using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Numerics;
using System.Xml;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.VariantTypes;
using XLibur.Excel.Drawings;
using XLibur.Excel.IO;
using XLibur.Excel.IO.Packaging;
using XLibur.Excel.RichText;
using XLibur.Excel.Tables;
using XLibur.Extensions;
using XLibur.Utils;
using Ap = DocumentFormat.OpenXml.ExtendedProperties;
using Op = DocumentFormat.OpenXml.CustomProperties;
using TC = DocumentFormat.OpenXml.Office2019.Excel.ThreadedComments;

namespace XLibur.Excel;

// ReSharper disable once InconsistentNaming
public partial class XLWorkbook
{
    private void Load(string file)
    {
        LoadSheets(file);
    }

    private void Load(Stream stream)
    {
        LoadSheets(stream);
    }

    private void LoadSheets(string fileName)
    {
        using var file = OpenToRead(fileName);
        LoadSheets(file);
    }

    private void LoadSheets(Stream stream)
    {
        if (!stream.CanSeek)
        {
            // The sizes of the entries are at the end of the archive. The zip reader copies a stream
            // that cannot seek all the same.
            using var copy = new MemoryStream();
            stream.CopyTo(copy);
            copy.Position = 0;
            LoadSheets(copy);
            return;
        }

        InflationLimit.Check(stream, _maxUncompressedSize);
        if (TryLoadFromReadOnlyPackage(stream))
            return;

        LoadPackage(() => Checked(SpreadsheetDocument.Open(stream, false)));
    }

    /// <summary>
    /// Opens a file as the SDK opens one to read it, so a caller sees the same sharing rules. The
    /// SDK is given this stream, never the path: from a path it rewrites a relationship target that
    /// is no URI in the file itself, which it then holds open for writing (#1110). From a stream it
    /// cannot write, it rewrites a copy of its own.
    /// </summary>
    private static FileStream OpenToRead(string fileName) =>
        File.Open(fileName, FileMode.Open, FileAccess.Read, FileShare.Read);

    /// <summary>
    /// Loads from a package opened directly rather than through the SDK's read-only open, which
    /// copies the whole package to a temporary file first. Returns false, having loaded nothing,
    /// when the package needs what that copy is for; see <see cref="ReadOnlyPackageOpener"/>.
    /// </summary>
    private bool TryLoadFromReadOnlyPackage(Stream stream)
    {
        using var package = ReadOnlyPackageOpener.TryOpen(stream);
        if (package is null)
            return false;

        if (BinaryWorkbook.IsBinaryWorkbook(package))
            throw BinaryWorkbook.NotSupported();

        LoadPackage(() => OpenGuarded(package));
        return true;
    }

    /// <summary>
    /// Opens the document of a package XLibur opened to read. From here on the SDK reads the
    /// package, so each part is checked before its first read (<see cref="PartDepthGuard"/>). Until
    /// here only readers that do not recurse have read it: the package's own, of the relationships
    /// and the core properties, and <see cref="DocumentPropertiesReader"/>.
    /// </summary>
    private static SpreadsheetDocument OpenGuarded(System.IO.Packaging.Package package) =>
        SpreadsheetDocument.Open(new DepthGuardedPackage(package));

    /// <summary>
    /// Checks a document the SDK opened from a package of its own, which gives no stream to guard:
    /// every part a reader can reach, now, but those left to their readers
    /// (<see cref="PartDepthGuard.CheckAllParts"/>). Until here the SDK has read the relationships
    /// and copied parts as bytes, and has loaded none.
    /// </summary>
    private static SpreadsheetDocument Checked(SpreadsheetDocument document)
    {
        try
        {
            PartDepthGuard.CheckAllParts(document);
            return document;
        }
        catch
        {
            document.Dispose();
            throw;
        }
    }

    /// <summary>
    /// Open a package and load it, converting the package reader's own exception types into
    /// <see cref="PartStructureException"/>. A caller of a public XLibur entry point should not
    /// have to catch a <c>DocumentFormat.OpenXml</c> type to handle a malformed file. The load is
    /// inside the conversion too, because the SDK checks a part's content type only when the
    /// part is first read (#970), and so is <paramref name="afterLoad"/>, which a template open
    /// needs (#1006).
    /// </summary>
    /// <param name="open">Opens the package.</param>
    /// <param name="afterLoad">Run on the package once it is loaded.</param>
    /// <param name="readsDocumentProperties">
    /// False for the read a load left for later: that load read the document properties, and the
    /// caller may have set them since.
    /// </param>
    private void LoadPackage(Func<SpreadsheetDocument> open, Action<SpreadsheetDocument>? afterLoad = null,
        bool readsDocumentProperties = true)
    {
        try
        {
            using var dSpreadsheet = open();
            PartChainGuard.Check(dSpreadsheet);
            try
            {
                LoadSpreadsheetDocument(dSpreadsheet, readsDocumentProperties);
                afterLoad?.Invoke(dSpreadsheet);
            }
            catch (InvalidDataException e)
            {
                // The part is looked for here, not in a filter: that runs before the SDK has
                // closed the stream of the part it refused.
                if (PartWithUnexpectedRoot(dSpreadsheet, e) is not { } partName)
                    throw;

                throw PartStructureException.UnexpectedRootElement(partName, e);
            }
        }
        catch (OpenXmlPackageException e)
        {
            throw PartStructureException.PackageCannotBeOpened(e);
        }
    }

    /// <summary>
    /// The first part whose root element the SDK refuses as it did in <paramref name="refusal"/>, or
    /// null. The SDK refuses a root with an <see cref="InvalidDataException"/> that does not name the
    /// part (#1128), so each part not yet loaded is loaded, and let go of again, until one fails with
    /// the same message. Any other <see cref="InvalidDataException"/>, such as a damaged zip entry,
    /// matches no part.
    /// </summary>
    private static string? PartWithUnexpectedRoot(SpreadsheetDocument dSpreadsheet, InvalidDataException refusal)
    {
        foreach (var part in dSpreadsheet.GetAllParts())
        {
            if (part.IsRootElementLoaded)
                continue;

            try
            {
                _ = part.RootElement;
                part.UnloadRootElement();
            }
            catch (InvalidDataException e) when (e.Message == refusal.Message)
            {
                return part.Uri.OriginalString;
            }
            catch (Exception e) when (e is InvalidDataException or XmlException or OpenXmlPackageException or IOException or InvalidOperationException)
            {
                // Some other fault, which is not the one the SDK refused.
            }
        }

        return null;
    }

    private void LoadSheetsFromTemplate(string fileName)
    {
        // A save out of a template writes a new package, so a sheet XLibur keeps but does not
        // model, such as a chartsheet, has no part to be written from unless the template's
        // package is kept for it (#527).
        LoadPackage(() => CreateFromTemplate(fileName), dSpreadsheet =>
        {
            if (UnsupportedSheets.Count > 0)
                _templateSheetSource = new(ClonePackage(dSpreadsheet), StandInTargets.Of(dSpreadsheet));
        });

        // If we load a workbook as a template, we have to treat it as a "new" workbook.
        // The original file will NOT be copied into place before changes are applied
        // Hence all loaded RelIds have to be cleared
        ResetAllRelIds();
    }

    /// <summary>
    /// Does what <see cref="SpreadsheetDocument.CreateFromTemplate"/> does, from a stream. That
    /// method opens the template from its path (see <see cref="OpenToRead"/>), and never disposes
    /// it, so a file the SDK had rewritten stayed open after the workbook was disposed. The template
    /// is read as a plain open reads a file, without the SDK's copy of it unless it needs that copy
    /// (<see cref="ReadOnlyPackageOpener"/>, #1124).
    /// </summary>
    private static SpreadsheetDocument CreateFromTemplate(string fileName)
    {
        try
        {
            using var file = OpenToRead(fileName);

            // The SDK refuses an encrypted file it opens from a path with this exception, and one
            // it is given as a stream with whatever the zip reader makes of it.
            if (IO.Encryption.EncryptedPackageContainer.IsCompoundFile(file))
                throw new OpenXmlPackageException("Encrypted packages are not supported.");

            InflationLimit.Check(file, LoadOptions.DefaultMaxUncompressedSize);

            // Refuses a package whose relationships or core properties the SDK cannot read. The
            // package it opens is given to the SDK unguarded, as the SDK's own open is: the clone
            // is checked before anything reads it.
            using var package = ReadOnlyPackageOpener.TryOpen(file);
            using var template = package is null ? SpreadsheetDocument.Open(file, false) : SpreadsheetDocument.Open(package);

            // The clone walks the template's parts by recursion.
            PartChainGuard.Check(template);

            var document = template.StrictRelationshipFound ? TransitionalClone(template, file) : template.Clone();
            if (document.DocumentType != SpreadsheetDocumentType.Workbook)
                document.ChangeDocumentType(SpreadsheetDocumentType.Workbook);

            return Checked(document);
        }
        catch (OpenXmlPackageException) when (BinaryWorkbook.IsBinaryWorkbook(fileName))
        {
            throw BinaryWorkbook.NotSupported();
        }
    }

    /// <summary>
    /// The clone of a Strict template, with its parts written in the Transitional form a save
    /// writes them in (see <see cref="OpenForEdit"/>).
    /// </summary>
    /// <remarks>
    /// The SDK reads a Strict part in Transitional namespaces only in a package where it found a
    /// Strict relationship. Its clone has the Transitional relationship types and the parts as the
    /// file had them, so the SDK refused the clone's workbook part (#1117). Each part is checked
    /// for depth before the conversion loads it.
    /// </remarks>
    private static SpreadsheetDocument TransitionalClone(SpreadsheetDocument template, Stream file)
    {
        PartDepthGuard.CheckAllParts(template);

        using var copy = new MemoryStream();
        file.Position = 0;
        file.CopyTo(copy);

        var (zip, transitional, converted) = OpenForEdit(copy, System.IO.Compression.CompressionLevel.NoCompression);
        using var _ = converted;
        try
        {
            using (transitional)
                return transitional.Clone();
        }
        finally
        {
            zip.Close();
        }
    }

    private static byte[] ClonePackage(SpreadsheetDocument document)
    {
        using var buffer = new MemoryStream();

        // Disposing the clone writes it out to the buffer.
        document.Clone(buffer).Dispose();
        return buffer.ToArray();
    }

    /// <remarks>
    /// Each sheet keeps the <c>sheetId</c> it was loaded with. The loader has already refused a file
    /// that declares an id twice (D35), and the sheets XLibur does not model keep theirs, so the ids
    /// are unique as they stand. Numbering the worksheets again from 1 gave a worksheet the id of a
    /// chartsheet that had a low one, and the writer, which finds a <c>&lt;sheet&gt;</c> element by
    /// its id, then took one sheet for the other (#527). A worksheet added later takes an id past all
    /// of them (D76).
    /// </remarks>
    private void ResetAllRelIds()
    {
        foreach (var pc in PivotCachesInternal)
            pc.WorkbookCacheRelId = null;

        foreach (var ws in WorksheetsInternal)
        {
            ws.RelId = null;
            ws.TakePartWithoutSheetData();
            ws.ForgetLoadedCells();

            foreach (var pt in ws.PivotTables.Cast<XLPivotTable>())
            {
                pt.CacheDefinitionRelId = null;
                pt.RelId = null;
            }

            foreach (var picture in ws.Pictures.Cast<XLPicture>())
                picture.RelId = null;

            foreach (var table in ws.Tables.Cast<XLTable>())
                table.RelId = null;

            foreach (var chart in ws.Charts.Cast<XLChart>())
            {
                chart.RelId = null;
                chart.IsNew = true;
            }
        }
    }

    /// <summary>
    /// Get the package's workbook part, or throw a <see cref="PartStructureException"/> naming it.
    /// The property is nullable for a reason: a well-formed package need not contain a workbook,
    /// and reading it can also fail when a relationship names a part the package does not hold.
    /// Neither case is a fault in XLibur, so neither may surface as a <see cref="NullReferenceException"/>
    /// or as a package-reader exception type.
    /// </summary>
    private static WorkbookPart GetWorkbookPart(SpreadsheetDocument dSpreadsheet)
    {
        WorkbookPart? workbookPart;
        try
        {
            workbookPart = dSpreadsheet.WorkbookPart;
        }
        catch (InvalidOperationException e)
        {
            throw PartStructureException.ReferencedPartIsMissing(e);
        }

        return workbookPart ?? throw PartStructureException.MissingPart("/xl/workbook.xml");
    }

    /// <summary>
    /// Loads the workbook. The calc engine hears of no cell the load writes, and learns at the end
    /// whether the load left any formula clean (#504).
    /// </summary>
    /// <remarks>
    /// Each sheet records its cells as soon as they are read, so a save can tell which sheets still
    /// hold what the file had (#702). The comments and images loaded after them are taken in here,
    /// at the end.
    /// </remarks>
    private void LoadSpreadsheetDocument(SpreadsheetDocument dSpreadsheet, bool readsDocumentProperties)
    {
        CalcEngine.BeginLoad();
        try
        {
            LoadSpreadsheetDocumentContent(dSpreadsheet, readsDocumentProperties);
        }
        finally
        {
            CalcEngine.EndLoad(this);
        }

        foreach (var ws in WorksheetsInternal)
            ws.RecordLoadedAnnotations();
    }

    private void LoadSpreadsheetDocumentContent(SpreadsheetDocument dSpreadsheet, bool readsDocumentProperties)
    {
        var context = new LoadContext();
        ShapeIdManager = new XLIdManager();
        if (readsDocumentProperties)
            SetProperties(dSpreadsheet);

        SharedStringEntry[]? sharedStrings = null;
        var workbookPart = GetWorkbookPart(dSpreadsheet);
        var shareStringPart = workbookPart.GetPartsOfType<SharedStringTablePart>().FirstOrDefault();
        if (shareStringPart is not null)
        {
            sharedStrings = SharedStringReader.Read(shareStringPart);

            if (sharedStrings.Length > 0)
                SharedStringTable.BeginLoad(sharedStrings.Length);
        }

        LoadWorkbookTheme(workbookPart.ThemePart, this);

        RichDataReader.LoadRichData(workbookPart, this, context);

        context.LoadDynamicArrayMetadata(workbookPart.CellMetadataPart?.Metadata);

        LoadCustomFileProperties(dSpreadsheet);

        if (workbookPart.Workbook!.WorkbookProperties is { } wbProps)
            Use1904DateSystem = OpenXmlHelper.GetBooleanValueAsBool(wbProps.Date1904, false);

        if (workbookPart.Workbook.FileSharing is { } wbFilesharing)
        {
            FileSharing.ReadOnlyRecommended =
                OpenXmlHelper.GetBooleanValueAsBool(wbFilesharing.ReadOnlyRecommended, false);
            FileSharing.UserName = wbFilesharing.UserName?.Value;
        }

        LoadWorkbookProtection(workbookPart.Workbook.WorkbookProtection, this);

        LoadCalculationProperties(workbookPart.Workbook.CalculationProperties);

        if (readsDocumentProperties)
            LoadExtendedFileProperties(dSpreadsheet);

        var s = workbookPart.WorkbookStylesPart?.Stylesheet;
        context.Styles = StylesheetData.From(s);

        var normalStyle = s?.CellStyles?.Elements<CellStyle>()
            .FirstOrDefault(x => x.BuiltinId is not null && x.BuiltinId.Value == 0);
        if (normalStyle != null)
        {
            // A cell style's xfId indexes cellStyleXfs, not cellXfs (#799).
            var normalStyleKey = StyleDecoder.DecodeCellStyleFormat((int)normalStyle.FormatId!.Value,
                context.Styles, ((XLStyle)Style).Key);
            Style = new XLStyle(null!, normalStyleKey);
        }

        // Excel measures the default width of a column in digits of the first font, not the Normal
        // style's (#786). ColumnWidth follows from it, measured when it is first asked for (#798).
        if (s?.Fonts?.GetFirstChild<Font>() is { } firstFont)
            SetFirstFont(new XLFont(StyleDecoder.FontKey(firstFont, XLFontValue.Default.Key)));

        // We loop through the sheets in 2 passes: first just to add the sheets and second to add all the data for the sheets.
        // We do this mainly because it skips a very costly calculation invalidation step, but it also make things more consistent,
        // e.g. when reading calculations that reference other sheets, we know that those sheets always already exist.
        // That consistency point isn't required yet but could be taken advantage of in the future.
        // Persons are workbook level and referenced by the threaded comments of every sheet, so they
        // have to be in place before the sheets are read.
        LoadPersons(workbookPart);

        var sheets = workbookPart.Workbook.Sheets;
        LoadSheetsPass1(workbookPart, sheets!);

        LoadSheetsPass2(workbookPart, sheets!, sharedStrings, context);

        LoadActiveTab(workbookPart.Workbook);

        DefinedNameReader.LoadDefinedNames(workbookPart.Workbook, this);

        PivotTableCacheDefinitionPartReader.Load(workbookPart, this, context);

        LoadPivotTables(workbookPart, sheets!, context);

        // Last, because a slicer binds to the pivot tables and tables it filters, and both have to
        // exist before it can find them.
        SlicerReader.LoadSlicers(workbookPart, sheets!, WorksheetsInternal);

        // Same ordering constraint as slicers: a timeline binds to the pivot tables it filters, and
        // they have to exist before it can find them.
        TimelineReader.LoadTimelines(workbookPart, sheets!, WorksheetsInternal);
    }

    private void LoadCustomFileProperties(SpreadsheetDocument dSpreadsheet)
    {
        if (dSpreadsheet.CustomFilePropertiesPart == null)
            return;

        foreach (var m in dSpreadsheet.CustomFilePropertiesPart.Properties!.Elements<Op.CustomDocumentProperty>())
        {
            var name = m.Name?.Value;

            if (string.IsNullOrWhiteSpace(name))
                continue;

            AddCustomProperty(name, m);
        }
    }

    private void AddCustomProperty(string name, Op.CustomDocumentProperty m)
    {
        object? value = m.FirstChild switch
        {
            VTLPWSTR v => v.Text,
            VTFileTime v => DateTime.ParseExact(v.Text, "yyyy'-'MM'-'dd'T'HH':'mm':'ssK", CultureInfo.InvariantCulture),
            VTDouble v => double.Parse(v.Text, CultureInfo.InvariantCulture),
            VTBool v => v.Text == "true",
            VTByte v => ParseInteger<sbyte>(v.Text),
            VTShort v => ParseInteger<short>(v.Text),
            VTInt32 v => ParseInteger<int>(v.Text),
            VTInteger v => ParseInteger<int>(v.Text),
            VTInt64 v => ParseInteger<long>(v.Text),
            VTUnsignedByte v => ParseInteger<byte>(v.Text),
            VTUnsignedShort v => ParseInteger<ushort>(v.Text),
            VTUnsignedInt32 v => ParseInteger<uint>(v.Text),
            VTUnsignedInteger v => ParseInteger<uint>(v.Text),
            VTUnsignedInt64 v => ParseInteger<ulong>(v.Text),
            _ => null
        };

        if (value is not null)
            CustomProperties.Add(new XLCustomProperty(this) { Name = name, Value = value, LinkTarget = m.LinkTarget?.Value });
        else
            CustomPropertiesInternal.AddUnmodeled(name, (Op.CustomDocumentProperty)m.CloneNode(true));
    }

    private static object? ParseInteger<T>(string text) where T : struct, IBinaryInteger<T> =>
        T.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value : null;

    private void LoadCalculationProperties(CalculationProperties? calculationProperties)
    {
        if (calculationProperties is null)
            return;

        if (calculationProperties.CalculationMode is { } calculateMode)
            CalculateMode = calculateMode.Value.ToXLibur();

        if (calculationProperties.CalculationOnSave is { } calculationOnSave)
            CalculationOnSave = calculationOnSave.Value;

        if (calculationProperties.ForceFullCalculation is { } forceFullCalculation)
            ForceFullCalculation = forceFullCalculation.Value;

        if (calculationProperties.FullCalculationOnLoad is { } fullCalculationOnLoad)
            FullCalculationOnLoad = fullCalculationOnLoad.Value;

        if (calculationProperties.FullPrecision is { } fullPrecision)
            FullPrecision = fullPrecision.Value;

        if (calculationProperties.ReferenceMode is { } referenceMode)
            ReferenceStyle = referenceMode.Value.ToXLibur();
    }

    private void LoadExtendedFileProperties(SpreadsheetDocument dSpreadsheet)
    {
        var efp = dSpreadsheet.ExtendedFilePropertiesPart;
        if (efp is { Properties: not null })
        {
            if (efp.Properties.Elements<Ap.Company>().Any())
                Properties.Company = efp.Properties.GetFirstChild<Ap.Company>()!.Text;

            if (efp.Properties.Elements<Ap.Manager>().Any())
                Properties.Manager = efp.Properties.GetFirstChild<Ap.Manager>()!.Text;
        }
    }

    private void LoadSheetsPass1(WorkbookPart workbookPart, Sheets sheets)
    {
        var position = 0;
        var declaredSheetIds = new HashSet<uint>();
        foreach (var dSheet in sheets.OfType<Sheet>())
        {
            position++;

            var (sheetName, sheetIdValue) = ValidateDeclaredSheet(dSheet, position, declaredSheetIds);
            declaredSheetIds.Add(sheetIdValue);

            AddDeclaredSheet(workbookPart, dSheet, sheetName, sheetIdValue, position);
        }
    }

    /// <summary>
    /// Rejects a <c>&lt;sheet&gt;</c> declaration that would leave the loaded workbook unwritable, and
    /// returns its required name and id.
    /// </summary>
    private (string SheetName, uint SheetId) ValidateDeclaredSheet(Sheet dSheet, int position,
        HashSet<uint> declaredSheetIds)
    {
        // `name` and `sheetId` are required by the format, and the `!` suppressions these
        // replaced only silenced the compiler — a <sheet> element omitting either is
        // well-formed XML and threw NullReferenceException straight out of the constructor,
        // which is the exact fault this whole change exists to remove. Raised by CodeRabbit's
        // review of this PR, not by the suite or by the fuzzer: the generator always writes
        // both attributes, so it cannot reach this (D42).
        if (dSheet.Name?.Value is not { } sheetName)
            throw PartStructureException.MissingAttribute("<sheet>", "name", position);

        if (dSheet.SheetId?.Value is not { } sheetIdValue)
            throw PartStructureException.MissingAttribute("<sheet>", "sheetId", position);

        // Sheet names out of a file get the loader's own rejection, not the public API's.
        //
        // Both checks below guard rules that are enforced elsewhere by throwing
        // ArgumentException naming 'sheetName' — correct for AddWorksheet("Sheet1"), where the
        // caller supplied that argument and can fix it, and wrong here, where the name came
        // out of a file the caller merely handed over. Naming a parameter they never passed
        // tells them nothing about which file is broken (D32, D33).
        if (!XLHelper.TryValidateSheetName(sheetName, out var invalidNameReason))
            throw PartStructureException.InvalidSheetName(invalidNameReason);

        // Both collections have to be consulted. A sheet XLibur cannot model is still declared
        // in the file and is still written back out, so a duplicate between an unsupported
        // sheet and a loaded one is a duplicate in the saved file even though neither
        // collection alone can see it. Checking only the worksheets let XLibur write a
        // workbook it then refused to read (D34).
        // Case-insensitively, because Excel sheet names are: a workbook cannot hold both
        // "Data" and "DATA", and XLWorksheets keys its collection with
        // StringComparer.OrdinalIgnoreCase. Comparing the unsupported sheets ordinally left
        // the two halves of this check disagreeing, so "Data" as a chartsheet followed by
        // "DATA" as a worksheet passed it and was written back out as a duplicate — D34 again,
        // through the one door its own fix left open. Raised by CodeRabbit's review of this PR.
        if (WorksheetsInternal.Contains(sheetName) ||
            UnsupportedSheets.Exists(s => XLHelper.SheetComparer.Equals(s.Name, sheetName)))
        {
            throw PartStructureException.DuplicateSheetName(sheetName);
        }

        // Sheet ids must be unique, and the write path silently depends on it:
        // WorkbookPartWriter.ReorderUnsupportedSheet locates a sheet element by sheetId alone
        // (`Elements<Sheet>().First(s => s.SheetId == id)`). Given two sheets sharing an id it
        // selects the wrong element, and the workbook XLibur writes out then declares one
        // sheet's name twice and drops the other's — a file XLibur cannot read back (D35).
        //
        // The precondition belongs at the door. Enforcing it here also keeps the writer's
        // lookup honest rather than making it defensive about a state that should never load.
        if (declaredSheetIds.Contains(sheetIdValue))
            throw PartStructureException.DuplicateSheetId(sheetIdValue);

        return (sheetName, sheetIdValue);
    }

    /// <summary>
    /// Adds a validated <c>&lt;sheet&gt;</c> declaration either as a worksheet or, when XLibur cannot
    /// load what backs it, as an unsupported sheet to copy through on save.
    /// </summary>
    private void AddDeclaredSheet(WorkbookPart workbookPart, Sheet dSheet, string sheetName, uint sheetIdValue,
        int position)
    {
        if (string.IsNullOrEmpty(dSheet.Id))
        {
            // Some non-Excel producers create sheets with empty relId.
            var emptySheet = WorksheetsInternal.Add(sheetName, position, sheetIdValue);
            if (dSheet.State != null)
                emptySheet.Visibility = dSheet.State.Value.ToXLibur();

            return;
        }

        // Although the relationship to worksheet is most common, there can be other types
        // than worksheet, e.g., chartSheet. Since we can't load them, add them to the list
        // of unsupported sheets and copy them when saving. See Codeplex #6932.
        //
        // A relationship id naming no part at all lands here too. The sheet element exists in
        // the source XML but nothing backs it, which is exactly the "cannot load, copy it
        // through" case — and treating it as such preserves the original element rather than
        // fabricating a sheet the file never had.
        if (!workbookPart.TryGetPartById(dSheet.Id.Value!, out var sheetPart) || sheetPart is not WorksheetPart)
        {
            UnsupportedSheets.Add(new UnsupportedSheet { SheetId = sheetIdValue, Position = position, Name = sheetName });

            // A ChartEx chart on a chartsheet is copied through with the sheet, so a sheet delete
            // must not take the hidden names it uses.
            if (sheetPart is ChartsheetPart { DrawingsPart: { } chartsheetDrawing })
                ChartReader.KeepChartDataNamesOfUnloadedCharts(chartsheetDrawing, new HashSet<string>(),
                    DefinedNamesInternal);

            return;
        }

        var ws = WorksheetsInternal.Add(sheetName, position, sheetIdValue);
        ws.RelId = dSheet.Id;

        if (dSheet.State != null)
            ws.Visibility = dSheet.State.Value.ToXLibur();
    }

    private void LoadSheetsPass2(
        WorkbookPart workbookPart,
        Sheets sheets,
        SharedStringEntry[]? sharedStrings,
        LoadContext context)
    {
        var styles = context.Styles;
        var cells = new LoadedCellContext(sharedStrings, context.StyleCache, Use1904DateSystem,
            context.DynamicArrayCmIndexes);
        context.CellDeferral = new CellDeferral(cells, _eagerLoad, _recalculatesAtLoad, context.HasRichData);

        foreach (var dSheet in sheets.OfType<Sheet>())
        {
            if (string.IsNullOrEmpty(dSheet.Id))
            {
                // Some non-Excel producers create sheets with empty relId.
                continue;
            }

            // Although the relationship to worksheet is most common, there can be other types
            // than worksheet, e.g., chartSheet. Since we can't load them, add them to a list
            // of unsupported sheets and copy them when saving. See Codeplex #6932.
            // A relationship id naming no part is skipped for the same reason.
            if (!workbookPart.TryGetPartById(dSheet.Id.Value!, out var sheetPart) ||
                sheetPart is not WorksheetPart worksheetPart)
            {
                continue;
            }

            var sheetName = dSheet.Name!.Value!;

            // By raw name: this is the name attribute of <sheet>, not a name out of a formula, so
            // it must not be unescaped. A legal name containing '' unescaped to a name no sheet
            // has, and this branch then skipped the sheet's contents entirely — the sheet loaded,
            // empty, with nothing reported (D40).
            if (!WorksheetsInternal.TryGetWorksheetByRawName(sheetName, out var ws))
            {
                // This shouldn't be possible, as all worksheets should have already been added in the loop before this loop
                continue;
            }

            StyleDecoder.ApplyStyle(ws, 0, styles);

            context.SheetColumnWidths = new StatedColumnWidths();
            LoadWorksheetElements(worksheetPart, ws, cells, context);

            // Before the cells are recorded as the file had them: the error is what the file holds.
            LoadRichValueErrors(ws);

            // Before anything else writes a cell: loading a table, for one, names empty header cells
            // after their fields, and the file's cells do not hold those names.
            ws.RecordLoadedCells();

            // Hydrate in-cell images from rich data metadata
            LoadRichValueImages(context, ws);

            ws.ConditionalFormats.ReorderAccordingToOriginalPriority();

            LoadTables(worksheetPart, ws);

            DrawingPartReader.LoadDrawings(worksheetPart, ws, context);

            ChartReader.LoadCharts(worksheetPart, ws);

            LoadComments(worksheetPart, ws);

            LoadThreadedComments(worksheetPart, ws);
        }
    }

    private void LoadWorksheetElements(
        WorksheetPart worksheetPart,
        XLWorksheet ws,
        LoadedCellContext cells,
        LoadContext context)
    {
        var elementContext = new WorksheetElementContext
        {
            Part = worksheetPart,
            Worksheet = ws,
            Styles = context.Styles,
            Load = context,
            Workbook = this,
        };

        using (var partBuffer = WorksheetPartBuffer.TryRead(worksheetPart))
        {
            if (partBuffer is not null && TryLoadWorksheetFromBuffer(partBuffer, in elementContext, cells))
                return;

            if (partBuffer is null && TryLoadLargeWorksheet(in elementContext, cells))
                return;
        }

        // The locator did not place <sheetData>, so the part cannot be split around it.
        // Pass 1: structural elements via the OpenXML SDK reader (the proven DOM path). The
        // <sheetData> hot path is skipped here and read in pass 2. Structural elements such as
        // <cols> are parsed here (before pass 2 runs), so column styles are already available
        // when cells resolve their inherited style.
        using (var reader = OpenWholePartReader(worksheetPart))
        {
            var elementState = default(WorksheetElementState);
            LoadStructuralElements(reader, in elementContext, ref elementState, StructuralElements.All);
        }

        if (!LoadBehaviour.ScansCells)
        {
            LoadSheetDataRaw(worksheetPart, cells, ws);
            return;
        }

        // Pass 2. Unchecked: pass 1 checked the part's depth, and the scanner does not recurse.
        using var scan = WorksheetSheetDataReader.TryScanToSheetData(
            () => PartDepthGuard.OpenUnchecked(worksheetPart), PartName(in elementContext));
        if (scan is { IsEmptyElement: false })
            WorksheetSheetDataReader.ScanSheetDataRows(scan, cells, ws, InheritedStyles.Capture(ws));
    }

    /// <summary>
    /// Loads a worksheet from its inflated part, tokenising the cells once. Returns false, having
    /// loaded nothing, when a tokeniser does not find <c>&lt;sheetData&gt;</c> where
    /// <see cref="SheetDataLocator"/> put it; the caller then streams the part instead.
    /// </summary>
    /// <remarks>
    /// The structural elements are read from the part with the cells cut out, and that copy is kept
    /// for the first save, which would otherwise read the part again to cut them out itself.
    /// </remarks>
    private static bool TryLoadWorksheetFromBuffer(
        WorksheetPartBuffer partBuffer,
        in WorksheetElementContext elementContext,
        LoadedCellContext cells)
    {
        if (LoadBehaviour.ScansCells)
        {
            using var scan = WorksheetSheetDataReader.TryScanToSheetData(partBuffer.OpenRead,
                PartName(in elementContext), partBuffer.SheetData.Start);
            if (scan is null)
                return false;

            LoadWorksheetFromSplitPart(!scan.IsEmptyElement,
                (ws, inherited) => WorksheetSheetDataReader.ScanSheetDataRows(scan, cells, ws, inherited),
                partBuffer, in elementContext);
            return true;
        }

        using var cellStream = partBuffer.OpenRead();
        using var cellReader = WorksheetSheetDataReader.CreateReader(cellStream);

        if (!WorksheetSheetDataReader.MoveToLocatedSheetData(cellReader, partBuffer.SheetData.Prefix))
            return false;

        LoadWorksheetFromSplitPart(!cellReader.IsEmptyElement, ReadCellsFrom(cellReader, cells), partBuffer,
            in elementContext);
        return true;
    }

    private static void LoadWorksheetFromSplitPart(bool hasCells, Action<XLWorksheet, InheritedStyles> readCells,
        WorksheetPartBuffer partBuffer, in WorksheetElementContext elementContext)
    {
        var withoutSheetData = CheckedMarkup.Check(partBuffer.CopyWithoutSheetData(), PartName(in elementContext));
        LoadWorksheetFromSplitPart(hasCells, readCells, withoutSheetData, () => withoutSheetData, in elementContext,
            partBuffer);
    }

    /// <summary>Reads the rows of the <c>&lt;sheetData&gt;</c> that <paramref name="cellReader"/> is on.</summary>
    private static Action<XLWorksheet, InheritedStyles> ReadCellsFrom(XmlReader cellReader, LoadedCellContext cells) =>
        (ws, inherited) =>
        {
            cellReader.Read(); // Move into <sheetData> (first <row> or </sheetData>).
            WorksheetSheetDataReader.LoadSheetDataRows(cellReader, cells, ws, inherited);
        };

    /// <summary>
    /// Loads a worksheet whose part is too large to buffer (#723) the way
    /// <see cref="TryLoadWorksheetFromBuffer"/> loads a smaller one, without holding the part: the
    /// cells are read from <see cref="PartWithoutSheetDataReader"/>, which makes the copy without
    /// them as the part passes, so the part is inflated once. Returns false, having loaded nothing, for
    /// a part that is not too large to buffer, or whose <c>&lt;sheetData&gt;</c> start tag cannot be
    /// placed exactly.
    /// </summary>
    /// <remarks>
    /// Keeping the copy lets the first save leave an unchanged sheet's part as it was (#702, tier 1).
    /// Tier 2 still needs the part buffered, so a changed large sheet has its cells written from the
    /// model. A copy refused once the cells are read, for a comment among them, say, is not kept,
    /// and the elements after the cells are read from the part instead.
    /// </remarks>
    private static bool TryLoadLargeWorksheet(
        in WorksheetElementContext elementContext,
        LoadedCellContext cells)
    {
        // Unchecked: the cells go to a reader that does not recurse, and the markup around them to
        // the SDK as CheckedMarkup.
        using var stream = PartDepthGuard.OpenUnchecked(elementContext.Part);
        if (!IsTooLargeToBuffer(stream))
            return false;

        using var part = PartWithoutSheetDataReader.TryOpen(stream, out var sheetData);
        if (part is null)
            return false;

        var partName = PartName(in elementContext);
        if (LoadBehaviour.ScansCells)
        {
            var worksheetPart = elementContext.Part;
            using var scan = WorksheetSheetDataReader.TryScanToSheetData(part,
                () => PartDepthGuard.OpenUnchecked(worksheetPart), partName, sheetData.Start);
            if (scan is null)
                return false;

            LoadLargeWorksheet(part, !scan.IsEmptyElement,
                (ws, inherited) => WorksheetSheetDataReader.ScanSheetDataRows(scan, cells, ws, inherited),
                partName, in elementContext);
            return true;
        }

        using var cellReader = WorksheetSheetDataReader.CreateReader(part);
        if (!WorksheetSheetDataReader.MoveToLocatedSheetData(cellReader, sheetData.Prefix))
            return false;

        LoadLargeWorksheet(part, !cellReader.IsEmptyElement, ReadCellsFrom(cellReader, cells), partName,
            in elementContext);
        return true;
    }

    private static void LoadLargeWorksheet(PartWithoutSheetDataReader part, bool hasCells,
        Action<XLWorksheet, InheritedStyles> readCells, string partName, in WorksheetElementContext elementContext) =>
        LoadWorksheetFromSplitPart(hasCells, readCells, CheckedMarkup.Check(part.MarkupBeforeCells, partName),
            () => part.ReadToEndAndTakeCopy() is { } copy ? CheckedMarkup.Check(copy, partName) : null,
            in elementContext, buffered: null);

    private static string PartName(in WorksheetElementContext elementContext) => elementContext.Part.Uri.OriginalString;

    /// <summary>
    /// Is the part longer than <see cref="WorksheetPartBuffer"/> buffers? False also when its stream
    /// does not know its length, which the buffer does not read either.
    /// </summary>
    private static bool IsTooLargeToBuffer(Stream stream)
    {
        try
        {
            return WorksheetPartBuffer.IsTooLarge(stream.Length);
        }
        catch (NotSupportedException)
        {
            return false;
        }
    }

    /// <summary>
    /// Loads the structural elements ahead of the cells, then the cells with
    /// <paramref name="readCells"/>, then the elements after them, and keeps the copy for the first
    /// save.
    /// </summary>
    /// <remarks>
    /// The cells resolve their inherited style against <c>&lt;cols&gt;</c>, which comes before
    /// <c>&lt;sheetData&gt;</c>. Nothing after it, such as merges, hyperlinks or the autofilter,
    /// depends on whether the cells are loaded yet, so those can follow the cells, and a part too
    /// large to buffer is read through once.
    /// </remarks>
    /// <param name="hasCells">Whether <c>&lt;sheetData&gt;</c> has content.</param>
    /// <param name="readCells">
    /// Reads the content of <c>&lt;sheetData&gt;</c> into a worksheet, against the styles its cells inherit.
    /// </param>
    /// <param name="markupBeforeCells">
    /// The part with <c>&lt;sheetData&gt;</c> reduced to an empty element, at least up to that element.
    /// </param>
    /// <param name="readWithoutSheetData">
    /// Returns the whole of that copy once the cells are read, or null when it was refused.
    /// </param>
    /// <param name="elementContext">The worksheet being loaded.</param>
    /// <param name="buffered">
    /// The whole part, when it is buffered. The cells of such a sheet can be left in a copy of its
    /// bytes until they are first read (<see cref="CellDeferral.TryDefer"/>).
    /// </param>
    private static void LoadWorksheetFromSplitPart(
        bool hasCells,
        Action<XLWorksheet, InheritedStyles> readCells,
        CheckedMarkup markupBeforeCells,
        Func<CheckedMarkup?> readWithoutSheetData,
        in WorksheetElementContext elementContext,
        WorksheetPartBuffer? buffered)
    {
        var worksheetPart = elementContext.Part;
        var elementState = default(WorksheetElementState);
        using (var reader = OpenMarkupReader(markupBeforeCells, worksheetPart))
            LoadStructuralElements(reader, in elementContext, ref elementState, StructuralElements.BeforeCells);

        if (hasCells)
        {
            // Here, where the cells are read, and not sooner: making the columns of <cols> reads
            // the sheet's rows, and a sheet that already waited would read its cells for it.
            var ws = elementContext.Worksheet;
            var inherited = InheritedStyles.Capture(ws);
            var pending = buffered is null
                ? null
                : elementContext.Load.CellDeferral?.TryDefer(buffered, worksheetPart, inherited);
            if (pending is not null)
                ws.Internals.CellsCollection.Defer(pending);
            else
                readCells(ws, inherited);
        }

        var withoutSheetData = readWithoutSheetData();
        using (var reader = withoutSheetData is { } markupAfterCells
                   ? OpenMarkupReader(markupAfterCells, worksheetPart)
                   : OpenWholePartReader(worksheetPart))
        {
            LoadStructuralElements(reader, in elementContext, ref elementState, StructuralElements.AfterCells);
        }

        if (withoutSheetData is { } kept)
            elementContext.Worksheet.KeepPartWithoutSheetData(kept);
    }

    private static OpenXmlPartReader OpenMarkupReader(CheckedMarkup markup, WorksheetPart worksheetPart) =>
        new(markup.OpenRead(), worksheetPart.Features, new OpenXmlPartReaderOptions { CloseStream = true });

    /// <summary>
    /// Opens the SDK's reader over a worksheet part whose cells could not be cut out of it. The SDK
    /// loads the elements around the cells from the part itself, so the whole part is checked first.
    /// </summary>
    private static OpenXmlPartReader OpenWholePartReader(WorksheetPart worksheetPart)
    {
        PartDepthGuard.Check(worksheetPart);
        return new OpenXmlPartReader(worksheetPart);
    }

    /// <summary>Which of a worksheet's structural elements <see cref="LoadStructuralElements"/> loads.</summary>
    private enum StructuralElements
    {
        /// <summary>Every one.</summary>
        All,

        /// <summary>Those ahead of <c>&lt;sheetData&gt;</c>; the reader stops on it.</summary>
        BeforeCells,

        /// <summary>Those after <c>&lt;sheetData&gt;</c>.</summary>
        AfterCells,
    }

    private static void LoadStructuralElements(OpenXmlPartReader reader, in WorksheetElementContext elementContext,
        ref WorksheetElementState elementState, StructuralElements which)
    {
        var loading = which != StructuralElements.AfterCells;
        while (reader.Read())
        {
            // Skipped wholesale, without descending:
            //  - CustomSheetViews carries its own auto filter data and more, ignored for now.
            //  - SheetData is read by the raw reader.
            // ReadNextSibling leaves the reader *on* the next sibling rather than needing
            // another Read, which is why this is a leading loop rather than a `continue`.
            while (reader.ElementType == typeof(CustomSheetViews) || reader.ElementType == typeof(SheetData))
            {
                if (reader.ElementType == typeof(SheetData))
                {
                    // The elements after it are loaded once the cells are.
                    if (which == StructuralElements.BeforeCells)
                        return;

                    loading = true;
                }

                reader.ReadNextSibling();
            }

            if (loading)
                WorksheetElementReader.TryLoad(reader, in elementContext, ref elementState);
        }
    }

    /// <summary>
    /// Reads the <c>&lt;sheetData&gt;</c> rows and cells from a raw <see cref="XmlReader"/> opened
    /// over the worksheet part stream. See <see cref="WorksheetSheetDataReader.LoadSheetDataRows"/>.
    /// </summary>
    /// <remarks>
    /// Opening a second stream over the part and rescanning to <c>&lt;sheetData&gt;</c> is close to
    /// free — measured at 0.05–0.65 ms per load across sheet shapes, because everything ahead of
    /// <c>&lt;sheetData&gt;</c> is small. Collapsing the two passes into one is therefore not worth
    /// the loader rewrite it would take.
    /// </remarks>
    private static void LoadSheetDataRaw(WorksheetPart worksheetPart, LoadedCellContext cells, XLWorksheet ws)
    {
        using var stream = worksheetPart.GetStream(FileMode.Open, FileAccess.Read);
        using var reader = WorksheetSheetDataReader.CreateReader(stream);

        while (reader.Read())
        {
            if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "sheetData"
                || !OpenXmlConst.IsMainSsNs(reader.NamespaceURI))
                continue;

            if (reader.IsEmptyElement)
                return;

            reader.Read(); // Move into <sheetData> (first <row> or </sheetData>).
            WorksheetSheetDataReader.LoadSheetDataRows(reader, cells, ws, InheritedStyles.Capture(ws));
            return;
        }
    }

    /// <summary>
    /// Reads each error newer than Excel 2007 the file holds: <c>#VALUE!</c>, with a vm index whose rich
    /// value names the error, as Excel writes <c>#CALC!</c> or <c>#SPILL!</c>. The cell keeps the index,
    /// which the save numbers again.
    /// </summary>
    private static void LoadRichValueErrors(XLWorksheet ws)
    {
        var errors = ws.Workbook.ErrorRichValues;
        if (errors.Count == 0)
            return;

        var cellsCollection = ws.Internals.CellsCollection;
        foreach (var point in cellsCollection.GetValueMetaPoints())
        {
            var vm = cellsCollection.MiscSlice[point].ValueMetaIndex!.Value;
            if (errors.TryGetValue(vm, out var richValue) && cellsCollection.ValueSlice.GetCellValue(point).IsError)
                cellsCollection.ValueSlice.SetCellValue(point, richValue.Error);
        }
    }

    private static void LoadRichValueImages(LoadContext context, XLWorksheet ws)
    {
        // Hydrate in-cell images from rich data metadata
        if (context.RichValueImages is not null)
        {
            foreach (var cell in ws.Internals.CellsCollection.GetCells(c => c.ValueMetaIndex is not null))
            {
                if (context.RichValueImages.TryGetValue(cell.ValueMetaIndex!.Value, out var cellImage))
                {
                    cell.CellImage = cellImage;
                }
            }
        }
    }

    private static void LoadTables(WorksheetPart worksheetPart, XLWorksheet ws)
    {
        foreach (var tableDefinitionPart in worksheetPart.TableDefinitionParts)
        {
            var relId = worksheetPart.GetIdOfPart(tableDefinitionPart);
            LoadSingleTable(tableDefinitionPart.Table!, relId, ws);
        }
    }

    private static void LoadSingleTable(Table dTable, string relId, XLWorksheet ws)
    {
        var reference = dTable.Reference!.Value!;
        var tableName = dTable.Name?.Value ?? dTable.DisplayName?.Value ?? string.Empty;
        if (string.IsNullOrWhiteSpace(tableName))
            throw new InvalidDataException("The table name is missing.");

        var range = ws.Range(reference)!;
        XLTable xlTable;
        if (dTable.HeaderRowCount is not null && dTable.HeaderRowCount == 0)
        {
            // Not through ws.Table, which makes the first row a header: it names the row's empty
            // cells after the fields, and puts a row below a table of one row (#750).
            xlTable = ws.LoadTableWithoutHeaderRow(range, tableName);
            xlTable.AddFields(dTable.TableColumns!.Cast<TableColumn>()
                .Select(t => TableColumnName.Decode(t.Name!.Value!)));
        }
        else
        {
            xlTable = (XLTable)ws.Table(range, tableName, addToTables: true, setAutofilter: false, validateOverlap: false);
            xlTable.InitializeAutoFilter();
        }

        xlTable.RelId = relId;
        LoadTableIds(dTable, xlTable);

        if (dTable.TotalsRowCount is not null && dTable.TotalsRowCount.Value > 0)
            xlTable.HydrateShowTotalsRow(true);

        LoadTableStyleInfo(dTable, xlTable);
        LoadTableAutoFilter(dTable, xlTable);
        LoadTableTotalsRow(dTable, xlTable);
    }

    private static void LoadTableIds(Table dTable, XLTable xlTable)
    {
        xlTable.Id = dTable.Id?.Value;

        var columnCount = xlTable.ColumnCount();
        var position = 0;
        foreach (var tableColumn in dTable.TableColumns?.Elements<TableColumn>() ?? [])
        {
            if (position == columnCount)
                break;

            ((XLTableField)xlTable.Field(position++)).Id = tableColumn.Id?.Value;
        }
    }

    private static void LoadTableAutoFilter(Table dTable, XLTable xlTable)
    {
        if (dTable.AutoFilter is not null)
        {
            xlTable.ShowAutoFilter = true;
            WorksheetElementReader.LoadAutoFilterColumns(dTable.AutoFilter, xlTable.AutoFilter);
        }
        else
        {
            xlTable.ShowAutoFilter = false;
        }
    }

    private static void LoadTableTotalsRow(Table dTable, XLTable xlTable)
    {
        if (!xlTable.ShowTotalsRow)
        {
            if (xlTable.AutoFilter is not null)
                xlTable.AutoFilter.Range = xlTable.Worksheet.Range(xlTable.RangeAddress);

            return;
        }

        foreach (var tableColumn in dTable.TableColumns!.Cast<TableColumn>())
            LoadTotalsRowField(tableColumn, xlTable);

        if (xlTable.AutoFilter is not null)
            xlTable.AutoFilter.Range = xlTable.Worksheet.Range(
                xlTable.RangeAddress.FirstAddress.RowNumber, xlTable.RangeAddress.FirstAddress.ColumnNumber,
                xlTable.RangeAddress.LastAddress.RowNumber - 1,
                xlTable.RangeAddress.LastAddress.ColumnNumber);
    }

    private static void LoadTotalsRowField(TableColumn tableColumn, XLTable xlTable)
    {
        var tableColumnName = TableColumnName.Decode(tableColumn.Name!.Value!);
        var field = (XLTableField)xlTable.Field(tableColumnName);

        if (tableColumn.TotalsRowFunction is not null)
            field.LoadTotalsRowFunction(tableColumn.TotalsRowFunction.Value.ToXLibur());

        if (tableColumn.TotalsRowFormula is not null)
            field.LoadTotalsRowFormula(tableColumn.TotalsRowFormula.Text);

        if (tableColumn.TotalsRowLabel?.Value is { } label)
            field.LoadTotalsRowLabel(label);
    }

    private static void LoadTableStyleInfo(Table dTable, XLTable xlTable)
    {
        if (dTable.TableStyleInfo is not { } info)
        {
            xlTable.Theme = XLTableTheme.None;
            xlTable.ShowRowStripes = false;
            xlTable.ShowColumnStripes = false;
            xlTable.EmphasizeFirstColumn = false;
            xlTable.EmphasizeLastColumn = false;
            return;
        }

        if (info.ShowFirstColumn != null)
            xlTable.EmphasizeFirstColumn = info.ShowFirstColumn.Value;
        if (info.ShowLastColumn != null)
            xlTable.EmphasizeLastColumn = info.ShowLastColumn.Value;
        if (info.ShowRowStripes != null)
            xlTable.ShowRowStripes = info.ShowRowStripes.Value;
        if (info.ShowColumnStripes != null)
            xlTable.ShowColumnStripes = info.ShowColumnStripes.Value;

        if (info.Name != null)
        {
            var theme = XLTableTheme.FromName(info.Name.Value!);
            xlTable.Theme = theme ?? new XLTableTheme(info.Name.Value!);
        }
        else
            xlTable.Theme = XLTableTheme.None;
    }

    private void LoadComments(WorksheetPart worksheetPart, XLWorksheet ws)
    {
        if (worksheetPart.WorksheetCommentsPart != null)
        {
            var root = worksheetPart.WorksheetCommentsPart.Comments!;
            var authors = root.GetFirstChild<Authors>()!.ChildElements.OfType<Author>().ToList();
            var comments = root.GetFirstChild<CommentList>()!.ChildElements.OfType<Comment>().ToList();

            var shapes = DrawingPartReader.GetCommentShapes(worksheetPart);

            // A note's shape names its cell. The two parts need not list notes in the same order
            // (EditingComments.xlsx lists comments by row and shapes by column), so pairing them by
            // position gave C1 the box of B3. A shape that names no cell still pairs by position.
            var shapesByCell = new Dictionary<(int Row, int Column), XElement>();
            foreach (var shape in shapes)
            {
                if (DrawingPartReader.ReadNoteCell(shape) is { } cell)
                    shapesByCell.TryAdd(cell, shape);
            }

            for (var i = 0; i < comments.Count; i++)
            {
                var address = ws.Cell(comments[i].Reference!)!.Address;
                var shape = shapesByCell.GetValueOrDefault((address.RowNumber, address.ColumnNumber));
                if (shape is null && i < shapes.Count && DrawingPartReader.ReadNoteCell(shapes[i]) is null)
                    shape = shapes[i];

                LoadSingleComment(comments[i], shape, authors, ws);
            }
        }
    }

    private void LoadSingleComment(Comment c, XElement? shape, List<Author> authors, XLWorksheet ws)
    {
        // find cell by reference
        var cell = ws.Cell(c.Reference!);

        var shapeIdString = shape?.Attribute("id")?.Value;
        if (shapeIdString?.StartsWith("_x0000_s") ?? false)
            shapeIdString = shapeIdString[8..];

        int? shapeId = int.TryParse(shapeIdString, out var sid) ? sid : null;
        var xlComment = cell!.CreateComment(shapeId);

        xlComment.Author = authors[(int)c.AuthorId!.Value].InnerText;
        ShapeIdManager.Add(xlComment.ShapeId);

        var commentTextNode = c.GetFirstChild<CommentText>()!;
        var runs = commentTextNode.Elements<Run>();
        foreach (var run in runs)
        {
            var runProperties = run.RunProperties;
            var text = XmlEncoder.DecodeString(run.Text!.InnerText.FixNewLines());
            var rt = xlComment.AddText(text);
            var stated = StyleDecoder.ApplyRunFont(runProperties, rt);
            ((XLRichString)rt).SetStatedProperties(stated);
        }

        // Comments can have text not wrapped in a Run element (e.g., Google Sheets exports)
        if (commentTextNode.Text != null)
        {
            var plainText = XmlEncoder.DecodeString(commentTextNode.Text.Text.FixNewLines());
            xlComment.AddText(plainText);
        }

        if (shape != null)
        {
            DrawingPartReader.LoadShapeProperties(xlComment, shape);

            var clientData = shape.Elements().First(e => e.Name.LocalName == "ClientData");
            DrawingPartReader.LoadClientData(xlComment, clientData);

            var textBox = shape.Elements().FirstOrDefault(e => e.Name.LocalName == "textbox");
            if (textBox is not null)
                DrawingPartReader.LoadTextBox(xlComment, textBox, DpiX, DpiY);

            var alt = shape.Attribute("alt");
            if (alt != null) xlComment.Style.Web.SetAlternateText(alt.Value);

            DrawingPartReader.LoadColorsAndLines(xlComment, shape);
            xlComment.StartArrow = DrawingPartReader.ReadNoteStartArrow(shape);

            // Last, once the note's position, size and text are all loaded: they decide the anchor.
            if (DrawingPartReader.ReadNoteAnchor(clientData) is { } fileAnchor)
                xlComment.LoadedAnchor = new LoadedNoteAnchor(fileAnchor, VmlDrawingPartWriter.ComputeAnchor(cell, xlComment));
        }

        if (ReadCommentPropertiesMarkup(c) is { Count: > 0 } markup)
            xlComment.LoadedProperties = new LoadedCommentProperties(markup, NoteProperties.Of(cell, xlComment));
    }

    /// <summary>
    /// Every element of a comment besides its text: a <c>commentPr</c>, or the
    /// <c>mc:AlternateContent</c> LibreOffice wraps one in. An <c>mc:Choice</c> names in its
    /// <c>Requires</c> a prefix the comment or the part's root declares, and markup compatibility
    /// rejects a prefix nothing declares, so each element takes the declarations in scope along.
    /// </summary>
    private static List<XElement> ReadCommentPropertiesMarkup(Comment c)
    {
        var markup = new List<XElement>();
        foreach (var element in c.ChildElements.Where(e => e is not CommentText))
        {
            var kept = XElement.Parse(element.OuterXml);
            for (OpenXmlElement? ancestor = c; ancestor is not null; ancestor = ancestor.Parent)
            {
                foreach (var (prefix, uri) in ancestor.NamespaceDeclarations)
                {
                    if (prefix.Length > 0 && kept.GetNamespaceOfPrefix(prefix) is null)
                        kept.Add(new XAttribute(XNamespace.Xmlns + prefix, uri));
                }
            }

            markup.Add(kept);
        }

        return markup;
    }

    /// <summary>
    /// Reads <c>xl/persons/person.xml</c>, the workbook-level list of identities that threaded
    /// comments are attributed to.
    /// </summary>
    private void LoadPersons(WorkbookPart workbookPart)
    {
        foreach (var personPart in workbookPart.GetPartsOfType<WorkbookPersonPart>())
        {
            var personList = personPart.PersonList;
            if (personList is null)
                continue;

            foreach (var person in personList.Elements<TC.Person>())
            {
                // A person without a parsable id cannot be referenced by a threaded comment, so
                // there is nothing meaningful to attach it to.
                if (!TryParseGuid(person.Id?.Value, out var id))
                    continue;

                PersonsInternal.AddOrGet(
                    id,
                    person.DisplayName?.Value ?? string.Empty,
                    person.UserId?.Value,
                    person.ProviderId?.Value);
            }
        }
    }

    /// <summary>
    /// Reads the threaded comments of a sheet into the cell model. Excel pairs every thread with a
    /// legacy note carrying "[Threaded comment]" boilerplate so that older versions show something;
    /// that note is taken off the cell here and kept only for its shape, because the thread is what
    /// the user model exposes.
    /// </summary>
    private void LoadThreadedComments(WorksheetPart worksheetPart, XLWorksheet ws)
    {
        foreach (var threadedComments in worksheetPart.WorksheetThreadedCommentsParts
            .Select(p => p.ThreadedComments)
            .Where(tc => tc is not null))
        {
            // Roots have no parentId; replies point at their root through it. A file may list them
            // in any order, so roots are created first and replies attached afterwards.
            var all = threadedComments!.Elements<TC.ThreadedComment>().ToList();
            var rootsById = new Dictionary<Guid, XLThreadedComment>();

            foreach (var tc in all)
            {
                if (tc.ParentId is not null)
                    continue;

                if (LoadThreadRoot(tc, ws) is { } root)
                    rootsById[root.Id] = root;
            }

            LoadThreadReplies(all, rootsById);
        }
    }

    private XLThreadedComment? LoadThreadRoot(TC.ThreadedComment tc, XLWorksheet ws)
    {
        var reference = tc.Ref?.Value;
        if (string.IsNullOrEmpty(reference) || !TryParseGuid(tc.Id?.Value, out var id))
            return null;

        var cell = ws.Cell(reference);
        if (cell is null)
            return null;

        var author = ResolvePerson(tc.PersonId?.Value);

        // The paired fallback note was loaded moments ago by LoadComments. Move it onto the thread
        // so that its position and size survive a round trip, and take it off the cell so that
        // HasComment reports what the user actually sees.
        var fallbackNote = cell.SliceComment;
        cell.SliceComment = null;

        var root = new XLThreadedComment(ws, id, author, tc.ThreadedCommentText?.InnerText ?? string.Empty,
            ParseThreadedCommentDate(tc.DT?.Value))
        {
            LegacyNote = fallbackNote,
            MentionsXml = tc.ThreadedCommentMentions?.OuterXml
        };

        if (tc.Done?.Value == true)
            root.Resolved = true;

        cell.SliceThreadedComment = root;
        return root;
    }

    private void LoadThreadReplies(List<TC.ThreadedComment> all, Dictionary<Guid, XLThreadedComment> rootsById)
    {
        // Excel writes replies in thread order, but the schema does not guarantee it, so sort by
        // timestamp to get a deterministic order regardless of producer.
        foreach (var tc in all
            .Where(tc => tc.ParentId is not null)
            .OrderBy(tc => ParseThreadedCommentDate(tc.DT?.Value)))
        {
            if (!TryParseGuid(tc.ParentId?.Value, out var parentId) ||
                !rootsById.TryGetValue(parentId, out var root))
            {
                // A reply whose root is missing has nothing to attach to. Excel does not produce
                // this, but a damaged or hand-edited file can.
                continue;
            }

            if (!TryParseGuid(tc.Id?.Value, out var id))
                continue;

            var reply = root.AddLoadedReply(
                id,
                ResolvePerson(tc.PersonId?.Value),
                tc.ThreadedCommentText?.InnerText ?? string.Empty,
                ParseThreadedCommentDate(tc.DT?.Value));

            reply.MentionsXml = tc.ThreadedCommentMentions?.OuterXml;
        }
    }

    /// <summary>
    /// Returns the person a threaded comment is attributed to, inventing a placeholder when the
    /// file references an id that <c>person.xml</c> does not define. Losing the comment over a
    /// dangling reference would be worse than showing it without a real author.
    /// </summary>
    private XLPerson ResolvePerson(string? personId)
    {
        if (TryParseGuid(personId, out var id))
        {
            if (PersonsInternal.Get(id) is XLPerson known)
                return known;

            return PersonsInternal.AddOrGet(id, string.Empty, userId: null, providerId: null);
        }

        return PersonsInternal.AddOrGet(Guid.NewGuid(), string.Empty, userId: null, providerId: null);
    }

    /// <summary>
    /// Parses the <c>{XXXXXXXX-XXXX-...}</c> braced GUIDs Excel writes for person and comment ids.
    /// </summary>
    private static bool TryParseGuid(string? value, out Guid guid)
    {
        if (!string.IsNullOrEmpty(value))
            return Guid.TryParse(value, out guid);

        guid = Guid.Empty;
        return false;
    }

    /// <summary>
    /// Excel writes the timestamp without a time zone designator and means UTC by it, so a parsed
    /// value has to be pinned to UTC rather than left as Unspecified or shifted by the local zone.
    /// </summary>
    private static DateTime ParseThreadedCommentDate(DateTime? value)
    {
        // Kind matters even with no value to convert: CreatedUtc promises UTC, and a bare default
        // would hand back an Unspecified DateTime that silently shifts if anyone converts it.
        if (value is not { } dt)
            return DateTime.SpecifyKind(default, DateTimeKind.Utc);

        return dt.Kind switch
        {
            DateTimeKind.Utc => dt,
            DateTimeKind.Local => dt.ToUniversalTime(),
            _ => DateTime.SpecifyKind(dt, DateTimeKind.Utc)
        };
    }

    private void LoadActiveTab(Workbook workbook)
    {
        var bookViews = workbook.BookViews;
        if (bookViews?.FirstOrDefault(v => v is not OpenXmlMiscNode) is WorkbookView workbookView)
        {
            if (workbookView.ActiveTab == null || !workbookView.ActiveTab.HasValue)
            {
                Worksheets.First().SetTabActive().Unhide();
            }
            else
            {
                var unsupportedSheet =
                    UnsupportedSheets.FirstOrDefault(us => us.Position == (int)(workbookView.ActiveTab.Value + 1));
                if (unsupportedSheet != null)
                    unsupportedSheet.IsActive = true;
                else
                {
                    Worksheet((int)(workbookView.ActiveTab.Value + 1)).SetTabActive();
                }
            }
        }
    }

    private void LoadPivotTables(
        WorkbookPart workbookPart,
        Sheets sheets,
        LoadContext context)
    {
        // Delay loading of pivot tables until all sheets have been loaded
        foreach (var dSheet in sheets.OfType<Sheet>())
        {
            if (string.IsNullOrEmpty(dSheet.Id))
            {
                // Some non-Excel producers create sheets with empty relId.
                continue;
            }

            // The referenced sheet can also be ChartsheetPart, or the relationship id may name no
            // part at all. Only look for pivot tables in normal sheet parts.
            if (workbookPart.TryGetPartById(dSheet.Id.Value!, out var sheetPart) &&
                sheetPart is WorksheetPart worksheetPart)
            {
                LoadSheetPivotTables(workbookPart, dSheet, worksheetPart, context);
            }
        }
    }

    private void LoadSheetPivotTables(
        WorkbookPart workbookPart,
        Sheet dSheet,
        WorksheetPart worksheetPart,
        LoadContext context)
    {
        // By raw name, for the reason given on TryGetWorksheetByRawName: unescaping a name
        // that came from the file threw ArgumentException out of the constructor for any
        // workbook holding a sheet whose legal name contains '' (D40).
        if (!WorksheetsInternal.TryGetWorksheetByRawName(dSheet.Name!.Value!, out var ws))
            return;

        foreach (var pivotTablePart in worksheetPart.PivotTableParts)
        {
            PivotTableDefinitionPartReader.Load(workbookPart, context.Styles.DifferentialFormats, pivotTablePart,
                worksheetPart, ws, context);
        }
    }

    /// <summary>
    /// Calculate expected column width as a number displayed in the column in Excel from
    /// the number of characters that should fit into the width and the maximum digit width in pixels.
    /// </summary>
    internal static double CalculateColumnWidth(double charWidth, int mdw)
    {
        // Convert width as a number of characters and translate it into a given number of pixels.
        var defaultColWidthPx = XLHelper.NoCToPixels(charWidth, mdw).RoundToInt();

        // Excel then rounds this number up to the nearest multiple of 8 pixels so that
        // scrolling across columns and rows is faster.
        var roundUpToMultiple = defaultColWidthPx + (8 - defaultColWidthPx % 8);

        // and last, convert the width in pixels to width displayed in Excel. Shouldn't round the number, because
        // it causes inconsistency with conversion to other units, but other places in XLibur do = keep for now.
        var defaultColumnWidth = XLHelper.PixelToNoC(roundUpToMultiple, mdw).Round(2);
        return defaultColumnWidth;
    }

    /// <summary>
    /// Reads the twelve theme colours out of <c>&lt;a:clrScheme&gt;</c>.
    /// </summary>
    /// <remarks>
    /// Deliberately a raw <see cref="XmlReader"/> rather than <c>tp.Theme</c>. Touching the DOM
    /// property materialises the whole theme part — font scheme, format scheme, gradient fills,
    /// effect styles, and often an <c>extraClrSchemeLst</c> — which for a stock Excel theme is
    /// ~7 KB of dense XML built into an object graph, all to read twelve hex strings. That is a
    /// fixed cost paid on every workbook load regardless of its size, and it measured at ~8% of
    /// total load time for a small workbook.
    /// <para>
    /// Only <c>&lt;a:srgbClr&gt;</c> is honoured, matching the DOM version this replaced: a slot
    /// carrying <c>&lt;a:sysClr&gt;</c> leaves the corresponding <see cref="XLWorkbook.Theme"/>
    /// property at its default.
    /// </para>
    /// </remarks>
    private static void LoadWorkbookTheme(ThemePart? tp, XLWorkbook wb)
    {
        if (tp is null) return;

        using var stream = tp.GetStream(FileMode.Open, FileAccess.Read);
        using var reader = PartXmlReader.Create(stream);

        // <a:theme> (0) / <a:themeElements> (1) / <a:clrScheme> (2). Matching on depth as well as
        // name is what keeps the scan off the <a:clrScheme> nested inside <a:extraClrSchemeLst>,
        // which lives a level deeper and would otherwise overwrite the real scheme.
        if (!MoveToThemeElement(reader, "theme", depth: 0) ||
            !MoveToThemeElement(reader, "themeElements", depth: 1) ||
            !MoveToThemeElement(reader, "clrScheme", depth: 2) ||
            reader.IsEmptyElement)
            return;

        var schemeDepth = reader.Depth;
        var theme = wb.Theme;

        while (reader.Read())
        {
            if (reader.NodeType == XmlNodeType.EndElement && reader.Depth == schemeDepth)
                break;

            if (reader.NodeType != XmlNodeType.Element ||
                !OpenXmlConst.IsDrawingMainNs(reader.NamespaceURI))
                continue;

            LoadThemeSlot(reader, theme);
        }
    }

    /// <summary>
    /// Reads the <c>clrScheme</c> slot the reader is positioned on into <paramref name="theme"/>.
    /// </summary>
    private static void LoadThemeSlot(XmlReader reader, IXLTheme theme)
    {
        // ReadSlotColor consumes the slot's subtree, so the next Read lands on the next slot.
        var slot = reader.LocalName;
        var hex = ReadSlotColor(reader);
        if (string.IsNullOrEmpty(hex))
            return;

        // A theme is decoration, so a malformed slot should cost that one colour rather than
        // the whole workbook. FromHexRgb throws FormatException both for a value that is not
        // six characters and for one containing a non-hex character.
        XLColor color;
        try
        {
            color = XLColor.FromHexRgb(hex);
        }
        catch (FormatException)
        {
            return;
        }

        ApplyThemeSlot(theme, slot, color);
    }

    /// <summary>
    /// Assigns a parsed colour to the theme property its <c>clrScheme</c> slot names. A slot this
    /// table does not list is ignored, leaving that theme property at its default.
    /// </summary>
    private static void ApplyThemeSlot(IXLTheme theme, string slot, XLColor color)
    {
        switch (slot)
        {
            case "lt1": theme.Background1 = color; break;
            case "dk1": theme.Text1 = color; break;
            case "lt2": theme.Background2 = color; break;
            case "dk2": theme.Text2 = color; break;
            case "accent1": theme.Accent1 = color; break;
            case "accent2": theme.Accent2 = color; break;
            case "accent3": theme.Accent3 = color; break;
            case "accent4": theme.Accent4 = color; break;
            case "accent5": theme.Accent5 = color; break;
            case "accent6": theme.Accent6 = color; break;
            case "hlink": theme.Hyperlink = color; break;
            case "folHlink": theme.FollowedHyperlink = color; break;
        }
    }

    /// <summary>
    /// Advances to the next DrawingML element with the given name at the given depth, giving up
    /// once the reader leaves the current parent.
    /// </summary>
    private static bool MoveToThemeElement(XmlReader reader, string localName, int depth)
    {
        while (reader.Read())
        {
            if (reader.Depth < depth)
                return false;

            if (reader.NodeType == XmlNodeType.Element &&
                reader.Depth == depth &&
                reader.LocalName == localName &&
                OpenXmlConst.IsDrawingMainNs(reader.NamespaceURI))
                return true;
        }

        return false;
    }

    /// <summary>
    /// Reads the <c>val</c> of the first <c>&lt;a:srgbClr&gt;</c> inside the colour slot the
    /// reader is positioned on, consuming the slot's subtree.
    /// </summary>
    private static string? ReadSlotColor(XmlReader reader)
    {
        if (reader.IsEmptyElement)
            return null;

        var slotDepth = reader.Depth;
        string? hex = null;

        while (reader.Read())
        {
            if (reader.NodeType == XmlNodeType.EndElement && reader.Depth == slotDepth)
                break;

            if (hex is null &&
                reader.NodeType == XmlNodeType.Element &&
                reader.LocalName == "srgbClr" &&
                OpenXmlConst.IsDrawingMainNs(reader.NamespaceURI))
                hex = reader.GetAttribute("val");
        }

        return hex;
    }

    private static void LoadWorkbookProtection(WorkbookProtection? wp, XLWorkbook wb)
    {
        if (wp == null) return;

        wb.Protection.IsProtected = true;

        var algorithmName = wp.WorkbookAlgorithmName?.Value ?? string.Empty;
        if (string.IsNullOrEmpty(algorithmName))
        {
            wb.Protection.PasswordHash = wp.WorkbookPassword?.Value ?? string.Empty;
            wb.Protection.Base64EncodedSalt = string.Empty;
        }
        else if (DescribedEnumParser<XLProtectionAlgorithm.Algorithm>.IsValidDescription(algorithmName))
        {
            wb.Protection.Algorithm =
                DescribedEnumParser<XLProtectionAlgorithm.Algorithm>.FromDescription(algorithmName);
            wb.Protection.PasswordHash = wp.WorkbookHashValue?.Value ?? string.Empty;
            wb.Protection.SpinCount = wp.WorkbookSpinCount?.Value ?? 0;
            wb.Protection.Base64EncodedSalt = wp.WorkbookSaltValue?.Value ?? string.Empty;
        }

        wb.Protection.AllowElement(XLWorkbookProtectionElements.Structure,
            !OpenXmlHelper.GetBooleanValueAsBool(wp.LockStructure, false));
        wb.Protection.AllowElement(XLWorkbookProtectionElements.Windows,
            !OpenXmlHelper.GetBooleanValueAsBool(wp.LockWindows, false));
    }

    private void SetProperties(SpreadsheetDocument dSpreadsheet)
    {
        var p = dSpreadsheet.PackageProperties;
        Properties.Author = p.Creator;
        Properties.Category = p.Category;
        Properties.Comments = p.Description;
        if (p.Created != null)
            Properties.Created = p.Created.Value;
        if (p.Modified != null)
            Properties.Modified = p.Modified.Value;
        Properties.Keywords = p.Keywords;
        Properties.LastModifiedBy = p.LastModifiedBy;
        Properties.Status = p.ContentStatus;
        Properties.Subject = p.Subject;
        Properties.Title = p.Title;
    }
}
