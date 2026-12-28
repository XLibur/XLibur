using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.IO.Packaging;
using System.Linq;
using System.Threading;
using System.Xml;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;
using XLibur.Excel.Coordinates;
using XLibur.Excel.IO;
using XLibur.Excel.IO.Packaging;
using XLibur.Excel.Tables;
using XLibur.Extensions;
using XLibur.Utils;
using Path = System.IO.Path;

namespace XLibur.Excel;

// S4136 wants every overload group adjacent. Members here are ordered by the stage of the save
// pipeline they belong to, which is the order a reader follows; regrouping by name would break it.
#pragma warning disable S4136
public partial class XLWorkbook
{
    // Name of the future-metadata block that carries rich value indices.
    private const string RichValueMetadataName = "XLRICHVALUE";

    private static void Validate(SpreadsheetDocument package)
    {
        var backupCulture = Thread.CurrentThread.CurrentCulture;

        ValidationErrorInfo[] errors;
        try
        {
            Thread.CurrentThread.CurrentCulture = CultureInfo.InvariantCulture;
            var validator = new OpenXmlValidator();
            errors = validator.Validate(package).ToArray();
        }
        finally
        {
            Thread.CurrentThread.CurrentCulture = backupCulture;
        }

        if (errors.Length == 0) return;
        var message = string.Join("\r\n",
            errors.Select(e => $"Part {e.Part?.Uri}, Path {e.Path?.XPath}: {e.Description}").ToArray());
        throw new InvalidOperationException(message);
    }

    private void CreatePackage(string filePath, SpreadsheetDocumentType spreadsheetDocumentType, SaveOptions options)
    {
        var directoryName = Path.GetDirectoryName(filePath);
        if (!string.IsNullOrWhiteSpace(directoryName)) Directory.CreateDirectory(directoryName);

        if (File.Exists(filePath))
        {
            using var stream = File.Open(filePath, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
            EditPackage(stream, spreadsheetDocumentType, options);
            return;
        }

        using var created = new FileStream(filePath, FileMode.Create, FileAccess.ReadWrite, FileShare.None);
        WriteNewPackage(created, spreadsheetDocumentType, options);
    }

    /// <summary>
    /// Map the framework's compression level onto the packaging option the OpenXML SDK takes.
    /// </summary>
    /// <remarks>
    /// <see cref="SaveOptions.CompressionLevel"/> is declared in terms of
    /// <see cref="CompressionLevel"/> rather than <see cref="CompressionOption"/> so that it
    /// reads the same as <c>XLStreamingOptions.CompressionLevel</c>, which writes its own zip
    /// and so has no packaging layer to go through.
    /// </remarks>
    private static CompressionOption ToCompressionOption(CompressionLevel level) => level switch
    {
        CompressionLevel.NoCompression => CompressionOption.NotCompressed,
        CompressionLevel.Fastest => CompressionOption.Fast,
        CompressionLevel.SmallestSize => CompressionOption.Maximum,
        _ => CompressionOption.Normal
    };

    private void CreatePackage(Stream stream, bool newStream, SpreadsheetDocumentType spreadsheetDocumentType,
        SaveOptions options)
    {
        if (!newStream)
        {
            EditPackage(stream, null, options);
            return;
        }

        WriteNewPackage(stream, spreadsheetDocumentType, options);
    }

    /// <summary>
    /// Saves a workbook that has no package to edit into <paramref name="stream"/>, replacing
    /// whatever the stream holds.
    /// </summary>
    /// <remarks>
    /// The SDK does not close a package it was given, so the package is closed here, after the
    /// document.
    /// </remarks>
    private void WriteNewPackage(Stream stream, SpreadsheetDocumentType spreadsheetDocumentType, SaveOptions options)
    {
        stream.Position = 0;
        var zip = new XLNewZipPackage(stream, options.CompressionLevel);
        try
        {
            using var package = SpreadsheetDocument.Create(zip, spreadsheetDocumentType);
            var context = new SaveContext { NewPartChecksums = zip.WrittenChecksums };
            try
            {
                package.CompressionOption = ToCompressionOption(options.CompressionLevel);
                CreateParts(package, options, context);
                if (options.ValidatePackage) Validate(package);
            }
            finally
            {
                // A hyperlink and a part copied from a template are the only external targets XLibur
                // writes into a new package, so the walk over every part is left to a save that
                // wrote a stand-in.
                if (context.WroteStandIn || context.CopiedTargetsByStandIn is not null)
                    zip.RestoreTargetsOf(package, context.CopiedTargetsByStandIn);
            }
        }
        finally
        {
            zip.Close();
        }

        stream.SetLength(stream.Position);
    }

    /// <summary>
    /// Saves into the existing package in <paramref name="stream"/>: the copy of the loaded package,
    /// or the origin itself for <see cref="Save()"/>. Changes its document type to
    /// <paramref name="spreadsheetDocumentType"/> when one is given.
    /// </summary>
    /// <remarks>
    /// The package is opened through <see cref="XLZipPackage"/> rather than the SDK's own, so that each
    /// part the save writes is stored at <see cref="SaveOptions.CompressionLevel"/>. The SDK's package
    /// applies the level only to parts it creates (#688). The SDK does not close a package it was
    /// given, so the package is closed here, after the document. A save that throws closes neither,
    /// so the stream keeps what it held (#1121).
    /// </remarks>
    private void EditPackage(Stream stream, SpreadsheetDocumentType? spreadsheetDocumentType, SaveOptions options)
    {
        var level = options.CompressionLevel;
        var (zip, package, converted) = OpenForEdit(stream, level);
        using var _ = converted;
        try
        {
            if (spreadsheetDocumentType is { } type && package.DocumentType != type)
            {
                if (type is SpreadsheetDocumentType.Workbook or SpreadsheetDocumentType.Template)
                    RemoveVbaProjectOrRefuse(package.WorkbookPart!, options);

                package.ChangeDocumentType(type);
            }

            package.CompressionOption = ToCompressionOption(level);
            CreateParts(package, options, new SaveContext { EditedPackage = zip });
            if (options.ValidatePackage) Validate(package);

            zip.RestoreTargetsOf(package);
            package.Dispose();
        }
        catch
        {
            zip.Discard();
            throw;
        }

        zip.Close();
        if (converted is not null)
            Overwrite(stream, converted);
    }

    /// <summary>Replaces what <paramref name="destination"/> holds with <paramref name="package"/>.</summary>
    private static void Overwrite(Stream destination, MemoryStream package)
    {
        destination.Position = 0;
        package.WriteTo(destination);
        destination.SetLength(destination.Position);
    }

    private static void RemoveVbaProjectOrRefuse(WorkbookPart workbookPart, SaveOptions options)
    {
        if (workbookPart.VbaProjectPart is not { } vbaProject)
            return;

        if (!options.DiscardVbaProject)
        {
            var parts = string.Join(", ", new[] { vbaProject }.Concat(vbaProject.Parts.Select(p => p.OpenXmlPart))
                .Select(p => p.Uri.OriginalString));
            throw new InvalidOperationException(
                $"The workbook holds a VBA project ({parts}), which a macro-free file cannot hold. " +
                $"Save it as .xlsm or .xltm to keep the macros, or set {nameof(SaveOptions)}.{nameof(SaveOptions.DiscardVbaProject)} to remove them.");
        }

        // Open XML SDK DeletePart also deletes the child parts nothing else references: the signatures.
        workbookPart.DeletePart(vbaProject);
    }

    /// <summary>
    /// Opens the copy of the loaded package that the save edits. A Strict package is first written
    /// once unchanged, to a copy in memory, so the save edits a package whose relationships are
    /// transitional. That copy is returned, and the save writes it to <paramref name="stream"/> once
    /// it succeeded; until then the stream keeps what it held.
    /// </summary>
    /// <remarks>
    /// The SDK reads a Strict relationship type as its transitional counterpart, and remembers each
    /// relationship it translated. When the package is closed it removes each of those and creates it
    /// again with the transitional type — whether or not the part it targets still exists. A part the
    /// save deleted, such as a calcChain with no formulas left to list, so kept its relationship, and
    /// the saved package named a part it did not hold (#743). Closed before any edit, the package has
    /// nothing deleted for the SDK to bring back, and opened again it has no Strict relationship left.
    /// <para>
    /// The check costs a package that is not Strict nothing: the SDK asks the same question of every
    /// part when it closes the package, and the parts it loads to answer it stay loaded. A Strict
    /// package is copied, opened once more, and rewritten one more time, which the SDK already does in
    /// full on every close of one.
    /// </para>
    /// </remarks>
    private static (XLZipPackage Zip, SpreadsheetDocument Package, MemoryStream? Converted) OpenForEdit(Stream stream,
        CompressionLevel level)
    {
        var opened = Open(stream, level);
        if (!opened.Package.StrictRelationshipFound)
            return (opened.Zip, opened.Package, null);

        opened.Zip.Discard();
        var converted = new MemoryStream();
        CopyStream(stream, converted);
        var strict = Open(converted, level);
        ConvertStrictDrawingPercentages(strict.Package);
        strict.Zip.RestoreTargetsOf(strict.Package);
        strict.Package.Dispose();
        strict.Zip.Close();
        var (zip, package) = Open(converted, level);
        return (zip, package, converted);

        static (XLZipPackage Zip, SpreadsheetDocument Package) Open(Stream stream, CompressionLevel level)
        {
            var zip = new XLZipPackage(stream, level);
            try
            {
                return (zip, SpreadsheetDocument.Open(zip, new OpenSettings { PreserveDefaultNamespace = true }));
            }
            catch
            {
                zip.Close();
                throw;
            }
        }
    }

    /// <summary>
    /// Rewrites each Strict DrawingML percentage in the form Transitional requires: a DrawingML main
    /// percentage, such as <c>val="120%"</c>, as thousandths of a percent, <c>val="120000"</c>, and a
    /// chart percentage, such as <c>c:gapWidth val="150%"</c>, as the whole number, <c>val="150"</c>.
    /// </summary>
    /// <remarks>
    /// The SDK translates a Strict part's namespaces to Transitional as it loads the part, but leaves
    /// attribute values as written. Every <c>ST_*Percentage</c> type of DrawingML main is a number
    /// with a <c>%</c> suffix in Strict and an integer of thousandths in Transitional, so the
    /// translated theme and drawings held values their namespace does not allow (#973). The chart
    /// namespace has its own percentage types, each the <c>val</c> of one element (see
    /// <see cref="IsChartPercentage"/>), whole numbers with a <c>%</c> suffix in Strict and without
    /// one in Transitional (#997). Any other chart attribute, such as a <c>c:numFmt</c> format code of
    /// <c>"0%"</c>, is text and keeps its value.
    /// Loading each root here costs nothing extra: the SDK loads and rewrites every part when it
    /// closes a Strict package.
    /// </remarks>
    private static void ConvertStrictDrawingPercentages(SpreadsheetDocument package)
    {
        foreach (var part in package.GetAllParts())
        {
            if (part.RootElement is not { } root)
                continue;

            foreach (var element in root.Descendants().Prepend(root))
                ConvertElementPercentages(element);
        }
    }

    private static void ConvertElementPercentages(OpenXmlElement element)
    {
        if (!element.HasAttributes)
            return;

        if (element.NamespaceUri == OpenXmlConst.DrawingMain2006Ns)
        {
            foreach (var attribute in element.GetAttributes())
                ConvertAttribute(element, attribute, scale: 1000);
        }
        else if (element.NamespaceUri == OpenXmlConst.DrawingChart2006Ns && IsChartPercentage(element.LocalName))
        {
            foreach (var attribute in element.GetAttributes())
            {
                if (attribute.LocalName == "val" && string.IsNullOrEmpty(attribute.NamespaceUri))
                    ConvertAttribute(element, attribute, scale: 1);
            }
        }

        static void ConvertAttribute(OpenXmlElement element, OpenXmlAttribute attribute, int scale)
        {
            if (TryParseStrictPercentage(attribute.Value, scale, out var converted))
                element.SetAttribute(new OpenXmlAttribute(attribute.Prefix, attribute.LocalName,
                    attribute.NamespaceUri, converted.ToString(CultureInfo.InvariantCulture)));
        }

        // ST_Percentage of the Strict schema: -?[0-9]+(\.[0-9]+)?%
        static bool TryParseStrictPercentage(string? value, int scale, out int converted)
        {
            converted = 0;
            if (value is not [.., '%'] ||
                !decimal.TryParse(value.AsSpan(0, value.Length - 1),
                    NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint,
                    CultureInfo.InvariantCulture, out var percent) ||
                Math.Abs(percent) > int.MaxValue / scale)
                return false;

            converted = (int)Math.Round(percent * scale, MidpointRounding.AwayFromZero);
            return true;
        }
    }

    /// <summary>
    /// Whether the <c>val</c> of a chart-namespace element is one of the chart percentage types:
    /// <c>ST_GapAmount</c>, <c>ST_Overlap</c>, <c>ST_HoleSize</c>, <c>ST_SecondPieSize</c>,
    /// <c>ST_BubbleScale</c>, <c>ST_LblOffset</c>, <c>ST_DepthPercent</c>, <c>ST_HPercent</c> and
    /// <c>ST_Thickness</c>.
    /// </summary>
    private static bool IsChartPercentage(string localName) =>
        localName is "gapWidth" or "gapDepth" or "overlap" or "holeSize" or "secondPieSize" or "bubbleScale"
            or "lblOffset" or "depthPercent" or "hPercent" or "thickness";

    // http://blogs.msdn.com/b/vsod/archive/2010/02/05/how-to-delete-a-worksheet-from-excel-using-open-xml-sdk-2-0.aspx
    private static void DeleteSheetAndDependencies(WorkbookPart wbPart, string sheetId)
    {
        var sheet = wbPart.Workbook!.Descendants<Sheet>().FirstOrDefault(s => s.Id == sheetId);
        if (sheet == null)
            return;

        // A pivot cache whose source was on the sheet stays, with its records and the pivot tables on
        // other sheets that use it: the delete-* fixture shows Excel keeping them (spec 55). The
        // sheet's defined names need nothing here either. The workbook part's defined names are
        // written again from the model, where the delete has already rewritten them, so a pass over
        // the loaded ones could only drop names the model kept.
        DeleteWorksheetPart(wbPart, sheet, sheetId);
        DeleteCalculationChainEntries(wbPart, sheetId);
    }

    private static void DeleteWorksheetPart(WorkbookPart wbPart, Sheet sheet, string sheetId)
    {
        var worksheetPart = (WorksheetPart)wbPart.GetPartById(sheetId);
        sheet.Remove();
        wbPart.DeletePart(worksheetPart);
    }

    private static void DeleteCalculationChainEntries(WorkbookPart wbPart, string sheetId)
    {
        var calChainPart = wbPart.CalculationChainPart;
        if (calChainPart == null)
            return;

        var toDelete = calChainPart.CalculationChain!
            .Descendants<CalculationCell>()
            .Where(c => c.SheetId == sheetId)
            .ToList();

        foreach (var item in toDelete)
            item.Remove();

        if (!calChainPart.CalculationChain.Any())
            wbPart.DeletePart(calChainPart);
    }

    /// <summary>
    /// What the last save that wrote all its parts hands the next one, until
    /// <see cref="KeepWhatTheSaveWrote"/> takes it. Only that, not the whole save, so a save that
    /// fails afterwards leaves little behind.
    /// </summary>
    private (int[] SstMap,
        List<(XLWorksheet Sheet, byte[] Markup, SheetDataBaseline? Cells, Func<PartChecksum?>? Checksum)> Parts,
        List<(Drawings.XLPicture Picture, int Id, string RelId, string PictureXml)> PictureIds,
        List<Action> AfterSave)? _unkeptSave;

    /// <summary>
    /// Keeps what the last save wrote for the next save to compare against (#719): each worksheet
    /// part minus its cells, the cells as saved, the index each text was written at, and the drawing
    /// id and image link each picture was written under (#781). Called once
    /// the destination of the save is what the next save copies, and not before: a save that fails
    /// after writing its parts, such as when the destination cannot be written, leaves the next save
    /// copying the old source, which these would not describe.
    /// </summary>
    private void KeepWhatTheSaveWrote()
    {
        if (_unkeptSave is not { } save)
            return;

        _unkeptSave = null;
        SharedStringTable.RecordSavedIndices(save.SstMap);
        foreach (var (sheet, markup, cells, checksum) in save.Parts)
        {
            // Markup that needs a checksum is not kept without one: nothing could tell whether it
            // still describes the file.
            var written = checksum?.Invoke();
            if (checksum is null || written is not null)
                sheet.KeepSavedPart(markup, cells, written);
        }

        foreach (var (picture, id, relId, pictureXml) in save.PictureIds)
            picture.KeepSavedIds(id, relId, pictureXml);

        foreach (var keep in save.AfterSave)
            keep();
    }

    // Adds child parts and generates content of the specified part.
    private void CreateParts(SpreadsheetDocument document, SaveOptions options, SaveContext context)
    {
        _unkeptSave = null;

        // Nothing edits the workbook while it is saved, so a formula that fails to calculate fails
        // the same way every time another formula reads it (spec 04, #841).
        using var failures = CalcEngine.RememberFailures();
        var workbookPart = document.WorkbookPart ?? document.AddWorkbookPart();
        var worksheets = WorksheetsInternal;

        // A save of the model reads every cell: for the styles, the shared strings and the sheets.
        // Read first, a sheet's texts are in the shared string table before any index is given out.
        foreach (var worksheet in worksheets)
            worksheet.Internals.CellsCollection.EnsureCells();

        // Before the first sheet is written, or found unchanged: a dynamic array of any sheet can fill
        // new cells, and a clean formula that read one of them is then calculated too.
        if (options.EvaluateFormulasBeforeSaving)
            CalcEngine.SettleSpills();

        DeleteRemovedWorksheets(workbookPart, worksheets);

        context.RelIdGenerator.AddExistingValues(workbookPart, this);

        // Before the workbook part is generated: its writer puts each sheet in its tab, and it
        // finds an unsupported sheet's <sheet> element by sheetId.
        CopyUnsupportedSheetsFromTemplate(workbookPart, context);

        // Before the workbook part is generated: the #N/A defined name each slicer cache needs has
        // to be in the model by the time WorkbookPartWriter rebuilds the defined-name block.
        SlicerCacheWriter.PrepareSlicerCaches(workbookPart, this, context);
        TimelineCacheWriter.PrepareTimelineCaches(workbookPart, this, context);

        var sharedStrings = GenerateWorkbookLevelParts(document, workbookPart, options, context);
        BackgroundWork.FinishAfter(sharedStrings, () => GenerateSheets(workbookPart, options, context));

        GenerateSupplementaryParts(document, workbookPart, options, context);

        // After the worksheets: a pivot slicer cache quotes the identifier its pivot cache was
        // written with.
        SlicerCacheWriter.WriteSlicerCaches(workbookPart, this, context);
        TimelineCacheWriter.WriteTimelineCaches(workbookPart, this, context);

        // The SDK writes each loaded root when the package closes, with the namespace bindings the root
        // declares. A part nothing loaded is not rewritten, so it keeps the bytes it had.
        foreach (var part in document.GetAllParts())
        {
            if (part.IsRootElementLoaded && part.RootElement is { } root)
                ExcelNamespaceConvention.Apply(root);
        }

        // Clear list of deleted worksheets to prevent errors on multiple saves
        worksheets.Deleted.Clear();

        _unkeptSave = (context.SstMap, context.PartsForNextSave, context.PictureIdsForNextSave, context.KeepAfterSave);
    }

    /// <summary>Writes the worksheet parts, and the parts whose content the sheets decide or number.</summary>
    private void GenerateSheets(WorkbookPart workbookPart, SaveOptions options, SaveContext context)
    {
        PreparePivotCaches(workbookPart, context);
        EnsureDynamicArrayMetadata(workbookPart, context);
        PlanRichValues(workbookPart, context);

        var orderedWorksheets = new List<XLWorksheet>(WorksheetsInternal.Count);
        foreach (var ws in WorksheetsInternal)
            orderedWorksheets.Add(ws);
        orderedWorksheets.Sort(static (a, b) => a.Position.CompareTo(b.Position));
        IO.TablePartWriter.AssignTableIds(orderedWorksheets, context);

        foreach (var worksheet in orderedWorksheets)
        {
            var (worksheetPart, partIsEmpty) = GetOrCreateWorksheetPart(workbookPart, worksheet);
            GenerateCommentsAndVmlParts(worksheetPart, worksheet, context);
            GenerateTableParts(worksheetPart, worksheet, context);
            WorksheetPartWriter.GenerateWorksheetPartContent(partIsEmpty, worksheetPart, worksheet, options, context);

            RemoveDeletedPivotTableParts(worksheetPart, worksheet);

            if (worksheet.PivotTables.Any<XLPivotTable>())
                GeneratePivotTables(workbookPart, worksheetPart, worksheet, context);
        }

        // A formula still dirty here was saved with no cached value, whether its sheet was written
        // or kept from the last save.
        if (orderedWorksheets.Exists(static ws => ws.Internals.CellsCollection.FormulaSlice.HasDirtyFormula()))
            WorkbookPartWriter.RequestFullCalculationOnLoad(workbookPart);

        // After the worksheets: the writer numbers an error as it writes the cell.
        if (context.RichValues is { } richValues)
        {
            richValues.Write(InCellImages);

            // The next save reads a cell's error rich value by the index this one gave it. Kept rich
            // data keeps its indexes, and each cell its own.
            if (!KeepsLoadedRichData)
                ErrorRichValues = richValues.ErrorsByIndex;
        }
    }

    /// <summary>
    /// Copies each sheet XLibur keeps but does not model, such as a chartsheet, from the template the
    /// workbook was opened from into the new package the save writes. The part is copied with the
    /// parts it relates to (a chartsheet's drawing and chart), and the <c>&lt;sheet&gt;</c> element with
    /// its name, <c>sheetId</c> and state, under a relationship id no other part has.
    /// </summary>
    /// <remarks>
    /// A save of a workbook loaded from a file or stream starts from a copy of that package, which
    /// already holds these sheets. A save out of a template starts from an empty one, so without this
    /// the chartsheet was lost, and the writer threw when it looked for its <c>&lt;sheet&gt;</c>
    /// element (#527). A sheet whose relationship names no part is copied as the template declares
    /// it, without a part. A target the copied parts hold through a stand-in is put back as the
    /// package is written (#1142).
    /// </remarks>
    private void CopyUnsupportedSheetsFromTemplate(WorkbookPart workbookPart, SaveContext context)
    {
        if (_loadSource != XLLoadSource.New || _templateSheetSource is null)
            return;

        context.CopiedTargetsByStandIn = _templateSheetSource.TargetsByStandIn;
        using var buffer = new MemoryStream(_templateSheetSource.Package, writable: false);
        using var template = SpreadsheetDocument.Open(buffer, false);
        var templateWorkbookPart = template.WorkbookPart!;
        var templateSheets = templateWorkbookPart.Workbook!.Sheets!.Elements<Sheet>().ToList();

        workbookPart.Workbook ??= new Workbook();
        var sheets = workbookPart.Workbook.Sheets ??= new Sheets();

        foreach (var unsupportedSheet in UnsupportedSheets)
        {
            var templateSheet = templateSheets.Single(s => s.SheetId! == unsupportedSheet.SheetId);
            var relId = context.RelIdGenerator.GetNext(RelType.Workbook);
            if (templateWorkbookPart.TryGetPartById(templateSheet.Id!.Value!, out var sheetPart))
                workbookPart.AddPart(sheetPart, relId);

            var sheet = (Sheet)templateSheet.CloneNode(true);
            sheet.Id = relId;
            sheets.AppendChild(sheet);
        }
    }

    /// <summary>
    /// Deletes the part of every pivot table removed from a worksheet that still exists.
    /// </summary>
    /// <remarks>
    /// Deleting a worksheet took its pivot table parts with it, but deleting a pivot table on its
    /// own left the part behind — still holding a <c>cacheId</c> that points into a
    /// <c>pivotCaches</c> element the save then rebuilt without it. <c>OpenXmlValidator</c> reports
    /// that as a dangling reference and Excel offers to repair the file.
    /// <para>
    /// This is the same synchronisation <see cref="IO.TablePartWriter.SynchronizeTableParts"/> does
    /// for tables, and it is separate from <see cref="SynchronizePivotTableParts"/>, which is about
    /// the cache definitions hanging off the workbook rather than the definitions on the sheet.
    /// </para>
    /// </remarks>
    private static void RemoveDeletedPivotTableParts(WorksheetPart worksheetPart, XLWorksheet worksheet)
    {
        foreach (var pivotTablePart in worksheetPart.GetPartsOfType<PivotTablePart>().ToList())
        {
            var partId = worksheetPart.GetIdOfPart(pivotTablePart);
            if (!worksheet.PivotTables.Any<XLPivotTable>(pt => pt.RelId == partId))
                worksheetPart.DeletePart(pivotTablePart);
        }
    }

    private static void DeleteRemovedWorksheets(WorkbookPart workbookPart, XLWorksheets worksheets)
    {
        var partsToRemove = CollectDeletedWorksheetParts(workbookPart, worksheets);
        var pivotCacheDefinitionsToRemove = CollectPivotCacheDefinitions(partsToRemove);

        // Collect relationship IDs before deleting parts, because GetIdOfPart
        // throws after the part has been removed.
        var pivotCacheRelIds = CollectPivotCacheRelIds(workbookPart, pivotCacheDefinitionsToRemove);

        foreach (var c in pivotCacheDefinitionsToRemove)
            workbookPart.DeletePart(c);

        if (pivotCacheRelIds is not null)
            RemovePivotCacheElements(workbookPart, pivotCacheRelIds);

        foreach (var ws in worksheets.Deleted)
            DeleteSheetAndDependencies(workbookPart, ws);
    }

    private static List<IdPartPair> CollectDeletedWorksheetParts(WorkbookPart workbookPart, XLWorksheets worksheets)
    {
        var partsToRemove = new List<IdPartPair>();
        foreach (var s in workbookPart.Parts)
        {
            if (worksheets.Deleted.Contains(s.RelationshipId))
                partsToRemove.Add(s);
        }

        return partsToRemove;
    }

    private static List<PivotTableCacheDefinitionPart> CollectPivotCacheDefinitions(List<IdPartPair> partsToRemove)
    {
        var pivotCacheDefinitionsToRemove = new List<PivotTableCacheDefinitionPart>();
        var seenDefs = new HashSet<PivotTableCacheDefinitionPart>();
        foreach (var s in partsToRemove)
        {
            foreach (var pt in ((WorksheetPart)s.OpenXmlPart).PivotTableParts)
            {
                var def = pt.PivotTableCacheDefinitionPart;
                if (def is not null && seenDefs.Add(def))
                    pivotCacheDefinitionsToRemove.Add(def);
            }
        }

        return pivotCacheDefinitionsToRemove;
    }

    private static HashSet<string>? CollectPivotCacheRelIds(WorkbookPart workbookPart,
        List<PivotTableCacheDefinitionPart> pivotCacheDefinitionsToRemove)
    {
        if (workbookPart.Workbook is not { PivotCaches: not null })
            return null;

        var pivotCacheRelIds = new HashSet<string>(pivotCacheDefinitionsToRemove.Count);
        foreach (var def in pivotCacheDefinitionsToRemove)
            pivotCacheRelIds.Add(workbookPart.GetIdOfPart(def));

        return pivotCacheRelIds;
    }

    private static void RemovePivotCacheElements(WorkbookPart workbookPart, HashSet<string> pivotCacheRelIds)
    {
        List<OpenXmlElement>? pivotCachesToRemove = null;
        foreach (var pc in workbookPart.Workbook!.PivotCaches!)
        {
            if (((PivotCache)pc).Id?.Value is { } idVal && pivotCacheRelIds.Contains(idVal))
                (pivotCachesToRemove ??= []).Add(pc);
        }

        if (pivotCachesToRemove is null)
            return;

        foreach (var c in pivotCachesToRemove)
            workbookPart.Workbook.PivotCaches.RemoveChild(c);
    }

    /// <returns>The writing of the shared strings, when it goes on in the background.</returns>
    private BackgroundWork? GenerateWorkbookLevelParts(SpreadsheetDocument document, WorkbookPart workbookPart,
        SaveOptions options, SaveContext context)
    {
        var extendedFilePropertiesPart = document.ExtendedFilePropertiesPart ??
                                         document.AddNewPart<ExtendedFilePropertiesPart>(
                                             context.RelIdGenerator.GetNext(RelType.Workbook));
        ExtendedFilePropertiesPartWriter.GenerateContent(extendedFilePropertiesPart, this);

        WorkbookPartWriter.GenerateContent(workbookPart, this, options, context);

        // Call all table headers to make sure their names are filled, before the styles and the
        // texts of the cells are collected.
        Worksheets.ForEach(w => w.Tables.ForEach(t => _ = ((XLTable)t).FieldNames.Count));

        // The parts are added in this order so a new package keeps its relationship ids.
        var sharedStringTablePart = workbookPart.SharedStringTablePart ??
                                    workbookPart.AddNewPart<SharedStringTablePart>(
                                        context.RelIdGenerator.GetNext(RelType.Workbook));

        context.StylesheetWasLoaded = workbookPart.WorkbookStylesPart?.Stylesheet is not null;
        var workbookStylesPart = workbookPart.WorkbookStylesPart ??
                                 workbookPart.AddNewPart<WorkbookStylesPart>(
                                     context.RelIdGenerator.GetNext(RelType.Workbook));
        workbookStylesPart.Stylesheet ??= new Stylesheet();

        // The styles go first: they give the fonts their ids, and a text's phonetic properties
        // name their font by its id (#801). Written first, the texts registered that font before
        // the default font, which then lost index 0 (#802).
        WorkbookStylesPartWriter.GenerateContent(workbookStylesPart.Stylesheet, this, context);
        return SharedStringTableWriter.GenerateSharedStringTablePartContent(this, sharedStringTablePart, context);
    }

    /// <summary>
    /// If any cell in the workbook has a dynamic array formula, ensure that the
    /// <c>CellMetadataPart</c> (metadata.xml) contains the <c>XLDAPR</c> future
    /// metadata entry required by Excel 365+ to suppress the implicit intersection
    /// <c>@</c> operator. Sets <see cref="SaveContext.DynamicArrayMetaIndex"/> so
    /// the sheet writer can emit the <c>cm</c> attribute on those cells.
    /// </summary>
    /// <summary>
    /// Walk the formula slices directly rather than <c>GetCells()</c>, which would materialise an
    /// <c>XLCell</c> for every used cell in the workbook just to test a formula flag.
    /// </summary>
    private bool AnyDynamicArrayFormula()
    {
        foreach (var worksheet in WorksheetsInternal)
        {
            var formulas = worksheet.Internals.CellsCollection.FormulaSlice;
            if (!formulas.MayHoldDynamicArray)
                continue;

            using var formulaEnumerator = formulas.GetForwardEnumerator(Area.Full);
            while (formulaEnumerator.MoveNext())
            {
                if (formulaEnumerator.Current.IsDynamicArray)
                    return true;
            }
        }

        return false;
    }

    private void EnsureDynamicArrayMetadata(WorkbookPart workbookPart, SaveContext context)
    {
        if (!AnyDynamicArrayFormula())
            return;

        // The XLDAPR metadata structure in metadata.xml consists of three parts:
        // 1. metadataTypes - declares the "XLDAPR" type with its capabilities
        // 2. futureMetadata - contains the dynamic array properties extension
        // 3. cellMetadata - one record referencing the type, used by cm attribute on cells

        var cellMetadataPart = workbookPart.CellMetadataPart;
        if (cellMetadataPart?.Metadata is not null)
        {
            SetDynamicArrayMetaFromExisting(cellMetadataPart.Metadata, context);
            PutMetadataChildrenInSchemaOrder(cellMetadataPart.Metadata);
            return;
        }

        // No metadata part at all - create from scratch
        cellMetadataPart ??= workbookPart.AddNewPart<CellMetadataPart>(
            context.RelIdGenerator.GetNext(RelType.Workbook));

        var newMetadata = CreateXldaprMetadata();
        cellMetadataPart.Metadata = newMetadata;
        context.DynamicArrayMetaIndex = 1;
    }

    private static void SetDynamicArrayMetaFromExisting(Metadata metadata, SaveContext context)
    {
        var metadataTypes = metadata.MetadataTypes;
        if (metadataTypes is not null)
        {
            var xldaprIndex = FindXldaprTypeIndex(metadataTypes);
            if (xldaprIndex is not null)
            {
                EnsureXldaprCellMetadata(metadata, xldaprIndex.Value, context);
                return;
            }
        }

        // XLDAPR type doesn't exist - add everything
        AppendXldaprToMetadata(metadata);
        context.DynamicArrayMetaIndex = metadata.GetFirstChild<CellMetadata>()!.Count!.Value;
    }

    private static uint? FindXldaprTypeIndex(MetadataTypes metadataTypes)
    {
        uint typeIndex = 1;
        foreach (var mt in metadataTypes.Elements<MetadataType>())
        {
            if (mt.Name?.Value == "XLDAPR")
                return typeIndex;
            typeIndex++;
        }

        return null;
    }

    private static void EnsureXldaprCellMetadata(Metadata metadata, uint typeIndex, SaveContext context)
    {
        var cellMeta = metadata.GetFirstChild<CellMetadata>();
        if (cellMeta is not null)
        {
            uint cmIndex = 1;
            foreach (var bk in cellMeta.Elements<MetadataBlock>())
            {
                var rc = bk.GetFirstChild<MetadataRecord>();
                if (rc?.TypeIndex?.Value == typeIndex)
                {
                    context.DynamicArrayMetaIndex = cmIndex;
                    return;
                }

                cmIndex++;
            }
        }

        // Type exists but no cellMetadata record for it - add one
        if (cellMeta is null)
        {
            cellMeta = new CellMetadata { Count = 0 };
            metadata.Append(cellMeta);
        }

        var newBlock = new MetadataBlock();
        newBlock.Append(new MetadataRecord { TypeIndex = typeIndex, Val = 0 });
        cellMeta.Append(newBlock);
        cellMeta.Count = (uint)(cellMeta.Count ?? 0) + 1;
        context.DynamicArrayMetaIndex = cellMeta.Count.Value;
    }

    /// <summary>
    /// Create a new <see cref="Metadata"/> element with the XLDAPR dynamic array support.
    /// </summary>
    private static Metadata CreateXldaprMetadata()
    {
        var metadata = new Metadata();
        AppendXldaprToMetadata(metadata);
        return metadata;
    }

    /// <summary>
    /// Append the XLDAPR metadata type, future metadata, and cell metadata record
    /// to an existing <see cref="Metadata"/> element.
    /// </summary>
    private static void AppendXldaprToMetadata(Metadata metadata)
    {
        // 1. Add MetadataType
        var metadataTypes = metadata.MetadataTypes;
        if (metadataTypes is null)
        {
            metadataTypes = new MetadataTypes { Count = 0 };
            metadata.Append(metadataTypes);
        }

        metadataTypes.Append(new MetadataType
        {
            Name = "XLDAPR",
            MinSupportedVersion = 120000,
            Copy = true,
            PasteAll = true,
            PasteValues = true,
            Merge = true,
            SplitFirst = true,
            RowColumnShift = true,
            ClearFormats = true,
            ClearComments = true,
            Assign = true,
            Coerce = true,
            CellMeta = true
        });
        metadataTypes.Count = (uint)(metadataTypes.Count ?? 0) + 1;

        var typeIndex = metadataTypes.Count.Value; // 1-based index of the just-added type

        // 2. Add FutureMetadata with dynamic array properties extension
        var futureMetadata = new FutureMetadata { Name = "XLDAPR", Count = 1 };
        var fmBlock = new FutureMetadataBlock();
        var extList = new ExtensionList();
        var ext = new Extension { Uri = "{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}" };

        // The `xda:dynamicArrayProperties` element must be in the correct namespace
        const string xdaNs = "http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray";
        var dynArrayProps = new OpenXmlUnknownElement("xda", "dynamicArrayProperties", xdaNs);
        dynArrayProps.SetAttribute(new OpenXmlAttribute("", "fDynamic", "", "1"));
        dynArrayProps.SetAttribute(new OpenXmlAttribute("", "fCollapsed", "", "0"));
        ext.Append(dynArrayProps);
        extList.Append(ext);
        fmBlock.Append(extList);
        futureMetadata.Append(fmBlock);
        metadata.Append(futureMetadata);

        // 3. Add CellMetadata record referencing the XLDAPR type
        var cellMeta = metadata.GetFirstChild<CellMetadata>();
        if (cellMeta is null)
        {
            cellMeta = new CellMetadata { Count = 0 };
            metadata.Append(cellMeta);
        }

        var block = new MetadataBlock();
        block.Append(new MetadataRecord { TypeIndex = typeIndex, Val = 0 });
        cellMeta.Append(block);
        cellMeta.Count = (uint)(cellMeta.Count ?? 0) + 1;
    }

    /// <summary>
    /// Plans the rich values of the save (<see cref="RichValuePlan"/>): the in-cell images, numbered
    /// here, and the errors newer than Excel 2007, numbered here for the cells that have an index and
    /// as the writer meets the others. Sets each image cell's ValueMetaIndex and SliceCellValue for the
    /// sheet writer. The parts are written once the sheets are (<see cref="RichValuePlan.Write"/>).
    /// </summary>
    private void PlanRichValues(WorkbookPart workbookPart, SaveContext context)
    {
        // Collect all cells with CellImage across all worksheets
        var cellsWithImages = new List<(XLCell Cell, XLCellImage Image)>();
        foreach (var ws in WorksheetsInternal.Cast<XLWorksheet>())
        {
            var cellsCollection = ws.Internals.CellsCollection;
            foreach (var point in cellsCollection.GetCellImagePoints())
            {
                var cell = cellsCollection.GetCell(point);
                cellsWithImages.Add((cell, cell.CellImage!));
            }
        }

        // SetCellImage refuses first; this catches an image that came in another way, e.g. a copy.
        if (cellsWithImages.Count > 0)
            ThrowIfCellImagesCannotBeWritten();

        // Rich data XLibur does not know is kept as loaded, and so is each cell's vm index; a new
        // error's rich value is added after the kept ones.
        var plan = new RichValuePlan(workbookPart, context, KeepsLoadedRichData, ErrorRichValues);
        context.RichValues = plan;
        if (KeepsLoadedRichData)
            return;

        // Add one valueMetadata record per cell, set each cell's ValueMetaIndex
        for (var i = 0; i < cellsWithImages.Count; i++)
        {
            var (cell, image) = cellsWithImages[i];
            cell.ValueMetaIndex = plan.AddImage(new RichDataWriter.RichValueEntry(image.WorkbookImageIndex, image.AltText));

            // #VALUE!, as Excel writes an image cell and reads it over COM; the index of its rich
            // value, written before, was a 0 to a reader that does not know in-cell images (#960).
            // It is the save's own bookkeeping, not an edit, so it is written to the value slice
            // directly: the cell's setter marks formulas dirty, and a formula whose precedents are
            // unknown then lost its cached value on every save. A cell that already holds it is
            // left alone, as the setter of ValueMetaIndex leaves an index that does not move: a
            // sheet whose cells this save does not change can then keep them as the file had them
            // (#702, #721).
            var values = cell.Worksheet.Internals.CellsCollection.ValueSlice;
            XLCellValue imageValue = XLError.IncompatibleValue;
            if (!values.GetCellValue(cell.SheetPoint).Equals(imageValue))
                values.SetCellValue(cell.SheetPoint, imageValue);
        }

        plan.NumberCellsWithIndexes(WorksheetsInternal.Cast<XLWorksheet>());
    }

    /// <summary>
    /// Puts the children of <c>metadata.xml</c> in the order <c>CT_Metadata</c> requires. The
    /// writers append a <c>futureMetadata</c>, <c>cellMetadata</c> or <c>valueMetadata</c> to
    /// whatever the part already holds, so a loaded part, or a part with both dynamic arrays and
    /// in-cell images, got a <c>futureMetadata</c> after a <c>cellMetadata</c> or
    /// <c>valueMetadata</c>, and Excel refused to open the file (#739).
    /// </summary>
    private static void PutMetadataChildrenInSchemaOrder(Metadata metadata)
    {
        var children = metadata.ChildElements.ToList();
        var ordered = children.OrderBy(MetadataChildRank).ToList(); // stable: keeps same-kind order
        if (children.SequenceEqual(ordered))
            return;

        metadata.RemoveAllChildren();
        foreach (var child in ordered)
            metadata.AppendChild(child);
    }

    private static int MetadataChildRank(OpenXmlElement element) => element switch
    {
        MetadataTypes => 0,
        MetadataStrings => 1,
        MdxMetadata => 2,
        FutureMetadata => 3,
        CellMetadata => 4,
        ValueMetadata => 5,
        _ => 6, // extLst, the last child
    };

    private static Metadata EnsureMetadataPart(WorkbookPart workbookPart, SaveContext context)
    {
        var cellMetadataPart = workbookPart.CellMetadataPart;
        if (cellMetadataPart is not null)
            return cellMetadataPart.Metadata ??= new Metadata(); // attached, so the records are saved

        cellMetadataPart = workbookPart.AddNewPart<CellMetadataPart>(
            context.RelIdGenerator.GetNext(RelType.Workbook));
        var metadata = new Metadata();
        cellMetadataPart.Metadata = metadata;
        return metadata;
    }

    private static uint EnsureRichValueMetadataType(Metadata metadata)
    {
        var metadataTypes = metadata.MetadataTypes;
        if (metadataTypes is null)
        {
            metadataTypes = new MetadataTypes { Count = 0 };
            metadata.Append(metadataTypes);
        }

        uint typeIdx = 1;
        foreach (var mt in metadataTypes.Elements<MetadataType>())
        {
            if (mt.Name?.Value == RichValueMetadataName)
                return typeIdx;
            typeIdx++;
        }

        metadataTypes.Append(new MetadataType
        {
            Name = RichValueMetadataName,
            MinSupportedVersion = 120000,
            Copy = true,
            PasteAll = true,
            PasteValues = true,
            Merge = true,
            SplitFirst = true,
            RowColumnShift = true,
            ClearFormats = true,
            ClearComments = true,
            Assign = true,
            Coerce = true
        });
        metadataTypes.Count = (uint)(metadataTypes.Count ?? 0) + 1;
        return metadataTypes.Count.Value;
    }

    private static void AppendRichValueFutureMetadata(Metadata metadata, int richValueCount)
    {
        var existingFm = metadata.Elements<FutureMetadata>()
            .FirstOrDefault(fm => fm.Name?.Value == RichValueMetadataName);
        existingFm?.Remove();

        var futureMetadata = new FutureMetadata { Name = RichValueMetadataName, Count = (uint)richValueCount };
        for (var i = 0; i < richValueCount; i++)
            futureMetadata.Append(NewRichValueFutureBlock(i));

        metadata.Append(futureMetadata);
    }

    /// <summary>The future metadata block that names the rich value at <paramref name="richValueIndex"/>.</summary>
    private static FutureMetadataBlock NewRichValueFutureBlock(int richValueIndex)
    {
        var fmBlock = new FutureMetadataBlock();
        var extList = new ExtensionList();
        var ext = new Extension { Uri = "{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}" };

        var rvb = new OpenXmlUnknownElement("xlrv", "rvb", OpenXmlConst.RichDataNs);
        rvb.SetAttribute(new OpenXmlAttribute("", "i", "", richValueIndex.ToString(CultureInfo.InvariantCulture)));
        ext.Append(rvb);
        extList.Append(ext);
        fmBlock.Append(extList);
        return fmBlock;
    }

    private void PreparePivotCaches(WorkbookPart workbookPart, SaveContext context)
    {
        ClearExistingCacheFields(workbookPart);

        var allPivotTables = new List<IXLPivotTable>();
        foreach (var ws in WorksheetsInternal)
        {
            foreach (var pt in ws.PivotTables)
                allPivotTables.Add(pt);
        }

        SynchronizePivotTableParts(workbookPart, allPivotTables, context);

        if (allPivotTables.Count != 0)
            GeneratePivotCaches(workbookPart, context);
    }

    /// <summary>
    /// Empties the cache fields of every pivot cache definition part the caches already have, once
    /// per part.
    /// </summary>
    private void ClearExistingCacheFields(WorkbookPart workbookPart)
    {
        HashSet<string>? seenRelIds = null;
        foreach (var cache in PivotCachesInternal)
        {
            var relId = cache.WorkbookCacheRelId;
            if (string.IsNullOrWhiteSpace(relId))
                continue;

            seenRelIds ??= new HashSet<string>(StringComparer.Ordinal);
            if (!seenRelIds.Add(relId))
                continue;

            // The part might have been removed when a worksheet with pivot tables was deleted.
            if (workbookPart.TryGetPartById(relId, out var part) &&
                part is PivotTableCacheDefinitionPart pivotTableCacheDefinitionPart)
                pivotTableCacheDefinitionPart.PivotCacheDefinition!.CacheFields!.RemoveAllChildren();
        }
    }

    private static (WorksheetPart worksheetPart, bool partIsEmpty) GetOrCreateWorksheetPart(WorkbookPart workbookPart,
        XLWorksheet worksheet)
    {
        var wsRelId = worksheet.RelId;
        if (workbookPart.GetPartOrNull<WorksheetPart>(wsRelId) is { } worksheetPart)
            return (worksheetPart, false);

        return (workbookPart.AddNewPart<WorksheetPart>(wsRelId!), true);
    }

    private static void GenerateCommentsAndVmlParts(WorksheetPart worksheetPart, XLWorksheet worksheet,
        SaveContext context)
    {
        // Counts threads too: each is written with a paired legacy note, so a sheet holding only
        // threads still needs the comments and VML parts.
        var worksheetHasComments = worksheet.Internals.CellsCollection.HasAnyComment();

        GenerateThreadedCommentsPart(worksheetPart, worksheet, context);

        // VML part is the source of truth for shapes of comments, form controls and likely others.
        // Excel won't display any shape without VML. The drawing part is always present but is likely
        // only a different rendering of VML (more precisely the shapes behind VML).
        var vmlDrawingPart = worksheetPart.VmlDrawingParts.FirstOrDefault();
        var hasAnyVmlElements = DeleteExistingCommentsShapes(vmlDrawingPart);

        if (worksheetHasComments)
            hasAnyVmlElements = EnsureCommentAndVmlParts(worksheetPart, worksheet, context, ref vmlDrawingPart);
        else
            RemoveCommentsPartIfPresent(worksheetPart);

        RemoveEmptyVmlPart(worksheetPart, worksheet, vmlDrawingPart, hasAnyVmlElements);
    }

    private static bool EnsureCommentAndVmlParts(WorksheetPart worksheetPart, XLWorksheet worksheet,
        SaveContext context, ref VmlDrawingPart? vmlDrawingPart)
    {
        var commentsPart = worksheetPart.WorksheetCommentsPart
                           ?? worksheetPart.AddNewPart<WorksheetCommentsPart>(
                               context.RelIdGenerator.GetNext(RelType.Workbook));

        if (vmlDrawingPart == null)
        {
            if (string.IsNullOrWhiteSpace(worksheet.LegacyDrawingId))
                worksheet.LegacyDrawingId = context.RelIdGenerator.GetNext(RelType.Workbook);

            vmlDrawingPart = worksheetPart.AddNewPart<VmlDrawingPart>(worksheet.LegacyDrawingId);
        }

        CommentPartWriter.GenerateWorksheetCommentsPartContent(commentsPart, worksheet);
        return VmlDrawingPartWriter.GenerateContent(vmlDrawingPart, worksheet);
    }

    /// <summary>
    /// Synchronises the sheet's threaded comments part with the model: written when the sheet has
    /// threads, deleted when it no longer does. A sheet needs at most one part, so any extras a
    /// producer left behind are removed.
    /// </summary>
    private static void GenerateThreadedCommentsPart(WorksheetPart worksheetPart, XLWorksheet worksheet,
        SaveContext context)
    {
        var existing = worksheetPart.WorksheetThreadedCommentsParts.ToList();
        if (!worksheet.Internals.CellsCollection.HasAnyThreadedComment())
        {
            foreach (var part in existing)
                worksheetPart.DeletePart(part);

            return;
        }

        for (var i = 1; i < existing.Count; i++)
            worksheetPart.DeletePart(existing[i]);

        var threadedCommentsPart = existing.Count > 0
            ? existing[0]
            : worksheetPart.AddNewPart<WorksheetThreadedCommentsPart>(
                context.RelIdGenerator.GetNext(RelType.Workbook));

        ThreadedCommentPartWriter.GenerateContent(threadedCommentsPart, worksheet);
    }

    private static void RemoveCommentsPartIfPresent(WorksheetPart worksheetPart)
    {
        if (worksheetPart.WorksheetCommentsPart is { } commentsPart)
            worksheetPart.DeletePart(commentsPart);
    }

    private static void RemoveEmptyVmlPart(WorksheetPart worksheetPart, XLWorksheet worksheet,
        VmlDrawingPart? vmlDrawingPart, bool hasAnyVmlElements)
    {
        if (!hasAnyVmlElements && vmlDrawingPart is not null)
        {
            worksheet.LegacyDrawingId = null;
            worksheetPart.DeletePart(vmlDrawingPart);
        }
    }

    private static void GenerateTableParts(WorksheetPart worksheetPart, XLWorksheet worksheet, SaveContext context)
    {
        var xlTables = worksheet.Tables;

        // Phase 1 - synchronize part existence with tables, so each
        // table has a corresponding part and parts that don't are deleted.
        TablePartWriter.SynchronizeTableParts(xlTables, worksheetPart, context);

        // Phase 2 - all pieces have corresponding parts, fill in content.
        TablePartWriter.GenerateTableParts(xlTables, worksheetPart, context);
    }

    private void GenerateSupplementaryParts(SpreadsheetDocument document, WorkbookPart workbookPart,
        SaveOptions options, SaveContext context)
    {
        if (options.GenerateCalculationChain)
        {
            CalculationChainPartWriter.GenerateContent(workbookPart, this, context);
        }
        else
        {
            if (workbookPart.CalculationChainPart is not null)
                workbookPart.DeletePart(workbookPart.CalculationChainPart);
        }

        if (workbookPart.ThemePart == null)
        {
            var themePart = workbookPart.AddNewPart<ThemePart>(context.RelIdGenerator.GetNext(RelType.Workbook));
            ThemePartWriter.GenerateContent(themePart, (XLTheme)Theme);
        }

        if (CustomPropertiesInternal.HasAnyToSave)
        {
            var customFilePropertiesPart =
                document.CustomFilePropertiesPart ??
                document.AddNewPart<CustomFilePropertiesPart>(context.RelIdGenerator.GetNext(RelType.Workbook));
            CustomFilePropertiesPartWriter.GenerateContent(customFilePropertiesPart, this);
        }
        else
        {
            if (document.CustomFilePropertiesPart != null)
                document.DeletePart(document.CustomFilePropertiesPart);
        }

        GeneratePersonPart(workbookPart, context);

        SetPackageProperties(document);
    }

    /// <summary>
    /// Synchronises <c>xl/persons/person.xml</c> with the workbook's person list. An unreferenced
    /// person is still written out rather than pruned, matching Excel, which keeps the list around
    /// after the last comment by someone is deleted.
    /// </summary>
    private void GeneratePersonPart(WorkbookPart workbookPart, SaveContext context)
    {
        var existing = workbookPart.GetPartsOfType<WorkbookPersonPart>().ToList();

        // Counts authors a thread still references, not just the workbook list, so that removing a
        // person who has commented does not delete the part their comments point at.
        if (PersonPartWriter.CollectReferencedPersons(this).Count == 0)
        {
            foreach (var part in existing)
                workbookPart.DeletePart(part);

            return;
        }

        for (var i = 1; i < existing.Count; i++)
            workbookPart.DeletePart(existing[i]);

        var personPart = existing.Count > 0
            ? existing[0]
            : workbookPart.AddNewPart<WorkbookPersonPart>(context.RelIdGenerator.GetNext(RelType.Workbook));

        PersonPartWriter.GenerateContent(personPart, this);
    }

    private static bool DeleteExistingCommentsShapes(VmlDrawingPart? vmlDrawingPart)
    {
        if (vmlDrawingPart == null)
            return false;

        // Nuke the VmlDrawingPart elements for comments.
        using var vmlStream = vmlDrawingPart.GetStream(FileMode.Open);
        var xdoc = XDocumentExtensions.Load(vmlStream);
        if (xdoc == null)
            return false;

        // Remove existing shapes for comments
        xdoc.Root!
            .Elements()
            .Where(e => e.Name.LocalName == "shapetype" && e.Attribute("id")?.Value == XLConstants.Comment.ShapeTypeId)
            .Remove();

        // A shape of the comment shape type goes with that shape type, note or not, or it would
        // name a type the part no longer has.
        xdoc.Root
            .Elements()
            .Where(e => DrawingPartReader.IsNoteShape(e) ||
                        (e.Name.LocalName == "shape" && e.Attribute("type")?.Value == "#" + XLConstants.Comment.ShapeTypeId))
            .Remove();

        vmlStream.SetLength(0);
        vmlStream.Position = 0;

        using (var writer = VmlDrawingPartWriter.VmlXmlWriter(vmlStream))
            writer.WriteRaw(xdoc.ToString());

        return xdoc.Root.HasElements;
    }

    private void SetPackageProperties(OpenXmlPackage document)
    {
        var created = Properties.Created == DateTime.MinValue ? DateTime.Now : Properties.Created;
        var modified = Properties.Modified == DateTime.MinValue ? DateTime.Now : Properties.Modified;
        document.PackageProperties.Created = created;
        document.PackageProperties.Modified = modified;

        if (Properties.LastModifiedBy == null) document.PackageProperties.LastModifiedBy = "";
        if (Properties.Author == null) document.PackageProperties.Creator = "";
        if (Properties.Title == null) document.PackageProperties.Title = "";
        if (Properties.Subject == null) document.PackageProperties.Subject = "";
        if (Properties.Category == null) document.PackageProperties.Category = "";
        if (Properties.Keywords == null) document.PackageProperties.Keywords = "";
        if (Properties.Comments == null) document.PackageProperties.Description = "";
        if (Properties.Status == null) document.PackageProperties.ContentStatus = "";

        document.PackageProperties.LastModifiedBy = XmlEncoder.EncodeString(Properties.LastModifiedBy);
        document.PackageProperties.Creator = XmlEncoder.EncodeString(Properties.Author);
        document.PackageProperties.Title = XmlEncoder.EncodeString(Properties.Title);
        document.PackageProperties.Subject = XmlEncoder.EncodeString(Properties.Subject);
        document.PackageProperties.Category = XmlEncoder.EncodeString(Properties.Category);
        document.PackageProperties.Keywords = XmlEncoder.EncodeString(Properties.Keywords);
        document.PackageProperties.Description = XmlEncoder.EncodeString(Properties.Comments);
        document.PackageProperties.ContentStatus = XmlEncoder.EncodeString(Properties.Status);
    }

    /// <summary>
    /// The same assignments as <see cref="SetPackageProperties(OpenXmlPackage)"/>, in the same order,
    /// on the package itself. The order decides the order of the elements in the part, and the SDK's
    /// properties share no type with the package's.
    /// </summary>
    private void SetPackageProperties(PackageProperties properties)
    {
        var created = Properties.Created == DateTime.MinValue ? DateTime.Now : Properties.Created;
        var modified = Properties.Modified == DateTime.MinValue ? DateTime.Now : Properties.Modified;
        properties.Created = created;
        properties.Modified = modified;

        if (Properties.LastModifiedBy == null) properties.LastModifiedBy = "";
        if (Properties.Author == null) properties.Creator = "";
        if (Properties.Title == null) properties.Title = "";
        if (Properties.Subject == null) properties.Subject = "";
        if (Properties.Category == null) properties.Category = "";
        if (Properties.Keywords == null) properties.Keywords = "";
        if (Properties.Comments == null) properties.Description = "";
        if (Properties.Status == null) properties.ContentStatus = "";

        properties.LastModifiedBy = XmlEncoder.EncodeString(Properties.LastModifiedBy);
        properties.Creator = XmlEncoder.EncodeString(Properties.Author);
        properties.Title = XmlEncoder.EncodeString(Properties.Title);
        properties.Subject = XmlEncoder.EncodeString(Properties.Subject);
        properties.Category = XmlEncoder.EncodeString(Properties.Category);
        properties.Keywords = XmlEncoder.EncodeString(Properties.Keywords);
        properties.Description = XmlEncoder.EncodeString(Properties.Comments);
        properties.ContentStatus = XmlEncoder.EncodeString(Properties.Status);
    }

    private static void SynchronizePivotTableParts(WorkbookPart workbookPart,
        IReadOnlyList<IXLPivotTable> allPivotTables, SaveContext context)
    {
        RemoveUnusedPivotCacheDefinitionParts(workbookPart, allPivotTables);
        AddUsedPivotCacheDefinitionParts(workbookPart, allPivotTables, context);
        SynchronizeWorkbookPivotCacheReferences(workbookPart, allPivotTables, context);
    }

    /// <summary>
    /// Remove pivot cache parts that are in the loaded document but aren't used by any pivot table.
    /// </summary>
    private static void RemoveUnusedPivotCacheDefinitionParts(WorkbookPart workbookPart,
        IReadOnlyList<IXLPivotTable> allPivotTables)
    {
        var workbookCacheRelIds = new HashSet<string?>();
        foreach (var pt in allPivotTables)
            workbookCacheRelIds.Add(pt.PivotCache.CastTo<XLPivotCache>().WorkbookCacheRelId);

        RemoveOrphanedCacheDefinitionParts(workbookPart, workbookCacheRelIds);
        RemoveOrphanedPivotCacheReferences(workbookPart);
    }

    private static void RemoveOrphanedCacheDefinitionParts(WorkbookPart workbookPart,
        HashSet<string?> workbookCacheRelIds)
    {
        // Materialize before deleting because DeletePart invalidates the GetPartsOfType enumerator.
        List<PivotTableCacheDefinitionPart>? orphanedParts = null;
        foreach (var pcdp in workbookPart.GetPartsOfType<PivotTableCacheDefinitionPart>())
        {
            if (!workbookCacheRelIds.Contains(workbookPart.GetIdOfPart(pcdp)))
                (orphanedParts ??= []).Add(pcdp);
        }

        if (orphanedParts is null)
            return;

        foreach (var orphanPart in orphanedParts)
        {
            // PivotTableCacheRecordsPart is optional per ECMA-376 (caches with
            // external data sources may have no records part).
            if (orphanPart.PivotTableCacheRecordsPart is { } recordsPart)
                orphanPart.DeletePart(recordsPart);
            workbookPart.DeletePart(orphanPart);
        }
    }

    private static void RemoveOrphanedPivotCacheReferences(WorkbookPart workbookPart)
    {
        if (workbookPart.Workbook!.PivotCaches is null)
            return;

        // Materialize before removing because Remove() mutates the iterated collection.
        List<PivotCache>? orphanedCaches = null;
        foreach (var pc in workbookPart.Workbook.PivotCaches.Elements<PivotCache>())
        {
            if (!workbookPart.HasPartWithId(pc.Id?.Value))
                (orphanedCaches ??= []).Add(pc);
        }

        if (orphanedCaches is null)
            return;

        foreach (var pc in orphanedCaches)
            pc.Remove();
    }

    /// <summary>
    /// Add cache definition parts for pivot caches that don't yet have a corresponding part in the workbook.
    /// </summary>
    private static void AddUsedPivotCacheDefinitionParts(WorkbookPart workbookPart,
        IReadOnlyList<IXLPivotTable> allPivotTables, SaveContext context)
    {
        var newPivotSources = new List<XLPivotCache>();
        var seenSources = new HashSet<XLPivotCache>();
        foreach (var pt in allPivotTables)
        {
            var ps = pt.PivotCache.CastTo<XLPivotCache>();
            if (workbookPart.HasPartWithId(ps.WorkbookCacheRelId))
                continue;

            if (seenSources.Add(ps))
                newPivotSources.Add(ps);
        }

        foreach (var pivotSource in newPivotSources)
        {
            var cacheRelId = context.RelIdGenerator.GetNext(RelType.Workbook);
            pivotSource.WorkbookCacheRelId = cacheRelId;
            workbookPart.AddNewPart<PivotTableCacheDefinitionPart>(pivotSource.WorkbookCacheRelId);
        }
    }

    /// <summary>
    /// Rebuild the <c>&lt;pivotCaches&gt;</c> element in workbook.xml to match the pivot tables being saved.
    /// </summary>
    private static void SynchronizeWorkbookPivotCacheReferences(WorkbookPart workbookPart,
        IReadOnlyList<IXLPivotTable> allPivotTables, SaveContext context)
    {
        context.PivotCacheIds.Clear();
        var xlUsedCaches = new List<XLPivotCache>();
        var seenUsedCaches = new HashSet<IXLPivotCache>();
        foreach (var pt in allPivotTables)
        {
            if (seenUsedCaches.Add(pt.PivotCache))
                xlUsedCaches.Add((XLPivotCache)pt.PivotCache);
        }

        if (xlUsedCaches.Count != 0)
        {
            var pivotCaches = new PivotCaches();
            workbookPart.Workbook!.PivotCaches = pivotCaches;

            for (var i = 0; i < xlUsedCaches.Count; i++)
            {
                var source = xlUsedCaches[i];
                var cacheId = (uint)i;
                context.PivotCacheIds[source] = cacheId;
                pivotCaches.AppendChild(new PivotCache { CacheId = cacheId, Id = source.WorkbookCacheRelId });
            }
        }
        else if (workbookPart.Workbook!.PivotCaches is not null)
        {
            workbookPart.Workbook.RemoveChild(workbookPart.Workbook.PivotCaches);
        }
    }

    private void GeneratePivotCaches(WorkbookPart workbookPart, SaveContext context)
    {
        var seenCaches = new HashSet<XLPivotCache>();
        foreach (var ws in WorksheetsInternal)
            foreach (var pt in ws.PivotTables)
            {
                var xlPivotCache = pt.PivotCache;
                if (!seenCaches.Add(xlPivotCache))
                    continue;

                Debug.Assert(workbookPart.Workbook!.PivotCaches is not null);
                Debug.Assert(!string.IsNullOrEmpty(xlPivotCache.WorkbookCacheRelId));

                var pivotTableCacheDefinitionPart =
                    (PivotTableCacheDefinitionPart)workbookPart.GetPartById(xlPivotCache.WorkbookCacheRelId);

                PivotTableCacheDefinitionPartWriter.GenerateContent(pivotTableCacheDefinitionPart, xlPivotCache, context);
                GeneratePivotCacheRecords(pivotTableCacheDefinitionPart, xlPivotCache);
            }
    }

    private static void GeneratePivotCacheRecords(PivotTableCacheDefinitionPart definitionPart, XLPivotCache pivotCache)
    {
        var recordsPart = definitionPart.GetPartsOfType<PivotTableCacheRecordsPart>().SingleOrDefault();
        var definition = definitionPart.PivotCacheDefinition!;
        if (!pivotCache.SaveSourceData)
        {
            if (recordsPart is not null)
                definitionPart.DeletePart(recordsPart);

            definition.Id = null;
            return;
        }

        recordsPart ??= definitionPart.AddNewPart<PivotTableCacheRecordsPart>("rId1");
        PivotTableCacheRecordsPartWriter.WriteContent(recordsPart, pivotCache);
        definition.Id = definitionPart.GetIdOfPart(recordsPart);
    }

    private static void GeneratePivotTables(
        WorkbookPart workbookPart,
        WorksheetPart worksheetPart,
        XLWorksheet xlWorksheet,
        SaveContext context)
    {
        foreach (var pt in xlWorksheet.PivotTables)
        {
            PivotTablePart pivotTablePart;
            var createNewPivotTablePart = string.IsNullOrWhiteSpace(pt.RelId);
            if (createNewPivotTablePart)
            {
                var relId = context.RelIdGenerator.GetNext(RelType.Workbook);
                pt.RelId = relId;
                pivotTablePart = worksheetPart.AddNewPart<PivotTablePart>(relId);
            }
            else
                pivotTablePart = (PivotTablePart)worksheetPart.GetPartById(pt.RelId!);

            var pivotSource = pt.PivotCache;
            var pivotTableCacheDefinitionPart = pivotTablePart.PivotTableCacheDefinitionPart;
            if (!workbookPart.GetPartById(pivotSource.WorkbookCacheRelId!).Equals(pivotTableCacheDefinitionPart))
            {
                pivotTablePart.DeletePart(pivotTableCacheDefinitionPart!);
                pivotTablePart.CreateRelationshipToPart(workbookPart.GetPartById(pivotSource.WorkbookCacheRelId!),
                    context.RelIdGenerator.GetNext(RelType.Workbook));
            }

            PivotTableDefinitionPartWriter2.WriteContent(pivotTablePart, pt, context);
        }
    }
}
