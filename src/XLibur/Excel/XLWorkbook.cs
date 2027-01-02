using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.IO;
using System.Linq;
using DocumentFormat.OpenXml;
using XLibur.Excel.CalcEngine;
using XLibur.Excel.Coordinates;
using XLibur.Excel.IO;
using XLibur.Excel.Rows;
using XLibur.Excel.Tables;
using XLibur.Extensions;
using XLibur.Graphics;
using static XLibur.Excel.XLProtectionAlgorithm;

namespace XLibur.Excel;

// ReSharper disable once InconsistentNaming
public enum XLCalculateMode
{
    Auto,
    AutoNoTable,
    Manual,
    Default
}

// ReSharper disable once InconsistentNaming
public enum XLReferenceStyle
{
    R1C1,
    A1,
    Default
}

// ReSharper disable once InconsistentNaming
public enum XLCellSetValueBehavior
{
    /// <summary>
    /// Analyze input string and convert value. For avoid analyzing use escape symbol '
    /// </summary>
    Smart = 0,

    /// <summary>
    /// Direct set value. If a value has an unsupported type-value will be stored as string returned by <see cref = "object.ToString()" />
    /// </summary>
    Simple = 1,
}

// ReSharper disable once InconsistentNaming
// S4136 wants every overload group adjacent. Members here are ordered by the lifecycle stage they belong to,
// which is the order a reader follows; regrouping by name would break it.
#pragma warning disable S4136
public partial class XLWorkbook : IXLWorkbook
{
    #region Static

    public static IXLStyle DefaultStyle => XLStyle.Default;

    internal static XLStyleValue DefaultStyleValue => XLStyleValue.Default;

    public static double DefaultRowHeight { get; private set; }

    /// <summary>
    /// The default column width of a workbook in Calibri 11 at 96 DPI, 8.43 characters. A workbook's
    /// own default, <see cref="ColumnWidth"/>, follows its first font and its DPI: at 120 DPI it is 8.11.
    /// </summary>
    public static double DefaultColumnWidth => 8.43;

    public static IXLPageSetup DefaultPageOptions
    {
        get
        {
            var defaultPageOptions = new XLPageSetup(null!, null!)
            {
                PageOrientation = XLPageOrientation.Default,
                Scale = 100,
                PaperSize = XLPaperSize.LetterPaper,
                // Excel's "Normal" margins, which it gives every new sheet (#709).
                Margins = new XLMargins
                {
                    Top = 0.75,
                    Bottom = 0.75,
                    Left = 0.7,
                    Right = 0.7,
                    Header = 0.3,
                    Footer = 0.3
                },
                ScaleHFWithDocument = true,
                AlignHFWithMargins = true,
                PrintErrorValue = XLPrintErrorValues.Displayed,
                ShowComments = XLShowCommentsValues.None
            };
            return defaultPageOptions;
        }
    }

    public static IXLOutline DefaultOutline => new XLOutline
    {
        SummaryHLocation = XLOutlineSummaryHLocation.Right,
        SummaryVLocation = XLOutlineSummaryVLocation.Bottom
    };

    /// <summary>
    ///   Behavior for <see cref = "IXLCell.set_Value" />
    /// </summary>
    public static XLCellSetValueBehavior CellSetValueBehavior { get; set; }

    public static XLWorkbook OpenFromTemplate(string path)
    {
        return new XLWorkbook(path, asTemplate: true);
    }

    #endregion Static

    internal List<UnsupportedSheet> UnsupportedSheets => Graph.UnsupportedSheets;

    private IXLGraphicEngine? _graphicEngine;
    private IXLFontEngine? _fontEngine;

    internal IXLGraphicEngine GraphicEngine
    {
        get
        {
            if (_fontEngine is null)
                CompleteEngines(DefaultFontEngineProbe.TryResolveDefault());

            return _graphicEngine!;
        }
    }

    internal IXLFontEngine FontEngine
    {
        get
        {
            if (_fontEngine is null)
                CompleteEngines(DefaultFontEngineProbe.TryResolveDefault());

            return _fontEngine!;
        }
    }

    /// <summary>
    /// Settles both engines from the font engine, once it is known. The default font package is probed
    /// at the first measurement or picture, not when the workbook is built: probing it loads SkiaSharp
    /// and four embedded fonts, and a workbook opened only to be read never measures text.
    /// </summary>
    private void CompleteEngines(IXLFontEngine? fontEngine)
    {
        _graphicEngine ??= fontEngine is not null
            ? new DefaultGraphicEngine(fontEngine)
            : throw new InvalidOperationException(
                "No font engine is available. Install the XLibur.Fonts.SkiaSharp package (or XLibur.Bundle) " +
                "for the default engine, or register one explicitly by setting LoadOptions.FontEngine / " +
                "LoadOptions.DefaultFontEngine (e.g. SkiaSharpFontBootstrap.Register() or PinataLabsFontBootstrap.Register()).");
        _fontEngine = fontEngine ?? (_graphicEngine as IXLFontEngine ?? new GraphicEngineFontAdapter(_graphicEngine));
    }

    internal double DpiX { get; }

    internal double DpiY { get; }

    /// <summary>
    /// The first font of the stylesheet (<c>&lt;fonts&gt;</c>, index 0), which Excel measures column
    /// widths in, whatever font the Normal style or the default cell format has. Excel even reports
    /// it as the Normal style's font. Measured in Excel over COM (#782, #786).
    /// </summary>
    /// <remarks>
    /// A workbook created in memory, or loaded from a stylesheet with no fonts, has the default font:
    /// the save writes that font first, whatever <see cref="Style"/> holds. A loaded stylesheet keeps
    /// its fonts in order when it is saved, so its first font stays first. Only the load sets it, once
    /// (<see cref="SetFirstFont"/>).
    /// </remarks>
    internal XLFont FirstFont => Graph.FirstFont ??= new XLFont(XLFontValue.Default.Key);

    /// <summary>
    /// Sets <see cref="FirstFont"/> to the first font of the stylesheet being loaded. It is set once,
    /// before any column is measured, so <see cref="MaxDigitWidth"/> never holds another font's width.
    /// </summary>
    internal void SetFirstFont(XLFont firstFont)
    {
        if (Graph.FirstFont is not null || Graph.MaxDigitWidth is not null)
            throw new InvalidOperationException("The first font is set once, by the load, before any column is measured.");

        Graph.FirstFont = firstFont;
    }

    /// <summary>
    /// The maximum digit width of <see cref="FirstFont"/>, in whole pixels at <see cref="DpiX"/>: the
    /// unit of the column widths Excel shows and the file states.
    /// </summary>
    internal int MaxDigitWidth => Graph.MaxDigitWidth ??= XLHelper.GetMdw(FirstFont, this);

    internal XLPivotCaches PivotCachesInternal => Graph.PivotCaches;

    internal SharedStringTable SharedStringTable => Graph.SharedStringTable;

    internal XLInCellImageStore InCellImages => Graph.InCellImages;

    /// <summary>
    /// The loaded workbook has rich values that the load did not take over as in-cell images,
    /// such as data types, so its rich data parts and the <c>vm</c> indexes of its cells are saved
    /// as the file had them. The save can only write the rich data of in-cell images, so an image
    /// cannot be added to such a workbook without losing the other rich values.
    /// </summary>
    internal bool KeepsLoadedRichData { get => Graph.KeepsLoadedRichData; set => Graph.KeepsLoadedRichData = value; }

    /// <summary>
    /// The rich value of each error, by the 1-based vm index that names it, as the file or the last
    /// save wrote them. A cell holds an error newer than Excel 2007, such as <c>#CALC!</c>, as
    /// <c>#VALUE!</c> with such an index, and any error may have one that says more about it (#954).
    /// </summary>
    internal IReadOnlyDictionary<uint, ErrorRichValue> ErrorRichValues { get => Graph.ErrorRichValues; set => Graph.ErrorRichValues = value; }

    /// <summary>
    /// Throws if an in-cell image cannot be written to this workbook. See
    /// <see cref="KeepsLoadedRichData"/>.
    /// </summary>
    internal void ThrowIfCellImagesCannotBeWritten()
    {
        if (KeepsLoadedRichData)
        {
            throw new NotSupportedException(
                "The workbook has rich values that are not in-cell images, such as data types. " +
                "XLibur keeps them as loaded, but cannot write them together with new in-cell images.");
        }
    }

    #region Nested Type : XLLoadSource

    // ReSharper disable once InconsistentNaming
    private enum XLLoadSource
    {
        New,
        File,
        Stream
    }

    #endregion Nested Type : XLLoadSource

    internal XLWorksheets WorksheetsInternal => Graph.Worksheets;

    /// <summary>
    ///   Gets an object to manipulate the worksheets.
    /// </summary>
    public IXLWorksheets Worksheets => WorksheetsInternal;

    internal XLDefinedNames DefinedNamesInternal => Graph.DefinedNames;

    /// <summary>
    ///   Gets an object to manipulate this workbook's named ranges.
    /// </summary>
    public IXLDefinedNames DefinedNames => DefinedNamesInternal;

    /// <summary>
    ///   Gets an object to manipulate this workbook's theme.
    /// </summary>
    public IXLTheme Theme => Graph.Theme;

    /// <summary>
    /// All pivot caches in the workbook, whether they have a pivot table or not.
    /// </summary>
    public IXLPivotCaches PivotCaches => PivotCachesInternal;

    /// <summary>
    ///   Gets or sets the default style for the workbook.
    ///   <para>All new worksheets will use this style.</para>
    /// </summary>
    public IXLStyle Style { get => Graph.Style; set => Graph.Style = value; }

    /// <summary>
    ///   Gets or sets the default row height for the workbook.
    ///   <para>All new worksheets will use this row height.</para>
    /// </summary>
    public double RowHeight { get => Graph.RowHeight; set => Graph.RowHeight = value; }

    /// <summary>
    ///   Gets or sets the default column width for the workbook.
    ///   <para>All new worksheets will use this column width.</para>
    /// </summary>
    /// <remarks>
    ///   Until it is set, it is the width Excel gives a column whose file states no width:
    ///   8 digits of the first font plus padding, rounded up to a multiple of 8 px. It depends on the
    ///   DPI: Calibri 11 is 8.43 at 96 DPI and 8.11 at 120 DPI (#798).
    /// </remarks>
    public double ColumnWidth
    {
        get => Graph.ColumnWidth ?? StandardColumnWidth;
        set => Graph.ColumnWidth = value;
    }

    /// <summary>
    ///   The <see cref="ColumnWidth"/> set on the workbook, or <c>null</c> while it is the
    ///   <see cref="StandardColumnWidth"/>.
    /// </summary>
    internal double? ExplicitColumnWidth => Graph.ColumnWidth;

    /// <summary>
    ///   The width Excel gives a column whose file states no width, in digits of
    ///   <see cref="FirstFont"/> at <see cref="DpiX"/>. It is measured the first time it is asked for,
    ///   so creating a workbook measures no font.
    /// </summary>
    internal double StandardColumnWidth => CalculateColumnWidth(8, MaxDigitWidth);

    /// <summary>
    ///   Gets or sets the default page options for the workbook.
    ///   <para>All new worksheets will use these page options.</para>
    /// </summary>
    public IXLPageSetup PageOptions { get => Graph.PageOptions; set => Graph.PageOptions = value; }

    /// <summary>
    ///   Gets or sets the default outline options for the workbook.
    ///   <para>All new worksheets will use these outline options.</para>
    /// </summary>
    public IXLOutline Outline { get => Graph.Outline; set => Graph.Outline = value; }

    /// <summary>
    ///   Gets or sets the workbook's properties.
    /// </summary>
    public XLWorkbookProperties Properties { get; set; }

    /// <summary>
    ///   Gets or sets the workbook's calculation mode.
    /// </summary>
    public XLCalculateMode CalculateMode { get => Graph.CalculateMode; set => Graph.CalculateMode = value; }

    public bool CalculationOnSave { get => Graph.CalculationOnSave; set => Graph.CalculationOnSave = value; }

    public bool ForceFullCalculation { get => Graph.ForceFullCalculation; set => Graph.ForceFullCalculation = value; }

    public bool FullCalculationOnLoad { get => Graph.FullCalculationOnLoad; set => Graph.FullCalculationOnLoad = value; }

    public bool FullPrecision { get => Graph.FullPrecision; set => Graph.FullPrecision = value; }

    /// <summary>
    ///   Gets or sets the workbook's reference style.
    /// </summary>
    public XLReferenceStyle ReferenceStyle { get => Graph.ReferenceStyle; set => Graph.ReferenceStyle = value; }

    public IXLCustomProperties CustomProperties => CustomPropertiesInternal;

    internal XLCustomProperties CustomPropertiesInternal => Graph.CustomProperties;

    public bool ShowFormulas { get => Graph.ShowFormulas; set => Graph.ShowFormulas = value; }

    public bool ShowGridLines { get => Graph.ShowGridLines; set => Graph.ShowGridLines = value; }

    public bool ShowOutlineSymbols { get => Graph.ShowOutlineSymbols; set => Graph.ShowOutlineSymbols = value; }

    public bool ShowRowColHeaders { get => Graph.ShowRowColHeaders; set => Graph.ShowRowColHeaders = value; }

    public bool ShowRuler { get => Graph.ShowRuler; set => Graph.ShowRuler = value; }

    public bool ShowWhiteSpace { get => Graph.ShowWhiteSpace; set => Graph.ShowWhiteSpace = value; }

    public bool ShowZeros { get => Graph.ShowZeros; set => Graph.ShowZeros = value; }

    public bool RightToLeft { get => Graph.RightToLeft; set => Graph.RightToLeft = value; }

    public bool DefaultShowFormulas => false;

    public bool DefaultShowGridLines => true;

    public bool DefaultShowOutlineSymbols => true;

    public bool DefaultShowRowColHeaders => true;

    public bool DefaultShowRuler => true;

    public bool DefaultShowWhiteSpace => true;

    public bool DefaultShowZeros => true;

    public IXLFileSharing FileSharing => Graph.FileSharing;

    public IXLPersons Persons => PersonsInternal;

    internal XLPersons PersonsInternal => Graph.Persons;

    public bool DefaultRightToLeft => false;

    /// <inheritdoc/>
    public IXLDefinedName? DefinedName(string name)
    {
        ArgumentNullException.ThrowIfNull(name);
        if (name.Contains('!'))
        {
            var split = name.Split('!');
            var first = split[0];
            var wsName = first.UnescapeSheetName();
            var sheetlessName = split[1];
            if (TryGetWorksheet(wsName, out XLWorksheet? ws) && ws.DefinedNames.TryGetScopedValue(sheetlessName, out var sheetDefinedName))
                return sheetDefinedName;

            name = sheetlessName;
        }

        return DefinedNamesInternal.TryGetScopedValue(name, out var definedName) ? definedName : null;
    }

    public bool TryGetWorksheet(string name, [NotNullWhen(true)] out IXLWorksheet? worksheet)
    {
        if (TryGetWorksheet(name, out XLWorksheet? foundSheet))
        {
            worksheet = foundSheet;
            return true;
        }

        worksheet = null;
        return false;
    }

    internal bool TryGetWorksheet(string name, [NotNullWhen(true)] out XLWorksheet? worksheet)
    {
        return WorksheetsInternal.TryGetWorksheet(name, out worksheet);
    }

    public IXLRange? RangeFromFullAddress(string rangeAddress, out IXLWorksheet? ws)
    {
        ArgumentNullException.ThrowIfNull(rangeAddress);
        if (!rangeAddress.Contains('!'))
        {
            ws = null;
            return null;
        }

        var split = rangeAddress.Split('!');
        var wsName = split[0].UnescapeSheetName();
        if (TryGetWorksheet(wsName, out XLWorksheet? sheet))
        {
            ws = sheet;
            return sheet.Range(split[1]);
        }

        ws = null;
        return null;
    }

    public IXLCell? CellFromFullAddress(string cellAddress, out IXLWorksheet? ws)
    {
        ArgumentNullException.ThrowIfNull(cellAddress);
        if (!cellAddress.Contains('!'))
        {
            ws = null;
            return null;
        }

        var split = cellAddress.Split('!');
        var wsName = split[0].UnescapeSheetName();
        if (TryGetWorksheet(wsName, out XLWorksheet? sheet))
        {
            ws = sheet;
            return sheet.Cell(split[1]);
        }

        ws = null;
        return null;
    }

    /// <summary>
    ///   Saves the current workbook back to the file or stream it was loaded from.
    /// </summary>
    /// <remarks>
    /// Preserves the encryption of the origin: a workbook opened with
    /// <see cref="LoadOptions.Password"/> is written back encrypted with that same password. Use
    /// <see cref="SaveAs(string)"/> to write a workbook without the encryption it was loaded with.
    /// </remarks>
    /// <exception cref="NotSupportedException">
    /// The workbook was opened from a binary workbook (.xlsb), a format XLibur reads but does not
    /// write. Use one of the <c>SaveAs</c> methods to write it as an .xlsx.
    /// </exception>
    public void Save()
    {
        Save(false);
    }

    /// <summary>
    ///   Saves the current workbook and optionally performs validation
    /// </summary>
    public void Save(bool validate, bool evaluateFormulae = false)
    {
        Save(new SaveOptions
        {
            ValidatePackage = validate,
            EvaluateFormulasBeforeSaving = evaluateFormulae,
            GenerateCalculationChain = true
        });
    }

    public void Save(SaveOptions options)
    {
        if (_isFromBinaryWorkbook)
            throw IO.BinaryWorkbook.SaveNotSupported();

        // Decided before anything reads the workbook: a save that keeps the package reads none of it.
        var originType = _loadSource == XLLoadSource.File ? GetSpreadsheetDocumentType(_originalFile!) : (SpreadsheetDocumentType?)null;
        if (PackageToKeep(originType, options) is { } loaded)
        {
            if (_loadSource == XLLoadSource.File)
                ReplaceWithKeptPackage(loaded, _originalFile!, options);
            else
                OverwriteWithKeptPackage(loaded, _originalStream!, options);

            return;
        }

        CheckForWorksheetsPresent();
        if (_loadSource == XLLoadSource.New)
            throw new InvalidOperationException("This is a new file. Please use one of the 'SaveAs' methods.");

        // A null password here means "leave the encryption as it was", not "write plaintext": Save
        // puts a workbook back the way it came, so one opened with a password goes back encrypted
        // under that password. Naming a password rotates it, or encrypts an origin that was plain.
        // Dropping encryption is deliberately not expressible here — that is what SaveAs is for.
        var password = string.IsNullOrEmpty(options.Password) ? _encryptionPassword : options.Password;
        if (!string.IsNullOrEmpty(password))
        {
            SaveEncrypted(password, options);
            return;
        }

        if (_loadSource == XLLoadSource.Stream)
        {
            CreatePackage(_originalStream!, false, _spreadsheetDocumentType, options);
        }
        else
            CreatePackage(_originalFile!, GetSpreadsheetDocumentType(_originalFile!), options);

        KeepWhatTheSaveWrote();
    }

    /// <summary>
    /// Writes the workbook back to its origin as an encrypted compound file.
    /// </summary>
    private void SaveEncrypted(string password, SaveOptions options)
    {
        // Build the whole package before touching the destination. When the origin is not yet
        // encrypted the destination is also the file or stream this package is being copied from,
        // so writing to it first would pull the ground out from under the copy.
        var file = _encryptedFile ?? (_loadSource == XLLoadSource.File ? _originalFile : null);
        var package = BuildPackageInMemory(options, file is null ? null : GetSpreadsheetDocumentType(file));

        if (file is not null)
        {
            using (var container = EncryptToBuffer(package, password))
            using (var destination = File.Create(file))
                container.WriteTo(destination);

            AdoptEncryptedOrigin(package, password, file, stream: null);
            return;
        }

        // Checked before the encryption rather than after it, so an unusable stream costs the
        // caller an exception rather than a key derivation first.
        var originStream = _encryptedStream ?? _originalStream!;
        if (!originStream.CanWrite || !originStream.CanSeek)
        {
            throw new InvalidOperationException(
                "The stream this workbook was loaded from is not writable and seekable, so Save cannot write the encrypted workbook back to it. Use one of the 'SaveAs' methods.");
        }

        using (var container = EncryptToBuffer(package, password))
        {
            originStream.Position = 0;
            container.WriteTo(originStream);
        }

        // Only now, once the new content is in: anything the old container had beyond the end of
        // the new one is what is left to drop.
        originStream.SetLength(originStream.Position);

        AdoptEncryptedOrigin(package, password, file: null, originStream);
    }

    /// <summary>
    /// Encrypts a package into a buffer, so that a destination is overwritten only once the bytes
    /// that replace it exist.
    /// </summary>
    /// <remarks>
    /// Encrypting straight into the destination would empty it first and then spend the key
    /// derivation, the encryption and the integrity hash with nothing in it, because the container
    /// is only written once all of that is done. A failure anywhere in there — and these are the
    /// steps that allocate the workbook twice over — would leave an empty file where the workbook
    /// was. This trades one more copy of the encrypted container for that not happening.
    /// </remarks>
    private MemoryStream EncryptToBuffer(MemoryStream package, string password)
    {
        var container = new MemoryStream();
        Encryptor.Encrypt(container, package.ToArray(), password);

        // No rewind: WriteTo copies the whole buffer regardless of position.
        return container;
    }

    /// <summary>
    /// Records the encrypted compound file just written as the workbook's origin, and keeps the
    /// plaintext package that produced it as the base the next save copies and patches.
    /// </summary>
    /// <remarks>
    /// The container that was written is a compound file rather than a package, so it cannot serve
    /// as that base itself. Neither can whatever the base was a moment ago, because this save may
    /// have written over it. The package built here is the one copy of the plaintext that is
    /// certainly still good.
    /// </remarks>
    private void AdoptEncryptedOrigin(MemoryStream package, string password, string? file, Stream? stream)
    {
        _loadSource = XLLoadSource.Stream;
        _originalStream = package;
        _originalFile = null;
        _isFromBinaryWorkbook = false;
        _templateSheetSource = null;

        _encryptionPassword = password;
        _encryptedFile = file;
        _encryptedStream = stream;

        KeepWhatTheSaveWrote();
    }

    /// <summary>
    /// Forgets that the workbook came from an encrypted container, after a save that wrote it out
    /// as an ordinary package.
    /// </summary>
    private void ClearEncryptedOrigin()
    {
        _encryptionPassword = null;
        _encryptedFile = null;
        _encryptedStream = null;
    }

    /// <summary>
    ///   Saves the current workbook to a file.
    /// </summary>
    public void SaveAs(string file)
    {
        SaveAs(file, false);
    }

    /// <summary>
    ///   Saves the current workbook to a file and optionally validates it.
    /// </summary>
    public void SaveAs(string file, bool validate, bool evaluateFormulae = false)
    {
        SaveAs(file, new SaveOptions
        {
            ValidatePackage = validate,
            EvaluateFormulasBeforeSaving = evaluateFormulae,
            GenerateCalculationChain = true
        });
    }

    public void SaveAs(string file, SaveOptions options)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(file);

        // Refused before anything touches the file at that path (#1116).
        var documentType = GetSpreadsheetDocumentType(file);

        // As in Save: decided before anything reads the workbook.
        var loaded = IsGraphLoaded ? null : PackageToKeep(documentType, options);
        if (loaded is null)
            CheckForWorksheetsPresent();

        var directoryName = Path.GetDirectoryName(file);
        if (!string.IsNullOrWhiteSpace(directoryName)) Directory.CreateDirectory(directoryName);

        if (loaded is not null)
        {
            ReplaceWithKeptPackage(loaded, file, options);
            AdoptOrigin(file);
            return;
        }

        // SaveAs states the encryption of the file it writes: a password means encrypt with it,
        // no password means write plaintext, whichever the workbook was loaded as. That asymmetry
        // with Save is the point — Save puts a file back as it was, SaveAs describes a new one.
        if (!string.IsNullOrEmpty(options.Password))
        {
            var package = BuildPackageInMemory(options, documentType);
            using (var container = EncryptToBuffer(package, options.Password))
            using (var destination = File.Create(file))
                container.WriteTo(destination);

            AdoptEncryptedOrigin(package, options.Password, file, stream: null);
            return;
        }

        if (_loadSource == XLLoadSource.New && !File.Exists(file))
        {
            // Nothing at that path to keep: the package is written there, and a save that throws
            // removes it again (#1123).
            try
            {
                CreatePackage(file, documentType, options);
            }
            catch
            {
                // Checked first: a path that names a directory would throw from Delete over the
                // exception the save threw.
                if (File.Exists(file))
                    File.Delete(file);

                throw;
            }
        }
        else if (_loadSource == XLLoadSource.File &&
                 string.Compare(_originalFile!.Trim(), file.Trim(), StringComparison.OrdinalIgnoreCase) == 0)
        {
            CreatePackage(file, documentType, options);
        }
        else
        {
            SaveCopyThenReplace(file, documentType, options);
        }

        AdoptOrigin(file);
    }

    /// <summary>The file a save wrote is where the next save copies the package from.</summary>
    private void AdoptOrigin(string file)
    {
        _loadSource = XLLoadSource.File;
        _originalFile = file;
        _originalStream = null;
        _isFromBinaryWorkbook = false;
        _templateSheetSource = null;
        ClearEncryptedOrigin();
        KeepWhatTheSaveWrote();
    }

    /// <summary>The stream a save wrote is where the next save copies the package from.</summary>
    private void AdoptOrigin(Stream stream)
    {
        _loadSource = XLLoadSource.Stream;
        _originalStream = stream;
        _originalFile = null;
        _isFromBinaryWorkbook = false;
        _templateSheetSource = null;
        ClearEncryptedOrigin();
        KeepWhatTheSaveWrote();
    }

    /// <summary>
    /// Saves the workbook to a file in the temp folder, a copy of the loaded package or a new one,
    /// and copies it onto <paramref name="file"/> only once the save succeeded, so a save that fails,
    /// such as one refused for its VBA project, leaves a file already at that path as it was. Copying
    /// onto the target, rather than moving the copy over it, writes through a symlink, keeps the
    /// target's attributes and ACL, and throws <see cref="IOException"/> when another process (Excel)
    /// holds the target open.
    /// </summary>
    private void SaveCopyThenReplace(string file, SpreadsheetDocumentType documentType, SaveOptions options)
    {
        var copy = Path.Combine(Path.GetTempPath(), Path.GetRandomFileName());
        try
        {
            if (_loadSource == XLLoadSource.File)
            {
                File.Copy(_originalFile!, copy);
                File.SetAttributes(copy, FileAttributes.Normal);
            }
            else if (_loadSource == XLLoadSource.Stream)
            {
                _originalStream!.Position = 0;
                using var copyStream = File.Create(copy);
                CopyStream(_originalStream, copyStream);
            }

            CreatePackage(copy, documentType, options);
            File.Copy(copy, file, overwrite: true);
        }
        finally
        {
            File.Delete(copy);
        }
    }

    /// <summary>
    ///   Saves the current workbook to a stream.
    /// </summary>
    public void SaveAs(Stream stream)
    {
        SaveAs(stream, false);
    }

    /// <summary>
    ///   Saves the current workbook to a stream and optionally validates it.
    /// </summary>
    public void SaveAs(Stream stream, bool validate, bool evaluateFormulae = false)
    {
        SaveAs(stream, new SaveOptions
        {
            ValidatePackage = validate,
            EvaluateFormulasBeforeSaving = evaluateFormulae,
            GenerateCalculationChain = true
        });
    }

    public void SaveAs(Stream stream, SaveOptions options)
    {
        // As in Save: decided before anything reads the workbook.
        if (PackageToKeep(documentType: null, options) is { } loaded)
        {
            if (_loadSource == XLLoadSource.Stream && _originalStream == stream)
                OverwriteWithKeptPackage(loaded, stream, options);
            else
                WriteKeptPackage(loaded, stream, options);

            AdoptOrigin(stream);
            return;
        }

        CheckForWorksheetsPresent();

        if (!string.IsNullOrEmpty(options.Password))
        {
            var package = BuildPackageInMemory(options, documentType: null);
            Encryptor.Encrypt(stream, package.ToArray(), options.Password);

            AdoptEncryptedOrigin(package, options.Password, file: null, stream);
            return;
        }

        if (_loadSource == XLLoadSource.Stream && _originalStream == stream)
        {
            CreatePackage(stream, false, _spreadsheetDocumentType, options);
        }
        else if (stream is { CanRead: true, CanSeek: true, CanWrite: true, Length: 0 })
        {
            // Nothing in the stream to keep: the package is written in it, and a save that throws
            // empties it again (#1121, #1123).
            try
            {
                WritePackage(stream, documentType: null, options);
            }
            catch
            {
                stream.SetLength(0);
                throw;
            }
        }
        else
        {
            // Built apart and written only once it is whole, so a save that throws leaves the
            // stream as it was. The package needs a stream it can seek and read, which a
            // response stream of a web server is not.
            using var package = BuildPackageInMemory(options, documentType: null);
            if (stream.CanSeek)
                Overwrite(stream, package);
            else
                package.WriteTo(stream);
        }

        AdoptOrigin(stream);
    }

    /// <summary>
    /// Builds the complete unencrypted package in memory: to be encrypted as a whole, because a
    /// compound file has to be written in one go rather than patched in place, or to be written to
    /// a stream only once the save succeeded. The returned stream is positioned at the start and
    /// owned by the caller; an encrypted save keeps it as the workbook's new package base — see
    /// <see cref="AdoptEncryptedOrigin"/>.
    /// </summary>
    /// <param name="options">The save options.</param>
    /// <param name="documentType">
    /// The document type of the file being written, taken from its extension, so the package gets the
    /// same check and conversion as a plain save to that file. <c>null</c> for a stream, which has no
    /// extension and keeps the type the package already has.
    /// </param>
    private MemoryStream BuildPackageInMemory(SaveOptions options, SpreadsheetDocumentType? documentType)
    {
        var package = new MemoryStream();
        WritePackage(package, documentType, options);
        package.Position = 0;
        return package;
    }

    /// <summary>
    /// Writes the whole package into <paramref name="destination"/>, an empty stream: a new package,
    /// or a copy of the loaded one with the save's edits.
    /// </summary>
    private void WritePackage(Stream destination, SpreadsheetDocumentType? documentType, SaveOptions options)
    {
        if (_loadSource == XLLoadSource.New)
        {
            CreatePackage(destination, true, documentType ?? _spreadsheetDocumentType, options);
        }
        else
        {
            CopyOriginTo(destination);
            EditPackage(destination, documentType, options);
        }
    }

    /// <summary>Copies the package the workbook was loaded from into <paramref name="destination"/>.</summary>
    private void CopyOriginTo(Stream destination)
    {
        if (_loadSource == XLLoadSource.File)
        {
            using var fileStream = new FileStream(_originalFile!, FileMode.Open, FileAccess.Read);
            CopyStream(fileStream, destination);
        }
        else
        {
            CopyStream(_originalStream!, destination);
        }
    }

    private static SpreadsheetDocumentType GetSpreadsheetDocumentType(string filePath)
    {
        var extension = Path.GetExtension(filePath);

        if (string.IsNullOrEmpty(extension)) throw new ArgumentException("Empty extension is not supported.");
        extension = extension[1..].ToLowerInvariant();

        return extension switch
        {
            "xlsm" => SpreadsheetDocumentType.MacroEnabledWorkbook,
            "xltm" => SpreadsheetDocumentType.MacroEnabledTemplate,
            "xlsx" => SpreadsheetDocumentType.Workbook,
            "xltx" => SpreadsheetDocumentType.Template,
            "xlsb" => throw IO.BinaryWorkbook.SaveNotSupported(),
            _ => throw new ArgumentException(
                $"Extension '{extension}' is not supported. Supported extensions are '.xlsx', '.xlsm', '.xltx' and '.xltm'.")
        };
    }

    private void CheckForWorksheetsPresent()
    {
        // D31: this refuses a workbook made only of sheets XLibur cannot model — a chartsheet, or
        // one whose relationship names no part. Those are held in UnsupportedSheets and copied
        // through on save, so arguably the count below should include them and the round trip
        // should work.
        //
        // Relaxing it alone is not the fix, and that was measured rather than assumed: with the
        // guard widened, saving such a workbook fails further down with "Id conflicts with the Id
        // of an existing relationship", because the write path re-creates a relationship for a
        // sheet element it is also copying through. One guard hides the other. Fixing this needs
        // the relationship-writing path examined, not a wider condition here.
        if (WorksheetsInternal.Count == 0)
            throw new InvalidOperationException("Workbooks need at least one worksheet.");
    }

    internal static void CopyStream(Stream input, Stream output)
    {
        if (input.CanSeek)
            input.Seek(0, SeekOrigin.Begin);

        input.CopyTo(output);
        output.Flush();
    }

    public IXLTable Table(string tableName, StringComparison comparisonType = StringComparison.OrdinalIgnoreCase)
    {
        return !TryGetTable(tableName, out var table, comparisonType)
            ? throw new ArgumentOutOfRangeException($"Table {tableName} was not found.")
            : table;
    }

    /// <summary>
    /// Try to find a table with <paramref name="tableName"/> in a workbook.
    /// </summary>
    internal bool TryGetTable(string tableName, [NotNullWhen(true)] out XLTable? table,
        StringComparison comparisonType = StringComparison.OrdinalIgnoreCase)
    {
        table = WorksheetsInternal
            .SelectMany<XLWorksheet, XLTable>(ws => ws.Tables)
            .FirstOrDefault(t => t.Name.Equals(tableName, comparisonType));

        return table is not null;
    }

    /// <summary>
    /// Try to find a table that covers same area as the <paramref name="area"/> in a workbook.
    /// </summary>
    internal bool TryGetTable(SheetArea area, [NotNullWhen(true)] out XLTable? foundTable)
    {
        var sheet = WorksheetsInternal.FirstOrDefault<XLWorksheet>(s => XLHelper.SheetComparer.Equals(s.Name, area.Name));
        if (sheet is not null)
        {
            foreach (var table in sheet.Tables)
            {
                if (table.Area != area.Area) continue;
                foundTable = table;
                return true;
            }
        }

        foundTable = null;
        return false;
    }

    public IXLWorksheet Worksheet(string name)
    {
        return WorksheetsInternal.Worksheet(name);
    }

    public IXLWorksheet Worksheet(int position)
    {
        return WorksheetsInternal.Worksheet(position);
    }

    public IXLCustomProperty CustomProperty(string name)
    {
        return CustomProperties.CustomProperty(name);
    }

    public IXLCells FindCells(Func<IXLCell, bool> predicate)
    {
        var cells = new XLCells(false, XLCellsUsedOptions.AllContents);
        foreach (var ws in WorksheetsInternal)
        {
            foreach (var xlCell in ws.CellsUsed(XLCellsUsedOptions.All))
            {
                var cell = (XLCell)xlCell;
                if (predicate(cell))
                    cells.Add(cell);
            }
        }

        return cells;
    }

    public IXLRows FindRows(Func<IXLRow, bool> predicate)
    {
        var rows = new XLRows(worksheet: null);
        foreach (var ws in WorksheetsInternal)
        {
            foreach (var row in ws.Rows().Where(predicate))
                rows.Add((XLRow)row);
        }

        return rows;
    }

    public IXLColumns FindColumns(Func<IXLColumn, bool> predicate)
    {
        var columns = new XLColumns(worksheet: null);
        foreach (var ws in WorksheetsInternal)
        {
            foreach (var column in ws.Columns().Where(predicate))
                columns.Add((XLColumn)column);
        }

        return columns;
    }

    /// <summary>
    /// Searches the cells' contents for a given piece of text
    /// </summary>
    /// <param name="searchText">The search text.</param>
    /// <param name="compareOptions">The compare options.</param>
    /// <param name="searchFormulae">if set to <c>true</c> search formulae instead of cell values.</param>
    public IEnumerable<IXLCell> Search(string searchText, CompareOptions compareOptions = CompareOptions.Ordinal,
        bool searchFormulae = false)
    {
        // Taken here, not when the result is first enumerated: a workbook that cannot be read says so now.
        var worksheets = WorksheetsInternal;
        return SearchSheets();

        IEnumerable<IXLCell> SearchSheets()
        {
            foreach (var ws in worksheets)
            {
                foreach (var cell in ws.Search(searchText, compareOptions, searchFormulae))
                    yield return cell;
            }
        }
    }

    #region Fields

    /// <summary>
    /// Where the plaintext package a save copies and patches comes from. For an encrypted workbook
    /// this is always <see cref="XLLoadSource.Stream"/> over a package held in memory, because the
    /// container the workbook actually came from is a compound file rather than a package.
    /// </summary>
    private XLLoadSource _loadSource;

    private string? _originalFile;
    private Stream? _originalStream;

    /// <summary>
    /// The workbook was opened from a binary workbook (.xlsb) and not saved since. The package it is
    /// backed by is then the .xlsx it was converted to, which <see cref="Save()"/> must not write over
    /// the .xlsb.
    /// </summary>
    private bool _isFromBinaryWorkbook;

    /// <summary>The .xlsb, while <see cref="_isFromBinaryWorkbook"/> is set. Null when it came from a stream.</summary>
    private string? _binaryWorkbookFile;

    internal string? FilePath
    {
        get
        {
            string? file = null;
            if (_isFromBinaryWorkbook)
                file = _binaryWorkbookFile;
            else if (_loadSource == XLLoadSource.File)
                file = _originalFile;

            return file is null ? null : Path.GetFullPath(file);
        }
    }

    /// <summary>
    /// The package of the template this workbook was opened from, kept only when the template holds
    /// sheets XLibur keeps but does not model, such as a chartsheet. A save out of a template writes
    /// a new package (<see cref="XLLoadSource.New"/>), and those sheets are copied into it from here.
    /// The first save that succeeds clears it: the workbook's package then holds those sheets, so
    /// later saves copy them from there.
    /// </summary>
    private TemplateSheetSource? _templateSheetSource;

    /// <summary>
    /// A clone of the template's package, and each external target it holds through a stand-in, by
    /// the stand-in, or null when it holds none. The clone was written from a document the SDK
    /// read the targets into, so it holds the stand-ins themselves (<see cref="IO.Packaging.StandInTargets"/>).
    /// </summary>
    private sealed record TemplateSheetSource(byte[] Package, Dictionary<string, string>? TargetsByStandIn);

    /// <summary>
    /// The password this workbook was opened with, or last saved under. Non-null exactly when the
    /// workbook's origin is an encrypted container, which is what lets <see cref="Save()"/> put it
    /// back the way it came. Held for the lifetime of the workbook rather than for the load, so a
    /// caller who wants the password out of memory sooner should keep the workbook short-lived.
    /// </summary>
    private string? _encryptionPassword;

    /// <summary>
    /// The encrypted container <see cref="Save()"/> writes back to. Exactly one of these is set
    /// while <see cref="_encryptionPassword"/> is non-null, and neither is otherwise.
    /// </summary>
    private string? _encryptedFile;

    private Stream? _encryptedStream;

    /// <summary>
    /// The encryption a save runs the built package through before it touches the destination.
    /// </summary>
    /// <remarks>
    /// Settable so that a test can substitute an encryption that fails, which is the only way to
    /// exercise what a save leaves behind when the encryption does. Per workbook rather than static,
    /// so a substitution cannot outlive the workbook it was made for. Production code never assigns
    /// it.
    /// </remarks>
    internal IO.Encryption.IWorkbookEncryptor Encryptor { get; set; } =
        IO.Encryption.WorkbookEncryptor.Default;

    /// <summary>
    /// <see cref="LoadOptions.RecalculateAllFormulas"/>: the constructor calculates every formula as
    /// soon as the load ends, so the load leaves no sheet's cells unread.
    /// </summary>
    private readonly bool _recalculatesAtLoad;

    private readonly bool _eagerLoad;

    /// <summary><see cref="LoadOptions.MaxUncompressedSize"/>.</summary>
    private readonly long _maxUncompressedSize;

    #endregion Fields

    #region Constructor

    /// <summary>
    ///   Creates a new Excel workbook.
    /// </summary>
    public XLWorkbook()
        : this(new LoadOptions())
    {
    }

    internal XLWorkbook(string file, bool asTemplate)
        : this(new LoadOptions(), XLLoadSource.New)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(file);
        StartEmptyGraph();
        LoadSheetsFromTemplate(file);
        SharedStringTable.TrimExcess();
    }

    /// <summary>
    ///   Opens an existing workbook from a file.
    /// </summary>
    /// <param name = "file">The file to open.</param>
    public XLWorkbook(string file)
        : this(file, new LoadOptions())
    {
    }

    public XLWorkbook(string file, LoadOptions loadOptions)
        : this(loadOptions, XLLoadSource.File)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(file);
        _spreadsheetDocumentType = Path.GetExtension(file).Equals(IO.BinaryWorkbook.Extension, StringComparison.OrdinalIgnoreCase)
            ? SpreadsheetDocumentType.Workbook
            : GetSpreadsheetDocumentType(file);

        var decrypted = OpenDecryptedIfEncrypted(file, loadOptions.Password);
        if (decrypted is not null)
        {
            // The workbook is backed by the decrypted package rather than by the file on disk. The
            // file is a compound file, not a package, so the save path could not copy and patch it.
            // It stays the origin all the same, so Save writes it back re-encrypted rather than
            // patching the copy in memory that nothing would ever read again.
            _loadSource = XLLoadSource.Stream;
            _originalStream = decrypted;
            _encryptionPassword = loadOptions.Password;
            _encryptedFile = file;
            StartEmptyGraph();
            Load(decrypted);
        }
        else
        {
            _originalFile = file;
            if (TryDeferGraph(loadOptions, stream: null, file))
                return;

            StartEmptyGraph();
            Load(file);
        }

        SharedStringTable.TrimExcess();

        if (loadOptions.RecalculateAllFormulas)
            RecalculateAllFormulas();
    }

    /// <summary>
    /// Returns the decrypted package when <paramref name="file"/> is an encrypted workbook, or
    /// <c>null</c> when it is an ordinary one and should be loaded straight from disk.
    /// </summary>
    private static MemoryStream? OpenDecryptedIfEncrypted(string file, string? password)
    {
        using var stream = File.Open(file, FileMode.Open, FileAccess.Read, FileShare.Read);
        return IO.Encryption.EncryptedPackageContainer.IsCompoundFile(stream)
            ? IO.Encryption.WorkbookEncryption.Decrypt(stream, password)
            : null;
    }

    /// <summary>
    ///   Opens an existing workbook from a stream.
    /// </summary>
    /// <param name = "stream">The stream to open.</param>
    public XLWorkbook(Stream stream)
        : this(stream, new LoadOptions())
    {
    }

    public XLWorkbook(Stream stream, LoadOptions loadOptions)
        : this(loadOptions, XLLoadSource.Stream)
    {
        ArgumentNullException.ThrowIfNull(stream);

        // A seekable stream can be sniffed for the compound file signature that marks an encrypted
        // workbook. One that isn't can only be an ordinary package, and is passed straight through
        // so that callers streaming a plain .xlsx keep working exactly as before.
        var isEncrypted = stream.CanSeek && IO.Encryption.EncryptedPackageContainer.IsCompoundFile(stream);
        if (isEncrypted)
        {
            // As with the file constructor: the decrypted package backs the workbook, while the
            // caller's stream stays the origin Save writes the re-encrypted container back to.
            _originalStream = IO.Encryption.WorkbookEncryption.Decrypt(stream, loadOptions.Password);
            _encryptionPassword = loadOptions.Password;
            _encryptedStream = stream;
        }
        else
            _originalStream = stream;

        if (TryDeferGraph(loadOptions, _originalStream, file: null))
            return;

        StartEmptyGraph();
        Load(_originalStream);
        SharedStringTable.TrimExcess();

        if (loadOptions.RecalculateAllFormulas)
            RecalculateAllFormulas();
    }

    public XLWorkbook(LoadOptions loadOptions)
        : this(loadOptions, XLLoadSource.New)
    {
        StartEmptyGraph();
    }

    /// <summary>
    /// What every workbook has before it has a model: a new workbook starts an empty one, and a
    /// load reads one, in the constructor or when something first asks for it.
    /// </summary>
    private XLWorkbook(LoadOptions loadOptions, XLLoadSource loadSource)
    {
        ArgumentNullException.ThrowIfNull(loadOptions);

        _loadSource = loadSource;
        _recalculatesAtLoad = loadOptions.RecalculateAllFormulas;
        _eagerLoad = loadOptions.EagerLoad;
        _maxUncompressedSize = loadOptions.MaxUncompressedSize;
        DpiX = loadOptions.Dpi.X;
        DpiY = loadOptions.Dpi.Y;
        var explicitGraphic = loadOptions.GraphicEngine;
        var fontEngine = loadOptions.FontEngine
                         ?? (explicitGraphic as IXLFontEngine)
                         ?? LoadOptions.DefaultFontEngine;
        _graphicEngine = explicitGraphic ?? LoadOptions.DefaultGraphicEngine;
        if (fontEngine is not null)
            CompleteEngines(fontEngine);
        DefaultRowHeight = 15;
        Properties = new XLWorkbookProperties();
    }

    #endregion Constructor

    #region Nested type: UnsupportedSheet

    internal sealed class UnsupportedSheet
    {
        public bool IsActive;
        public uint SheetId;
        public int Position;

        /// <summary>
        /// The name this sheet was declared with. Carried so that the duplicate-name check on
        /// load can see it: without it a workbook could hold a loadable sheet and an unsupported
        /// one sharing a name, pass the check, and be written back out with both declarations —
        /// producing a file XLibur then refuses to read (D34).
        /// </summary>
        public string Name = string.Empty;
    }

    #endregion Nested type: UnsupportedSheet

    public IXLCell? Cell(string namedCell)
    {
        var namedRange = DefinedName(namedCell);
        return namedRange != null
            ? namedRange.Ranges.FirstOrDefault()?.FirstCell()
            : CellFromFullAddress(namedCell, out _);
    }

    public IXLCells Cells(string namedCells)
    {
        return Ranges(namedCells).Cells();
    }

    public IXLRange? Range(string range)
    {
        var namedRange = DefinedName(range);
        return namedRange != null ? namedRange.Ranges.FirstOrDefault() : RangeFromFullAddress(range, out _);
    }

    public IXLRanges Ranges(string ranges)
    {
        var retVal = new XLRanges();
        var rangePairs = ranges.Split(',');
        foreach (var range in rangePairs.Select(r => Range(r.Trim())).Where(range => range != null))
        {
            retVal.Add(range!);
        }

        return retVal;
    }

    internal XLIdManager ShapeIdManager { get => Graph.ShapeIdManager; private set => Graph.ShapeIdManager = value; }

    public void Dispose()
    {
        Dispose(true);
        GC.SuppressFinalize(this);
    }

    protected virtual void Dispose(bool disposing)
    {
        if (!disposing)
            return;

        if (CloseGraph() is null)
        {
            _calcEngine = null;
            return;
        }

        foreach (var worksheet in WorksheetsInternal)
            worksheet.Cleanup(workbookDisposing: true);

        // Release calc engine and its heavy structures (DependencyTree,
        // CalculationChain, ExpressionCache, ArrayPool buffers).
        _calcEngine = null;

        // Release shared string table entries and reverse dictionary.
        SharedStringTable.Clear();

        // Dispose in-cell image MemoryStreams and release collections.
        InCellImages.Dispose();
    }


    public bool Use1904DateSystem
    {
        get => Graph.Use1904DateSystem;
        set
        {
            if (Graph.Use1904DateSystem == value)
                return;

            Graph.Use1904DateSystem = value;
            CalcEngine.OnDateSystemChanged(this);
        }
    }

    public XLWorkbook SetUse1904DateSystem()
    {
        return SetUse1904DateSystem(true);
    }

    public XLWorkbook SetUse1904DateSystem(bool value)
    {
        Use1904DateSystem = value;
        return this;
    }

    public IXLWorksheet AddWorksheet()
    {
        return Worksheets.Add();
    }

    public IXLWorksheet AddWorksheet(int position)
    {
        return Worksheets.Add(position);
    }

    public IXLWorksheet AddWorksheet(string sheetName)
    {
        return Worksheets.Add(sheetName);
    }

    public IXLWorksheet AddWorksheet(string sheetName, int position)
    {
        return Worksheets.Add(sheetName, position);
    }

    public void AddWorksheet(DataSet dataSet)
    {
        Worksheets.Add(dataSet);
    }

    public void AddWorksheet(IXLWorksheet worksheet)
    {
        worksheet.CopyTo(this, worksheet.Name);
    }

    public IXLWorksheet AddWorksheet(DataTable dataTable)
    {
        return Worksheets.Add(dataTable);
    }

    public IXLWorksheet AddWorksheet(DataTable dataTable, string sheetName)
    {
        return Worksheets.Add(dataTable, sheetName);
    }

    public IXLWorksheet AddWorksheet(DataTable dataTable, string sheetName, string tableName)
    {
        return Worksheets.Add(dataTable, sheetName, tableName);
    }

    private XLCalcEngine? _calcEngine;

    internal XLCalcEngine CalcEngine
    {
        get { return _calcEngine ??= new XLCalcEngine(CultureInfo.CurrentCulture) { Workbook = this }; }

        // A test seam, for an engine over a function table of the test's own. Set it before any
        // formula is evaluated: the engine it replaces is dropped with its dependency tree and chain,
        // but a formula keeps the AST the old engine parsed for it (XLCellFormula.GetAst).
        set
        {
            value.Workbook = this;
            _calcEngine = value;
        }
    }

    public XLCellValue Evaluate(string expression)
    {
        // Recursive, as IXLWorksheet.Evaluate and a cell read are: a dirty cell the expression reads
        // is calculated first. Without it the engine's internal pending signal escaped (D57).
        ReadWorkbook();
        expression = LambdaParameterPrefixes.AddToExpression(expression, GetNameMeaning);
        return CalcEngine.EvaluateFormula(expression, this, recursive: true).ToCellValue();
    }

    /// <summary>
    /// What <paramref name="name"/> means in a formula that is on no sheet, with <paramref name="sheetName"/>
    /// before it or, for <c>null</c>, none. A name with a sheet the workbook does not have means nothing.
    /// </summary>
    internal NameMeaning GetNameMeaning(string? sheetName, string name)
    {
        if (sheetName is not null)
        {
            return WorksheetsInternal.TryGetWorksheetByRawName(sheetName, out var namedSheet)
                ? namedSheet.MeaningOfName(null, name)
                : NameMeaning.Nothing;
        }

        if (DefinedNamesInternal.Contains(name))
            return NameMeaning.DefinedName;

        // Each sheet finds a table by its name without a scan. This runs for each formula that is set and
        // has a name or a whole column in it.
        foreach (var sheet in WorksheetsInternal)
        {
            if (sheet.Tables.TryGetTable(name, out XLTable? _))
                return NameMeaning.Table;
        }

        return NameMeaning.Nothing;
    }

    public XLEvaluationResult TryEvaluate(string expression)
        => EvaluationPolicy.TryEvaluate((Book: this, Expression: expression), static s => s.Book.Evaluate(s.Expression));

    /// <summary>
    /// Force recalculation of all cell formulas.
    /// </summary>
    /// <remarks>
    /// The cells of a circular reference, and the formulas that depend on them, are left dirty and
    /// everything else is calculated. Reading one of those cells throws
    /// <see cref="XLibur.Excel.CalcEngine.Exceptions.XLCircularReferenceException"/>. A formula the
    /// parser cannot read, or one that uses a feature XLibur does not evaluate, is left dirty the same
    /// way, and reading it throws <see cref="ExpressionParseException"/> or
    /// <see cref="NotImplementedException"/>.
    /// </remarks>
    public void RecalculateAllFormulas()
    {
        foreach (var sheet in WorksheetsInternal)
            sheet.Internals.CellsCollection.FormulaSlice.MarkDirty(Area.Full);

        CalcEngine.Recalculate(this, null, EvaluationEntryPoint.Recalculation);
    }

    /// <summary>
    /// The engine behind <see cref="EvaluateExpr"/>, one per thread. The method is static, so callers
    /// that know nothing of each other would otherwise share one engine, and its parse cache cannot be
    /// filled from two threads at once.
    /// </summary>
    [ThreadStatic]
    private static XLCalcEngine? _calcEngineExpr;

    private readonly SpreadsheetDocumentType _spreadsheetDocumentType;

    private static XLCalcEngine CalcEngineExpr
    {
        get { return _calcEngineExpr ??= new XLCalcEngine(CultureInfo.InvariantCulture); }
    }

    /// <summary>
    /// Evaluate a formula and return a value. Formulas with References don't work,
    /// and culture used for conversion is invariant.
    /// </summary>
    public static XLCellValue EvaluateExpr(string expression)
    {
        return CalcEngineExpr.EvaluateFormula(expression).ToCellValue();
    }

    /// <summary>
    /// Evaluate a formula and return a value. Use current culture.
    /// </summary>
    internal static XLCellValue EvaluateExprCurrent(string expression)
    {
        return new XLCalcEngine(CultureInfo.CurrentCulture).EvaluateFormula(expression).ToCellValue();
    }

    public string Author
    {
        get => Graph.Author;
        set
        {
            var current = Graph.Author;
            foreach (var worksheet in WorksheetsInternal)
                worksheet.PinInheritedAuthor(current);

            Graph.Author = value;
        }
    }

    public bool LockStructure
    {
        get => Protection.IsProtected && !Protection.AllowedElements.HasFlag(XLWorkbookProtectionElements.Structure);
        set
        {
            if (!Protection.IsProtected)
                throw new InvalidOperationException(
                    $"Enable workbook protection before setting the {nameof(LockStructure)} property");

            Protection.AllowElement(XLWorkbookProtectionElements.Structure, value);
        }
    }

    public XLWorkbook SetLockStructure(bool value)
    {
        LockStructure = value;
        return this;
    }

    public bool LockWindows
    {
        get => Protection.IsProtected && !Protection.AllowedElements.HasFlag(XLWorkbookProtectionElements.Windows);
        set
        {
            if (!Protection.IsProtected)
                throw new InvalidOperationException(
                    $"Enable workbook protection before setting the {nameof(LockWindows)} property");

            Protection.AllowElement(XLWorkbookProtectionElements.Windows, value);
        }
    }

    public XLWorkbook SetLockWindows(bool value)
    {
        LockWindows = value;
        return this;
    }

    public bool IsPasswordProtected => Protection.IsPasswordProtected;

    public bool IsProtected => Protection.IsProtected;

    IXLWorkbookProtection IXLProtectable<IXLWorkbookProtection, XLWorkbookProtectionElements>.Protection
    {
        get => Protection;
        set => Protection = (XLWorkbookProtection)value;
    }

    internal XLWorkbookProtection Protection
    {
        get => Graph.Protection;
        set => Graph.Protection = value.Clone().CastTo<XLWorkbookProtection>();
    }

    public IXLWorkbookProtection Protect(Algorithm algorithm = DefaultProtectionAlgorithm)
    {
        return Protection.Protect(algorithm);
    }

    public IXLWorkbookProtection Protect(XLWorkbookProtectionElements allowedElements)
        => Protection.Protect(allowedElements);

    public IXLWorkbookProtection Protect(Algorithm algorithm, XLWorkbookProtectionElements allowedElements)
        => Protection.Protect(algorithm, allowedElements);

    public IXLWorkbookProtection Protect(string password, Algorithm algorithm = DefaultProtectionAlgorithm)

    {
        return Protect(password, algorithm, XLWorkbookProtectionElements.Windows);
    }

    public IXLWorkbookProtection Protect(string password, Algorithm algorithm,
        XLWorkbookProtectionElements allowedElements)
    {
        return Protection.Protect(password, algorithm, allowedElements);
    }

    IXLElementProtection IXLProtectable.Protect(Algorithm algorithm)
    {
        return Protect(algorithm);
    }

    IXLElementProtection IXLProtectable.Protect(string password, Algorithm algorithm)
    {
        return Protect(password, algorithm);
    }

    IXLWorkbookProtection IXLProtectable<IXLWorkbookProtection, XLWorkbookProtectionElements>.Protect(
        XLWorkbookProtectionElements allowedElements)
        => Protect(allowedElements);

    IXLWorkbookProtection IXLProtectable<IXLWorkbookProtection, XLWorkbookProtectionElements>.Protect(
        Algorithm algorithm, XLWorkbookProtectionElements allowedElements)
        => Protect(algorithm, allowedElements);

    IXLWorkbookProtection IXLProtectable<IXLWorkbookProtection, XLWorkbookProtectionElements>.Protect(string password,
        Algorithm algorithm, XLWorkbookProtectionElements allowedElements)
        => Protect(password, algorithm, allowedElements);

    public IXLWorkbookProtection Unprotect()
    {
        return Protection.Unprotect();
    }

    public IXLWorkbookProtection Unprotect(string password)
    {
        return Protection.Unprotect(password);
    }

    IXLElementProtection IXLProtectable.Unprotect()
    {
        return Unprotect();
    }

    IXLElementProtection IXLProtectable.Unprotect(string password)
    {
        return Unprotect(password);
    }

    /// <summary>
    /// Notify various components of a workbook that a sheet has been added.
    /// </summary>
    internal void NotifyWorksheetAdded(XLWorksheet newSheet)
    {
        _calcEngine?.OnAddedSheet(newSheet);
    }

    public override string ToString()
    {
        // An encrypted workbook is backed by a package in memory, which says nothing useful about
        // where it came from. Name the container instead.
        if (_encryptedFile is not null)
            return $"XLWorkbook({_encryptedFile}, encrypted)";

        if (_encryptedStream is not null)
            return $"XLWorkbook({_encryptedStream}, encrypted)";

        return _loadSource switch
        {
            XLLoadSource.New => "XLWorkbook(new)",
            XLLoadSource.File => $"XLWorkbook({_originalFile})",
            XLLoadSource.Stream => $"XLWorkbook({_originalStream})",
            _ => throw new NotImplementedException()
        };
    }
}
