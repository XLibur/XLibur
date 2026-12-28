using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.IO;
using System.Linq;
using XLibur.Excel.IO;
using XLibur.Extensions;

namespace XLibur.Excel.Streaming;

/// <summary>
/// A forward-only, read-only reader of .xlsx workbooks: the read-side counterpart of
/// <see cref="XLStreamingWorkbook"/>. It reads cell values as <see cref="XLWorkbook"/> loads them, without
/// building the cell model, so the memory it holds is bounded by the shared strings and one row.
/// </summary>
/// <remarks>
/// <para>
/// <see cref="Open(Stream)"/> reads the package's relationships and the workbook part. The styles are read when
/// the first worksheet is opened, and the shared strings when the first cell that uses one is read. A worksheet
/// is read once, from start to end, and nothing after its cells.
/// </para>
/// <para>
/// One worksheet can be open at a time. The reader is not thread-safe.
/// </para>
/// </remarks>
/// <example>
/// <code>
/// using var reader = XLStreamingReader.Open("big.xlsx");
/// using var sheet = reader.OpenWorksheet("Data");
/// while (sheet.ReadRow())
/// {
///     foreach (var cell in sheet.Cells)
///         Console.WriteLine($"R{sheet.RowNumber}C{cell.ColumnNumber} = {cell.Value}");
/// }
/// </code>
/// </example>
public sealed class XLStreamingReader : IDisposable
{
    private const string DisableReadAheadSwitch = "XLibur.Streaming.DisableReadAhead";

    private static readonly bool ReadAhead = Environment.ProcessorCount > 1 && !OperatingSystem.IsBrowser()
        && !(AppContext.TryGetSwitch(DisableReadAheadSwitch, out var disabled) && disabled);

    private readonly ZipPackageIndex _package;
    private readonly XLStreamingSheetInfo[] _worksheets;
    private readonly string? _stylesPart;
    private readonly string? _sharedStringsPart;
    private ReaderStyles? _styles;
    private List<ReaderSharedString>? _sharedStrings;
    private XLStreamingSheetReader? _openSheet;
    private bool _disposed;

    private XLStreamingReader(ZipPackageIndex package, XLStreamingReaderOptions options)
    {
        _package = package;
        Options = options;

        var workbookPart = package.Relationships(string.Empty)
            .FirstOrDefault(r => r.Type == "officeDocument" && r.PartName is not null).PartName
            ?? throw PartStructureException.MissingPart("(no officeDocument relationship)");

        if (!package.TryOpenScanner(workbookPart, out var workbookScanner))
            throw PartStructureException.MissingPart(ZipPackageIndex.DisplayName(workbookPart));

        List<WorkbookSheet> sheets;
        bool showsFirstWorksheet;
        using (workbookScanner)
            (sheets, Date1904, showsFirstWorksheet, RecalculationRequested) = StreamingReaderParts.ReadWorkbook(workbookScanner.Scanner);

        var relationships = new Dictionary<string, ZipRelationship>(StringComparer.Ordinal);
        foreach (var relationship in package.Relationships(workbookPart))
        {
            relationships.TryAdd(relationship.Id, relationship);
            if (relationship.PartName is { } part)
            {
                if (relationship.Type == "styles")
                    _stylesPart ??= part;
                else if (relationship.Type == "sharedStrings")
                    _sharedStringsPart ??= part;
            }
        }

        var worksheets = new List<XLStreamingSheetInfo>();
        for (var i = 0; i < sheets.Count; i++)
        {
            var sheet = sheets[i];
            if (!TryFindWorksheetPart(package, relationships, sheet, out var partName))
                continue;

            var visibility = showsFirstWorksheet && worksheets.Count == 0 ? XLWorksheetVisibility.Visible : sheet.Visibility;
            worksheets.Add(new XLStreamingSheetInfo(sheet.Name, i + 1, visibility, partName, this));
        }

        _worksheets = worksheets.ToArray();
    }

    /// <summary>
    /// The part of a sheet, or null for a sheet with no relationship. False for a relationship that does not
    /// lead to a worksheet part in the package: such a sheet is left out.
    /// </summary>
    private static bool TryFindWorksheetPart(ZipPackageIndex package, Dictionary<string, ZipRelationship> relationships,
        WorkbookSheet sheet, out string? partName)
    {
        partName = null;
        if (sheet.RelationshipId is not { } id)
            return true;

        if (!relationships.TryGetValue(id, out var relationship) || relationship.Type != "worksheet"
            || relationship.PartName is not { } target || !package.HasPart(target))
        {
            return false;
        }

        partName = target;
        return true;
    }

    /// <summary>
    /// Opens a workbook from a stream, which must be readable. A stream that cannot seek is copied into memory
    /// first, as <see cref="XLWorkbook"/> copies it, because a zip's directory is at its end. The stream is
    /// left open.
    /// </summary>
    /// <remarks>
    /// A binary workbook (.xlsb) is first converted to an .xlsx in memory as a whole, so it takes more memory
    /// than an .xlsx, and <see cref="XLStreamingReaderOptions.MaxUncompressedSize"/> bounds the .xlsx too.
    /// </remarks>
    /// <exception cref="ArgumentNullException"><paramref name="input"/> is null.</exception>
    /// <exception cref="ArgumentException"><paramref name="input"/> cannot be read.</exception>
    /// <exception cref="PartStructureException">
    /// The package is over <see cref="XLStreamingReaderOptions.MaxUncompressedSize"/>, is not a zip archive, or
    /// has no workbook part, or a relationships part or the workbook part is not well-formed.
    /// </exception>
    /// <exception cref="Exceptions.XLInvalidPasswordException">The workbook is encrypted and the password is missing or wrong.</exception>
    public static XLStreamingReader Open(Stream input) => Open(input, null);

    /// <inheritdoc cref="Open(Stream)"/>
    /// <param name="input">The package.</param>
    /// <param name="options">How to read it, or null for the defaults.</param>
    public static XLStreamingReader Open(Stream input, XLStreamingReaderOptions? options)
    {
        ArgumentNullException.ThrowIfNull(input);
        if (!input.CanRead)
            throw new ArgumentException("The stream cannot be read.", nameof(input));

        options ??= new XLStreamingReaderOptions();
        var package = ZipPackageIndex.Open(input, ownsInput: false, options.Password, options.MaxUncompressedSize);
        return Create(package, options);
    }

    /// <summary>
    /// Opens a workbook file to read. The file is shared for reading, as <see cref="XLWorkbook"/> shares it, and
    /// is closed when the reader is disposed.
    /// </summary>
    /// <remarks>
    /// A binary workbook (.xlsb) is first converted to an .xlsx in memory as a whole, so it takes more memory
    /// than an .xlsx, and <see cref="XLStreamingReaderOptions.MaxUncompressedSize"/> bounds the .xlsx too.
    /// </remarks>
    /// <exception cref="ArgumentNullException"><paramref name="path"/> is null.</exception>
    /// <exception cref="PartStructureException">
    /// The package is over <see cref="XLStreamingReaderOptions.MaxUncompressedSize"/>, is not a zip archive, or
    /// has no workbook part, or a relationships part or the workbook part is not well-formed.
    /// </exception>
    /// <exception cref="Exceptions.XLInvalidPasswordException">The workbook is encrypted and the password is missing or wrong.</exception>
    public static XLStreamingReader Open(string path) => Open(path, null);

    /// <inheritdoc cref="Open(string)"/>
    /// <param name="path">The file.</param>
    /// <param name="options">How to read it, or null for the defaults.</param>
    public static XLStreamingReader Open(string path, XLStreamingReaderOptions? options)
    {
        ArgumentNullException.ThrowIfNull(path);

        options ??= new XLStreamingReaderOptions();
        var file = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        ZipPackageIndex package;
        try
        {
            package = ZipPackageIndex.Open(file, ownsInput: true, options.Password, options.MaxUncompressedSize);
        }
        catch
        {
            file.Dispose();
            throw;
        }

        return Create(package, options);
    }

    /// <summary>
    /// The worksheets in workbook order. Chartsheets and dialog sheets are left out, as
    /// <see cref="XLWorkbook.Worksheets"/> leaves them out.
    /// </summary>
    public IReadOnlyList<XLStreamingSheetInfo> Worksheets => _worksheets;

    /// <summary>
    /// Whether the workbook asks to be calculated when it is opened: <c>fullCalcOnLoad</c> on its
    /// <c>&lt;calcPr&gt;</c>. A program sets it when the formula results it saved may be missing or out of date,
    /// and <see cref="XLWorkbook"/> sets it when it saves a formula it has not calculated. The reader does not
    /// calculate formulas, so when this is true a formula cell's <see cref="XLStreamingCell.Value"/> can be wrong.
    /// Load the workbook with <see cref="XLWorkbook"/> and <see cref="LoadOptions.RecalculateAllFormulas"/> to
    /// calculate them. See also
    /// <see cref="XLStreamingCell.IsUncalculated"/>.
    /// </summary>
    public bool RecalculationRequested { get; }

    internal XLStreamingReaderOptions Options { get; }

    internal bool Date1904 { get; }

    internal ReaderStyles Styles
    {
        get
        {
            if (_styles is not null)
                return _styles;

            if (_stylesPart is null || !_package.TryOpenScanner(_stylesPart, out var part))
                return _styles = StreamingReaderParts.ReadStyles(null);

            using (part)
                return _styles = StreamingReaderParts.ReadStyles(part.Scanner);
        }
    }

    internal List<ReaderSharedString> SharedStrings
    {
        get
        {
            if (_sharedStrings is not null)
                return _sharedStrings;

            if (_sharedStringsPart is null || !_package.TryOpenScanner(_sharedStringsPart, out var part))
                return _sharedStrings = [];

            using (part)
                return _sharedStrings = StreamingReaderParts.ReadSharedStrings(part.Scanner);
        }
    }

    /// <summary>
    /// Opens the worksheet with this name. Names are compared case-insensitively, as Excel compares them, and a
    /// quoted name is unquoted, as <see cref="XLWorkbook.Worksheet(string)"/> does.
    /// </summary>
    /// <exception cref="ArgumentNullException"><paramref name="name"/> is null.</exception>
    /// <exception cref="ArgumentException">No worksheet has this name.</exception>
    /// <exception cref="InvalidOperationException">Another worksheet of this reader is still open.</exception>
    /// <exception cref="ObjectDisposedException">The reader is disposed.</exception>
    public XLStreamingSheetReader OpenWorksheet(string name)
    {
        ArgumentNullException.ThrowIfNull(name);
        ObjectDisposedException.ThrowIf(_disposed, this);
        return FindWorksheet(name) is { } info
            ? OpenWorksheet(info)
            : throw new ArgumentException($"There isn't a worksheet named '{name}'.", nameof(name));
    }

    /// <summary>
    /// Opens the worksheet at a 1-based position, as <see cref="XLWorkbook.Worksheet(int)"/> finds it: the
    /// position of <see cref="XLStreamingSheetInfo.Position"/>.
    /// </summary>
    /// <exception cref="ArgumentOutOfRangeException">No worksheet has this position.</exception>
    /// <exception cref="InvalidOperationException">Another worksheet of this reader is still open.</exception>
    /// <exception cref="ObjectDisposedException">The reader is disposed.</exception>
    public XLStreamingSheetReader OpenWorksheet(int position)
    {
        ObjectDisposedException.ThrowIf(_disposed, this);
        foreach (var info in _worksheets)
        {
            if (info.Position == position)
                return OpenWorksheet(info);
        }

        throw new ArgumentOutOfRangeException(nameof(position), position, "There isn't a worksheet at that position.");
    }

    /// <summary>Opens a worksheet of <see cref="Worksheets"/>.</summary>
    /// <exception cref="ArgumentNullException"><paramref name="sheet"/> is null.</exception>
    /// <exception cref="ArgumentException">The sheet belongs to another reader.</exception>
    /// <exception cref="InvalidOperationException">Another worksheet of this reader is still open.</exception>
    /// <exception cref="ObjectDisposedException">The reader is disposed.</exception>
    /// <exception cref="PartStructureException">The styles part is not well-formed.</exception>
    public XLStreamingSheetReader OpenWorksheet(XLStreamingSheetInfo sheet)
    {
        ArgumentNullException.ThrowIfNull(sheet);
        ObjectDisposedException.ThrowIf(_disposed, this);
        if (sheet.Owner != this)
            throw new ArgumentException("The sheet belongs to another reader.", nameof(sheet));

        if (_openSheet is not null)
            throw new InvalidOperationException(
                $"The worksheet '{_openSheet.Info.Name}' is still open. Dispose it before opening another.");

        var styles = Styles;
        PartScanner? part = null;
        if (sheet.PartName is { } partName && !(ReadAhead
                ? _package.TryOpenReadAheadScanner(partName, out part)
                : _package.TryOpenScanner(partName, out part)))
        {
            throw PartStructureException.MissingPart(ZipPackageIndex.DisplayName(partName));
        }

        return _openSheet = new XLStreamingSheetReader(this, sheet, styles, part);
    }

    /// <summary>Opens the worksheet with this name, or returns false when there is none.</summary>
    /// <inheritdoc cref="OpenWorksheet(string)"/>
    public bool TryOpenWorksheet(string name, [NotNullWhen(true)] out XLStreamingSheetReader? sheet)
    {
        ArgumentNullException.ThrowIfNull(name);
        ObjectDisposedException.ThrowIf(_disposed, this);
        sheet = FindWorksheet(name) is { } info ? OpenWorksheet(info) : null;
        return sheet is not null;
    }

    /// <summary>
    /// The number format of the cell format at <paramref name="styleIndex"/>, the value of
    /// <see cref="XLStreamingCell.StyleIndex"/>. An index past the end of the table gives the default format, as
    /// <see cref="XLWorkbook"/> gives it.
    /// </summary>
    /// <exception cref="ObjectDisposedException">The reader is disposed.</exception>
    /// <exception cref="PartStructureException">The styles part is not well-formed.</exception>
    public XLStreamingNumberFormat GetNumberFormat(int styleIndex)
    {
        ObjectDisposedException.ThrowIf(_disposed, this);
        return Styles.NumberFormatOf(styleIndex);
    }

    /// <summary>Closes the package, and a worksheet that is still open. Safe to call more than once.</summary>
    public void Dispose()
    {
        if (_disposed)
            return;

        _disposed = true;
        _openSheet?.Dispose();
        _package.Dispose();
    }

    internal void Release(XLStreamingSheetReader sheet)
    {
        if (_openSheet == sheet)
            _openSheet = null;
    }

    private static XLStreamingReader Create(ZipPackageIndex package, XLStreamingReaderOptions options)
    {
        try
        {
            return new XLStreamingReader(package, options);
        }
        catch
        {
            package.Dispose();
            throw;
        }
    }

    private XLStreamingSheetInfo? FindWorksheet(string name)
    {
        var unescaped = name.UnescapeSheetName();
        return _worksheets.FirstOrDefault(info => XLHelper.SheetComparer.Equals(info.Name, unescaped));
    }
}
