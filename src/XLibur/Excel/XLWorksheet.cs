using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.CompilerServices;
using XLibur.Excel.Caching;
using XLibur.Excel.CalcEngine;
using XLibur.Excel.CalcEngine.Visitors;
using XLibur.Excel.ConditionalFormats;
using XLibur.Excel.Coordinates;
using XLibur.Excel.Drawings;
using XLibur.Excel.InsertData;
using XLibur.Excel.Ranges.Index;
using XLibur.Excel.Rows;
using XLibur.Excel.Tables;
using XLibur.Extensions;
using static XLibur.Excel.XLProtectionAlgorithm;

#pragma warning disable S1244 // Intentional exact float comparison for Excel formula compatibility

namespace XLibur.Excel;

internal sealed class XLWorksheet : XLStoredRangeBase, IXLWorksheet
{
    private const string OutlineLevelOutOfRange = "Outline level must be between 1 and 8.";

    #region Fields

    private readonly XLRangeFactory _rangeFactory;
    private readonly XLRangeRepository _rangeRepository;

    /// <summary>
    /// Every table of the sheet that is still in use, also one made with <c>AsTable</c> and one that was
    /// removed, so that each moves with its cells. Unlike a range, a table is not looked up by its address:
    /// it has a name and settings, and another table can be created where it was (#1597).
    /// </summary>
    private readonly ConditionalWeakTable<XLTable, object?> _liveTables = [];
    private readonly List<IXLRangeIndex> _rangeIndices;
    private readonly XLOutlineTracker _outlineTracker = new();
    private readonly XLWorksheetRangeShifter _rangeShifter;

    /// <summary>
    /// Carries the merged-range straddle split, which has no collection of its own to live on — the
    /// merges are a general-purpose <see cref="XLRanges"/> shared with every other range collection.
    /// </summary>
    private readonly MergedRangeSplitListener _mergedRangeSplitter;

    /// <summary>
    /// Carries the chart, note and picture anchors, which hold raw positions rather than ranges and
    /// so have no collection of their own that could react.
    /// </summary>
    private readonly DrawingAnchorListener _drawingAnchors;
    private readonly XLWorksheetDataInserter _dataInserter;
    private readonly XLRanges _selectedRanges;

    internal int ZOrder = 1;
    private string _name;
    internal int _position;

    private double _rowHeight;
    private bool _tabActive;
    private XLSheetProtection _protection;

    /// <summary>
    /// Fake address to be used everywhere the invalid address is needed.
    /// </summary>
    internal readonly XLAddress InvalidAddress;

    /// <summary>
    /// Number of range-shift notification passes run on this worksheet. A pass is one call to
    /// <see cref="NotifyRangeShiftedRows"/> or <see cref="NotifyRangeShiftedColumns"/>, and each visits
    /// every live range that the shift can reach. A batch structural edit must therefore run exactly
    /// one pass however many rows or columns it moves — this counter is the seam the tests assert that
    /// on, since the work is otherwise invisible from outside.
    /// </summary>
    internal int RangeShiftPasses { get; private set; }

    #endregion Fields

    #region Constructor

    public XLWorksheet(string sheetName, XLWorkbook workbook, uint sheetId)
        : base(
            new XLRangeAddress(
                new XLAddress(null, XLHelper.MinRowNumber, XLHelper.MinColumnNumber, false, false),
                new XLAddress(null, XLHelper.MaxRowNumber, XLHelper.MaxColumnNumber, false, false)),
            ((XLStyle)workbook.Style).Value)
    {
        Workbook = workbook;
        SheetId = sheetId;
        InvalidAddress = new XLAddress(this, 0, 0, false, false);

        var firstAddress = new XLAddress(this, RangeAddress.FirstAddress.RowNumber,
            RangeAddress.FirstAddress.ColumnNumber,
            RangeAddress.FirstAddress.FixedRow, RangeAddress.FirstAddress.FixedColumn);
        var lastAddress = new XLAddress(this, RangeAddress.LastAddress.RowNumber, RangeAddress.LastAddress.ColumnNumber,
            RangeAddress.LastAddress.FixedRow, RangeAddress.LastAddress.FixedColumn);
        RangeAddress = new XLRangeAddress(firstAddress, lastAddress);
        _rangeFactory = new XLRangeFactory(this);
        _rangeRepository = new XLRangeRepository(workbook, _rangeFactory.Create);
        _rangeIndices = [];
        _rangeShifter = new XLWorksheetRangeShifter(this);
        _mergedRangeSplitter = new MergedRangeSplitListener(this);
        _drawingAnchors = new DrawingAnchorListener(this);
        _dataInserter = new XLWorksheetDataInserter(this);

        Pictures = new XLPictures(this);
        Shapes = new XLShapes(this);
        DefinedNames = new XLDefinedNames(this);
        SheetView = new XLSheetView(this, workbook);
        Tables = [];
        Hyperlinks = new XLHyperlinks(this);
        DataValidations = new XLDataValidations(this);
        PivotTables = new XLPivotTables(this);
        _protection = new XLSheetProtection(DefaultProtectionAlgorithm);
        AutoFilter = new XLAutoFilter();
        ConditionalFormats = new XLConditionalFormats(this);
        SparklineGroupsInternal = new XLSparklineGroups(this);
        Internals = new XLWorksheetInternals(new XLCellsCollection(this), new XLColumnsCollection(),
            new XLRowsCollection(), new XLRanges());
        PageSetup = new XLPageSetup((XLPageSetup)workbook.PageOptions, this);
        Outline = new XLOutline(workbook.Outline);
        // A width set on the workbook is not the one Excel works out for a file that states none, so
        // the sheet writes it (#798).
        _columnWidth = workbook.ExplicitColumnWidth;
        ColumnWidthChanged = _columnWidth is not null;
        _rowHeight = workbook.RowHeight;
        RowHeightChanged = Math.Abs(workbook.RowHeight - XLWorkbook.DefaultRowHeight) > XLHelper.Epsilon;

        XLHelper.ValidateSheetName(sheetName);
        _name = sheetName;
        Charts = new XLCharts(this);
        _selectedRanges = new XLRanges();
    }

    #endregion Constructor

    IXLDefinedNames IXLWorksheet.DefinedNames => DefinedNames;

    internal XLDefinedNames DefinedNames { get; }

    /// <summary>
    /// What <paramref name="name"/> means in a formula on this sheet: a defined name of the sheet or the
    /// workbook, or a table. <paramref name="sheetName"/> is the sheet before the name, if it has one.
    /// </summary>
    private NameMeaning GetNameMeaning(string? sheetName, string name)
        => sheetName is null && DefinedNames.Contains(name)
            ? NameMeaning.DefinedName
            : Workbook.GetNameMeaning(sheetName, name);

    private NameLookup? _meaningOfName;

    /// <summary><see cref="GetNameMeaning"/> as one delegate for the sheet, so setting a formula does not allocate one.</summary>
    internal NameLookup MeaningOfName => _meaningOfName ??= GetNameMeaning;

    public override XLRangeType RangeType => XLRangeType.Worksheet;

    /// <summary>
    /// Reference to a VML that contains notes, forms controls, and so on. All such things are generally unified into
    /// a single legacy VML file, set during load/save.
    /// </summary>
    public string? LegacyDrawingId;

    /// <summary>
    /// The sheet's width, or <c>null</c> while it is the workbook's standard width, which is measured
    /// only when it is first asked for (#798).
    /// </summary>
    private double? _columnWidth;

    public XLWorksheetInternals Internals { get; private set; }

    internal XLSparklineGroups SparklineGroupsInternal { get; }

    public XLRangeFactory RangeFactory => _rangeFactory;

    protected override IEnumerable<XLStylizedBase> Children
    {
        get
        {
            var columnsUsed = Internals.ColumnsCollection.Keys
                .Union(Internals.CellsCollection.ColumnsUsedKeys)
                .Distinct()
                .OrderBy(c => c)
                .ToList();
            foreach (var col in columnsUsed)
                yield return Column(col);

            var rowsUsed = Internals.RowsCollection.Keys
                .Union(Internals.CellsCollection.RowsUsedKeys)
                .Distinct()
                .OrderBy(r => r)
                .ToList();
            foreach (var row in rowsUsed)
                yield return Row(row);
        }
    }

    /// <summary>
    /// A worksheet styles its used rows and columns, which then style their own cells — not the
    /// whole 16,384 × 1,048,576 rectangle its <c>RangeAddress</c> spans. Opt out of the fast path
    /// <see cref="XLRangeBase"/> provides and keep walking <see cref="Children"/>.
    /// </summary>
    private protected override bool TryApplyToCellStyles(Func<XLStyleValue, XLStyleValue> transform)
    {
        return false;
    }

    internal bool RowHeightChanged { get; set; }

    internal bool ColumnWidthChanged { get; set; }

    /// <summary>
    /// <para>
    /// The id of a sheet that is unique across the workbook, kept across load/save.
    /// The ids of sheets are not reused. That is important for referencing the sheet
    /// range/point through sheetId. If sheetIds were reused, references would refer
    /// to the wrong sheet after the original sheetId was reused. Excel also doesn't
    /// reuse sheetIds.
    /// </para>
    /// <para>
    /// Referencing a sheet through non-reused sheetIds means that a reference can survive
    /// sheet renaming without any changes. Always &gt; 0 (Excel will crash on 0).
    /// </para>
    /// </summary>
    internal uint SheetId { get; set; }

    /// <summary>
    /// A cached <c>r:id</c> of the sheet from the file. If the sheet is a new one (not
    /// yet saved), the value is null until the workbook is saved. Use <see cref="SheetId"/>
    /// instead is possible. Mostly for removing deleted sheet parts during save.
    /// </summary>
    internal string? RelId { get; set; }

    /// <summary>
    /// The worksheet part as loaded, or as the last save left it (#719), with <c>&lt;sheetData&gt;</c>
    /// emptied, and the <see cref="RelId"/> it was read or written under. Null when the sheet was
    /// neither loaded nor saved, was streamed, or a save is writing it or failed to.
    /// </summary>
    private (byte[] Markup, string? RelId)? _partWithoutSheetData;

    /// <summary>
    /// The part the last save wrote, when the markup it kept may be used only while the file still has
    /// that part. Null for a sheet with recorded cells, whose part is taken as the
    /// one the load read or the last save left.
    /// </summary>
    internal IO.Packaging.PartChecksum? SavedPartChecksum { get; private set; }

    /// <summary>
    /// Keeps the loaded part minus its cells, so the first save can rebuild the part's DOM without
    /// reading the part and skipping over every cell again.
    /// </summary>
    internal void KeepPartWithoutSheetData(IO.Packaging.CheckedMarkup markup) => _partWithoutSheetData = (markup.Bytes, RelId);

    /// <summary>
    /// Returns the part kept by <see cref="KeepPartWithoutSheetData"/> and forgets it.
    /// </summary>
    /// <remarks>
    /// Valid once. A save writes a new part and makes its destination the source of the next save,
    /// so the markup kept from the load no longer describes the part that save will find; the save
    /// keeps the markup of the part it leaves instead (<see cref="KeepSavedPart"/>). Null also when
    /// the sheet now points at a different part than the one it was loaded from.
    /// </remarks>
    internal byte[]? TakePartWithoutSheetData()
    {
        var kept = _partWithoutSheetData;
        _partWithoutSheetData = null;
        return kept is { } k && k.RelId == RelId ? k.Markup : null;
    }

    /// <summary>
    /// Keeps the part a save has just written or left as it was, minus its cells, and the cells as
    /// saved, once the destination of that save is the source of the next one (#719). The next save
    /// compares against these as the first save compares against what the load kept.
    /// </summary>
    /// <param name="markup">The part as the save left it, with <c>&lt;sheetData&gt;</c> emptied.</param>
    /// <param name="cells">
    /// The cells as saved. Null when the save kept cells that had not changed since they were
    /// recorded, so the record still describes them, or when the sheet has no record
    /// (<see cref="HasRecordedCells"/>).
    /// </param>
    /// <param name="checksum">The part to check for before the markup is used, or null to use it unchecked.</param>
    internal void KeepSavedPart(byte[] markup, SheetDataBaseline? cells, IO.Packaging.PartChecksum? checksum)
    {
        _partWithoutSheetData = (markup, RelId);
        SavedPartChecksum = checksum;
        if (cells is not null)
            _loadedCells = cells;
    }

    /// <summary>
    /// The cells as the file had them, or as the last save wrote them (<see cref="KeepSavedPart"/>).
    /// Null when the sheet was not loaded, was loaded from a template, or its part was too large to
    /// keep (see <see cref="RecordLoadedCells"/>).
    /// </summary>
    private SheetDataBaseline? _loadedCells;

    /// <summary>
    /// Records the cells as they are now, as the ones the file had. Called as soon as the load has
    /// read them, before a later step of the load can write to a cell.
    /// </summary>
    /// <remarks>
    /// Only for a sheet whose part was kept by <see cref="KeepPartWithoutSheetData"/>. A save can keep
    /// the cells of no other sheet (#702), and the record holds an entry for each row with
    /// attributes, which in a file from Excel is every row.
    /// </remarks>
    internal void RecordLoadedCells()
    {
        if (_partWithoutSheetData is not null)
            _loadedCells = SheetDataBaseline.CaptureLoaded(this);
    }

    /// <summary>
    /// Takes the comments and images the load added after the cells into the record of
    /// <see cref="RecordLoadedCells"/>. Called when the load ends.
    /// </summary>
    /// <remarks>
    /// Not for a sheet whose cells the load left in the file's bytes: it has no comment or image
    /// (<see cref="IO.CellDeferral.TryDefer"/>), and <see cref="RecordDeferredCells"/> takes every
    /// version once the cells are read.
    /// </remarks>
    internal void RecordLoadedAnnotations()
    {
        if (!Internals.CellsCollection.IsPending)
            _loadedCells?.RecordAnnotations(this);
    }

    /// <summary>
    /// Completes the record of <see cref="RecordLoadedCells"/> for a sheet whose cells were read
    /// after the load took it. Called straight after that read.
    /// </summary>
    /// <remarks>
    /// When the read came first, inside the load, there is no record yet and
    /// <see cref="RecordLoadedCells"/> takes all of it.
    /// </remarks>
    internal void RecordDeferredCells() => _loadedCells?.RecordCells(this);

    /// <summary>
    /// Can a save keep the cells of the part it finds? Not for a sheet made in code or opened from a
    /// template: its saves write every cell from the model.
    /// </summary>
    internal bool HasRecordedCells => _loadedCells is not null;

    /// <summary>
    /// Forgets the cells recorded by <see cref="RecordLoadedCells"/>.
    /// </summary>
    internal void ForgetLoadedCells() => _loadedCells = null;

    /// <summary>
    /// Would a save write the sheet's <c>&lt;sheetData&gt;</c> differently from how the load read it,
    /// or from how the last save wrote it?
    /// </summary>
    /// <remarks>
    /// <c>true</c> also when there is nothing to compare with: a sheet that was not loaded, was
    /// loaded from a template, or had a part too large to keep. See <see cref="SheetDataBaseline"/>
    /// for what counts as a change.
    /// </remarks>
    internal bool CellsChangedSinceLoad()
    {
        // The record of a sheet whose cells are not read yet lacks them until they are.
        Internals.CellsCollection.EnsureCells();
        return _loadedCells is null || !_loadedCells.Matches(this);
    }

    public XLDataValidations DataValidations { get; private set; }

    public IXLCharts Charts { get; private set; }

    private XLSlicers? _slicers;

    public IXLSlicers Slicers => SlicersInternal;

    /// <summary>
    /// The slicers drawn on this sheet, as the concrete collection the reader adds to.
    /// </summary>
    internal XLSlicers SlicersInternal => _slicers ??= new XLSlicers(this);

    private XLTimelines? _timelines;

    public IXLTimelines Timelines => TimelinesInternal;

    /// <summary>
    /// The timelines drawn on this sheet, as the concrete collection the reader adds to.
    /// </summary>
    internal XLTimelines TimelinesInternal => _timelines ??= new XLTimelines(this);

    public XLSheetProtection Protection
    {
        get => _protection;
        set => _protection = value.Clone().CastTo<XLSheetProtection>();
    }

    public XLAutoFilter AutoFilter { get; private set; }

    /// <summary>
    /// Has the sheet been deleted? Set by <see cref="XLWorksheets.Delete(int)"/>, the one door a
    /// sheet is deleted through.
    /// </summary>
    public bool IsDeleted { get; internal set; }

    #region IXLWorksheet Members

    public XLWorkbook Workbook { get; private set; }

    public double ColumnWidth
    {
        get => _columnWidth ?? Workbook.StandardColumnWidth;
        set
        {
            ColumnWidthChanged = true;
            _columnWidth = value;
        }
    }

    public double RowHeight
    {
        get => _rowHeight;
        set
        {
            RowHeightChanged = true;
            _rowHeight = value;
        }
    }

    public bool RowsHiddenByDefault { get; set; }

    public string Name
    {
        get => _name;
        // Rename writes the field itself, so the collection's key and the sheet's name change
        // together, before any listener hears of the rename.
        set => Workbook.WorksheetsInternal.Rename(this, value, ref _name);
    }

    public int Position
    {
        get => _position;
        set
        {
            if (value > Workbook.WorksheetsInternal.Count + Workbook.UnsupportedSheets.Count + 1)
                throw new ArgumentOutOfRangeException(nameof(value),
                    "Index must be equal or less than the number of worksheets + 1.");

            // An unsupported sheet, such as a chartsheet, has a place in the tab order too. It moves
            // with the modelled sheets, as it does on an add and a delete, or two sheets would end up
            // sharing a position.
            if (value < _position)
            {
                Workbook.WorksheetsInternal
                    .Where<XLWorksheet>(w => w.Position >= value && w.Position < _position)
                    .ForEach(w => w._position += 1);
                Workbook.UnsupportedSheets
                    .Where(s => s.Position >= value && s.Position < _position)
                    .ForEach(s => s.Position += 1);
            }

            if (value > _position)
            {
                Workbook.WorksheetsInternal
                    .Where<XLWorksheet>(w => w.Position <= value && w.Position > _position)
                    .ForEach(w => (w)._position -= 1);
                Workbook.UnsupportedSheets
                    .Where(s => s.Position <= value && s.Position > _position)
                    .ForEach(s => s.Position -= 1);
            }

            _position = value;
        }
    }

    public IXLPageSetup PageSetup { get; private set; }

    public IXLOutline Outline { get; private set; }

    IXLRow? IXLWorksheet.FirstRowUsed()
    {
        return FirstRowUsed();
    }

    IXLRow? IXLWorksheet.FirstRowUsed(XLCellsUsedOptions options)
    {
        return FirstRowUsed(options);
    }

    /// <summary>
    /// Returns the last row used in the worksheet.
    /// Can be null if the worksheet is empty;
    /// </summary>
    /// <returns></returns>
    IXLRow? IXLWorksheet.LastRowUsed()
    {
        return LastRowUsed();
    }

    IXLRow? IXLWorksheet.LastRowUsed(XLCellsUsedOptions options)
    {
        return LastRowUsed(options);
    }

    IXLColumn IXLWorksheet.LastColumn()
    {
        return LastColumn();
    }

    IXLColumn IXLWorksheet.FirstColumn()
    {
        return FirstColumn();
    }

    IXLRow IXLWorksheet.FirstRow()
    {
        return FirstRow();
    }

    IXLRow IXLWorksheet.LastRow()
    {
        return LastRow();
    }

    IXLColumn? IXLWorksheet.FirstColumnUsed()
    {
        return FirstColumnUsed();
    }

    IXLColumn? IXLWorksheet.FirstColumnUsed(XLCellsUsedOptions options)
    {
        return FirstColumnUsed(options);
    }

    IXLColumn? IXLWorksheet.LastColumnUsed()
    {
        return LastColumnUsed();
    }

    IXLColumn? IXLWorksheet.LastColumnUsed(XLCellsUsedOptions options)
    {
        return LastColumnUsed(options);
    }

    public IXLColumns Columns()
    {
        var columnMap = new HashSet<int>();

        columnMap.UnionWith(Internals.CellsCollection.ColumnsUsedKeys);
        columnMap.UnionWith(Internals.ColumnsCollection.Keys);

        var retVal = new XLColumns(this, StyleValue, columnMap.Select(Column));
        return retVal;
    }

    public IXLColumns Columns(string columns)
    {
        ArgumentException.ThrowIfNullOrEmpty(columns);
        var retVal = new XLColumns(null, StyleValue);
        var columnPairs = columns.Split(',');
        foreach (var tPair in columnPairs.Select(pair => pair.Trim()))
        {
            var (firstColumn, lastColumn) = XLHelper.SplitRangePair(tPair);

            foreach (var col in ColumnsOfPair(firstColumn, lastColumn))
                retVal.Add((XLColumn)col);
        }

        return retVal;
    }

    public IXLColumns Columns(string firstColumn, string lastColumn)
    {
        return Columns(XLHelper.GetColumnNumberFromLetter(firstColumn),
            XLHelper.GetColumnNumberFromLetter(lastColumn));
    }

    public IXLColumns Columns(int firstColumn, int lastColumn)
    {
        var retVal = new XLColumns(null, StyleValue);

        for (var co = firstColumn; co <= lastColumn; co++)
            retVal.Add(Column(co));
        return retVal;
    }

    /// <summary>
    /// The columns between two column numbers, or two column letters.
    /// </summary>
    private IXLColumns ColumnsOfPair(string firstColumn, string lastColumn)
    {
        if (int.TryParse(firstColumn, out _))
            return Columns(int.Parse(firstColumn), int.Parse(lastColumn));

        return Columns(firstColumn, lastColumn);
    }

    public IXLRows Rows()
    {
        var rowMap = new HashSet<int>();

        rowMap.UnionWith(Internals.CellsCollection.RowsUsedKeys);
        rowMap.UnionWith(Internals.RowsCollection.Keys);

        var retVal = new XLRows(this, StyleValue, rowMap.Select(Row));
        return retVal;
    }

    public IXLRows Rows(string rows)
    {
        ArgumentException.ThrowIfNullOrEmpty(rows);
        var rowPairs = rows.Split(',');
        if (rowPairs.Length == 1)
        {
            var (first, last) = XLHelper.SplitRangePair(rowPairs[0].Trim());
            return Rows(int.Parse(first), int.Parse(last));
        }

        var retVal = new XLRows(null, StyleValue);
        foreach (var tPair in rowPairs.Select(pair => pair.Trim()))
        {
            var (firstRow, lastRow) = XLHelper.SplitRangePair(tPair);
            Rows(int.Parse(firstRow), int.Parse(lastRow))
                .ForEach(row => retVal.Add((XLRow)row));
        }

        return retVal;
    }

    public IXLRows Rows(int firstRow, int lastRow)
    {
        // Rows to the last row are made on first use, so hiding or showing them all need not make
        // a million rows (XLRows.Hide).
        if (lastRow == XLHelper.MaxRowNumber && firstRow is >= XLHelper.MinRowNumber and <= XLHelper.MaxRowNumber)
            return XLRows.ToLastRow(this, firstRow);

        var retVal = new XLRows(null, StyleValue);

        for (var ro = firstRow; ro <= lastRow; ro++)
            retVal.Add(Row(ro));
        return retVal;
    }

    IXLRow IXLWorksheet.Row(int row)
    {
        return Row(row);
    }

    IXLColumn IXLWorksheet.Column(int column)
    {
        return Column(column);
    }

    IXLColumn IXLWorksheet.Column(string column)
    {
        return Column(column);
    }

    IXLCell IXLWorksheet.Cell(int row, int column)
    {
        return Cell(row, column);
    }

    IXLCell IXLWorksheet.Cell(string cellAddressInRange)
    {
        return Cell(cellAddressInRange) ??
               throw new ArgumentException($"'{cellAddressInRange}' is not A1 address or workbook named range.");
    }

    IXLCell IXLWorksheet.Cell(int row, string column)
    {
        return Cell(row, column);
    }

    IXLCell IXLWorksheet.Cell(IXLAddress cellAddressInRange)
    {
        return Cell(cellAddressInRange);
    }

    IXLRange IXLWorksheet.Range(IXLRangeAddress rangeAddress)
    {
        return Range(rangeAddress);
    }

    IXLRange IXLWorksheet.Range(string rangeAddress)
    {
        return Range(rangeAddress) ??
               throw new ArgumentException($"'{rangeAddress}' is not A1 address or named range.");
    }

    IXLRange IXLWorksheet.Range(IXLCell firstCell, IXLCell lastCell)
    {
        return Range(firstCell, lastCell);
    }

    IXLRange IXLWorksheet.Range(string firstCellAddress, string lastCellAddress)
    {
        return Range(firstCellAddress, lastCellAddress);
    }

    IXLRange IXLWorksheet.Range(IXLAddress firstCellAddress, IXLAddress lastCellAddress)
    {
        return Range(firstCellAddress, lastCellAddress);
    }

    IXLRange IXLWorksheet.Range(int firstCellRow, int firstCellColumn, int lastCellRow, int lastCellColumn)
    {
        return Range(firstCellRow, firstCellColumn, lastCellRow, lastCellColumn);
    }

    IXLRanges IXLWorksheet.Ranges(string ranges) => Ranges(ranges);

    public IXLWorksheet CollapseRows()
    {
        Enumerable.Range(1, 8).ForEach(i => CollapseRows(i));
        return this;
    }

    public IXLWorksheet CollapseRows(int outlineLevel)
    {
        if (outlineLevel is < 1 or > 8)
            throw new ArgumentOutOfRangeException(nameof(outlineLevel), OutlineLevelOutOfRange);

        Internals.RowsCollection.Values.Where(r => r.OutlineLevel == outlineLevel).ForEach(r => r.Collapse());
        return this;
    }

    public IXLWorksheet CollapseColumns()
    {
        Enumerable.Range(1, 8).ForEach(i => CollapseColumns(i));
        return this;
    }

    public IXLWorksheet CollapseColumns(int outlineLevel)
    {
        if (outlineLevel is < 1 or > 8)
            throw new ArgumentOutOfRangeException(nameof(outlineLevel), OutlineLevelOutOfRange);

        Internals.ColumnsCollection.Values.Where(c => c.OutlineLevel == outlineLevel).ForEach(c => c.Collapse());
        return this;
    }

    public IXLWorksheet ExpandRows()
    {
        Enumerable.Range(1, 8).ForEach(i => ExpandRows(i));
        return this;
    }

    public IXLWorksheet ExpandRows(int outlineLevel)
    {
        if (outlineLevel is < 1 or > 8)
            throw new ArgumentOutOfRangeException(nameof(outlineLevel), OutlineLevelOutOfRange);

        Internals.RowsCollection.Values.Where(r => r.OutlineLevel == outlineLevel).ForEach(r => r.Expand());
        return this;
    }

    public IXLWorksheet ExpandColumns()
    {
        Enumerable.Range(1, 8).ForEach(i => ExpandColumns(i));
        return this;
    }

    public IXLWorksheet ExpandColumns(int outlineLevel)
    {
        if (outlineLevel is < 1 or > 8)
            throw new ArgumentOutOfRangeException(nameof(outlineLevel), OutlineLevelOutOfRange);

        Internals.ColumnsCollection.Values.Where(c => c.OutlineLevel == outlineLevel).ForEach(c => c.Expand());
        return this;
    }

    public void Delete() => Workbook.WorksheetsInternal.Delete(this);


    IXLDefinedName IXLWorksheet.DefinedName(string name) => DefinedName(name);

    internal XLDefinedName DefinedName(string name)
    {
        return DefinedNames.DefinedName(name);
    }

    IXLSheetView IXLWorksheet.SheetView => SheetView;

    public XLSheetView SheetView { get; private set; }

    IXLTables IXLWorksheet.Tables => Tables;

    internal XLTables Tables { get; }

    public IXLTable Table(int index)
    {
        return Tables.Table(index);
    }

    public IXLTable Table(string name)
    {
        return Tables.Table(name);
    }

    public IXLTable Table(XLRange range, bool addToTables, bool setAutofilter = true)
    {
        return Table(range, TableNameGenerator.GetNewTableName(Workbook), addToTables, setAutofilter);
    }

    public IXLTable Table(XLRange range, string name, bool addToTables, bool setAutofilter = true, bool validateOverlap = true)
    {
        if (validateOverlap)
            CheckRangeNotOverlappingOtherEntities(range);
        XLRangeAddress rangeAddress;
        if (range.Rows().Count() == 1)
        {
            rangeAddress = new XLRangeAddress(range.FirstCell().Address, range.LastCell().CellBelow().Address);
            range.InsertRowsBelow(1);
        }
        else
            rangeAddress = range.RangeAddress;

        var table = NewTable(rangeAddress);
        table.Name = name;
        if (addToTables)
            Tables.Add(table);

        if (setAutofilter)
            table.InitializeAutoFilter();

        return table;
    }

    private XLTable NewTable(XLRangeAddress address)
    {
        var table = _rangeFactory.CreateTable(address);
        _liveTables.Add(table, null);
        return table;
    }

    /// <summary>
    /// Creates a table that has no header row over exactly <paramref name="range"/>, as a file
    /// declares it or as a copy of such a table has it. Unlike <see cref="Table(XLRange, string, bool, bool, bool)"/>, it writes no cell:
    /// the first row of such a table holds data, not field names, and a table of one row gets no
    /// row inserted below it (#750).
    /// </summary>
    internal XLTable LoadTableWithoutHeaderRow(XLRange range, string name)
    {
        var table = NewTable(range.RangeAddress);

        // Before the table joins Tables, which names empty header cells after the fields.
        table.HydrateShowHeaderRow(false);

        // The setter refuses a name another table holds.
        table.Name = name;
        Tables.Add(table);

        return table;
    }

    public IXLWorksheet CopyTo(string newSheetName)
    {
        return CopyTo(Workbook, newSheetName, Workbook.WorksheetsInternal.Count + 1);
    }

    public IXLWorksheet CopyTo(string newSheetName, int position)
    {
        return CopyTo(Workbook, newSheetName, position);
    }

    public IXLWorksheet CopyTo(XLWorkbook workbook)
    {
        return CopyTo(workbook, Name, workbook.WorksheetsInternal.Count + 1);
    }

    public IXLWorksheet CopyTo(XLWorkbook workbook, string newSheetName)
    {
        return CopyTo(workbook, newSheetName, workbook.WorksheetsInternal.Count + 1);
    }

    public IXLWorksheet CopyTo(XLWorkbook workbook, string newSheetName, int position)
    {
        if (IsDeleted)
            throw new InvalidOperationException($"`{Name}` has been deleted and cannot be copied.");

        var targetSheet = (XLWorksheet)workbook.WorksheetsInternal.Add(newSheetName, position);
        // A row or column gives the copy its height or width, style and visibility, not its cells: the
        // cells, merges, validations and rules are each copied once below for the whole sheet. A row's or
        // column's own CopyTo copies its contents too, so a loaded sheet, which has a row for every row
        // with a cell, got each rule over those rows twice (#522).
        Internals.ColumnsCollection.ForEach(kp => kp.Value.CopyPropertiesTo(targetSheet.Column(kp.Key)));
        Internals.RowsCollection.ForEach(kp => kp.Value.CopyPropertiesTo(targetSheet.Row(kp.Key)));
        Internals.CellsCollection.GetCells().ForEach(c =>
            targetSheet.Cell(c.Address).CopyFrom(c, XLCellCopyOptions.Values | XLCellCopyOptions.Styles));

        // A formula that referred to this sheet by name must refer to the copy instead, the same way
        // Excel repoints a copied sheet's self-references. References to any other sheet are left
        // alone, because those still mean the sheet they name.
        targetSheet.Internals.CellsCollection.RenameSheetInFormulas(Name, newSheetName);
        DataValidations.ForEach(dv => targetSheet.DataValidations.Add(new XLDataValidation(dv, this)));
        // So must a data validation's criteria: Excel's copy of a rule refers to the copy's cells where the
        // original refers to the original's (dv-copy-after.xlsx, #525).
        targetSheet.DataValidations.RenameSheetInCriteria(Name, newSheetName);
        targetSheet.Visibility = Visibility;
        targetSheet.ColumnWidth = ColumnWidth;

        // A width the source took from its file, from baseColWidth or a range to the last column,
        // does not count as changed there, because the file's markup carries it. The copy has no
        // such markup, so it writes any width other than the one Excel works out for a sheet that
        // states none (#709, #798).
        targetSheet.ColumnWidthChanged = ColumnWidthChanged
                                         || Math.Abs(ColumnWidth - targetSheet.Workbook.StandardColumnWidth) > XLHelper.Epsilon;
        targetSheet.RowHeight = RowHeight;
        targetSheet.RowHeightChanged = RowHeightChanged;
        targetSheet.RowsHiddenByDefault = RowsHiddenByDefault;
        targetSheet.InnerStyle = InnerStyle;
        targetSheet.PageSetup = new XLPageSetup((XLPageSetup)PageSetup, targetSheet);
        ((XLHeaderFooter)targetSheet.PageSetup.Header).Changed = true;
        ((XLHeaderFooter)targetSheet.PageSetup.Footer).Changed = true;
        targetSheet.Outline = new XLOutline(Outline);
        targetSheet.SheetView = new XLSheetView(targetSheet, SheetView);
        targetSheet.SelectedRanges.RemoveAll();

        Pictures.ForEach(picture => picture.CopyTo(targetSheet));
        ((XLShapes)targetSheet.Shapes).CopyFrom((XLShapes)Shapes);
        Tables.ForEach<XLTable>(t => t.CopyTo(targetSheet, false));
        targetSheet.Tables.RewriteHiddenTotals(SheetRewrite.Rename(Name, newSheetName), newSheetName);
        DefinedNames.ForEach<XLDefinedName>(nr =>
            nr.CopyTo(targetSheet)); // Names must modify table references, so keep the order.
        // A sheet copy carries each pivot table's conditional formats, and the rules the sheet keeps only
        // in its x14 extension, which the copied pivot tables name by id (#515). A pivot table copied on
        // its own carries neither.
        PivotTables.ForEach<XLPivotTable>(pt => pt.CopyConditionalFormatsTo((XLPivotTable)pt.CopyTo(
            targetSheet.Cell(pt.TargetCell.Address.CastTo<XLAddress>().WithoutWorksheet()))));
        // Each copied rule keeps its priority, as a copied pivot table's rule does, so the copy writes the
        // sheet's rules and its pivot tables' rules in the order the original does. IXLConditionalFormat
        // .CopyTo alone still gives the copy priority 0, which puts it first among the target's rules.
        ConditionalFormats.ForEach(cf =>
        {
            var copy = cf.CopyTo(targetSheet);
            if (cf is XLConditionalFormat source && copy is XLConditionalFormat copied)
                copied.Priority = source.Priority;
        });
        ConditionalFormats.CopyKeptRulesTo(targetSheet.ConditionalFormats);
        // So must a conditional format's formulas, the sheet's own and its pivot tables', modelled or kept
        // only in x14: Excel's copy of a rule refers to the copy's cells (cf-copy-after.xlsx, #535).
        targetSheet.ConditionalFormats.RenameSheetInFormulas(Name, newSheetName);
        SparklineGroups.CopyTo(targetSheet);
        MergedRanges.ForEach(mr => targetSheet.Range(mr.RangeAddress.WithoutWorksheet()).Merge());
        SelectedRanges.ForEach(sr =>
            targetSheet.SelectedRanges.Add(targetSheet.Range(sr.RangeAddress.WithoutWorksheet())));

        if (AutoFilter.IsEnabled)
        {
            var range = targetSheet.Range(AutoFilter.Range.RangeAddress.WithoutWorksheet());
            range.SetAutoFilter();
        }

        return targetSheet;
    }

    internal XLHyperlinks Hyperlinks { get; }

    IXLHyperlinks IXLWorksheet.Hyperlinks => Hyperlinks;

    IXLDataValidations IXLWorksheet.DataValidations => DataValidations;

    public XLWorksheetVisibility Visibility
    {
        get;
        set
        {
            if (value != XLWorksheetVisibility.Visible)
                TabSelected = false;

            field = value;
        }
    }

    public IXLWorksheet Hide()
    {
        Visibility = XLWorksheetVisibility.Hidden;
        return this;
    }

    public IXLWorksheet Unhide()
    {
        Visibility = XLWorksheetVisibility.Visible;
        return this;
    }

    IXLSheetProtection IXLProtectable<IXLSheetProtection, XLSheetProtectionElements>.Protection
    {
        get => Protection;
        set => Protection = (XLSheetProtection)value;
    }

    public IXLSheetProtection Protect(Algorithm algorithm = DefaultProtectionAlgorithm)
    {
        return Protection.Protect(algorithm);
    }

    public IXLSheetProtection Protect(XLSheetProtectionElements allowedElements)
        => Protection.Protect(allowedElements);

    public IXLSheetProtection Protect(Algorithm algorithm, XLSheetProtectionElements allowedElements)
        => Protection.Protect(algorithm, allowedElements);

    public IXLSheetProtection Protect(string password, Algorithm algorithm = DefaultProtectionAlgorithm)
    {
        return Protection.Protect(password, algorithm);
    }

    public IXLSheetProtection Protect(string password, Algorithm algorithm, XLSheetProtectionElements allowedElements)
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

    public IXLSheetProtection Unprotect()
    {
        return Protection.Unprotect();
    }

    public IXLSheetProtection Unprotect(string password)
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

    public new IXLRange Sort()
    {
        return GetRangeForSort().Sort();
    }

    public new IXLRange Sort(string columnsToSortBy, XLSortOrder sortOrder = XLSortOrder.Ascending,
        bool matchCase = false, bool ignoreBlanks = true)
    {
        return GetRangeForSort().Sort(columnsToSortBy, sortOrder, matchCase, ignoreBlanks);
    }

    public new IXLRange Sort(int columnToSortBy, XLSortOrder sortOrder = XLSortOrder.Ascending,
        bool matchCase = false, bool ignoreBlanks = true)
    {
        return GetRangeForSort().Sort(columnToSortBy, sortOrder, matchCase, ignoreBlanks);
    }

    public new IXLRange SortLeftToRight(XLSortOrder sortOrder = XLSortOrder.Ascending, bool matchCase = false,
        bool ignoreBlanks = true)
    {
        return GetRangeForSort().SortLeftToRight(sortOrder, matchCase, ignoreBlanks);
    }

    public bool ShowFormulas
    {
        get => SheetView.ShowFormulas;
        set => SheetView.ShowFormulas = value;
    }

    public bool ShowGridLines
    {
        get => SheetView.ShowGridLines;
        set => SheetView.ShowGridLines = value;
    }

    public bool ShowOutlineSymbols
    {
        get => SheetView.ShowOutlineSymbols;
        set => SheetView.ShowOutlineSymbols = value;
    }

    public bool ShowRowColHeaders
    {
        get => SheetView.ShowRowColHeaders;
        set => SheetView.ShowRowColHeaders = value;
    }

    public bool ShowRuler
    {
        get => SheetView.ShowRuler;
        set => SheetView.ShowRuler = value;
    }

    public bool ShowWhiteSpace
    {
        get => SheetView.ShowWhiteSpace;
        set => SheetView.ShowWhiteSpace = value;
    }

    public bool ShowZeros
    {
        get => SheetView.ShowZeros;
        set => SheetView.ShowZeros = value;
    }

    public IXLWorksheet SetShowFormulas()
    {
        ShowFormulas = true;
        return this;
    }

    public IXLWorksheet SetShowFormulas(bool value)
    {
        ShowFormulas = value;
        return this;
    }

    public IXLWorksheet SetShowGridLines()
    {
        ShowGridLines = true;
        return this;
    }

    public IXLWorksheet SetShowGridLines(bool value)
    {
        ShowGridLines = value;
        return this;
    }

    public IXLWorksheet SetShowOutlineSymbols()
    {
        ShowOutlineSymbols = true;
        return this;
    }

    public IXLWorksheet SetShowOutlineSymbols(bool value)
    {
        ShowOutlineSymbols = value;
        return this;
    }

    public IXLWorksheet SetShowRowColHeaders()
    {
        ShowRowColHeaders = true;
        return this;
    }

    public IXLWorksheet SetShowRowColHeaders(bool value)
    {
        ShowRowColHeaders = value;
        return this;
    }

    public IXLWorksheet SetShowRuler()
    {
        ShowRuler = true;
        return this;
    }

    public IXLWorksheet SetShowRuler(bool value)
    {
        ShowRuler = value;
        return this;
    }

    public IXLWorksheet SetShowWhiteSpace()
    {
        ShowWhiteSpace = true;
        return this;
    }

    public IXLWorksheet SetShowWhiteSpace(bool value)
    {
        ShowWhiteSpace = value;
        return this;
    }

    public IXLWorksheet SetShowZeros()
    {
        ShowZeros = true;
        return this;
    }

    public IXLWorksheet SetShowZeros(bool value)
    {
        ShowZeros = value;
        return this;
    }

    public XLColor TabColor
    {
        get => SheetView.TabColor;
        set => SheetView.TabColor = value;
    }

    public IXLWorksheet SetTabColor(XLColor color)
    {
        TabColor = color;
        return this;
    }

    public bool TabSelected
    {
        get => SheetView.TabSelected;
        set => SheetView.TabSelected = value;
    }

    public bool TabActive
    {
        get => _tabActive;
        set
        {
            if (value && !_tabActive)
            {
                foreach (var ws in Worksheet.Workbook.WorksheetsInternal)
                    ws._tabActive = false;
            }

            _tabActive = value;
        }
    }

    public IXLWorksheet SetTabSelected()
    {
        TabSelected = true;
        return this;
    }

    public IXLWorksheet SetTabSelected(bool value)
    {
        TabSelected = value;
        return this;
    }

    public IXLWorksheet SetTabActive()
    {
        TabActive = true;
        return this;
    }

    public IXLWorksheet SetTabActive(bool value)
    {
        TabActive = value;
        return this;
    }

    IXLPivotTable IXLWorksheet.PivotTable(string name)
    {
        return PivotTable(name);
    }

    IXLPivotTables IXLWorksheet.PivotTables => PivotTables;

    public XLPivotTables PivotTables { get; }

    public bool RightToLeft
    {
        get => SheetView.RightToLeft;
        set => SheetView.RightToLeft = value;
    }

    public IXLWorksheet SetRightToLeft()
    {
        RightToLeft = true;
        return this;
    }

    public IXLWorksheet SetRightToLeft(bool value)
    {
        RightToLeft = value;
        return this;
    }

    public override XLRanges Ranges(string ranges)
    {
        var retVal = new XLRanges();
        foreach (var rangeAddressStr in ranges.Split(',').Select(s => s.Trim()))
        {
            if (rangeAddressStr.StartsWith("#REF!"))
            {
                continue;
            }

            if (XLHelper.IsValidRangeAddress(rangeAddressStr))
            {
                retVal.Add(Range(new XLRangeAddress(Worksheet, rangeAddressStr)));
            }
            else if (DefinedNames.TryGetValue(rangeAddressStr, out var worksheetNamedRange))
            {
                worksheetNamedRange.Ranges.ForEach(retVal.Add);
            }
            else if (Workbook.DefinedNames.TryGetValue(rangeAddressStr, out var workbookDefinedName)
                     && workbookDefinedName.Ranges.First().Worksheet == this)
            {
                workbookDefinedName.Ranges.ForEach(retVal.Add);
            }
        }

        return retVal;
    }

    IXLAutoFilter IXLWorksheet.AutoFilter => AutoFilter;

    public IXLRows RowsUsed(XLCellsUsedOptions options = XLCellsUsedOptions.AllContents,
        Func<IXLRow, bool>? predicate = null)
    {
        var rows = new XLRows(worksheet: null, StyleValue);
        var rowsUsed = new HashSet<int>();
        foreach (var rowNum in Internals.RowsCollection.Keys.Concat(Internals.CellsCollection.RowsUsedKeys))
        {
            if (!rowsUsed.Add(rowNum))
            {
                continue;
            }

            var row = Row(rowNum);
            if (!row.IsEmpty(options) && (predicate == null || predicate(row)))
                rows.Add(row);
        }

        return rows;
    }

    public IXLRows RowsUsed(Func<IXLRow, bool>? predicate)
    {
        return RowsUsed(XLCellsUsedOptions.AllContents, predicate);
    }

    public IXLColumns ColumnsUsed(XLCellsUsedOptions options = XLCellsUsedOptions.AllContents,
        Func<IXLColumn, bool>? predicate = null)
    {
        var columns = new XLColumns(worksheet: null, StyleValue);
        var columnsUsed = new HashSet<int>();
        Internals.ColumnsCollection.Keys.ForEach(r => columnsUsed.Add(r));
        Internals.CellsCollection.ColumnsUsedKeys.ForEach(r => columnsUsed.Add(r));
        foreach (var columnNum in columnsUsed)
        {
            var column = Column(columnNum);
            if (!column.IsEmpty(options) && (predicate == null || predicate(column)))
                columns.Add(column);
        }

        return columns;
    }

    public IXLColumns ColumnsUsed(Func<IXLColumn, bool>? predicate)
    {
        return ColumnsUsed(XLCellsUsedOptions.AllContents, predicate);
    }

    internal void RegisterRangeIndex(IXLRangeIndex rangeIndex)
    {
        _rangeIndices.Add(rangeIndex);
    }

    /// <param name="workbookDisposing">
    /// True when the whole workbook is being disposed, which lets the cells go without giving back
    /// their shared strings one at a time. False when only this sheet is being deleted.
    /// </param>
    internal void Cleanup(bool workbookDisposing = false)
    {
        if (workbookDisposing)
            Internals.DisposeWithWorkbook();
        else
            Internals.Dispose();

        Pictures.ForEach(p => p.Dispose());
        _rangeRepository.Clear();
        _liveTables.Clear();
        _rangeIndices.Clear();
    }

    #endregion IXLWorksheet Members

    #region Outlines

    public void IncrementColumnOutline(int level) => _outlineTracker.IncrementColumnOutline(level);

    public void DecrementColumnOutline(int level) => _outlineTracker.DecrementColumnOutline(level);

    public int GetMaxColumnOutline() => _outlineTracker.GetMaxColumnOutline();

    /// <summary>The row half of the outline levels. Rows load with the cells, so it is behind their gate.</summary>
    private XLOutlineTracker RowOutline
    {
        get
        {
            Internals.CellsCollection.EnsureCells();
            return _outlineTracker;
        }
    }

    public void IncrementRowOutline(int level) => RowOutline.IncrementRowOutline(level);

    public void DecrementRowOutline(int level) => RowOutline.DecrementRowOutline(level);

    public int GetMaxRowOutline() => RowOutline.GetMaxRowOutline();

    #endregion Outlines

    public XLRow? FirstRowUsed()
    {
        return FirstRowUsed(XLCellsUsedOptions.AllContents);
    }

    public XLRow? FirstRowUsed(XLCellsUsedOptions options)
    {
        var rngRow = AsRange().FirstRowUsed(options);
        return rngRow != null ? Row(rngRow.RangeAddress.FirstAddress.RowNumber) : null;
    }

    public XLRow? LastRowUsed()
    {
        return LastRowUsed(XLCellsUsedOptions.AllContents);
    }

    public XLRow? LastRowUsed(XLCellsUsedOptions options)
    {
        var rngRow = AsRange().LastRowUsed(options);
        return rngRow != null ? Row(rngRow.RangeAddress.LastAddress.RowNumber) : null;
    }

    public XLColumn LastColumn()
    {
        return Column(XLHelper.MaxColumnNumber);
    }

    public XLColumn FirstColumn()
    {
        return Column(1);
    }

    public XLRow FirstRow()
    {
        return Row(1);
    }

    public XLRow LastRow()
    {
        return Row(XLHelper.MaxRowNumber);
    }

    public XLColumn? FirstColumnUsed()
    {
        return FirstColumnUsed(XLCellsUsedOptions.AllContents);
    }

    public XLColumn? FirstColumnUsed(XLCellsUsedOptions options)
    {
        var rngColumn = AsRange().FirstColumnUsed(options);
        return rngColumn != null ? Column(rngColumn.RangeAddress.FirstAddress.ColumnNumber) : null;
    }

    public XLColumn? LastColumnUsed()
    {
        return LastColumnUsed(XLCellsUsedOptions.AllContents);
    }

    public XLColumn? LastColumnUsed(XLCellsUsedOptions options)
    {
        var rngColumn = AsRange().LastColumnUsed(options);
        return rngColumn != null ? Column(rngColumn.RangeAddress.LastAddress.ColumnNumber) : null;
    }

    internal static void ThrowIfNotRowNumber(int rowNumber)
    {
        if (rowNumber is <= 0 or > XLHelper.MaxRowNumber)
            throw new ArgumentOutOfRangeException(nameof(rowNumber),
                $"Row number must be between 1 and {XLHelper.MaxRowNumber}");
    }

    public XLRow Row(int row)
    {
        return Row(row, true);
    }

    public XLRow Row(int rowNumber, bool pingCells)
    {
        ThrowIfNotRowNumber(rowNumber);

        if (Internals.RowsCollection.TryGetValue(rowNumber, out var row))
            return row;
        if (pingCells)
        {
            // This is a new row, so we're going to reference all
            // cells in columns of this row to preserve their formatting
            Internals.ColumnsCollection.Keys.ForEach(c => Cell(rowNumber, c).MaterializeStyle());
        }

        row = RangeFactory.CreateRow(rowNumber);
        Internals.RowsCollection.Add(rowNumber, row);

        return row;
    }

    /// <summary>
    /// Is a row that was neither hidden nor shown hidden? Only when rows are hidden by default and
    /// the row has no value or formula. A cell with only a style does not show its row, so the styles
    /// <see cref="Row(int, bool)"/> gives a new row from the columns leave it hidden.
    /// </summary>
    internal bool IsRowHiddenByDefault(int rowNumber) =>
        RowsHiddenByDefault && !Internals.CellsCollection.HasContentInRow(rowNumber);

    /// <summary>
    /// How tall the rows are drawn, in points: the height of a row not listed, and each row that
    /// may differ from it, in no order. A hidden row is 0. Where rows are hidden by default, a row
    /// not listed is hidden, and the rows with a value the sheet holds no row for are listed at
    /// <see cref="RowHeight"/>.
    /// </summary>
    internal (double DefaultHeight, List<(int Row, double Height)> Rows) RowHeights()
    {
        var rows = new List<(int Row, double Height)>(Internals.RowsCollection.Count);
        foreach (var (number, row) in Internals.RowsCollection)
            rows.Add((number, row.IsHidden ? 0 : row.Height));

        if (!RowsHiddenByDefault)
            return (RowHeight, rows);

        foreach (var number in Internals.CellsCollection.RowsWithContent())
        {
            if (!Internals.RowsCollection.ContainsKey(number))
                rows.Add((number, RowHeight));
        }

        return (0, rows);
    }

    /// <summary>
    /// Hides or shows every row from <paramref name="firstRow"/> to the last row of the sheet without
    /// creating a row for each, by setting <see cref="RowsHiddenByDefault"/>. Rows above
    /// <paramref name="firstRow"/> keep how they look: a row that follows the default is set to how it
    /// looks now, and an empty row the sheet has not made gets a row of its own.
    /// Returns <c>false</c>, and changes nothing, when that costs more rows than it saves.
    /// </summary>
    internal bool TrySetHiddenToLastRow(int firstRow, bool hidden)
    {
        var rows = Internals.RowsCollection;
        if (RowsHiddenByDefault != hidden)
        {
            if (firstRow - 1 > XLHelper.MaxRowNumber - firstRow + 1)
                return false;

            foreach (var (number, row) in rows)
            {
                if (number < firstRow)
                    row.KeepVisibility();
            }

            for (var r = 1; r < firstRow; r++)
            {
                if (!rows.ContainsKey(r) && !Internals.CellsCollection.HasContentInRow(r))
                    Row(r).IsHidden = RowsHiddenByDefault;
            }

            RowsHiddenByDefault = hidden;
        }

        foreach (var (number, row) in rows)
        {
            if (number >= firstRow)
                row.IsHidden = hidden;
        }

        // A row with a value is shown unless a row of its own hides it.
        if (hidden)
        {
            foreach (var number in Internals.CellsCollection.RowsUsedKeys.Where(r => r >= firstRow).ToArray())
                Row(number).IsHidden = true;
        }

        return true;
    }

    public XLColumn Column(int columnNumber)
    {
        if (columnNumber is <= 0 or > XLHelper.MaxColumnNumber)
            throw new ArgumentOutOfRangeException(nameof(columnNumber),
                $"Column number must be between 1 and {XLHelper.MaxColumnNumber}");

        if (Internals.ColumnsCollection.TryGetValue(columnNumber, out var column))
            return column;
        // This is a new column, so we're going to reference all
        // cells in this column to preserve their formatting
        Internals.RowsCollection.Keys.ForEach(r => Cell(r, columnNumber).MaterializeStyle());

        column = RangeFactory.CreateColumn(columnNumber);
        Internals.ColumnsCollection.Add(columnNumber, column);

        return column;
    }

    public IXLColumn Column(string column)
    {
        return Column(XLHelper.GetColumnNumberFromLetter(column));
    }

    public override XLRange AsRange()
    {
        return Range(1, 1, XLHelper.MaxRowNumber, XLHelper.MaxColumnNumber);
    }

    /// <summary>
    /// Every component that must react when an area is inserted into or deleted from this sheet.
    /// The workbook-level counterpart is <see cref="XLWorksheets.GetWorkbookListeners"/>.
    /// </summary>
    /// <remarks>
    /// All components that should be updated when rows or columns are inserted or deleted should be
    /// enumerated here — and nowhere else. Adding a sheet feature that must survive a structural
    /// edit is one adapter plus one <c>yield return</c>.
    /// <para>
    /// <b>Order is part of the contract.</b> It is pinned by <c>SheetListenerOrderTests</c>;
    /// changing it is a behaviour change and needs that test updated deliberately. Listeners
    /// belonging to other sheets are yielded too — defined names, conditional-format formulas and
    /// data-validation criteria formulas are workbook-scoped and must see an edit on any sheet.
    /// Such a listener guards on the sheet it is given, the way <see cref="XLHyperlinks"/> does,
    /// unless it deliberately should not.
    /// </para>
    /// </remarks>
    internal IEnumerable<ISheetListener> GetSheetListeners()
    {
        yield return _mergedRangeSplitter;

        foreach (var sheet in Workbook.WorksheetsInternal)
            yield return sheet.DefinedNames;
        yield return Workbook.DefinedNamesInternal;

        // One per sheet, as for data validations below: each moves its own rules' ranges when its own
        // sheet was edited, then re-points every rule's formulas, which may refer to the edited sheet
        // from another (issue #499, D77).
        foreach (var sheet in Workbook.WorksheetsInternal)
            yield return sheet.ConditionalFormats;

        // One per sheet, not this sheet's twice: XLDataValidations shifts its own sqref coverage and
        // then every sheet's criteria formulas in one call, because the second must follow the first.
        foreach (var sheet in Workbook.WorksheetsInternal)
            yield return sheet.DataValidations;

        yield return (XLPageSetup)PageSetup;
        yield return SparklineGroupsInternal;

        yield return Workbook.CalcEngine;
        yield return Hyperlinks;

        // Features that did not react at all before spec 33.
        yield return _drawingAnchors;
        yield return SheetView;
        foreach (var pivotTable in PivotTables)
            yield return pivotTable;
    }

    internal override void WorksheetRangeShiftedColumns(XLRange range, int columnsShifted)
    {
        _rangeShifter.ShiftColumns(range, columnsShifted);
    }

    internal override void WorksheetRangeShiftedRows(XLRange range, int rowsShifted)
    {
        _rangeShifter.ShiftRows(range, rowsShifted);
    }

    public void NotifyRangeShiftedRows(XLRange range, int rowsShifted)
        => NotifyRangeShifted<RowAxis>(range, rowsShifted);

    public void NotifyRangeShiftedColumns(XLRange range, int columnsShifted)
        => NotifyRangeShifted<ColumnAxis>(range, columnsShifted);

    private void NotifyRangeShifted<TAxis>(XLRange range, int shift)
        where TAxis : struct, IGridAxis
    {
        RangeShiftPasses++;

        var axis = default(TAxis);
        var rangesToShift = CollectRangesShiftedBy<TAxis>(range, shift);

        axis.WorksheetRangeShifted(this, range, shift);

        // Conditional-format and data-validation coverage was already repositioned by the
        // worksheet-level shift above (ShiftConditionalFormatting* / ShiftDataValidation*). Both
        // store coverage as the value-typed XLAreaList — not live repository ranges — so the blanket
        // shift below can never alias and double-shift them (ClosedXML issue #2850); no skip-set is
        // needed.
        var collapsed = false;
        foreach (var storedRange in rangesToShift)
        {
            if (ReferenceEquals(range, storedRange))
                continue;

            axis.WorksheetRangeShifted(storedRange, range, shift);
            if (range.RangeAddress == storedRange.RangeAddress)
            {
                collapsed = true;
            }
        }

        if (!collapsed)
        {
            axis.WorksheetRangeShifted(range, range, shift);
        }

        if (shift < 0)
            Tables.RemoveTablesWithoutCells();
    }

    /// <summary>
    /// The live ranges a shift on <typeparamref name="TAxis"/> can actually move, ordered so that a
    /// range never lands on an address another range still occupies.
    /// </summary>
    /// <remarks>
    /// <para>
    /// The predicate mirrors <see cref="XLRangeShiftHelper"/>: a range moves only if the shifted range
    /// spans it on the cross axis and it extends to or past the shift line. Everything else is returned
    /// unchanged by the shift, so calling it is a no-op — but it used to be called anyway, and worse,
    /// sorted first. The sort now sees only the ranges that will move.
    /// </para>
    /// <para>
    /// Dropping the no-ops cannot change the <c>collapsed</c> decision the caller makes, even though
    /// that decision is evaluated for every visited range. <c>collapsed</c> asks whether some range now
    /// sits exactly on the shifted range's address — and a range at that address is spanned by it and
    /// ends at or past its first line, so it always satisfies the predicate. A range the predicate
    /// rejects cannot be at that address, and cannot move onto it either, since it does not move at all.
    /// </para>
    /// <para>
    /// Ranges that are an entire line on the <em>other</em> axis are excluded here rather than skipped
    /// in the loop, which is where the old code skipped them — before its <c>collapsed</c> check, so
    /// they could never set it. Same outcome.
    /// </para>
    /// <para>
    /// This was two copies of the same method; the row one carried the reasoning above and the column
    /// one carried a pointer to it (spec 26 task 7).
    /// </para>
    /// </remarks>
    private List<XLRangeBase> CollectRangesShiftedBy<TAxis>(XLRange range, int shift)
        where TAxis : struct, IGridAxis
    {
        var axis = default(TAxis);
        var shifted = range.RangeAddress;
        var shiftFirstIndex = axis.IndexOf(shifted.FirstAddress);
        var shiftFirstCross = axis.CrossOf(shifted.FirstAddress);
        var shiftLastCross = axis.CrossOf(shifted.LastAddress);

        var affected = new List<XLRangeBase>();
        foreach (var stored in _rangeRepository.Concat(_liveTables.Select(t => t.Key)))
        {
            var address = stored.RangeAddress;
            if (!address.IsValid || axis.IsEntireCrossLine(stored))
                continue;

            if (axis.IndexOf(address.LastAddress) < shiftFirstIndex)
                continue;

            if (axis.CrossOf(address.FirstAddress) < shiftFirstCross ||
                axis.CrossOf(address.LastAddress) > shiftLastCross)
                continue;

            affected.Add(stored);
        }

        // Furthest-first when inserting, nearest-first when deleting: a range must vacate its key
        // before the range behind it claims it, or XLRepositoryBase.Replace drops the move and the
        // range silently detaches. Unstable sort is fine — ties share a first line, and the repository
        // enumerates in no defined order to begin with, so there is no prior order to preserve.
        var direction = -Math.Sign(shift);
        affected.Sort((left, right) =>
        {
            // default(TAxis) rather than the captured axis: the closure then holds only `direction`,
            // exactly as the two longhand copies did, so this allocates no more than they did.
            var sortAxis = default(TAxis);
            return (sortAxis.IndexOf(left.RangeAddress.FirstAddress) * direction)
                .CompareTo(sortAxis.IndexOf(right.RangeAddress.FirstAddress) * direction);
        });

        return affected;
    }
    internal void CheckRangeNotOverlappingOtherEntities(XLRange range)
    {
        // Check that the range doesn't overlap with any existing tables
        var firstOverlappingTable = FirstTableIntersecting(range);
        if (firstOverlappingTable != null)
            throw new InvalidOperationException(
                $"The range {range.RangeAddress.ToStringRelative(includeSheet: true)} is already part of table '{firstOverlappingTable.Name}'");

        // Check that the range doesn't overlap with any filters
        if (AutoFilter.IsEnabled && AutoFilter.Range.Intersects(range))
            throw new InvalidOperationException(
                $"The range {range.RangeAddress.ToStringRelative(includeSheet: true)} overlaps with the worksheet's autofilter.");
    }

    /// <summary>
    /// The first table whose range, empty cells included, intersects <paramref name="range"/>. Not
    /// the table's used cells: those miss its empty rows, and a table without a header row can have
    /// none at all (#756).
    /// </summary>
    internal XLTable? FirstTableIntersecting(IXLRangeBase range) =>
        Tables.FirstOrDefault<XLTable>(t => t.Intersects(range));

    private IXLRange GetRangeForSort()
    {
        var range = RangeUsed()!;
        SortColumns.ForEach(e => range.SortColumns.Add(e.ElementNumber, e.SortOrder, e.IgnoreBlanks, e.MatchCase));
        SortRows.ForEach(e => range.SortRows.Add(e.ElementNumber, e.SortOrder, e.IgnoreBlanks, e.MatchCase));
        return range;
    }

    public XLPivotTable PivotTable(string name)
    {
        return PivotTables.PivotTable(name);
    }

    public override IXLCells Cells()
    {
        return Cells(true, XLCellsUsedOptions.All);
    }

    public override XLCells Cells(bool usedCellsOnly)
    {
        if (usedCellsOnly)
            return Cells(true, XLCellsUsedOptions.AllContents);
        return Range((this as IXLRangeBase).FirstCellUsed(XLCellsUsedOptions.All)!,
                (this as IXLRangeBase).LastCellUsed(XLCellsUsedOptions.All)!)
            .Cells(false, XLCellsUsedOptions.All);
    }

    public override XLCell? Cell(string cellAddressInRange)
    {
        var cell = base.Cell(cellAddressInRange);
        if (cell is not null)
            return cell;

        if (Workbook.DefinedNames.TryGetValue(cellAddressInRange, out var definedName))
        {
            return definedName.Ranges.Count == 0 ? null : definedName.Ranges.First().FirstCell().CastTo<XLCell>();
        }

        return null;
    }

    public override XLRange? Range(string rangeAddressStr)
    {
        if (XLHelper.IsValidRangeAddress(rangeAddressStr))
            return Range(new XLRangeAddress(Worksheet, rangeAddressStr));

        if (rangeAddressStr.Contains('['))
            return Table(rangeAddressStr[..rangeAddressStr.IndexOf('[')]) as XLRange;

        if (DefinedNames.TryGetValue(rangeAddressStr, out var sheetDefinedName))
            return sheetDefinedName.Ranges.First().CastTo<XLRange>();

        if (Workbook.DefinedNamesInternal.TryGetValue(rangeAddressStr, out var workbookDefinedName))
        {
            if (workbookDefinedName.Ranges.Count == 0)
                return null;

            return workbookDefinedName.Ranges.First().CastTo<XLRange>();
        }

        return null;
    }

    public IXLRanges MergedRanges => Internals.MergedRanges;

    IXLConditionalFormats IXLWorksheet.ConditionalFormats => ConditionalFormats;

    internal XLConditionalFormats ConditionalFormats { get; }

    public IXLSparklineGroups SparklineGroups => SparklineGroupsInternal;

    public IXLRanges SelectedRanges
    {
        get
        {
            _selectedRanges.RemoveAll(r => !r.RangeAddress.IsValid);
            return _selectedRanges;
        }
    }

    IXLCell? IXLWorksheet.ActiveCell
    {
        get => ActiveCell is not null ? new XLCell(this, ActiveCell.Value) : null;
        set => ActiveCell = value is not null ? Point.FromAddress(value.Address) : null;
    }

    /// <summary>
    /// Address of the active cell / cursor in the worksheet.
    /// </summary>
    internal Point? ActiveCell { get; set; }

    public IXLWorksheet SetActiveCell(string address) => SetActiveCell(ResolveCell(address));

    public IXLWorksheet SetActiveCell(IXLCell cell)
    {
        if (!ReferenceEquals(cell.Worksheet, this))
            throw new ArgumentException("The cell must belong to this worksheet.", nameof(cell));

        // Collapse the selection to the single target cell, like clicking it.
        SelectedRanges.RemoveAll();
        cell.SetActive();
        cell.Select();
        return this;
    }

    public IXLWorksheet FocusCell(string address) => FocusCell(ResolveCell(address));

    public IXLWorksheet FocusCell(IXLCell cell)
    {
        SetActiveCell(cell);
        ScrollIntoView(cell.Address);
        return this;
    }

    private XLCell ResolveCell(string address) =>
        Cell(address) ?? throw new ArgumentException($"'{address}' is not a valid cell address.", nameof(address));

    // Anchors the scroll so <paramref name="target"/> is at the top-left of the scrollable region.
    // No frozen pane  -> set the view's top-left to the target.
    // Frozen pane     -> set the pane's top-left to the target (clamped out of the frozen band),
    //                    resetting any single-axis orthogonal scroll to its origin, and reset the
    //                    overall view scroll to A1 so a residual sideways scroll is cleared.
    private void ScrollIntoView(XLAddress target)
    {
        // The splits count frozen lines only when the pane is frozen. An unfrozen split states its
        // position in twentieths of a point, which names no cell to anchor a pane to, so such a
        // sheet scrolls through the view's own top-left exactly as a sheet with no pane does.
        var sr = SheetView.FreezePanes ? SheetView.SplitRow : 0;
        var sc = SheetView.FreezePanes ? SheetView.SplitColumn : 0;

        if (sr == 0 && sc == 0)
        {
            SheetView.TopLeftCellAddress = new XLAddress(this, target.RowNumber, target.ColumnNumber,
                fixedRow: false, fixedColumn: false);
            SheetView.PaneTopLeftCellAddress = null;
            return;
        }

        var paneRow = PaneStart(sr, target.RowNumber);
        var paneColumn = PaneStart(sc, target.ColumnNumber);

        // With no split the pane starts at the first row/column; with one, it starts just past the
        // split unless the target already sits below it.
        static int PaneStart(int split, int index)
        {
            if (split <= 0)
                return 1;

            return index <= split ? split + 1 : index;
        }

        SheetView.PaneTopLeftCellAddress = new XLAddress(this, paneRow, paneColumn,
            fixedRow: false, fixedColumn: false);
        SheetView.TopLeftCellAddress = new XLAddress(this, 1, 1, fixedRow: false, fixedColumn: false);
    }

    private XLCalcEngine CalcEngine => Workbook.CalcEngine;

    public XLCellValue Evaluate(string expression, string? formulaAddress = null)
    {
        Point? point = null;
        if (formulaAddress is not null)
        {
            var address = XLAddress.Create(formulaAddress);
            point = new Point(address.RowNumber, address.ColumnNumber);
        }

        expression = LambdaParameterPrefixes.AddToExpression(expression, MeaningOfName);
        return CalcEngine.EvaluateFormula(expression, Workbook, this, point, true).ToCellValue();
    }

    public XLEvaluationResult TryEvaluate(string expression, string? formulaAddress = null)
        => EvaluationPolicy.TryEvaluate(
            (Sheet: this, Expression: expression, Address: formulaAddress),
            static s => s.Sheet.Evaluate(s.Expression, s.Address));

    public void RecalculateAllFormulas()
    {
        Internals.CellsCollection.FormulaSlice.MarkDirty(Area.Full);
        Workbook.CalcEngine.Recalculate(Workbook, SheetId, EvaluationEntryPoint.Recalculation);
    }

    public XLUsedCellEnumerable EnumerateUsedCells() =>
        new(Internals.CellsCollection.ValueSlice, Area.Full);

    private string? _author;

    public string Author
    {
        get => _author ?? Workbook.Author;
        set => _author = value;
    }

    internal void PinInheritedAuthor(string author) => _author ??= author;

    public override string ToString()
    {
        return Name;
    }

    public IXLPictures Pictures { get; private set; }

    public IXLShapes Shapes { get; }

    /// <summary>The drawing ids the load gave pictures and shapes whose id another already had (#859).</summary>
    internal DrawingIdRepairs DrawingIdRepairs { get; } = new();

    public IEnumerable<IXLPictureGroup> PictureGroups =>
        ((IEnumerable<XLPicture>)(XLPictures)Pictures)
        .Where(p => p.GroupInfo is not null)
        .Select(p => p.GroupInfo!.GroupKey)
        .Distinct()
        .Select(key => (IXLPictureGroup)new XLPictureGroupView(this, key));

    public bool IsPasswordProtected => Protection.IsPasswordProtected;

    public bool IsProtected => Protection.IsProtected;

    public IXLPicture Picture(string pictureName)
    {
        return Pictures.Picture(pictureName);
    }

    public IXLPicture AddPicture(Stream stream)
    {
        return Pictures.Add(stream);
    }

    public IXLPicture AddPicture(Stream stream, string name)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        return Pictures.Add(stream, name);
    }

    internal IXLPicture AddPicture(Stream stream, string name, int id)
    {
        return ((XLPictures)Pictures).Add(stream, name, id);
    }

    public IXLPicture AddPicture(Stream stream, XLPictureFormat format)
    {
        return Pictures.Add(stream, format);
    }

    public IXLPicture AddPicture(Stream stream, XLPictureFormat format, string name)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        return Pictures.Add(stream, format, name);
    }

    public IXLPicture AddPicture(string imageFile)
    {
        ArgumentException.ThrowIfNullOrEmpty(imageFile);
        return Pictures.Add(imageFile);
    }

    public IXLPicture AddPicture(string imageFile, string name)
    {
        ArgumentException.ThrowIfNullOrEmpty(imageFile);
        ArgumentException.ThrowIfNullOrEmpty(name);
        return Pictures.Add(imageFile, name);
    }

    public override bool IsEntireRow()
    {
        return true;
    }

    public override bool IsEntireColumn()
    {
        return true;
    }

    internal IXLTable InsertTable(Point origin, IInsertDataReader reader, string? tableName, bool createTable,
        bool addHeadings, bool transpose)
    {
        return _dataInserter.InsertTable(origin, reader, tableName, createTable, addHeadings, transpose);
    }

    internal XLRange InsertData(Point origin, IInsertDataReader reader, bool addHeadings, bool transpose)
    {
        return _dataInserter.InsertData(origin, reader, addHeadings, transpose);
    }

    /// <summary>
    /// Get cell or null if the cell doesn't exist.
    /// </summary>
    internal XLCell? GetCell(Point point)
    {
        return Worksheet.Internals.CellsCollection.GetUsedCell(point);
    }

    public XLRange GetOrCreateRange(in XLRangeParameters xlRangeParameters)
    {
        var rangeKey = new XLRangeKey(XLRangeType.Range, xlRangeParameters.RangeAddress);
        var range = _rangeRepository.GetOrCreate(ref rangeKey);
        if (xlRangeParameters.DefaultStyle != null && range.StyleValue == StyleValue)
            range.InnerStyle = xlRangeParameters.DefaultStyle;

        return (XLRange)range;
    }

    /// <summary>
    /// Get a range row from the shared repository or create a new one.
    /// </summary>
    /// <param name="address">Address of range row.</param>
    /// <param name="defaultStyle">Style to apply. If null, the worksheet's style is applied.</param>
    /// <returns>Range row with the specified address.</returns>
    public XLRangeRow RangeRow(XLRangeAddress address, IXLStyle? defaultStyle = null)
    {
        var rangeKey = new XLRangeKey(XLRangeType.RangeRow, address);
        var rangeRow = (XLRangeRow)_rangeRepository.GetOrCreate(ref rangeKey);

        if (defaultStyle != null && rangeRow.StyleValue == StyleValue)
            rangeRow.InnerStyle = defaultStyle;

        return rangeRow;
    }

    /// <summary>
    /// Get a range column from the shared repository or create a new one.
    /// </summary>
    /// <param name="address">Address of range column.</param>
    /// <param name="defaultStyle">Style to apply. If null, the worksheet's style is applied.</param>
    /// <returns>Range column with the specified address.</returns>
    public XLRangeColumn RangeColumn(XLRangeAddress address, IXLStyle? defaultStyle = null)
    {
        var rangeKey = new XLRangeKey(XLRangeType.RangeColumn, address);
        var rangeColumn = (XLRangeColumn)_rangeRepository.GetOrCreate(ref rangeKey);

        if (defaultStyle != null && rangeColumn.StyleValue == StyleValue)
            rangeColumn.InnerStyle = defaultStyle;

        return rangeColumn;
    }

    protected override void OnRangeAddressChanged(XLRangeAddress oldAddress, XLRangeAddress newAddress)
    {
        // Worksheets represent the entire sheet and don't need to respond to range address changes.
    }

    public void RelocateRange(XLRangeType rangeType, XLRangeAddress oldAddress, XLRangeAddress newAddress)
    {
        if (_rangeRepository == null)
            return;

        var oldKey = new XLRangeKey(rangeType, oldAddress);
        var newKey = new XLRangeKey(rangeType, newAddress);
        var range = _rangeRepository.Replace(ref oldKey, ref newKey);

        foreach (var rangeIndex in _rangeIndices)
        {
            if (!rangeIndex.MatchesType(rangeType))
                continue;

            if (rangeIndex.Remove(oldAddress) &&
                newAddress.IsValid &&
                range != null)
            {
                rangeIndex.Add(range);
            }
        }
    }

    internal void DeleteColumn(int columnNumber)
    {
        Internals.ColumnsCollection.DeleteLine(columnNumber);
    }

    internal void DeleteRow(int rowNumber)
    {
        Internals.RowsCollection.DeleteLine(rowNumber);
    }

    internal void DeleteRange(XLRangeAddress rangeAddress)
    {
        var rangeKey = new XLRangeKey(XLRangeType.Range, rangeAddress);
        _rangeRepository.Remove(ref rangeKey);
    }

    /// <summary>
    /// Get the actual style for a point in the sheet.
    /// </summary>
    internal XLStyleValue GetStyleValue(Point point)
    {
        var styleValue = Internals.CellsCollection.StyleSlice[point];
        if (styleValue is not null)
            return styleValue;

        return GetInheritedStyleValue(point.Row, point.Column);
    }

    /// <summary>
    /// Compute the style a cell at (<paramref name="row"/>, <paramref name="column"/>) would
    /// inherit from its row, column, and the worksheet — without consulting the StyleSlice.
    /// </summary>
    /// <remarks>
    /// As in Excel, a formatted row gives its style to each of its cells that has no record, ahead of
    /// the column (#958). That is also what Excel shows for such a cell once the sheet is saved, as
    /// the save writes no record for it. Creating or styling a row or a column gives the cells where
    /// it meets styled columns or formatted rows a record (#1030), so only a file can leave one out.
    /// </remarks>
    internal XLStyleValue GetInheritedStyleValue(int row, int column)
    {
        if (Internals.RowsCollection.TryGetValue(row, out var r) && r.IsFormatted)
            return r.StyleValue;

        return Internals.ColumnsCollection.TryGetValue(column, out var c)
            ? c.StyleValue
            : StyleValue;
    }

    // Cache for auto-formatted date/time styles to avoid repeated slice access + key computation.
    // Key is the source style, value is the derived style with the appropriate number format.
    private XLStyleValue? _cachedDateOnlySourceStyle;
    private XLStyleValue? _cachedDateOnlyResultStyle;
    private XLStyleValue? _cachedDateTimeSourceStyle;
    private XLStyleValue? _cachedDateTimeResultStyle;
    private XLStyleValue? _cachedTimeSpanSourceStyle;
    private XLStyleValue? _cachedTimeSpanResultStyle;

    /// <inheritdoc />
    public void SetCellValue(int row, int column, XLCellValue value)
    {
        var point = new Point(row, column);
        XLArrayFormulaPartGuard.EnsureNotPart(this, point);

        // Apply style changes for date/time/text values (number format, quote prefix, wrap text).
        var modifiedStyle = GetStyleForValue(value, point);
        if (modifiedStyle is not null)
            Internals.CellsCollection.StyleSlice.Set(row, column, modifiedStyle);

        // Strip leading quote prefix from text values (same as XLCell.SetValueAndStyle).
        if (value.Type == XLDataType.Text)
        {
            var text = value.GetText();
            if (text.Length > 0 && text[0] == '\'')
            {
                value = text[1..];
            }
        }

        Internals.CellsCollection.ValueSlice.SetCellValue(point, value.ZeroIfSubnormal());

        // Written to the slice directly, so the calc engine is told here, as XLCell.Value tells it:
        // every formula that reads the cell is marked dirty (#504).
        Workbook.CalcEngine.MarkDirty(this, point);
    }

    /// <summary>
    /// The read twin of <see cref="SetCellValue"/>: the value <c>Cell(row, column).Value</c> gives,
    /// without minting an <see cref="XLCell"/> wrapper (#842). A formula that needs recalculation is
    /// evaluated first, exactly as <see cref="XLCell.Value"/> does.
    /// </summary>
    /// <exception cref="ArgumentOutOfRangeException">The coordinates are outside the sheet.</exception>
#pragma warning disable S4136 // Kept beside SetCellValue, its write twin, rather than grouped with the other GetCellValue overload
    internal XLCellValue GetCellValue(int row, int column)
    {
        ValidateCellCoordinates(row, column);
        var point = new Point(row, column);
        EvaluateIfDirty(point);
        return Internals.CellsCollection.ValueSlice.GetCellValue(point);
    }
#pragma warning restore S4136

    /// <summary>
    /// Evaluates the formula of the cell at <paramref name="point"/> if it has one and it needs
    /// recalculation. The one copy of that rule, shared by <see cref="XLCell.Value"/> and the
    /// wrapper-free reads (#842).
    /// </summary>
    internal void EvaluateIfDirty(Point point)
    {
        var engine = Workbook.CalcEngine;
        engine.SettleSpills();
        var formula = Internals.CellsCollection.FormulaSlice.Get(point);
        if (formula is null)
            engine.EvaluateFailedSpillOwner(this, point);
        else if (formula.IsDirty())
            engine.TryEvaluateSingleCell(formula, point, this);
    }

    private static void ValidateCellCoordinates(int row, int column)
    {
        if (row is <= 0 or > XLHelper.MaxRowNumber)
            throw new ArgumentOutOfRangeException(nameof(row), $"Row number must be between 1 and {XLHelper.MaxRowNumber}");

        if (column is <= 0 or > XLHelper.MaxColumnNumber)
            throw new ArgumentOutOfRangeException(nameof(column), $"Column number must be between 1 and {XLHelper.MaxColumnNumber}");
    }

    /// <summary>
    /// The read twin of <see cref="XLCell.TryGetValue{T}"/> without the wrapper: converts the value at
    /// (<paramref name="row"/>, <paramref name="column"/>) to <typeparamref name="T"/>. Returns false when
    /// the value cannot be converted, or when the cell's formula cannot be evaluated.
    /// </summary>
    internal bool TryGetCellValue<T>(int row, int column, out T value)
    {
        // Checked before the try, so a bad coordinate never depends on the policy filter to escape.
        ValidateCellCoordinates(row, column);

        XLCellValue currentValue;
        try
        {
            currentValue = GetCellValue(row, column);
        }
        catch (Exception ex) when (EvaluationPolicy.For(EvaluationEntryPoint.TolerantRead, ex) == EvaluationOutcome.NoValue)
        {
            value = default!;
            return false;
        }

        return XLCellValueConverter.TryConvert(currentValue, Workbook.Use1904DateSystem, out value);
    }

    /// <inheritdoc />
    public T GetValue<T>(int row, int column) => GetCellValue<T>(row, column);

    /// <summary>
    /// The read twin of <see cref="XLCell.GetValue{T}"/> without the wrapper.
    /// </summary>
    /// <exception cref="InvalidCastException">The value cannot be converted to <typeparamref name="T"/>.</exception>
    internal T GetCellValue<T>(int row, int column)
    {
        if (TryGetCellValue(row, column, out T result))
            return result;

        throw new InvalidCastException(
            $"Cannot convert {new XLAddress(this, row, column, false, false).ToStringRelative(true)}'s value to " + typeof(T));
    }

    /// <summary>
    /// Get a style that should be used for a <paramref name="value"/>,
    /// if the value is set to the <paramref name="point"/>.
    /// </summary>
    /// <exception cref="ArgumentOutOfRangeException"></exception>
    internal XLStyleValue? GetStyleForValue(XLCellValue value, Point point)
    {
        // Because StyleValue property retrieves value from a slice, access it only if necessary.
        // This happens during every cell of modification and thus is performance-critical.
        switch (value.Type)
        {
            case XLDataType.DateTime:
                return GetStyleForDateTime(value, point);
            case XLDataType.TimeSpan:
                return GetStyleForTimeSpan(point);
            case XLDataType.Text:
                return GetStyleForText(value, point);
            case XLDataType.Blank:
            case XLDataType.Boolean:
            case XLDataType.Number:
            case XLDataType.Error:
                break;
            default:
                throw new ArgumentOutOfRangeException(nameof(value), value.Type, "Unexpected data type.");
        }

        return null;
    }

    private XLStyleValue? GetStyleForDateTime(XLCellValue value, Point point)
    {
        var onlyDatePart = value.GetUnifiedNumber() % 1 == 0;
        var styleValue = GetStyleValue(point);
        if (!XLValueStyleRules.HasGeneralNumberFormat(styleValue))
            return null;

        if (onlyDatePart)
        {
            if (ReferenceEquals(styleValue, _cachedDateOnlySourceStyle))
                return _cachedDateOnlyResultStyle;

            var result = XLValueStyleRules.WithDateTimeFormat(styleValue, onlyDatePart: true);
            _cachedDateOnlySourceStyle = styleValue;
            _cachedDateOnlyResultStyle = result;
            return result;
        }
        else
        {
            if (ReferenceEquals(styleValue, _cachedDateTimeSourceStyle))
                return _cachedDateTimeResultStyle;

            var result = XLValueStyleRules.WithDateTimeFormat(styleValue, onlyDatePart: false);
            _cachedDateTimeSourceStyle = styleValue;
            _cachedDateTimeResultStyle = result;
            return result;
        }
    }

    private XLStyleValue? GetStyleForTimeSpan(Point point)
    {
        var styleValue = GetStyleValue(point);
        if (!XLValueStyleRules.HasGeneralNumberFormat(styleValue))
            return null;

        if (ReferenceEquals(styleValue, _cachedTimeSpanSourceStyle))
            return _cachedTimeSpanResultStyle;

        var result = XLValueStyleRules.WithDurationFormat(styleValue);
        _cachedTimeSpanSourceStyle = styleValue;
        _cachedTimeSpanResultStyle = result;
        return result;
    }

    private XLStyleValue? GetStyleForText(XLCellValue value, Point point)
    {
        var text = value.GetText();

        // Reading the style out of the slice is the expensive part, so skip it entirely for the
        // overwhelmingly common text value that needs no adjustment at all.
        if ((text.Length == 0 || text[0] != '\'') &&
            text.AsSpan().IndexOfAny('\n', '\r') < 0)
        {
            return null;
        }

        return XLValueStyleRules.AdjustForText(GetStyleValue(point), text);
    }
}
