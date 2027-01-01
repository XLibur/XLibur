using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using XLibur.Excel.CalcEngine;
using XLibur.Excel.CalcEngine.Exceptions;
using XLibur.Excel.ConditionalFormats;
using XLibur.Excel.Coordinates;
using XLibur.Excel.Tables;
using XLibur.Extensions;

namespace XLibur.Excel;

internal abstract class XLRangeBase : XLStyleHolderBase, IXLRangeBase, IXLStylized
{
    #region Fields

    private XLSortElements? _sortRows;
    private XLSortElements? _sortColumns;

    #endregion Fields

    protected IXLStyle GetStyle()
    {
        return Style;
    }

    #region Constructor

    protected XLRangeBase(XLStyleValue styleValue)
        : base(styleValue)
    {
    }

    #endregion Constructor

    protected virtual void OnRangeAddressChanged(XLRangeAddress oldAddress, XLRangeAddress newAddress)
    {
        Worksheet.RelocateRange(RangeType, oldAddress, newAddress);
    }

    #region Public properties

    public abstract XLRangeAddress RangeAddress { get; protected set; }

    public virtual XLWorksheet Worksheet => RangeAddress.Sheet!;

    internal Area SheetRange => !RangeAddress.IsValid
        ? throw new InvalidOperationException("Range address is invalid.")
        : Area.FromRangeAddress(RangeAddress);

    /// <summary>
    /// The same normalised rectangle as <see cref="SheetRange"/>, but tolerant of a <c>#REF!</c>
    /// address. A range swallowed whole by a delete keeps <see cref="XLWorksheet.InvalidAddress"/>
    /// (row 0, column 0) in both corners - see <c>XLRangeShiftHelper</c> - which normalises to
    /// itself, so the members below go on producing whatever they produced for a destroyed range
    /// before normalisation was introduced. <see cref="SheetRange"/>'s guard is the right answer
    /// for a consumer that needs real geometry; it is the wrong answer for a plain count or a
    /// relative lookup, several of which run on stored ranges during save and copy.
    /// </summary>
    internal Area SheetRangeUnchecked => Area.FromRangeAddress(RangeAddress);

    public IXLDataValidation CreateDataValidation()
    {
        var newRange = AsRange();
        var dataValidation = new XLDataValidation(newRange);
        Worksheet.DataValidations.Add(dataValidation);
        return dataValidation;
    }

    public IXLDataValidation? GetDataValidation()
    {
        Worksheet.DataValidations.TryGet(RangeAddress, out var existingDataValidation);
        return existingDataValidation;
    }

    #region IXLRangeBase Members


    IXLWorksheet IXLRangeBase.Worksheet => RangeAddress.Sheet!;

    // Write-only properties: intentional design for setting values across a range
#pragma warning disable S2376
    public string FormulaA1
    {
        set
        {
            XLArrayFormulaPartGuard.RemoveWholeArrays([this]);
            Cells().ForEach(c =>
            {
                c.FormulaA1 = value;
                c.FormulaReference = RangeAddress;
            });
        }
    }

    public string FormulaArrayA1
    {
        set
        {
            var range = Area.FromRangeAddress(RangeAddress);
            if (Worksheet.MergedRanges.Any(mr => mr.Intersects(this)))
                throw new InvalidOperationException("Can't create array function over a merged range.");

            if (Worksheet.Tables.Any<XLTable>(t => t.Intersects(this)))
                throw new InvalidOperationException("Can't create array function over a table.");

            if (Cells(false).Any<XLCell>(c => c.HasArrayFormula && !RangeAddress.ContainsWhole(c.FormulaReference!)))
                throw new InvalidOperationException(
                    "Can't create array function that partially covers another array function.");

            SetArrayFormula(value, range);
        }
    }

    /// <summary>
    /// Sets the array formula without the checks of <see cref="FormulaArrayA1"/>. A file can have one where
    /// they refuse it, such as in the totals row of a table.
    /// </summary>
    internal void SetArrayFormula(string value, Area range)
    {
        var formula = value.TrimFormulaEqual();
        var fixedFunctionsFormula =
            FormulaText.AddFuturePrefixes(formula, Worksheet.Name, SheetRange.FirstPoint, Worksheet.DefinedNameTest);
        var arrayFormula = XLCellFormula.Array(fixedFunctionsFormula, range, false);

        var formulaSlice = Worksheet.Internals.CellsCollection.FormulaSlice;
        formulaSlice.SetArray(range, arrayFormula);

        // If formula evaluates to a text, it is stored directly in a worksheet, not in SST. Thus
        // when the switch to formula happens, disable shared string and enable when formula is removed.
        var valueSlice = Worksheet.Internals.CellsCollection.ValueSlice;
        for (var row = range.TopRow; row <= range.BottomRow; ++row)
        {
            for (var col = range.LeftColumn; col <= range.RightColumn; ++col)
            {
                valueSlice.SetShareString(new Point(row, col), false);
            }
        }

        // Formula is shared across all cells, so it's enough to invalidate master cell
        var masterCell = FirstCell();
        masterCell.InvalidateFormula();

        // The formula is set in the slice, not through the setters of its cells, so the formulas that
        // read the cells are marked dirty here (#1563).
        Worksheet.Workbook.CalcEngine.OnCellsWritten(Worksheet, range);
    }

    public string FormulaR1C1
    {
        set
        {
            XLArrayFormulaPartGuard.RemoveWholeArrays([this]);
            Cells().ForEach(c =>
            {
                c.FormulaR1C1 = value;
                c.FormulaReference = RangeAddress;
            });
        }
    }

    public bool ShareString
    {
        set { Cells().ForEach(c => c.ShareString = value); }
    }

    public XLCellValue Value
    {
        set => SetValue(value);
    }
#pragma warning restore S2376

    #endregion IXLRangeBase Members

    #region IXLStylized Members

    public override IXLRanges RangesUsed
    {
        get
        {
            var retVal = new XLRanges { AsRange() };
            return retVal;
        }
    }

    protected override IEnumerable<XLStylizedBase> Children
    {
        get
        {
            foreach (var cell in Cells().OfType<XLCell>())
                yield return cell;
        }
    }

    /// <summary>
    /// <see cref="Children"/> for a range is <c>Cells()</c>, which yields every point in the
    /// rectangle — used or not — so the style slice can be written point by point instead.
    /// </summary>
    private protected override bool TryApplyToCellStyles(Func<XLStyleValue, XLStyleValue> transform)
    {
        if (!RangeAddress.IsValid)
            return false;

        ApplyToCellStyles(Worksheet, EnumeratePoints(SheetRange), transform);
        return true;
    }

    private static IEnumerable<Point> EnumeratePoints(Area range)
    {
        var firstPoint = range.FirstPoint;
        var lastPoint = range.LastPoint;

        for (var row = firstPoint.Row; row <= lastPoint.Row; row++)
        {
            for (var column = firstPoint.Column; column <= lastPoint.Column; column++)
                yield return new Point(row, column);
        }
    }

    #endregion IXLStylized Members

    #endregion Public properties

    #region IXLRangeBase Members

    IXLCells IXLRangeBase.Cells(string cells) => Cells(cells);

    IXLCells IXLRangeBase.Cells(bool usedCellsOnly) => Cells(usedCellsOnly);

    IXLCells IXLRangeBase.Cells(bool usedCellsOnly, XLCellsUsedOptions options) => Cells(usedCellsOnly, options);

    IXLCells IXLRangeBase.CellsUsed() => CellsUsed();

    IXLCell IXLRangeBase.FirstCell()
    {
        return FirstCell();
    }

    IXLCell IXLRangeBase.LastCell()
    {
        return LastCell();
    }

    IXLCell? IXLRangeBase.FirstCellUsed()
    {
        return FirstCellUsed(XLCellsUsedOptions.AllContents);
    }

    IXLCell? IXLRangeBase.FirstCellUsed(XLCellsUsedOptions options)
    {
        return FirstCellUsed(options);
    }

    IXLCell? IXLRangeBase.FirstCellUsed(Func<IXLCell, bool> predicate)
    {
        return FirstCellUsed(predicate);
    }

    IXLCell? IXLRangeBase.FirstCellUsed(XLCellsUsedOptions options, Func<IXLCell, bool> predicate)
    {
        return FirstCellUsed(options, predicate);
    }

    IXLCell? IXLRangeBase.LastCellUsed()
    {
        return LastCellUsed(XLCellsUsedOptions.AllContents);
    }

    IXLCell? IXLRangeBase.LastCellUsed(XLCellsUsedOptions options)
    {
        return LastCellUsed(options);
    }

    IXLCell? IXLRangeBase.LastCellUsed(Func<IXLCell, bool> predicate)
    {
        return LastCellUsed(predicate);
    }

    IXLCell? IXLRangeBase.LastCellUsed(XLCellsUsedOptions options, Func<IXLCell, bool> predicate)
    {
        return LastCellUsed(options, predicate);
    }

    public virtual IXLCells Cells()
    {
        return Cells(false);
    }

    public virtual XLCells Cells(bool usedCellsOnly)
    {
        return Cells(usedCellsOnly, XLCellsUsedOptions.AllContents);
    }

    public XLCells Cells(bool usedCellsOnly, XLCellsUsedOptions options)
    {
        var cells = new XLCells(usedCellsOnly, options) { RangeAddress };
        return cells;
    }

    public virtual XLCells Cells(string cells)
    {
        return Ranges(cells).Cells();
    }

    public IXLCells Cells(Func<IXLCell, bool> predicate)
    {
        var cells = new XLCells(false, XLCellsUsedOptions.AllContents, predicate) { RangeAddress };
        return cells;
    }

    public XLCells CellsUsed()
    {
        return Cells(true);
    }

    public IXLRange Merge()
    {
        return Merge(true);
    }

    public IXLRange Merge(bool checkIntersect)
    {
        if (RangeAddress.FirstAddress.Equals(RangeAddress.LastAddress))
            return Worksheet.Range(RangeAddress);

        var asRange = AsRange();

        if (checkIntersect)
        {
            XLArrayFormulaPartGuard.EnsureNoArray(this);

            Worksheet.Internals.MergedRanges
                .GetIntersectedRanges(RangeAddress).ToList()
                .ForEach(r => Worksheet.Internals.MergedRanges.Remove(r));

            var firstCell = FirstCell();
            var firstCellStyleKey = ((XLStyle)firstCell.Style).Key;
            var firstCellStyle = firstCell.Style;
            var defaultStyleKey = XLStyle.Default.Key;
            var cellsUsed = CellsUsed(XLCellsUsedOptions.All & ~XLCellsUsedOptions.MergedRanges,
                    c => !c.Equals(firstCell))
                .ToList();

            cellsUsed.ForEach(c => c.Clear(XLClearOptions.All
                                           & ~XLClearOptions.MergedRanges
                                           & ~XLClearOptions.NormalFormats));

            // If the first cell has a non-default value for a style property, apply it to the
            // whole merged range; otherwise propagate the first cell's value to every used cell.
            void ApplyStyleProp<T>(bool nonDefault, T value, Action<IXLStyle, T> set)
            {
                if (nonDefault)
                    set(asRange.Style, value);
                else
                    cellsUsed.ForEach(c => set(c.Style, value));
            }

            ApplyStyleProp(firstCellStyleKey.Alignment != defaultStyleKey.Alignment, firstCellStyle.Alignment,
                (s, v) => s.Alignment = v);
            ApplyStyleProp(firstCellStyleKey.Fill != defaultStyleKey.Fill, firstCellStyle.Fill, (s, v) => s.Fill = v);
            ApplyStyleProp(firstCellStyleKey.Font != defaultStyleKey.Font, firstCellStyle.Font, (s, v) => s.Font = v);
            ApplyStyleProp(firstCellStyleKey.IncludeQuotePrefix != defaultStyleKey.IncludeQuotePrefix,
                firstCellStyle.IncludeQuotePrefix, (s, v) => s.IncludeQuotePrefix = v);
            ApplyStyleProp(firstCellStyleKey.NumberFormat != defaultStyleKey.NumberFormat, firstCellStyle.NumberFormat,
                (s, v) => s.NumberFormat = v);
            ApplyStyleProp(firstCellStyleKey.Protection != defaultStyleKey.Protection, firstCellStyle.Protection,
                (s, v) => s.Protection = v);

            if (cellsUsed.Any(c => ((XLStyle)c.Style).Key.Border != defaultStyleKey.Border))
                asRange.Style.Border.SetInsideBorder(XLBorderStyleValues.None);
        }

        Worksheet.Internals.MergedRanges.Add(asRange);
        return asRange;
    }

    public IXLRange Unmerge()
    {
        var tAddress = RangeAddress.ToString();
        var asRange = AsRange();
        if (Worksheet.Internals.MergedRanges.Select(m => m.RangeAddress.ToString())
            .Any(mAddress => mAddress == tAddress))
            Worksheet.Internals.MergedRanges.Remove(asRange);

        return asRange;
    }

    public IXLRangeBase Clear(XLClearOptions clearOptions = XLClearOptions.All)
    {
        if (clearOptions.HasFlag(XLClearOptions.Contents))
            XLArrayFormulaPartGuard.RemoveWholeArrays([this]);

        var cellClearOptions = clearOptions
                               & ~XLClearOptions.ConditionalFormats
                               & ~XLClearOptions.DataValidation
                               & ~XLClearOptions.MergedRanges
                               & ~XLClearOptions.Sparklines;
        var cellUsedOptions = cellClearOptions.ToCellsUsedOptions();
        IEnumerable<IXLCell> cells = CellsUsed(cellUsedOptions);

        // A cleared dynamic array empties its spilled cells, which then are not used cells any more.
        if (Worksheet.Internals.CellsCollection.FormulaSlice.MayHoldDynamicArray)
            cells = cells.ToList();

        foreach (var cell in cells)
        {
            // We'll clear the conditional formatting, data validations, sparklines
            // and merged ranges later down.
            ((XLCell)cell).Clear(cellClearOptions, true);
        }

        if (clearOptions.HasFlag(XLClearOptions.ConditionalFormats))
            RemoveConditionalFormatting();

        // Adding a rule over the range and deleting it again is not the same as Delete(range): going
        // through Add is what splits an overlapping rule so that only the cleared cells lose their
        // validation. With nothing overlapping it is a pure round trip, so skip it — that round trip
        // was the whole cost of CopyTo on a large sheet (#271).
        if (clearOptions.HasFlag(XLClearOptions.DataValidation) &&
            Worksheet.DataValidations.AnyInRange(RangeAddress))
        {
            var validation = CreateDataValidation();
            Worksheet.DataValidations.Delete(validation);
        }

        if (clearOptions.HasFlag(XLClearOptions.MergedRanges))
            ClearMerged();

        if (clearOptions.HasFlag(XLClearOptions.Sparklines))
            RemoveSparklines();

        if (clearOptions == XLClearOptions.All)
        {
            Worksheet.Internals.CellsCollection.Clear(Area.FromRangeAddress(RangeAddress));
        }

        return this;
    }

    public IXLRangeBase Relative(IXLRangeBase sourceBaseRange, IXLRangeBase targetBaseRange)
    {
        var xlSourceBaseRangeAddress = sourceBaseRange.RangeAddress;
        var xlTargetBaseRangeAddress = targetBaseRange.RangeAddress;
        var xlRangeAddress = RangeAddress.Relative(in xlSourceBaseRangeAddress, in xlTargetBaseRangeAddress);

        return ((XLRangeBase)targetBaseRange).Range(in xlRangeAddress);
    }

    internal void RemoveConditionalFormatting()
        => XLRangeConditionalFormatHelper.RemoveConditionalFormatting(this);

    internal void RemoveSparklines()
    {
        Worksheet.SparklineGroups.GetSparklines(this).ToList()
            .ForEach(sl => Worksheet.SparklineGroups.Remove(sl.Location));
    }

    public void DeleteComments()
    {
        Cells().DeleteComments();
    }

    public bool Contains(string rangeAddress)
    {
        ArgumentException.ThrowIfNullOrEmpty(rangeAddress);
        var addressToUse = rangeAddress.Contains('!')
            ? rangeAddress[(rangeAddress.IndexOf('!') + 1)..]
            : rangeAddress;

        XLAddress firstAddress;
        XLAddress lastAddress;
        if (addressToUse.Contains(':'))
        {
            var arrRange = addressToUse.Split(':');
            firstAddress = XLAddress.Create(Worksheet, arrRange[0]);
            lastAddress = XLAddress.Create(Worksheet, arrRange[1]);
        }
        else
        {
            firstAddress = XLAddress.Create(Worksheet, addressToUse);
            lastAddress = XLAddress.Create(Worksheet, addressToUse);
        }

        return Contains(firstAddress, lastAddress);
    }

    public bool Contains(IXLRangeBase range)
    {
        return Contains(range.RangeAddress.FirstAddress, range.RangeAddress.LastAddress);
    }

    public bool Contains(IXLCell cell)
    {
        return Contains(cell.Address);
    }

    public bool Contains(XLAddress first, XLAddress last)
    {
        return Contains(first) && Contains(last);
    }

    public bool Contains(XLAddress address)
    {
        return RangeAddress.Contains(in address);
    }

    public bool Intersects(string rangeAddress)
    {
        ArgumentException.ThrowIfNullOrEmpty(rangeAddress);
        return Intersects(Worksheet.Range(rangeAddress)!);
    }

    public bool Intersects(IXLRangeBase range)
    {
        if (!range.RangeAddress.IsValid || !RangeAddress.IsValid)
            return false;
        var ma = range.RangeAddress;
        var ra = RangeAddress;
        return ra.Intersects(ma);
    }

    IXLRange IXLRangeBase.AsRange()
    {
        return AsRange();
    }

    public virtual XLRange AsRange()
    {
        return Worksheet.Range(RangeAddress);
    }

    public IXLRange AddToNamed(string name)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        return AddToNamed(name, XLScope.Workbook);
    }

    public IXLRange AddToNamed(string name, XLScope scope)
    {
        return AddToNamed(name, scope, null);
    }

    public IXLRange AddToNamed(string name, XLScope scope, string? comment)
    {
        var definedNames = scope == XLScope.Workbook
            ? Worksheet.Workbook.DefinedNamesInternal
            : Worksheet.DefinedNames;

        if (definedNames.TryGetScopedValue(name, out var definedName))
            definedName.Add(RangeAddress.ToStringFixed(XLReferenceStyle.A1, true));
        else
            definedNames.Add(name, RangeAddress.ToStringFixed(XLReferenceStyle.A1, true), comment);

        return AsRange();
    }

    public IXLRangeBase SetValue(XLCellValue value)
    {
        XLArrayFormulaPartGuard.RemoveWholeArrays([this]);
        Cells().ForEach(c => c.SetValue(value));
        return this;
    }

    public bool IsMerged()
    {
        return Cells().Any(c => c.IsMerged());
    }

    public virtual bool IsEmpty()
    {
        return !CellsUsed().Any<XLCell>() || CellsUsed().Any<XLCell>(c => c.IsEmpty());
    }

    public virtual bool IsEmpty(XLCellsUsedOptions options)
    {
        return CellsUsed(options).All(cell => cell.IsEmpty(options));
    }

    public virtual bool IsEntireRow()
    {
        return RangeAddress.IsEntireRow();
    }

    public virtual bool IsEntireColumn()
    {
        return RangeAddress.IsEntireColumn();
    }

    public bool IsEntireSheet()
    {
        return RangeAddress.IsEntireSheet();
    }

    #endregion IXLRangeBase Members

    public IXLCells Search(string searchText, CompareOptions compareOptions = CompareOptions.Ordinal,
        bool searchFormulae = false)
    {
        ArgumentNullException.ThrowIfNull(searchText);
        var culture = CultureInfo.CurrentCulture;
        return CellsUsed(XLCellsUsedOptions.AllContents, c =>
        {
            try
            {
                if (searchFormulae)
                    return c.HasFormula
                           && culture.CompareInfo.IndexOf(c.FormulaA1, searchText, compareOptions) >= 0
                           || culture.CompareInfo.IndexOf(c.Value.ToString(CultureInfo.CurrentCulture), searchText,
                               compareOptions) >= 0;
                return culture.CompareInfo.IndexOf(c.Value.ToString(CultureInfo.CurrentCulture), searchText,
                    compareOptions) >= 0;
            }
            catch (Exception ex) when (EvaluationPolicy.For(EvaluationEntryPoint.TolerantRead, ex) == EvaluationOutcome.NoValue)
            {
                // A cell whose formula cannot be evaluated has no value to match.
                return false;
            }
        });
    }

    internal XLCell FirstCell()
    {
        return Cell(1, 1);
    }

    internal XLCell LastCell()
    {
        return Cell(RowCount(), ColumnCount());
    }

    internal XLCell? FirstCellUsed()
    {
        return FirstCellUsed(XLCellsUsedOptions.AllContents, predicate: null);
    }

    internal XLCell? FirstCellUsed(Func<IXLCell, bool> predicate)
    {
        return FirstCellUsed(XLCellsUsedOptions.AllContents, predicate);
    }

    internal XLCell? FirstCellUsed(XLCellsUsedOptions options, Func<IXLCell, bool>? predicate = null)
        => XLRangeCellsHelper.FirstCellUsed(this, options, predicate);

    internal XLCell? LastCellUsed()
    {
        return LastCellUsed(XLCellsUsedOptions.AllContents, predicate: null);
    }

    internal XLCell? LastCellUsed(Func<IXLCell, bool> predicate)
    {
        return LastCellUsed(XLCellsUsedOptions.AllContents, predicate);
    }

    internal XLCell? LastCellUsed(XLCellsUsedOptions options, Func<IXLCell, bool>? predicate = null)
        => XLRangeCellsHelper.LastCellUsed(this, options, predicate);

    public XLCell Cell(int row, int column)
    {
        return Cell(new XLAddress(Worksheet, row, column, false, false));
    }

    public virtual XLCell? Cell(string cellAddressInRange)
    {
        if (XLHelper.IsValidA1Address(cellAddressInRange))
            return Cell(XLAddress.Create(Worksheet, cellAddressInRange));

        if (Worksheet.DefinedNames.TryGetValue(cellAddressInRange, out var definedName))
            return definedName.Ranges.First().FirstCell().CastTo<XLCell>();

        return null;
    }

    public XLCell Cell(int row, string column)
    {
        return Cell(new XLAddress(Worksheet, row, column, false, false));
    }

    public XLCell Cell(IXLAddress cellAddressInRange)
    {
        return Cell(cellAddressInRange.RowNumber, cellAddressInRange.ColumnNumber);
    }

    public XLCell Cell(in XLAddress cellAddressInRange)
    {
        // Offsets are relative to the top-left of this range's rectangle. Anchoring on
        // RangeAddress.FirstAddress instead would disagree with RowCount()/ColumnCount(), which
        // measure the rectangle: on "B5:E2" that corner is row 5, so LastCell() - Cell(RowCount(),
        // ColumnCount()) - would land on row 8, outside the range entirely.
        var sheetRange = SheetRangeUnchecked;
        var absRow = cellAddressInRange.RowNumber + sheetRange.TopRow - 1;
        var absColumn = cellAddressInRange.ColumnNumber + sheetRange.LeftColumn - 1;

        if (absRow is <= 0 or > XLHelper.MaxRowNumber)
        {
            throw new ArgumentOutOfRangeException(
                nameof(cellAddressInRange),
                $"Row number must be between 1 and {XLHelper.MaxRowNumber}"
            );
        }

        if (absColumn is <= 0 or > XLHelper.MaxColumnNumber)
        {
            throw new ArgumentOutOfRangeException(
                nameof(cellAddressInRange),
                $"Column number must be between 1 and {XLHelper.MaxColumnNumber}"
            );
        }

        var cell = Worksheet.Internals.CellsCollection.GetCell(new Point(absRow, absColumn));
        return cell;
    }

    public int RowCount()
    {
        return SheetRangeUnchecked.Height;
    }

    public int RowCount(XLCellsUsedOptions cellsUsedOptions)
    {
        var lcu = LastCellUsed(cellsUsedOptions);
        if (lcu == null) return 0;

        var fcu = FirstCellUsed(cellsUsedOptions);
        if (fcu == null) return 0;

        return lcu.Address.RowNumber - fcu.Address.RowNumber + 1;
    }

    public int RowNumber()
    {
        return RangeAddress.FirstAddress.RowNumber;
    }

    public int ColumnCount()
    {
        return SheetRangeUnchecked.Width;
    }

    public int ColumnCount(XLCellsUsedOptions cellsUsedOptions)
    {
        var lcu = LastCellUsed(cellsUsedOptions);
        if (lcu == null) return 0;

        var fcu = FirstCellUsed(cellsUsedOptions);
        if (fcu == null) return 0;

        return lcu.Address.ColumnNumber - fcu.Address.ColumnNumber + 1;
    }

    public int ColumnNumber()
    {
        return RangeAddress.FirstAddress.ColumnNumber;
    }

    public string ColumnLetter()
    {
        return RangeAddress.FirstAddress.ColumnLetter;
    }

    internal abstract void WorksheetRangeShiftedColumns(XLRange range, int columnsShifted);

    internal abstract void WorksheetRangeShiftedRows(XLRange range, int rowsShifted);

    public abstract XLRangeType RangeType { get; }

    public virtual XLRange? Range(string rangeAddressStr)
    {
        var rangeAddress = new XLRangeAddress(Worksheet, rangeAddressStr);
        return Range(rangeAddress);
    }

    public XLRange Range(IXLCell firstCell, IXLCell lastCell)
    {
        var newFirstCellAddress = firstCell.Address;
        var newLastCellAddress = lastCell.Address;

        return GetRange(newFirstCellAddress, newLastCellAddress);
    }

    public XLRange Range(string firstCellAddress, string lastCellAddress)
    {
        var rangeAddress = new XLRangeAddress(XLAddress.Create(Worksheet, firstCellAddress),
            XLAddress.Create(Worksheet, lastCellAddress));
        return Range(rangeAddress);
    }

    public XLRange Range(int firstCellRow, int firstCellColumn, int lastCellRow, int lastCellColumn)
    {
        // Offsets are relative to the top-left of this range's rectangle, not to
        // RangeAddress.FirstAddress: that corner is only the top-left when the address happens
        // to be normalised, and this spec's whole point is that a range need not be.
        var sheetRange = SheetRangeUnchecked;
        var rangeAddress = new XLRangeAddress
        (
            new XLAddress
            (
                Worksheet,
                firstCellRow + sheetRange.TopRow - 1,
                firstCellColumn + sheetRange.LeftColumn - 1,
                fixedRow: false,
                fixedColumn: false
            ),
            new XLAddress
            (
                Worksheet,
                lastCellRow + sheetRange.TopRow - 1,
                lastCellColumn + sheetRange.LeftColumn - 1,
                fixedRow: false,
                fixedColumn: false
            )
        );
        return Range(rangeAddress);
    }

    public XLRange Range(IXLAddress firstCellAddress, IXLAddress lastCellAddress)
    {
        var rangeAddress = new XLRangeAddress((XLAddress)firstCellAddress, (XLAddress)lastCellAddress);
        return Range(rangeAddress);
    }

    public XLRange Range(IXLRangeAddress rangeAddress)
    {
        var xlRangeAddress = (XLRangeAddress)rangeAddress;
        return Range(in xlRangeAddress);
    }

    internal XLRange Range(in XLRangeAddress rangeAddress)
    {
        var ws = rangeAddress.FirstAddress.Sheet ??
                 rangeAddress.LastAddress.Sheet ??
                 Worksheet;

        var newFirstCellAddress = new XLAddress(ws,
            rangeAddress.FirstAddress.RowNumber,
            rangeAddress.FirstAddress.ColumnNumber,
            rangeAddress.FirstAddress.FixedRow,
            rangeAddress.FirstAddress.FixedColumn);

        var newLastCellAddress = new XLAddress(ws,
            rangeAddress.LastAddress.RowNumber,
            rangeAddress.LastAddress.ColumnNumber,
            rangeAddress.LastAddress.FixedRow,
            rangeAddress.LastAddress.FixedColumn);

        return GetRange(newFirstCellAddress, newLastCellAddress);
    }

    private XLRange GetRange(XLAddress newFirstCellAddress, XLAddress newLastCellAddress)
    {
        if (!Worksheet.Equals(newFirstCellAddress.Sheet))
            throw new ArgumentException("The address refers to a different worksheet.", nameof(newFirstCellAddress));

        if (!Worksheet.Equals(newLastCellAddress.Sheet))
            throw new ArgumentException("The address refers to a different worksheet.", nameof(newLastCellAddress));

        // Bounds are the normalised rectangle's, not RangeAddress.FirstAddress/LastAddress
        // directly: those are only the top-left/bottom-right corners when the address happens
        // to be normalised, which this spec does not require of it.
        var sheetRange = SheetRangeUnchecked;
        if (
            newFirstCellAddress.RowNumber < sheetRange.TopRow
            || newFirstCellAddress.RowNumber > sheetRange.BottomRow
            || newLastCellAddress.RowNumber > sheetRange.BottomRow
            || newFirstCellAddress.ColumnNumber < sheetRange.LeftColumn
            || newFirstCellAddress.ColumnNumber > sheetRange.RightColumn
            || newLastCellAddress.ColumnNumber > sheetRange.RightColumn
        )
        {
            throw new ArgumentOutOfRangeException(
                $"The cells {newFirstCellAddress} and {newLastCellAddress} are outside the range '{ToString()}'.");
        }

        // Built after the bounds check, not before it: `Style` materialises a style façade, and
        // there is no reason to pay for one on the path that throws.
        var newRangeAddress = new XLRangeAddress(newFirstCellAddress, newLastCellAddress);
        var xlRangeParameters = new XLRangeParameters(newRangeAddress, Style);

        return newFirstCellAddress.Sheet != null
            ? newFirstCellAddress.Sheet.GetOrCreateRange(in xlRangeParameters)
            : Worksheet.GetOrCreateRange(in xlRangeParameters);
    }

    public virtual XLRanges Ranges(string ranges)
    {
        ArgumentException.ThrowIfNullOrEmpty(ranges);
        var retVal = new XLRanges();
        var rangePairs = ranges.Split(',');
        foreach (var pair in rangePairs)
            retVal.Add(Range(pair.Trim())!);
        return retVal;
    }

    public IXLRanges Ranges(params string[] ranges)
    {
        var retVal = new XLRanges();
        foreach (var pair in ranges)
            retVal.Add(Range(pair)!);
        return retVal;
    }

    /// <summary>
    /// <c>Range(string)</c> for a range that is one row or one column wide. A bare number in the
    /// address counts along the line: in a row it names a column of that row, in a column it names
    /// a row of that column. So "2:4" (or "2-4") on a row is its 2nd to 4th cell. A1 parts pass
    /// through unchanged.
    /// </summary>
    /// <param name="rangeAddress">One part ("2", "B3") or a pair of parts ("2:4", "2-4", "B3:D3").</param>
    /// <param name="isRow"><c>true</c> when this range is a row, <c>false</c> when it is a column.</param>
    private protected XLRange RangeFromLineAddress(string rangeAddress, bool isRow)
    {
        string addressToUse;
        if (rangeAddress.Contains(':') || rangeAddress.Contains('-'))
        {
            var (first, last) = XLHelper.SplitRangePair(rangeAddress);
            addressToUse = FixLineAddress(first, isRow) + ":" + FixLineAddress(last, isRow);
        }
        else
            addressToUse = FixLineAddress(rangeAddress, isRow);

        return Range(new XLRangeAddress(Worksheet, addressToUse));
    }

    private string FixLineAddress(string address, bool isRow)
        => isRow ? FixRowAddress(address) : FixColumnAddress(address);

    protected string FixColumnAddress(string address)
    {
        if (int.TryParse(address, out var rowNumber))
            return RangeAddress.FirstAddress.ColumnLetter +
                   (rowNumber + RangeAddress.FirstAddress.RowNumber - 1).ToInvariantString();
        return address;
    }

    protected string FixRowAddress(string address)
    {
        if (int.TryParse(address, out var columnNumber))
            return XLHelper.GetColumnLetterFromNumber(columnNumber + RangeAddress.FirstAddress.ColumnNumber - 1) +
                   RangeAddress.FirstAddress.RowNumber.ToInvariantString();
        return address;
    }

    public IXLCells CellsUsed(XLCellsUsedOptions options)
    {
        var cells = new XLCells(true, options) { RangeAddress };
        return cells;
    }

    public IXLCells CellsUsed(Func<IXLCell, bool> predicate)
    {
        var cells = new XLCells(true, XLCellsUsedOptions.AllContents, predicate) { RangeAddress };
        return cells;
    }

    public IXLCells CellsUsed(XLCellsUsedOptions options, Func<IXLCell, bool> predicate)
    {
        var cells = new XLCells(true, options, predicate) { RangeAddress };
        return cells;
    }

    public IXLRangeColumns InsertColumnsAfter(int numberOfColumns)
    {
        return InsertColumnsAfter(numberOfColumns, true);
    }

    public IXLRangeColumns InsertColumnsAfter(int numberOfColumns, bool expandRange)
    {
        var retVal = InsertColumnsAfter(false, numberOfColumns);
        if (expandRange)
            ExpandBy<ColumnAxis>(numberOfColumns, atLeadingEdge: false);

        return retVal;
    }

    public IXLRangeColumns InsertColumnsAfter(bool onlyUsedCells, int numberOfColumns, bool formatFromLeft = true)
    {
        return InsertColumnsAfterInternal(onlyUsedCells, numberOfColumns, formatFromLeft)!;
    }

    public void InsertColumnsAfterVoid(bool onlyUsedCells, int numberOfColumns, bool formatFromLeft = true)
    {
        InsertColumnsAfterInternal(onlyUsedCells, numberOfColumns, formatFromLeft, nullReturn: true);
    }

    private IXLRangeColumns? InsertColumnsAfterInternal(bool onlyUsedCells, int numberOfColumns,
        bool formatFromLeft = true, bool nullReturn = false)
        => NextBlock<ColumnAxis>()
            .InsertColumnsBeforeInternal(onlyUsedCells, numberOfColumns, formatFromLeft, nullReturn);

    public IXLRangeColumns InsertColumnsBefore(int numberOfColumns)
    {
        return InsertColumnsBefore(numberOfColumns, false);
    }

    public IXLRangeColumns InsertColumnsBefore(int numberOfColumns, bool expandRange)
    {
        var retVal = InsertColumnsBefore(false, numberOfColumns);
        if (expandRange)
        {
            OnExpandingLeadingColumns(numberOfColumns);
            ExpandBy<ColumnAxis>(numberOfColumns, atLeadingEdge: true);
        }

        return retVal;
    }

    public IXLRangeColumns InsertColumnsBefore(bool onlyUsedCells, int numberOfColumns, bool formatFromLeft = true)
    {
        return InsertColumnsBeforeInternal(onlyUsedCells, numberOfColumns, formatFromLeft)!;
    }

    /// <summary>
    /// Called just before the range grows by <paramref name="count"/> columns at its first column.
    /// No column shift reports this growth, so a range whose state is indexed by column moves it
    /// here (#1017).
    /// </summary>
    internal virtual void OnExpandingLeadingColumns(int count)
    {
    }

    public void InsertColumnsBeforeVoid(bool onlyUsedCells, int numberOfColumns, bool formatFromLeft = true)
    {
        InsertColumnsBeforeInternal(onlyUsedCells, numberOfColumns, formatFromLeft, nullReturn: true);
    }

    private IXLRangeColumns? InsertColumnsBeforeInternal(bool onlyUsedCells, int numberOfColumns,
        bool formatFromLeft = true, bool nullReturn = false)
        => XLRangeInsertHelper.InsertColumnsBefore(this, onlyUsedCells, numberOfColumns, formatFromLeft, nullReturn);

    public IXLRangeRows InsertRowsBelow(int numberOfRows)
    {
        return InsertRowsBelow(numberOfRows, true);
    }

    public IXLRangeRows InsertRowsBelow(int numberOfRows, bool expandRange)
    {
        var retVal = InsertRowsBelow(false, numberOfRows);
        if (expandRange)
            ExpandBy<RowAxis>(numberOfRows, atLeadingEdge: false);

        return retVal;
    }

    public IXLRangeRows InsertRowsBelow(bool onlyUsedCells, int numberOfRows, bool formatFromAbove = true)
    {
        return InsertRowsBelowInternal(onlyUsedCells, numberOfRows, formatFromAbove, nullReturn: false)!;
    }

    public void InsertRowsBelowVoid(bool onlyUsedCells, int numberOfRows, bool formatFromAbove = true)
    {
        InsertRowsBelowInternal(onlyUsedCells, numberOfRows, formatFromAbove, nullReturn: true);
    }

    private IXLRangeRows? InsertRowsBelowInternal(bool onlyUsedCells, int numberOfRows, bool formatFromAbove,
        bool nullReturn)
        => NextBlock<RowAxis>()
            .InsertRowsAboveInternal(onlyUsedCells, numberOfRows, formatFromAbove, nullReturn);

    /// <summary>
    /// Widens the range by <paramref name="count"/> lines on <typeparamref name="TAxis"/>, at the
    /// leading edge (above / to the left) or the trailing edge (below / to the right). The four
    /// longhand copies of this rebuild differed only in which of the two edges moved.
    /// </summary>
    private void ExpandBy<TAxis>(int count, bool atLeadingEdge)
        where TAxis : struct, IGridAxis
    {
        var axis = default(TAxis);
        var first = RangeAddress.FirstAddress;
        var last = RangeAddress.LastAddress;

        RangeAddress = new XLRangeAddress(
            axis.AddressAt(Worksheet,
                axis.IndexOf(first) - (atLeadingEdge ? count : 0), axis.CrossOf(first),
                first.FixedRow, first.FixedColumn),
            axis.AddressAt(Worksheet,
                axis.IndexOf(last) + (atLeadingEdge ? 0 : count), axis.CrossOf(last),
                last.FixedRow, last.FixedColumn));
    }

    /// <summary>
    /// The block of the same size immediately after this range on <typeparamref name="TAxis"/>.
    /// Inserting <em>after</em> a range is inserting <em>before</em> that block, which is how both
    /// the after and below paths reach the single insert implementation. The far edges are clamped
    /// to the sheet, so a block that would run past it is cut short; the insert reads only its
    /// first line.
    /// </summary>
    /// <exception cref="InvalidOperationException">The range ends on the sheet's last row (or
    /// column), so there is no line after it. The insert used to clamp onto that last line and
    /// insert inside the range (#773).</exception>
    private XLRange NextBlock<TAxis>()
        where TAxis : struct, IGridAxis
    {
        var axis = default(TAxis);
        var first = RangeAddress.FirstAddress;

        if (axis.IndexOf(RangeAddress.LastAddress) == axis.MaxIndex)
            throw new InvalidOperationException(
                $"Cannot insert {axis.LineNoun} after the range: it already reaches the end of the "
                + $"worksheet ({axis.MaxIndex}).");

        var firstIndex = axis.IndexOf(first) + axis.IndexCount(this);
        var lastIndex = Math.Min(firstIndex + axis.IndexCount(this) - 1, axis.MaxIndex);
        var firstCross = axis.CrossOf(first);
        var lastCross = Math.Min(firstCross + axis.CrossCount(this) - 1, axis.MaxCross);

        return axis.RangeFor(Worksheet, firstIndex, lastIndex, firstCross, lastCross);
    }

    /// <summary>
    /// Runs the checks of an insert of <paramref name="count"/> lines before this range, or after
    /// it when <paramref name="after"/> is set, without inserting anything. For a caller that changes
    /// other state ahead of the insert, so that a refused insert leaves that state alone too.
    /// </summary>
    internal void EnsureInsertFits<TAxis>(int count, bool after, string countParamName)
        where TAxis : struct, IGridAxis
        => XLRangeInsertHelper.EnsureInsertFits<TAxis>(after ? NextBlock<TAxis>() : this, count, countParamName);

    public IXLRangeRows InsertRowsAbove(int numberOfRows)
    {
        return InsertRowsAbove(numberOfRows, false);
    }

    public IXLRangeRows InsertRowsAbove(int numberOfRows, bool expandRange)
    {
        var retVal = InsertRowsAbove(false, numberOfRows);
        if (expandRange)
            ExpandBy<RowAxis>(numberOfRows, atLeadingEdge: true);

        return retVal;
    }

    public IXLRangeRows InsertRowsAbove(bool onlyUsedCells, int numberOfRows, bool formatFromAbove = true)
    {
        return InsertRowsAboveInternal(onlyUsedCells, numberOfRows, formatFromAbove, nullReturn: false)!;
    }

    public void InsertRowsAboveVoid(bool onlyUsedCells, int numberOfRows, bool formatFromAbove = true)
    {
        InsertRowsAboveInternal(onlyUsedCells, numberOfRows, formatFromAbove, nullReturn: true);
    }

    private IXLRangeRows? InsertRowsAboveInternal(bool onlyUsedCells, int numberOfRows, bool formatFromAbove,
        bool nullReturn)
        => XLRangeInsertHelper.InsertRowsAbove(this, onlyUsedCells, numberOfRows, formatFromAbove, nullReturn);

    private void ClearMerged()
    {
        var mergeToDelete = Worksheet.Internals.MergedRanges.GetIntersectedRanges(RangeAddress).ToList();
        mergeToDelete.ForEach(m => Worksheet.Internals.MergedRanges.Remove(m));
    }

    public void Delete(XLShiftDeletedCells shiftDeleteCells) => Delete(shiftDeleteCells, shiftFormulas: true);

    /// <summary>
    /// Deletes the range, optionally skipping the formula pass.
    /// </summary>
    /// <param name="shiftDeleteCells">Which way the surviving cells close the gap.</param>
    /// <param name="shiftFormulas">
    /// <c>false</c> only for <see cref="XLRowBatchDelete"/>, which re-points every formula once against
    /// the whole set of deleted rows before removing them run by run. Running the per-run pass as well
    /// would be both wasted work and wrong, since the formulas already hold their final text.
    /// </param>
    /// <param name="moveCells">
    /// <c>false</c> only for <see cref="XLRowBatchDelete"/>, which compacts the cells for the whole
    /// deletion in one pass after the per-run bookkeeping has run. Everything else this method does —
    /// live ranges, merges, sparklines, conditional formats, data validations, page breaks,
    /// hyperlinks — is metadata that never reads a cell position, so it composes run by run and does
    /// not care whether the cells have moved yet.
    /// </param>
    internal void Delete(XLShiftDeletedCells shiftDeleteCells, bool shiftFormulas, bool moveCells = true)
    {
        var numberOfRows = RowCount();
        var numberOfColumns = ColumnCount();

        if (!RangeAddress.IsValid) return;

        // A batched delete runs without the formula pass only when the workbook holds no array formula
        // and no dynamic-array formula.
        if (shiftFormulas)
        {
            var deleted = Area.FromRangeAddress(RangeAddress);
            var shiftsRows = shiftDeleteCells == XLShiftDeletedCells.ShiftCellsUp;
            XLArrayFormulaSplitGuard.EnsureNotSplit(Worksheet, deleted, shiftsRows, deletes: true);
            Worksheet.Workbook.CalcEngine.EmptySplitSpills(Worksheet, deleted, shiftsRows, deletes: true);
        }

        Worksheet.SparklineGroups.Remove(this);

        if (shiftFormulas)
        {
            IXLRange shiftedRangeFormula = Worksheet.Range(
                RangeAddress.FirstAddress.RowNumber,
                RangeAddress.FirstAddress.ColumnNumber,
                RangeAddress.LastAddress.RowNumber,
                RangeAddress.LastAddress.ColumnNumber);

            if (shiftDeleteCells == XLShiftDeletedCells.ShiftCellsLeft)
                Worksheet.Tables.OnColumnsDeleting(Area.FromRangeAddress(RangeAddress));

            XLFormulaShiftPass.Run(
                Worksheet.Workbook,
                (XLRange)shiftedRangeFormula,
                shiftDeleteCells == XLShiftDeletedCells.ShiftCellsUp,
                shiftDeleteCells == XLShiftDeletedCells.ShiftCellsUp ? -numberOfRows : -numberOfColumns);
        }

        ShiftCellsAndSparklines(shiftDeleteCells, moveCells, numberOfRows, numberOfColumns,
            out var columnModifier, out var rowModifier);

        var mergesToRemove = Worksheet.Internals.MergedRanges.Where(Contains).ToList();
        mergesToRemove.ForEach(r => Worksheet.Internals.MergedRanges.Remove(r));

        var shiftedRange = AsRange();
        if (shiftDeleteCells == XLShiftDeletedCells.ShiftCellsUp)
            Worksheet.NotifyRangeShiftedRows(shiftedRange, rowModifier * -1);
        else
            Worksheet.NotifyRangeShiftedColumns(shiftedRange, columnModifier * -1);

        Worksheet.DeleteRange(RangeAddress);
    }

    /// <summary>
    /// Closes the gap left by the deleted range: moves the cells (unless <paramref name="moveCells"/>
    /// is <c>false</c>) and the sparklines, and reports how far the surviving range shifted.
    /// </summary>
    private void ShiftCellsAndSparklines(XLShiftDeletedCells shiftDeleteCells, bool moveCells,
        int numberOfRows, int numberOfColumns, out int columnModifier, out int rowModifier)
    {
        // Range to shift...
        columnModifier = 0;
        rowModifier = 0;
        var range = Area.FromRangeAddress(RangeAddress);
        switch (shiftDeleteCells)
        {
            case XLShiftDeletedCells.ShiftCellsLeft:
                if (moveCells)
                    Worksheet.Internals.CellsCollection.DeleteAreaAndShiftLeft(range);

                Worksheet.SparklineGroupsInternal.ShiftColumns(range, -numberOfColumns);
                columnModifier = ColumnCount();
                break;

            case XLShiftDeletedCells.ShiftCellsUp:
                if (moveCells)
                    Worksheet.Internals.CellsCollection.DeleteAreaAndShiftUp(range);

                Worksheet.SparklineGroupsInternal.ShiftRows(range, -numberOfRows);
                rowModifier = RowCount();
                break;
        }
    }

    public override string ToString()
    {
        return string.Concat(
            Worksheet.Name.EscapeSheetName(),
            '!',
            RangeAddress.FirstAddress,
            ':',
            RangeAddress.LastAddress);
    }

    protected IXLRangeAddress ShiftColumns(IXLRangeAddress thisRangeAddress, XLRange shiftedRange, int columnsShifted)
        => XLRangeShiftHelper.ShiftColumns(Worksheet, RangeAddress, thisRangeAddress, shiftedRange, columnsShifted);

    protected IXLRangeAddress ShiftRows(IXLRangeAddress thisRangeAddress, XLRange shiftedRange, int rowsShifted)
        => XLRangeShiftHelper.ShiftRows(Worksheet, RangeAddress, thisRangeAddress, shiftedRange, rowsShifted);

    public IXLRange? RangeUsed()
    {
        return RangeUsed(XLCellsUsedOptions.AllContents);
    }

    public IXLRange? RangeUsed(XLCellsUsedOptions options)
    {
        var firstCell = (this as IXLRangeBase).FirstCellUsed(options);
        if (firstCell == null)
            return null;
        var lastCell = (this as IXLRangeBase).LastCellUsed(options)!;
        return Worksheet.Range(firstCell, lastCell);
    }

    public virtual void CopyTo(IXLRangeBase target)
    {
        CopyToCell((XLCell)target.FirstCell());
    }

    internal void CopyToCell(XLCell target)
    {
        target.CopyFrom(this);
    }

    /// <summary>
    /// The range a copy of this range occupies when it is pasted with its top-left cell at
    /// (<paramref name="startRow"/>, <paramref name="startColumn"/>), clamped to the sheet bounds.
    /// </summary>
    protected IXLRange BuildCopyResult(IXLWorksheet worksheet, int startRow, int startColumn)
    {
        var lastRowNumber = Math.Min(startRow + RowCount() - 1, XLHelper.MaxRowNumber);
        var lastColumnNumber = Math.Min(startColumn + ColumnCount() - 1, XLHelper.MaxColumnNumber);
        return worksheet.Range(startRow, startColumn, lastRowNumber, lastColumnNumber);
    }

    IXLPivotTable IXLRangeBase.CreatePivotTable(IXLCell targetCell, string name)
    {
        return CreatePivotTable(targetCell, name);
    }

    public XLPivotTable CreatePivotTable(IXLCell targetCell, string name)
    {
        return (XLPivotTable)targetCell.Worksheet.PivotTables.Add(name, targetCell, AsRange());
    }

    public virtual IXLAutoFilter SetAutoFilter()
    {
        return SetAutoFilter(true);
    }

    public IXLAutoFilter SetAutoFilter(bool value)
    {
        return value ? Worksheet.AutoFilter.Set(this) : Worksheet.AutoFilter.Clear();
    }

    #region Sort

    public IXLSortElements SortRows
    {
        get { return _sortRows ??= new XLSortElements(); }
    }

    public IXLSortElements SortColumns
    {
        get { return _sortColumns ??= new XLSortElements(); }
    }

    private string DefaultSortString()
        => XLRangeSortHelper.DefaultSortString(this);

    public IXLRangeBase Sort()
    {
        if (!SortColumns.Any())
        {
            return Sort(DefaultSortString());
        }

        SortRangeRows();
        return this;
    }

    public IXLRangeBase Sort(string columnsToSortBy, XLSortOrder sortOrder = XLSortOrder.Ascending,
        bool matchCase = false, bool ignoreBlanks = true)
    {
        SortColumns.Clear();
        if (string.IsNullOrWhiteSpace(columnsToSortBy))
        {
            columnsToSortBy = DefaultSortString();
        }

        SortColumns.CastTo<XLSortElements>()
            .AddRange(XLRangeSortHelper.ParseSortOrder(columnsToSortBy, sortOrder, matchCase, ignoreBlanks));

        SortRangeRows();
        return this;
    }

    public IXLRangeBase Sort(int columnToSortBy, XLSortOrder sortOrder = XLSortOrder.Ascending, bool matchCase = false,
        bool ignoreBlanks = true)
    {
        return Sort(columnToSortBy.ToString(), sortOrder, matchCase, ignoreBlanks);
    }

    public IXLRangeBase SortLeftToRight(XLSortOrder sortOrder = XLSortOrder.Ascending, bool matchCase = false,
        bool ignoreBlanks = true)
    {
        SortRows.Clear();
        var maxColumn = ColumnCount();
        if (maxColumn == XLHelper.MaxColumnNumber)
            maxColumn = (this as IXLRangeBase).LastCellUsed(XLCellsUsedOptions.All)!.Address.ColumnNumber;

        for (var i = 1; i <= maxColumn; i++)
        {
            SortRows.Add(i, sortOrder, ignoreBlanks, matchCase);
        }

        SortRangeColumns();
        return this;
    }

    private void SortRangeRows()
        => XLRangeSortHelper.SortRangeRows(this, SortColumns);

    private void SortRangeColumns()
        => XLRangeSortHelper.SortRangeColumns(this, SortRows);

    #endregion Sort

    public XLRangeColumn ColumnQuick(int column)
    {
        // Offsets are relative to the rectangle, exactly as in Column(int) - see the note there.
        var sheetRange = SheetRangeUnchecked;
        var absColumn = sheetRange.LeftColumn + column - 1;
        var firstCellAddress = new XLAddress(Worksheet,
            sheetRange.TopRow,
            absColumn,
            false,
            false);
        var lastCellAddress = new XLAddress(Worksheet,
            sheetRange.BottomRow,
            absColumn,
            false,
            false);
        return Worksheet.RangeColumn(new XLRangeAddress(firstCellAddress, lastCellAddress));
    }

    public IXLConditionalFormat AddConditionalFormat()
    {
        var cf = new XLConditionalFormat(AsRange());
        Worksheet.ConditionalFormats.Add(cf);
        return cf;
    }

    internal IXLConditionalFormat AddConditionalFormat(IXLConditionalFormat source)
    {
        var cf = new XLConditionalFormat(AsRange());
        cf.CopyFrom(source);
        Worksheet.ConditionalFormats.Add(cf);
        return cf;
    }

    public void Select()
    {
        Worksheet.SelectedRanges.Add(AsRange());
    }

    public IXLRangeBase Grow()
    {
        return Grow(1);
    }

    public IXLRangeBase Grow(int growCount)
        => XLRangeSetOperationsHelper.Grow(this, growCount);

    public IXLRangeBase? Shrink()
    {
        return Shrink(1);
    }

    public IXLRangeBase? Shrink(int shrinkCount)
        => XLRangeSetOperationsHelper.Shrink(this, shrinkCount);

    public IXLRangeAddress? Intersection(IXLRangeBase otherRange, Func<IXLCell, bool>? thisRangePredicate = null,
        Func<IXLCell, bool>? otherRangePredicate = null)
        => XLRangeSetOperationsHelper.Intersection(this, otherRange, thisRangePredicate, otherRangePredicate);

    public IXLCells SurroundingCells(Func<IXLCell, bool>? predicate = null)
        => XLRangeSetOperationsHelper.SurroundingCells(this, predicate);

    public IXLCells Union(IXLRangeBase otherRange, Func<IXLCell, bool>? thisRangePredicate = null,
        Func<IXLCell, bool>? otherRangePredicate = null)
        => XLRangeSetOperationsHelper.Union(this, otherRange, thisRangePredicate, otherRangePredicate);

    public IXLCells Difference(IXLRangeBase otherRange, Func<IXLCell, bool>? thisRangePredicate = null,
        Func<IXLCell, bool>? otherRangePredicate = null)
        => XLRangeSetOperationsHelper.Difference(this, otherRange, thisRangePredicate, otherRangePredicate);
}
