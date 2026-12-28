using System.Collections.Generic;
using XLibur.Excel.CalcEngine;
using XLibur.Excel.Coordinates;

namespace XLibur.Excel;

internal sealed class FormulaSlice : ISlice
{
    private readonly XLWorksheet _sheet;
    private readonly XLCalcEngine _engine;
    private readonly Slice<XLCellFormula?> _formulas = new();

    /// <summary>
    /// The number of formulas of this slice edited in place. See <see cref="RecordInPlaceEdit"/>.
    /// </summary>
    private int _inPlaceEdits;

    public FormulaSlice(XLWorksheet sheet)
    {
        _sheet = sheet;
        _engine = sheet.Workbook.CalcEngine;
    }

    public bool IsEmpty => _formulas.IsEmpty;

    /// <inheritdoc />
    /// <remarks>
    /// Counts the formulas edited in place as well as the cells set, since both change what a save
    /// writes. Both counts only go up, so their sum changes whenever either does.
    /// </remarks>
    public int Version => _formulas.Version + _inPlaceEdits;

    /// <summary>
    /// Records that a formula this slice holds was changed without being set again, such as its text
    /// by a sheet rename or its <see cref="XLCellFormula.Range"/> by a shift.
    /// </summary>
    internal void RecordInPlaceEdit() => _inPlaceEdits++;

    /// <summary>
    /// Has a dynamic-array formula been set in this slice since it was made or reset? Only such a
    /// formula spills, so without one a formula-less cell holds its value, not a pending spill.
    /// It is never cleared when the formula goes, so it may be true without one.
    /// </summary>
    internal bool MayHoldDynamicArray { get; private set; }

    /// <summary>
    /// Has a data table formula been set in this slice since it was made or reset? Like
    /// <see cref="MayHoldDynamicArray"/>, it may be true without one.
    /// </summary>
    internal bool MayHoldDataTable { get; private set; }

    /// <summary>
    /// Has an array formula of more than one cell been set in this slice since it was made or reset?
    /// Like <see cref="MayHoldDynamicArray"/>, it may be true without one.
    /// </summary>
    internal bool MayHoldMultiCellArray { get; private set; }

    public int MaxColumn => _formulas.MaxColumn;

    public int MaxRow => _formulas.MaxRow;

    public Dictionary<int, int>.KeyCollection UsedColumns => _formulas.UsedColumns;

    public IEnumerable<int> UsedRows => _formulas.UsedRows;

    /// <summary>The number of cells with a formula.</summary>
    internal int UsedCount => _formulas.UsedCount;

    internal bool IsRowUsed(int row) => _formulas.IsRowUsed(row);

    public void Clear(Area range)
    {
        _formulas.Clear(range);
    }

    /// <inheritdoc />
    public void Reset()
    {
        _formulas.Reset();
        MayHoldDynamicArray = false;
        MayHoldDataTable = false;
        MayHoldMultiCellArray = false;
    }

    public void DeleteAreaAndShiftLeft(Area rangeToDelete)
    {
        _formulas.DeleteAreaAndShiftLeft(rangeToDelete);
    }

    public void DeleteAreaAndShiftUp(Area rangeToDelete)
    {
        _formulas.DeleteAreaAndShiftUp(rangeToDelete);
    }

    public void DeleteRowsAndCompact(XLRowDeletionMap map)
    {
        _formulas.DeleteRowsAndCompact(map);
    }

    public IEnumerator<Point> GetEnumerator(Area range, bool reverse = false)
    {
        return _formulas.GetEnumerator(range, reverse);
    }

    public void InsertAreaAndShiftDown(Area range)
    {
        _formulas.InsertAreaAndShiftDown(range);
    }

    public void InsertAreaAndShiftRight(Area range)
    {
        _formulas.InsertAreaAndShiftRight(range);
    }

    public bool IsUsed(Point address)
    {
        return _formulas.IsUsed(address);
    }

    public void Swap(Point sp1, Point sp2)
    {
        var value1 = _formulas[sp1];
        var value2 = _formulas[sp2];

        value1 = value1?.GetMovedTo(sp1, sp2);
        value2 = value2?.GetMovedTo(sp2, sp1);

        // A sort swaps the values too, so what is in the footprint now can be a value it moved there.
        Replace(sp1, value2);
        Replace(sp2, value1);
    }

    internal XLCellFormula? Get(Point point)
    {
        return _formulas[point];
    }

    /// <summary>
    /// Sets the formula of a cell. A dynamic-array formula it takes the place of loses the cells it
    /// spilled into, as in Excel.
    /// </summary>
    internal void Set(Point point, XLCellFormula? formula)
    {
        var original = _formulas[point];
        Replace(point, formula);
        if (original is { IsDynamicArray: true } && !ReferenceEquals(original, formula))
            _engine.EmptySpilledCells(_sheet, point, original);
    }

    private void Replace(Point point, XLCellFormula? formula)
    {
        var original = _formulas[point];
        if (ReferenceEquals(original, formula))
            return;

        _formulas.Set(point, formula);
        NoteKind(formula);

        // Remove first, so calc chain doesn't choke on two formulas
        // in one cell when changing a formula of a cell.
        var bookPoint = new SheetPoint(_sheet.SheetId, point);
        if (original is not null)
            _engine.RemoveFormula(bookPoint, original);

        if (formula is not null)
            _engine.AddNormalFormula(bookPoint, _sheet.Name, formula, _sheet.Workbook);
    }

    /// <summary>
    /// Fast path for initial worksheet loading. The caller guarantees that the cell
    /// has no existing formula (original is null) and that the calc engine's dependency
    /// tree/chain are not yet initialized, so we skip the original-value lookup,
    /// ReferenceEquals check, and calc engine registration.
    /// </summary>
    internal void SetDuringLoad(Point point, XLCellFormula formula)
    {
        _formulas.SetNonDefault(point, formula);
        NoteKind(formula);
    }

    private void NoteKind(XLCellFormula? formula)
    {
        if (formula is { IsDynamicArray: true })
        {
            MayHoldDynamicArray = true;
            _engine.OnDynamicArrayAdded();
        }

        if (formula is { Type: FormulaType.DataTable })
            MayHoldDataTable = true;

        if (formula is { IsMultiCellArray: true })
            MayHoldMultiCellArray = true;
    }

    /// <summary>
    /// Set all cells in a <paramref name="range"/> to the array formula.
    /// </summary>
    /// <remarks>
    /// This method doesn't check that the formula doesn't damage other array formulas.
    /// </remarks>
    internal void SetArray(Area range, XLCellFormula? arrayFormula)
    {
        NoteKind(arrayFormula);
        List<(Point Anchor, XLCellFormula Formula)>? replacedSpills = null;
        for (var row = range.TopRow; row <= range.BottomRow; ++row)
        {
            for (var col = range.LeftColumn; col <= range.RightColumn; ++col)
            {
                var point = new Point(row, col);
                var original = _formulas[point];

                _formulas.Set(point, arrayFormula);

                // The formula removal removes formula from a dependency tree
                // (the number of cells formula affects doesn't matter) and also
                // removes point from the calc chain. Therefore, it works for
                // array and normal formulas.
                var bookPoint = new SheetPoint(_sheet.SheetId, point);
                if (original is not null)
                    _engine.RemoveFormula(bookPoint, original);

                if (original is { IsDynamicArray: true })
                    (replacedSpills ??= []).Add((point, original));
            }
        }

        if (arrayFormula is not null)
            _engine.AddArrayFormula(range, arrayFormula, _sheet);

        foreach (var (anchor, formula) in replacedSpills ?? [])
            _engine.EmptySpilledCells(_sheet, anchor, formula);
    }

    internal Slice<XLCellFormula>.Enumerator GetForwardEnumerator(Area range)
    {
        return new Slice<XLCellFormula>.Enumerator(_formulas!, range);
    }

    internal bool HasDirtyFormula()
    {
        using var enumerator = GetForwardEnumerator(Area.Full);
        while (enumerator.MoveNext())
        {
            if (enumerator.Current.IsDirty())
                return true;
        }

        return false;
    }

    /// <summary>
    /// Mark all formulas in a range as explicitly dirty.
    /// </summary>
    internal void MarkDirty(Area range)
    {
        using var enumerator = GetForwardEnumerator(range);
        while (enumerator.MoveNext())
        {
            enumerator.Current.MarkExplicitlyDirty();
        }
    }
}
