using System;
using XLibur.Excel.Coordinates;

namespace XLibur.Excel;

/// <summary>
/// Walks the used cells of a sheet in the order and at the points of
/// <see cref="XLCellsCollection.SlicesEnumerator"/>, and holds what each of the four slices has at
/// the current cell, so a reader takes all of it without a lookup by point.
/// </summary>
/// <remarks>
/// The contents come from the slices' own enumerators, which a write to a slice can leave behind:
/// a row that grows gets a new array. From the first write after the cursor was made, the cursor
/// reads each cell by its point instead, so it always holds what a lookup returns.
/// </remarks>
internal sealed class UsedCellCursor
{
    private const ulong End = ulong.MaxValue;

    private readonly ValueSlice _valueSlice;
    private readonly FormulaSlice _formulaSlice;
    private readonly Slice<XLStyleValue?> _styleSlice;
    private readonly Slice<XLMiscSliceContent> _miscSlice;
    private readonly Slice<ValueSlice.XLValueSliceContent>.Enumerator _values;
    private readonly Slice<XLCellFormula>.Enumerator _formulas;
    private readonly Slice<XLStyleValue?>.Enumerator _styles;
    private readonly Slice<XLMiscSliceContent>.Enumerator _misc;
    private readonly int _versionWhenMade;

    private ulong _nextValue;
    private ulong _nextFormula;
    private ulong _nextStyle;
    private ulong _nextMisc;

    private ValueSlice.XLValueSliceContent _value;
    private XLMiscSliceContent _miscContent;
    private bool _hasMisc;

    internal UsedCellCursor(XLCellsCollection cells)
    {
        _valueSlice = cells.ValueSlice;
        _formulaSlice = cells.FormulaSlice;
        _styleSlice = cells.StyleSlice;
        _miscSlice = cells.MiscSlice;
        _values = _valueSlice.GetForwardEnumerator(Area.Full);
        _formulas = _formulaSlice.GetForwardEnumerator(Area.Full);
        _styles = new Slice<XLStyleValue?>.Enumerator(_styleSlice, Area.Full);
        _misc = new Slice<XLMiscSliceContent>.Enumerator(_miscSlice, Area.Full);
        _versionWhenMade = SlicesVersion;

        _nextValue = Next(_values);
        _nextFormula = Next(_formulas);
        _nextStyle = Next(_styles);
        _nextMisc = Next(_misc);
    }

    internal Point Point { get; private set; }

    /// <summary>The value slice's entry of the current cell: a blank one when the cell has no value.</summary>
    internal ref readonly ValueSlice.XLValueSliceContent Value => ref _value;

    internal XLCellFormula? Formula { get; private set; }

    /// <summary>The current cell's own style, or null when it takes its row's, column's or sheet's.</summary>
    internal XLStyleValue? Style { get; private set; }

    internal ref readonly XLMiscSliceContent Misc => ref _miscContent;

    internal bool MoveNext()
    {
        var next = Math.Min(Math.Min(_nextValue, _nextFormula), Math.Min(_nextStyle, _nextMisc));
        if (next == End)
            return false;

        if (SlicesVersion != _versionWhenMade)
        {
            AdvanceAfterWrite(next);
            ReadByPoint();
            return true;
        }

        if (_nextValue == next)
        {
            Point = _values.Point;
            _value = _values.Current;
            _nextValue = Next(_values);
        }
        else
        {
            _value = default;
        }

        if (_nextFormula == next)
        {
            Point = _formulas.Point;
            Formula = _formulas.Current;
            _nextFormula = Next(_formulas);
        }
        else
        {
            Formula = null;
        }

        if (_nextStyle == next)
        {
            Point = _styles.Point;
            Style = _styles.Current;
            _nextStyle = Next(_styles);
        }
        else
        {
            Style = null;
        }

        if (_nextMisc == next)
        {
            Point = _misc.Point;
            _miscContent = _misc.Current;
            _hasMisc = true;
            _nextMisc = Next(_misc);
        }
        else if (_hasMisc)
        {
            _miscContent = default;
            _hasMisc = false;
        }

        return true;
    }

    /// <summary>
    /// Moves the enumerators at <paramref name="next"/> on without reading their Current: a write can
    /// empty the bucket an enumerator has moved to, and its Current then throws. Its Point is its
    /// position, which a write does not change.
    /// </summary>
    private void AdvanceAfterWrite(ulong next)
    {
        if (_nextValue == next)
        {
            Point = _values.Point;
            _nextValue = Next(_values);
        }

        if (_nextFormula == next)
        {
            Point = _formulas.Point;
            _nextFormula = Next(_formulas);
        }

        if (_nextStyle == next)
        {
            Point = _styles.Point;
            _nextStyle = Next(_styles);
        }

        if (_nextMisc == next)
        {
            Point = _misc.Point;
            _nextMisc = Next(_misc);
        }
    }

    private void ReadByPoint()
    {
        _value = _valueSlice.GetEntry(Point);
        Formula = _formulaSlice.Get(Point);
        Style = _styleSlice[Point];
        _miscContent = _miscSlice[Point];
        _hasMisc = true;
    }

    private static ulong Next<T>(Slice<T>.Enumerator enumerator)
        => enumerator.MoveNext() ? enumerator.Point.PackedValue : End;

    private int SlicesVersion
        => _valueSlice.Version + _formulaSlice.Version + _styleSlice.Version + _miscSlice.Version;
}
