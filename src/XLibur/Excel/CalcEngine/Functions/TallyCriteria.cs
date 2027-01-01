using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using XLibur.Excel.Coordinates;

namespace XLibur.Excel.CalcEngine.Functions;

/// <summary>
/// Tally for <c>{SUM,COUNT,AVERAGE}IF/S</c> and database function. The created tally must contain
/// all selection areas and associated criteria. The main <see cref="Tally{T}"/> function is then
/// called with values that will be tallied, based on the areas+criteria in the tally object.
/// </summary>
internal sealed class TallyCriteria : ITally
{
    /// <summary>
    /// A collection of areas that are tested and if all satisfy the criteria, corresponding values
    /// in the tally areas are tallied.
    /// </summary>
    private readonly List<(XLRangeAddress Area, Criteria Criteria)> _criteriaRanges = new();

    /// <summary>
    /// A method to convert a value in the tally area to a number. If scalar value shouldn't be tallied, return null.
    /// </summary>
    private readonly Func<ScalarValue, double?> _toNumber;

    internal TallyCriteria()
        : this(static cellValue => cellValue.TryPickNumber(out var number) ? number : null)
    {
    }

    internal TallyCriteria(Func<ScalarValue, double?> toNumber)
    {
        _toNumber = toNumber;
    }

    /// <summary>
    /// Build the tally for a single-criterion <c>*IF</c> function (<c>SUMIF</c>, <c>AVERAGEIF</c>,
    /// <c>COUNTIF</c>). Both arguments must be areas, but unlike the <c>*IFS</c> forms their sizes
    /// don't have to agree.
    /// </summary>
    /// <param name="ctx">Calculation context, for the culture the criterion is parsed in.</param>
    /// <param name="criteriaRange">The area tested against <paramref name="criterion"/>.</param>
    /// <param name="criterion">The criterion value, e.g. <c>"&gt;5"</c>.</param>
    /// <param name="valueRange">The area whose values are tallied.</param>
    /// <param name="toNumber">Converts a tallied value to a number, <c>null</c> for the default.</param>
    /// <param name="tally">The built tally.</param>
    /// <param name="error">The error when an argument isn't an area.</param>
    internal static bool TryCreateSingle(
        CalcContext ctx,
        AnyValue criteriaRange,
        ScalarValue criterion,
        AnyValue valueRange,
        Func<ScalarValue, double?>? toNumber,
        [NotNullWhen(true)] out TallyCriteria? tally,
        out XLError error)
    {
        tally = null;

        // Excel doesn't support anything but area in the syntax, but we need to deal with it somehow.
        if (!criteriaRange.TryPickArea(out var criteriaArea, out error))
            return false;

        if (!valueRange.TryPickArea(out _, out error))
            return false;

        tally = toNumber is null ? new TallyCriteria() : new TallyCriteria(toNumber);
        tally.Add(criteriaArea, Criteria.Create(criterion, ctx));
        return true;
    }

    /// <summary>
    /// Build the tally for a multi-criteria <c>*IFS</c> function (<c>SUMIFS</c>, <c>COUNTIFS</c>,
    /// <c>AVERAGEIFS</c>, <c>MAXIFS</c>, <c>MINIFS</c>). Every criteria area must have the size of
    /// <paramref name="valueRange"/>, an Excel invariant the single-criterion <c>*IF</c> forms lack.
    /// </summary>
    /// <param name="ctx">Calculation context, for the culture the criteria are parsed in.</param>
    /// <param name="valueRange">The area whose values are tallied.</param>
    /// <param name="criteriaRanges">The pairs of tested area and criterion.</param>
    /// <param name="toNumber">Converts a tallied value to a number, <c>null</c> for the default.</param>
    /// <param name="tally">The built tally.</param>
    /// <param name="error">The error when an argument isn't an area or the sizes disagree.</param>
    internal static bool TryCreate(
        CalcContext ctx,
        AnyValue valueRange,
        List<(AnyValue Range, ScalarValue Criteria)> criteriaRanges,
        Func<ScalarValue, double?>? toNumber,
        [NotNullWhen(true)] out TallyCriteria? tally,
        out XLError error)
    {
        tally = null;
        if (!valueRange.TryPickArea(out var valueArea, out error))
            return false;

        var criteriaTally = toNumber is null ? new TallyCriteria() : new TallyCriteria(toNumber);
        foreach (var (selectionRange, selectionCriteria) in criteriaRanges)
        {
            if (!selectionRange.TryPickArea(out var selectionArea, out error))
                return false;

            if (valueArea.RowSpan != selectionArea.RowSpan ||
                valueArea.ColumnSpan != selectionArea.ColumnSpan)
            {
                error = XLError.IncompatibleValue;
                return false;
            }

            criteriaTally.Add(selectionArea, Criteria.Create(selectionCriteria, ctx));
        }

        tally = criteriaTally;
        return true;
    }

    /// <summary>
    /// Add criteria to the tally that limit which values should be tallied.
    /// </summary>
    internal void Add(XLRangeAddress area, Criteria criteria)
    {
        _criteriaRanges.Add((area, criteria));
    }

    public OneOf<T, XLError> Tally<T>(CalcContext ctx, Span<AnyValue> args, T initialState)
        where T : ITallyState<T>
    {
        // All criteria functions permit only area reference arguments. Excel ensures this
        // invariant by grammar, we just check the the argument value.
        var talliedAreas = new List<XLRangeAddress>(args.Length);
        foreach (var arg in args)
        {
            if (!arg.TryPickArea(out var tallyArea, out var error))
                return error;

            talliedAreas.Add(tallyArea);
        }

        var driver = DriverIndex();
        return OthersReadByPoint(ctx, driver)
            ? TallyFromDriver(ctx, talliedAreas, driver, initialState)
            : TallyByMerge(ctx, talliedAreas, initialState);
    }

    /// <summary>
    /// The criteria area whose scan finds the offsets to test: the first whose criteria can't
    /// match a blank cell, so the scan skips the empty cells.
    /// </summary>
    private int DriverIndex()
    {
        for (var i = 0; i < _criteriaRanges.Count; ++i)
        {
            if (!_criteriaRanges[i].Criteria.CanBlankValueMatch)
                return i;
        }

        return 0;
    }

    /// <summary>
    /// Can the areas other than the driver be read only at the offsets the driver matched? A
    /// skipped cell can't matter unless it is the anchor of a dynamic array that has not spilled
    /// yet: reading it is what writes its spill into the cells after it. The merge reads it.
    /// </summary>
    private bool OthersReadByPoint(CalcContext ctx, int driver)
    {
        for (var i = 0; i < _criteriaRanges.Count; ++i)
        {
            var sheet = _criteriaRanges[i].Area.Sheet ?? ctx.Worksheet;
            if (i != driver && sheet.Internals.CellsCollection.FormulaSlice.MayHoldDynamicArray)
                return false;
        }

        return true;
    }

    /// <summary>
    /// Scans the driver area and reads each other criteria area only at the offsets the driver
    /// matched, in the driver's row-major order.
    /// </summary>
    private T TallyFromDriver<T>(CalcContext ctx, List<XLRangeAddress> talliedAreas, int driver, T initialState)
        where T : ITallyState<T>
    {
        var (driverArea, driverCriteria) = _criteriaRanges[driver];
        var cursor = ctx.EnumerateCriteriaPoints(driverArea, driverCriteria);
        var state = initialState;
        while (cursor.MoveNext())
        {
            var offset = OffsetOf(ref cursor);
            if (OthersMatch(ctx, driver, offset))
                state = TallyOffset(ctx, talliedAreas, offset, state);
        }

        return state;
    }

    private bool OthersMatch(CalcContext ctx, int driver, XLSheetOffset offset)
    {
        for (var i = 0; i < _criteriaRanges.Count; ++i)
        {
            if (i == driver)
                continue;

            var (area, criteria) = _criteriaRanges[i];
            var origin = area.FirstAddress;
            var value = ctx.GetCellValue(area.Sheet, origin.RowNumber + offset.RowOfs, origin.ColumnNumber + offset.ColOfs);
            if (!criteria.Match(value))
                return false;
        }

        return true;
    }

    /// <summary>
    /// Scans every criteria area. Each yields its matching points in row-major order, and an
    /// offset whose points match in every area is tallied: a merge that advances the areas behind.
    /// </summary>
    private T TallyByMerge<T>(CalcContext ctx, List<XLRangeAddress> talliedAreas, T initialState)
        where T : ITallyState<T>
    {
        var cursors = new CalcContext.CriteriaPointEnumerator[_criteriaRanges.Count];
        for (var i = 0; i < cursors.Length; ++i)
        {
            var (area, criteria) = _criteriaRanges[i];
            cursors[i] = ctx.EnumerateCriteriaPoints(area, criteria);
            if (!cursors[i].MoveNext())
                return initialState;
        }

        var state = initialState;
        while (true)
        {
            var minOfs = MinOffset(cursors, out var allSame);
            if (allSame)
                state = TallyOffset(ctx, talliedAreas, minOfs, state);

            for (var i = 0; i < cursors.Length; ++i)
            {
                if (OffsetOf(ref cursors[i]) <= minOfs && !cursors[i].MoveNext())
                    return state;
            }
        }
    }

    private static XLSheetOffset MinOffset(CalcContext.CriteriaPointEnumerator[] cursors, out bool allSame)
    {
        var minOfs = OffsetOf(ref cursors[0]);
        allSame = true;
        for (var i = 1; i < cursors.Length; ++i)
        {
            var ofs = OffsetOf(ref cursors[i]);
            if (ofs != minOfs)
                allSame = false;

            if (ofs < minOfs)
                minOfs = ofs;
        }

        return minOfs;
    }

    private static XLSheetOffset OffsetOf(ref CalcContext.CriteriaPointEnumerator cursor)
        => cursor.Current - cursor.Origin;

    private T TallyOffset<T>(CalcContext ctx, List<XLRangeAddress> talliedAreas, XLSheetOffset offset, T state)
        where T : ITallyState<T>
    {
        foreach (var area in talliedAreas)
        {
            var origin = area.FirstAddress;
            var cellValue = ctx.GetCellValue(area.Sheet, origin.RowNumber + offset.RowOfs, origin.ColumnNumber + offset.ColOfs);
            var number = _toNumber(cellValue);
            if (number is not null)
                state = state.Tally(number.Value);
        }

        return state;
    }
}
