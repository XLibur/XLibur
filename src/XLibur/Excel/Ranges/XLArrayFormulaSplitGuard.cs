using System;
using XLibur.Excel.Coordinates;

namespace XLibur.Excel;

/// <summary>
/// Refuses an insert or delete that would move only part of an array or data table formula. Excel
/// refuses these ("You can't change part of an array"). The shift used to move some of the
/// formula's cells and leave its range behind, and the save then dropped the formula (#1101).
/// </summary>
internal static class XLArrayFormulaSplitGuard
{
    /// <summary>
    /// Throws when shifting the cells of <paramref name="range"/> splits an array or data table formula.
    /// </summary>
    /// <param name="worksheet">The sheet whose cells shift.</param>
    /// <param name="range">The inserted or deleted cells.</param>
    /// <param name="shiftsRows">The cells after <paramref name="range"/> move down or up, not right or left.</param>
    /// <param name="deletes">The cells of <paramref name="range"/> are deleted, not pushed along.</param>
    /// <exception cref="InvalidOperationException">Some cells of an array or data table formula
    /// would move, or be deleted, and others would not.</exception>
    internal static void EnsureNotSplit(XLWorksheet worksheet, Area range, bool shiftsRows, bool deletes)
    {
        using var formulas = worksheet.Internals.CellsCollection.FormulaSlice
            .GetForwardEnumerator(AffectedArea(range, shiftsRows));
        while (formulas.MoveNext())
        {
            var formula = formulas.Current;
            if (formula.Type == FormulaType.Normal)
                continue;

            if (IsSplit(formula.Range, range, shiftsRows, deletes))
                throw new InvalidOperationException(
                    $"Cannot change part of an array or data table formula. The formula at {formula.Range} would be split.");
        }
    }

    /// <summary>
    /// Whether shifting the cells of <paramref name="range"/> moves or deletes some cells of
    /// <paramref name="array"/>, and not all of them in the same way.
    /// </summary>
    internal static bool IsSplit(Area array, Area range, bool shiftsRows, bool deletes)
    {
        var affected = AffectedArea(range, shiftsRows);
        if (!affected.Intersects(array))
            return false;

        var allDeleted = deletes && ContainsWhole(range, array);
        var allMoved = ContainsWhole(affected, array) && !(deletes && range.Intersects(array));
        return !allDeleted && !allMoved;
    }

    /// <summary>
    /// Every cell in this area either moves or, for a delete, is removed. No cell outside it changes.
    /// </summary>
    private static Area AffectedArea(Area range, bool shiftsRows) => shiftsRows
        ? new Area(range.TopRow, range.LeftColumn, XLHelper.MaxRowNumber, range.RightColumn)
        : new Area(range.TopRow, range.LeftColumn, range.BottomRow, XLHelper.MaxColumnNumber);

    private static bool ContainsWhole(Area outer, Area inner)
        => outer.Contains(inner.FirstPoint) && outer.Contains(inner.LastPoint);
}
