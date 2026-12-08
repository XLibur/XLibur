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
        // Every cell in this area either moves or, for a delete, is removed. No cell outside it changes.
        var affected = shiftsRows
            ? new Area(range.TopRow, range.LeftColumn, XLHelper.MaxRowNumber, range.RightColumn)
            : new Area(range.TopRow, range.LeftColumn, range.BottomRow, XLHelper.MaxColumnNumber);

        using var formulas = worksheet.Internals.CellsCollection.FormulaSlice.GetForwardEnumerator(affected);
        while (formulas.MoveNext())
        {
            var formula = formulas.Current;
            if (formula.Type == FormulaType.Normal)
                continue;

            var array = formula.Range;
            var allDeleted = deletes && ContainsWhole(range, array);
            var allMoved = ContainsWhole(affected, array) && !(deletes && range.Intersects(array));
            if (!allDeleted && !allMoved)
                throw new InvalidOperationException(
                    $"Cannot change part of an array or data table formula. The formula at {array} would be split.");
        }
    }

    private static bool ContainsWhole(Area outer, Area inner)
        => outer.Contains(inner.FirstPoint) && outer.Contains(inner.LastPoint);
}
