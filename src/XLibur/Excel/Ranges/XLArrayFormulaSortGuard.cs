using System;
using System.Collections.Generic;
using XLibur.Excel.Coordinates;

namespace XLibur.Excel;

/// <summary>
/// Refuses a sort that would split an array formula, a data table or a spill. A sort moves each row, or
/// each column, on its own, so only one that lies in a single row or column of the sorted range can move.
/// Excel refuses the others ("You can't change part of an array"), also when the rows are in order already.
/// </summary>
internal static class XLArrayFormulaSortGuard
{
    /// <summary>
    /// Throws when a sort of <paramref name="sortRange"/> splits an array. Nothing is changed.
    /// </summary>
    /// <returns>The array formulas in the range, which all can move. Dynamic arrays are not among them.</returns>
    /// <exception cref="InvalidOperationException">An array covers more than one of the sorted rows or
    /// columns, or has cells outside of the range.</exception>
    internal static List<XLCellFormula> GetMovableArrays(XLWorksheet worksheet, Area sortRange, bool sortsRows)
    {
        foreach (var spill in worksheet.Workbook.CalcEngine.GetSpillsInto(worksheet, sortRange))
            EnsureMovable(spill, sortRange, sortsRows);

        var arrays = new List<XLCellFormula>();
        using var formulas = worksheet.Internals.CellsCollection.FormulaSlice.GetForwardEnumerator(sortRange);
        while (formulas.MoveNext())
        {
            var formula = formulas.Current;
            if (formula.Type == FormulaType.Normal)
                continue;

            // XLibur has no model of what a moved data table becomes.
            if (formula.Type == FormulaType.DataTable)
                throw new InvalidOperationException($"Cannot sort the cells of a data table. The data table is at {formula.Range}.");

            EnsureMovable(formula.Range, sortRange, sortsRows);

            // Each cell of an array formula holds it, so it is taken at the first one.
            if (formula.Range.FirstPoint == formulas.Point)
                arrays.Add(formula);
        }

        return arrays;
    }

    private static void EnsureMovable(Area array, Area sortRange, bool sortsRows)
    {
        var isInOneLine = (sortsRows ? array.Height : array.Width) == 1;
        var isInside = sortRange.Contains(array.FirstPoint) && sortRange.Contains(array.LastPoint);
        if (!isInOneLine || !isInside)
            throw new InvalidOperationException(
                $"Cannot sort part of an array. The formula in {array.FirstPoint} fills {array}, which is not in one {(sortsRows ? "row" : "column")} of the sorted range.");
    }
}
