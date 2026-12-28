using System;
using System.Collections.Generic;
using System.Linq;
using XLibur.Excel.Coordinates;

namespace XLibur.Excel;

/// <summary>
/// Refuses a change of the contents of only some cells of an array formula. Excel refuses it too ("You
/// can't change part of an array"). The next calculation of the formula used to write over such a
/// change (#1567). <see cref="XLArrayFormulaSplitGuard"/> does the same for an insert or a delete.
/// </summary>
internal static class XLArrayFormulaPartGuard
{
    /// <summary>
    /// Throws when <paramref name="point"/> is one of the cells of a larger array formula.
    /// </summary>
    /// <exception cref="InvalidOperationException">The cell is a part of an array formula.</exception>
    internal static void EnsureNotPart(XLWorksheet worksheet, Point point)
    {
        var formulas = worksheet.Internals.CellsCollection.FormulaSlice;
        if (formulas.MayHoldMultiCellArray && formulas.Get(point) is { IsMultiCellArray: true } formula)
            throw PartOf(formula);
    }

    /// <summary>
    /// Throws when a cell of <paramref name="range"/> is in an array formula of more than one cell.
    /// </summary>
    /// <exception cref="InvalidOperationException">The range has such a cell.</exception>
    internal static void EnsureNoArray(XLRangeBase range)
    {
        var formulas = range.Worksheet.Internals.CellsCollection.FormulaSlice;
        if (!formulas.MayHoldMultiCellArray)
            return;

        using var enumerator = formulas.GetForwardEnumerator(Area.FromRangeAddress(range.RangeAddress));
        while (enumerator.MoveNext())
        {
            if (enumerator.Current.IsMultiCellArray)
                throw new InvalidOperationException($"Cannot merge cells of an array formula. The formula is at {enumerator.Current.Range}.");
        }
    }

    /// <summary>
    /// Removes each array formula that has all of its cells in <paramref name="ranges"/>, for a caller
    /// that then writes the cells one at a time. The values stay.
    /// </summary>
    /// <exception cref="InvalidOperationException">An array formula has only some of its cells in the
    /// ranges. Nothing is removed.</exception>
    internal static void RemoveWholeArrays(IEnumerable<XLRangeBase> ranges)
    {
        var arrays = new ArrayCells();
        foreach (var range in ranges)
        {
            if (range.RangeAddress.IsValid)
                arrays.Add(range.Worksheet, Area.FromRangeAddress(range.RangeAddress));
        }

        arrays.Remove();
    }

    /// <inheritdoc cref="RemoveWholeArrays(IEnumerable{XLRangeBase})"/>
    internal static void RemoveWholeArrays(IEnumerable<XLCell> cells)
    {
        var arrays = new ArrayCells();
        foreach (var cell in cells)
            arrays.Add(cell.Worksheet, new Area(cell.SheetPoint));

        arrays.Remove();
    }

    /// <inheritdoc cref="RemoveWholeArrays(IEnumerable{XLRangeBase})"/>
    internal static void RemoveWholeArrays(XLWorksheet worksheet, IEnumerable<Area> areas)
    {
        var arrays = new ArrayCells();
        foreach (var area in areas)
            arrays.Add(worksheet, area);

        arrays.Remove();
    }

    private static InvalidOperationException PartOf(XLCellFormula formula)
        => new($"Cannot change part of an array formula. Change or clear all of {formula.Range}.");

    /// <summary>The cells a caller is about to write that are in an array formula, for each formula.</summary>
    private readonly struct ArrayCells()
    {
        private readonly Dictionary<XLCellFormula, (XLWorksheet Worksheet, HashSet<Point> Points)> _arrays =
            new(ReferenceEqualityComparer.Instance);

        internal void Add(XLWorksheet worksheet, Area area)
        {
            var formulas = worksheet.Internals.CellsCollection.FormulaSlice;
            if (!formulas.MayHoldMultiCellArray)
                return;

            using var enumerator = formulas.GetForwardEnumerator(area);
            while (enumerator.MoveNext())
            {
                var formula = enumerator.Current;
                if (!formula.IsMultiCellArray)
                    continue;

                if (!_arrays.TryGetValue(formula, out var array))
                {
                    array = (worksheet, []);
                    _arrays.Add(formula, array);
                }

                array.Points.Add(enumerator.Point);
            }
        }

        internal void Remove()
        {
            foreach (var (formula, (_, points)) in _arrays)
            {
                if (points.Count != formula.Range.Width * formula.Range.Height)
                    throw PartOf(formula);
            }

            foreach (var (formula, (worksheet, points)) in _arrays)
            {
                var cells = worksheet.Internals.CellsCollection;
                cells.FormulaSlice.SetArray(formula.Range, null);

                // The text of a formula's result is inline, and the text of a value is not.
                foreach (var point in points)
                    cells.ValueSlice.SetShareString(point, true);

                worksheet.Workbook.CalcEngine.MarkDirty(worksheet, formula.Range);
            }
        }
    }
}
