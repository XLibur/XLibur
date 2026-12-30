using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using XLibur.Excel.Coordinates;
using XLibur.Excel.Tables;

namespace XLibur.Excel;

/// <summary>
/// Contains the sort algorithm logic for ranges.
/// <see cref="XLRangeBase"/> delegates private sort helpers here.
/// </summary>
internal static class XLRangeSortHelper
{
    internal static void SortRangeRows(XLRangeBase range, IXLSortElements sortColumns)
    {
        var sortRange = range.SheetRange;
        var cellsCollection = range.Worksheet.Internals.CellsCollection;
        if (sortRange.IsEntireColumn())
        {
            // If we're dealing with the entire column, we're not interested in the unused cells
            var lastRowUsed = cellsCollection.LastRowUsed(Area.Full, XLCellsUsedOptions.Contents);
            sortRange = new Area(sortRange.FirstPoint, new Point(lastRowUsed, sortRange.RightColumn));
        }

        // Before the keys are read, as it calculates the dynamic arrays that a key can be a part of.
        var arrays = XLArrayFormulaSortGuard.GetMovableArrays(range.Worksheet, sortRange, sortsRows: true);
        var comparer = new XLRangeRowsSortComparer(range.Worksheet, sortRange, sortColumns);
        var rows = new int[sortRange.Height];
        for (var i = 0; i < sortRange.Height; ++i)
            rows[i] = i + sortRange.TopRow;

        Array.Sort(rows, comparer);

        var newPositions = GetNewPositions(rows, sortRange.TopRow);
        range.Worksheet.Hyperlinks.RepositionSorted(sortRange, sortsRows: true, old => newPositions[old - sortRange.TopRow]);
        var movedArrays = TakeOutMovedArrays(cellsCollection.FormulaSlice, arrays,
            old => new Point(newPositions[old.Row - sortRange.TopRow], old.Column));
        cellsCollection.RemapRows(rows, sortRange);
        foreach (var array in movedArrays)
            cellsCollection.FormulaSlice.SetArray(array.Range, array);

        MarkSortedDirty(range, sortRange);
    }

    internal static void SortRangeColumns(XLRangeBase range, IXLSortElements sortRows)
    {
        var sortRange = range.SheetRange;
        var cellsCollection = range.Worksheet.Internals.CellsCollection;
        if (sortRange.IsEntireRow())
        {
            // If we're dealing with the entire row, we're not interested in the unused cells
            var lastColumnCell = cellsCollection.LastColumnUsed(Area.Full, XLCellsUsedOptions.Contents);
            sortRange = new Area(sortRange.FirstPoint, new Point(sortRange.BottomRow, lastColumnCell));
        }

        // Before the keys are read, as it calculates the dynamic arrays that a key can be a part of.
        var arrays = XLArrayFormulaSortGuard.GetMovableArrays(range.Worksheet, sortRange, sortsRows: false);
        var comparer = new XLRangeColumnsSortComparer(range.Worksheet, sortRange, sortRows);
        var columns = new int[sortRange.Width];
        for (var i = 0; i < sortRange.Width; ++i)
            columns[i] = i + sortRange.LeftColumn;

        Array.Sort(columns, comparer);

        var newPositions = GetNewPositions(columns, sortRange.LeftColumn);
        range.Worksheet.Hyperlinks.RepositionSorted(sortRange, sortsRows: false, old => newPositions[old - sortRange.LeftColumn]);
        var movedArrays = TakeOutMovedArrays(cellsCollection.FormulaSlice, arrays,
            old => new Point(old.Row, newPositions[old.Column - sortRange.LeftColumn]));
        cellsCollection.RemapColumns(columns, sortRange);
        foreach (var array in movedArrays)
            cellsCollection.FormulaSlice.SetArray(array.Range, array);

        MarkSortedDirty(range, sortRange);
    }

    /// <summary>
    /// The row or column that each one of the sorted range moves to. Hyperlinks live beside the cells, not
    /// in their slices, and array formulas cover more than one cell, so the remap does not move either.
    /// <paramref name="sortedOrder"/> lists, for each position, the row or column whose contents
    /// land there. It is read before the remap, which overwrites it.
    /// </summary>
    private static int[] GetNewPositions(int[] sortedOrder, int offset)
    {
        var newPositions = new int[sortedOrder.Length];
        for (var i = 0; i < sortedOrder.Length; i++)
            newPositions[sortedOrder[i] - offset] = i + offset;

        return newPositions;
    }

    /// <summary>
    /// Takes each array formula that the sort moves out of its cells. The remap swaps cells one at a time,
    /// and an array formula has to move with all of its cells at once (#1584). Their values stay, for the
    /// remap to move.
    /// </summary>
    /// <returns>The formulas to set after the remap, each with its new range.</returns>
    private static List<XLCellFormula> TakeOutMovedArrays(FormulaSlice formulas, List<XLCellFormula> arrays, Func<Point, Point> getNewPoint)
    {
        var moved = new List<XLCellFormula>();
        foreach (var array in arrays)
        {
            var origin = array.Range.FirstPoint;
            var destination = getNewPoint(origin);
            if (destination == origin)
                continue;

            moved.Add(array.GetMovedTo(origin, destination));
            formulas.SetArray(array.Range, null);
        }

        return moved;
    }

    /// <summary>
    /// A sort moves cell contents between the cells' slices directly, not through the setters an edit
    /// uses, so it tells the calc engine itself, as a range value write does. Every formula that reads
    /// a cell of the sorted area is marked dirty. A formula the sort moved is a new, dirty formula
    /// already (#504). Each table the sort moved cells of is marked too, so a save drops the sort
    /// state its loaded part remembers (#904).
    /// </summary>
    private static void MarkSortedDirty(XLRangeBase range, Area sortRange)
    {
        range.Worksheet.Workbook.CalcEngine.OnCellsSorted(range.Worksheet, sortRange);
        foreach (var table in range.Worksheet.Tables.Cast<XLTable>())
        {
            if (table.SheetRange.Intersects(sortRange))
                table.SortedByModel = true;
        }
    }

    internal static IEnumerable<XLSortElement> ParseSortOrder(string columnsToSortBy, XLSortOrder defaultSortOrder, bool matchCase, bool ignoreBlanks)
    {
        foreach (var sortColumn in columnsToSortBy.Split(',').Select(coPair => coPair.Trim()))
        {
            var sortOrder = defaultSortOrder;

            string columnName;
            if (sortColumn.Contains(' '))
            {
                var pair = sortColumn.Split(' ');
                columnName = pair[0];
                sortOrder = pair[1].Equals("ASC", StringComparison.OrdinalIgnoreCase) ? XLSortOrder.Ascending : XLSortOrder.Descending;
            }
            else
            {
                columnName = sortColumn;
            }

            if (!int.TryParse(columnName, out var columnNumber))
                columnNumber = XLHelper.GetColumnNumberFromLetter(columnName);

            yield return new XLSortElement(
                columnNumber,
                sortOrder,
                ignoreBlanks,
                matchCase);
        }
    }

    internal static string DefaultSortString(XLRangeBase range)
    {
        var sb = new StringBuilder();
        var maxColumn = range.ColumnCount();
        if (maxColumn == XLHelper.MaxColumnNumber)
            maxColumn = ((IXLRangeBase)range).LastCellUsed(XLCellsUsedOptions.All)!.Address.ColumnNumber;
        for (var i = 1; i <= maxColumn; i++)
        {
            if (sb.Length > 0)
                sb.Append(',');

            sb.Append(i);
        }

        return sb.ToString();
    }
}
