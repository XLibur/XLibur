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

        var comparer = new XLRangeRowsSortComparer(range.Worksheet, sortRange, sortColumns);
        var rows = new int[sortRange.Height];
        for (var i = 0; i < sortRange.Height; ++i)
            rows[i] = i + sortRange.TopRow;

        Array.Sort(rows, comparer);

        RepositionHyperlinks(range.Worksheet, sortRange, rows, sortRange.TopRow, sortsRows: true);
        cellsCollection.RemapRows(rows, sortRange);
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

        var comparer = new XLRangeColumnsSortComparer(range.Worksheet, sortRange, sortRows);
        var columns = new int[sortRange.Width];
        for (var i = 0; i < sortRange.Width; ++i)
            columns[i] = i + sortRange.LeftColumn;

        Array.Sort(columns, comparer);

        RepositionHyperlinks(range.Worksheet, sortRange, columns, sortRange.LeftColumn, sortsRows: false);
        cellsCollection.RemapColumns(columns, sortRange);
        MarkSortedDirty(range, sortRange);
    }

    /// <summary>
    /// Hyperlinks live beside the cells, not in their slices, so the remap does not move them.
    /// <paramref name="sortedOrder"/> lists, for each position, the row or column whose contents
    /// land there. It is read before the remap, which overwrites it.
    /// </summary>
    private static void RepositionHyperlinks(XLWorksheet worksheet, Area sortRange, int[] sortedOrder, int offset, bool sortsRows)
    {
        var newPosition = new int[sortedOrder.Length];
        for (var i = 0; i < sortedOrder.Length; i++)
            newPosition[sortedOrder[i] - offset] = i + offset;

        worksheet.Hyperlinks.RepositionSorted(sortRange, sortsRows, old => newPosition[old - offset]);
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
        range.Worksheet.Workbook.CalcEngine.MarkDirty(range.Worksheet, sortRange);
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
