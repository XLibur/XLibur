using System;
using System.Collections.Generic;
using System.Linq;
using XLibur.Excel.Coordinates;

namespace XLibur.Excel;

/// <summary>
/// Deletes the rows of an <see cref="IXLRangeRows"/> or the columns of an <see cref="IXLRangeColumns"/>.
/// </summary>
/// <remarks>
/// Adjacent lines on one sheet that span the same cells are deleted as one block, so an array formula
/// the block removes whole is not first split by the delete of one of its lines (#1147). Every block
/// is checked before the first is deleted, so a block that would split an array formula refuses the
/// whole deletion.
/// </remarks>
internal static class XLRangeLinesDelete
{
    /// <param name="lines">The range rows or range columns to delete.</param>
    /// <param name="rows">The lines are rows, and the cells below them move up.</param>
    /// <param name="deleteAlone">The delete of a line that must not be merged into a block, or <c>null</c>
    /// for a line that may be.</param>
    internal static void Delete<TLine>(IEnumerable<TLine> lines, bool rows, Func<TLine, Action?>? deleteAlone = null)
        where TLine : XLRangeBase
    {
        var blocks = new List<Block>();
        var mergeable = new List<(XLWorksheet Worksheet, Area Area)>();
        foreach (var line in lines)
        {
            if (!line.RangeAddress.IsValid)
                continue;

            var area = Area.FromRangeAddress(line.RangeAddress);
            var delete = deleteAlone?.Invoke(line);
            if (delete is not null)
                blocks.Add(new Block(line.Worksheet, area, delete));
            else
                mergeable.Add((line.Worksheet, area));
        }

        foreach (var group in mergeable.GroupBy(l => (l.Worksheet, Span: Span(l.Area, rows)), l => Start(l.Area, rows)))
            AddRuns(blocks, group.Key.Worksheet, group.Key.Span, group, rows);

        // Last line first, so a delete never moves a block that is still to be deleted, and the check
        // of each block below, made before any delete, still holds when that block is deleted.
        var ordered = blocks.OrderByDescending(b => Start(b.Area, rows)).ToList();

        foreach (var block in ordered)
            XLArrayFormulaSplitGuard.EnsureNotSplit(block.Worksheet, block.Area, shiftsRows: rows, deletes: true);

        var shift = rows ? XLShiftDeletedCells.ShiftCellsUp : XLShiftDeletedCells.ShiftCellsLeft;
        foreach (var (worksheet, area, deleteLine) in ordered)
        {
            if (deleteLine is not null)
                deleteLine();
            else
                worksheet.Range(area.TopRow, area.LeftColumn, area.BottomRow, area.RightColumn).Delete(shift);
        }
    }

    private static void AddRuns(List<Block> blocks, XLWorksheet worksheet, (int First, int Last) span,
        IEnumerable<int> lineNumbers, bool rows)
    {
        var numbers = lineNumbers.Distinct().OrderByDescending(n => n).ToList();
        var i = 0;
        while (i < numbers.Count)
        {
            var last = numbers[i];
            while (i + 1 < numbers.Count && numbers[i + 1] == numbers[i] - 1)
                i++;

            var first = numbers[i];
            var area = rows
                ? new Area(first, span.First, last, span.Last)
                : new Area(span.First, first, span.Last, last);
            blocks.Add(new Block(worksheet, area, null));
            i++;
        }
    }

    private static int Start(Area area, bool rows) => rows ? area.TopRow : area.LeftColumn;

    private static (int First, int Last) Span(Area area, bool rows)
        => rows ? (area.LeftColumn, area.RightColumn) : (area.TopRow, area.BottomRow);

    /// <param name="Worksheet">The sheet of the block.</param>
    /// <param name="Area">The cells the block deletes.</param>
    /// <param name="DeleteLine">Deletes the block's one line, or <c>null</c> to delete the block's cells.</param>
    private readonly record struct Block(XLWorksheet Worksheet, Area Area, Action? DeleteLine);
}
