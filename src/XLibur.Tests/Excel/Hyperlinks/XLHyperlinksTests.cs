using System;
using System.Collections.Generic;
using System.Linq;
using XLibur.Excel;
using System.Threading.Tasks;

namespace XLibur.Tests.Excel.Hyperlinks;

public class XLHyperlinksTests
{
    [Test]
    [MethodDataSource(nameof(StructuralChangeCases))]
    public async Task Hyperlink_is_moved_on_sheet_structure_change(string hyperlinkPosition, Action<IXLWorksheet> structuralChange, string expectedPosition)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var hyperlink = new XLHyperlink("https://example.com");
        ws.Cell(hyperlinkPosition).SetHyperlink(hyperlink);

        structuralChange(ws);

        await Assert.That(ws.Cell(hyperlinkPosition).HasHyperlink).IsFalse();
        await Assert.That(hyperlink).IsSameReferenceAs(ws.Cell(expectedPosition).GetHyperlink());
    }

    public static IEnumerable<object[]> StructuralChangeCases
    {
        get
        {
            return new List<(string, Action<IXLWorksheet>, string)>
            {
                ("D5", ws => ws.Range("A5:B5").Delete(XLShiftDeletedCells.ShiftCellsLeft), "B5"),
                ("D5", ws => ws.Range("B2:D4").Delete(XLShiftDeletedCells.ShiftCellsUp), "D2"),
                ("D5", ws => ws.Column("D").InsertColumnsBefore(2), "F5"), // Insert column leftward
                ("D5", ws => ws.Row(2).InsertRowsAbove(4), "D9"), // Insert row above
            }.Select(x => new object[] { x.Item1, x.Item2, x.Item3 });
        }
    }

    [Test]
    [MethodDataSource(nameof(LandsOnLinkCases))]
    public async Task Hyperlink_can_move_onto_a_cell_whose_hyperlink_also_moves(
        string[] linkCells, Action<IXLWorksheet> structuralChange, string[] expectedCells)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var hyperlinks = linkCells.Select(cell =>
        {
            var hyperlink = new XLHyperlink($"https://example.com/{cell}");
            ws.Cell(cell).SetHyperlink(hyperlink);
            return hyperlink;
        }).ToArray();

        structuralChange(ws);

        await Assert.That(ws.Hyperlinks.Count()).IsEqualTo(expectedCells.Count(c => c is not null));
        for (var i = 0; i < hyperlinks.Length; i++)
        {
            if (expectedCells[i] is null)
                continue;

            await Assert.That(ws.Cell(expectedCells[i]).GetHyperlink()).IsSameReferenceAs(hyperlinks[i]);
        }
    }

    public static IEnumerable<Func<(string[], Action<IXLWorksheet>, string[])>> LandsOnLinkCases()
    {
        yield return () => (["A3", "A5"], ws => ws.Row(1).InsertRowsAbove(2), ["A5", "A7"]);
        yield return () => (["A3", "A5"], ws => ws.Row(1).InsertRowsBelow(2), ["A5", "A7"]);
        yield return () => (["C1", "E1"], ws => ws.Column(1).InsertColumnsBefore(2), ["E1", "G1"]);
        yield return () => (["C1", "E1"], ws => ws.Column(1).InsertColumnsAfter(2), ["E1", "G1"]);
        yield return () => (["A3", "A5"], ws => ws.Range("A1:B1").InsertRowsAbove(2), ["A5", "A7"]);
        yield return () => (["C1", "E1"], ws => ws.Range("A1:A2").InsertColumnsBefore(2), ["E1", "G1"]);
        yield return () => (["A5", "A3"], ws => ws.Rows(3, 4).Delete(), ["A3", null!]);
        yield return () => (["E1", "C1"], ws => ws.Columns(3, 4).Delete(), ["C1", null!]);
        yield return () => (["A5", "A3"], ws => ws.Range("A3:B4").Delete(XLShiftDeletedCells.ShiftCellsUp), ["A3", null!]);
        yield return () => (["E1", "C1"], ws => ws.Range("C1:D2").Delete(XLShiftDeletedCells.ShiftCellsLeft), ["C1", null!]);
        yield return () => (["A3", "A4", "A5", "A6"], ws => ws.Row(3).InsertRowsAbove(1), ["A4", "A5", "A6", "A7"]);
        yield return () => (["A6", "A5", "A4", "A3"], ws => ws.Row(3).Delete(), ["A5", "A4", "A3", null!]);
        yield return () => (["A3", "A5"], ws =>
        {
            ws.Range("A3:B3").Merge();
            ws.Range("A5:B5").Merge();
            ws.Row(1).InsertRowsAbove(2);
        }, ["A5", "A7"]);
    }

    [Test]
    public async Task Hyperlink_attached_to_one_cell_cannot_be_set_on_another_cell_of_the_same_sheet()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var hyperlink = new XLHyperlink("https://example.com");
        ws.Cell("A1").SetHyperlink(hyperlink);

        await Assert.That(() => ws.Cell("B1").SetHyperlink(hyperlink)).Throws<InvalidOperationException>();

        await Assert.That(ws.Cell("B1").HasHyperlink).IsFalse();
        await Assert.That(ws.Hyperlinks.Count()).IsEqualTo(1);
        await Assert.That(hyperlink.Cell!.Address.ToString()).IsEqualTo("A1");
        await Assert.That(ws.Hyperlinks.Delete(hyperlink)).IsTrue();
    }

    [Test]
    public async Task Rejected_SetHyperlink_keeps_the_target_cells_own_hyperlink()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var first = new XLHyperlink("https://example.com/first");
        var second = new XLHyperlink("https://example.com/second");
        ws.Cell("A1").SetHyperlink(first);
        ws.Cell("B1").SetHyperlink(second);

        await Assert.That(() => ws.Cell("B1").SetHyperlink(first)).Throws<InvalidOperationException>();

        await Assert.That(ws.Cell("B1").GetHyperlink()).IsSameReferenceAs(second);
        await Assert.That(ws.Cell("B1").Style.Font.Underline).IsEqualTo(XLFontUnderlineValues.Single);
    }

    [Test]
    public async Task Hyperlink_can_be_set_again_on_its_own_cell()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var hyperlink = new XLHyperlink("https://example.com");
        ws.Cell("A1").SetHyperlink(hyperlink);

        ws.Cell("A1").SetHyperlink(hyperlink);

        await Assert.That(ws.Hyperlinks.Count()).IsEqualTo(1);
        await Assert.That(hyperlink.Cell!.Address.ToString()).IsEqualTo("A1");
    }

    [Test]
    [MethodDataSource(nameof(RemovesLinkCellCases))]
    public async Task Hyperlink_whose_cell_is_removed_can_be_set_on_another_sheet(Action<IXLWorksheet> removeA3)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("First");
        var other = wb.AddWorksheet("Second");
        var hyperlink = new XLHyperlink("https://example.com/a");
        ws.Cell("A3").SetHyperlink(hyperlink);

        removeA3(ws);
        other.Cell("A1").SetHyperlink(hyperlink);

        await Assert.That(ws.Hyperlinks.Count()).IsEqualTo(0);
        await Assert.That(other.Cell("A1").GetHyperlink()).IsSameReferenceAs(hyperlink);
        await Assert.That(hyperlink.Cell!.Worksheet.Name).IsEqualTo("Second");
    }

    public static IEnumerable<Func<Action<IXLWorksheet>>> RemovesLinkCellCases()
    {
        yield return () => ws => ws.Row(3).Delete();
        yield return () => ws => ws.Column(1).Delete();
        yield return () => ws => ws.Range("A3:B3").Delete(XLShiftDeletedCells.ShiftCellsUp);
        yield return () => ws => ws.Range("A3:A4").Delete(XLShiftDeletedCells.ShiftCellsLeft);
    }

    [Test]
    public async Task Sorting_rows_moves_hyperlinks_with_their_cells()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var links = new XLHyperlink[4];
        for (var i = 0; i < 4; i++)
        {
            ws.Cell(i + 1, 1).Value = i + 1;
            links[i] = new XLHyperlink($"https://example.com/{i + 1}");
            ws.Cell(i + 1, 1).SetHyperlink(links[i]);
        }

        ws.Range("A1:A4").Sort(1, XLSortOrder.Descending);

        for (var row = 1; row <= 4; row++)
        {
            var cell = ws.Cell(row, 1);
            await Assert.That(cell.GetHyperlink()).IsSameReferenceAs(links[cell.GetValue<int>() - 1]);
        }

        await Assert.That(ws.Hyperlinks.Count()).IsEqualTo(4);
    }

    [Test]
    public async Task Sorting_columns_moves_hyperlinks_with_their_cells()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var links = new XLHyperlink[3];
        for (var i = 0; i < 3; i++)
        {
            ws.Cell(1, i + 1).Value = i + 1;
            links[i] = new XLHyperlink($"https://example.com/{i + 1}");
            ws.Cell(1, i + 1).SetHyperlink(links[i]);
        }

        ws.Range("A1:C1").SortLeftToRight(XLSortOrder.Descending);

        for (var column = 1; column <= 3; column++)
        {
            var cell = ws.Cell(1, column);
            await Assert.That(cell.GetHyperlink()).IsSameReferenceAs(links[cell.GetValue<int>() - 1]);
        }
    }

    [Test]
    public async Task Sorting_leaves_hyperlinks_outside_the_sorted_range_in_place()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = 1;
        ws.Cell("A2").Value = 2;
        var outside = new XLHyperlink("https://example.com/outside");
        ws.Cell("B1").SetHyperlink(outside);

        ws.Range("A1:A2").Sort(1, XLSortOrder.Descending);

        await Assert.That(ws.Cell("B1").GetHyperlink()).IsSameReferenceAs(outside);
    }
}
