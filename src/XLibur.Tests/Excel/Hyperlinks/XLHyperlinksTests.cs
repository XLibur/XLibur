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
}
