using System;
using System.Linq;
using XLibur.Excel;
using System.Threading.Tasks;

namespace XLibur.Tests.Excel.Sparklines;

public class SparklineShiftTests
{
    [Test]
    public async Task SparklineAreShiftedOnColumnInsert()
    {
        await AssertSparklinePosition("D2", ws => ws.Column("C").InsertColumnsAfter(2), "F2");
    }

    [Test]
    public async Task SparklineAreShiftedOnColumnDelete()
    {
        await AssertSparklinePosition("F2", ws => ws.Column("C").Delete(), "E2");
    }

    [Test]
    public async Task SparklineColumnShiftedOutOfSheetAreRemoved()
    {
        await AssertSparklinePosition("XFD1", ws => ws.Column("C").InsertColumnsAfter(1), null!);
    }

    [Test]
    public async Task SparklineAreShiftedOnRowInsert()
    {
        await AssertSparklinePosition("B3", ws => ws.Row(2).InsertRowsBelow(3), "B6");
    }

    [Test]
    public async Task SparklineAreShiftedOnRowDelete()
    {
        await AssertSparklinePosition("F8", ws => ws.Rows(4, 6).Delete(), "F5");
    }

    [Test]
    public async Task SparklineRowShiftedOutOfSheetAreRemoved()
    {
        await AssertSparklinePosition($"A{XLHelper.MaxRowNumber}", ws => ws.Row(2).InsertRowsBelow(1), null!);
    }

    [Test]
    public async Task RowInsertKeepsASparklineThatAnotherMovesOnto()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.SparklineGroups.Add("A3", "C3:E3");
        ws.SparklineGroups.Add("A5", "C5:E5");

        ws.Row(1).InsertRowsAbove(2);

        await Assert.That(SparklineLocations(ws)).IsEquivalentTo(["A5:C5:E5", "A7:C7:E7"]);
    }

    [Test]
    public async Task RowDeleteKeepsASparklineThatAnotherMovesOnto()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.SparklineGroups.Add("A5", "C5:E5");
        ws.SparklineGroups.Add("A4", "C4:E4");
        ws.SparklineGroups.Add("A3", "C3:E3");

        ws.Row(3).Delete();

        await Assert.That(SparklineLocations(ws)).IsEquivalentTo(["A3:C3:E3", "A4:C4:E4"]);
    }

    [Test]
    public async Task ColumnInsertAndDeleteKeepASparklineThatAnotherMovesOnto()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.SparklineGroups.Add("C1", "C3:C5");
        ws.SparklineGroups.Add("E1", "E3:E5");

        ws.Column(1).InsertColumnsBefore(2);
        await Assert.That(SparklineLocations(ws)).IsEquivalentTo(["E1:E3:E5", "G1:G3:G5"]);

        ws.Columns(1, 2).Delete();
        await Assert.That(SparklineLocations(ws)).IsEquivalentTo(["C1:C3:C5", "E1:E3:E5"]);
    }

    private static string[] SparklineLocations(IXLWorksheet ws)
        => ws.SparklineGroups
            .SelectMany(g => g)
            .Select(s => $"{s.Location.Address}:{s.SourceData.RangeAddress}")
            .ToArray();

    private static async Task AssertSparklinePosition(string sparklineAddress, Action<IXLWorksheet> insertAction, string expectedAddress)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("B2").Value = 1;
        ws.Cell("C2").Value = 2;
        var sparklineGroup = ws.SparklineGroups.Add(sparklineAddress, "B2:C2");
        insertAction(ws);
        await Assert.That(sparklineGroup.SingleOrDefault()?.Location.Address.ToString()).IsEqualTo(expectedAddress);
        if (expectedAddress is null)
            await Assert.That(sparklineGroup).IsEmpty();
    }
}
