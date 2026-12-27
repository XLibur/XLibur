using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.Ranges;

/// <summary>
/// Inserted cells take the style of the line before them, between the first and the last position that a
/// used cell or a merged range takes in it.
/// </summary>
public class InsertFormattingFromPreviousLineTests
{
    [Test]
    public async Task Inserted_columns_take_the_style_of_each_cell_to_their_left()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A2").Style.Font.Bold = true;
        ws.Cell("A4").Value = 1;
        ws.Cell("A5").Style.Font.Italic = true;
        ws.Cell("B3").Value = 2;

        ws.Column(2).InsertColumnsBefore(2);

        foreach (var column in new[] { "B", "C" })
        {
            await Assert.That(ws.Cell(column + "2").Style.Font.Bold).IsTrue();
            await Assert.That(ws.Cell(column + "3").Style.Font.Bold).IsFalse();
            await Assert.That(ws.Cell(column + "5").Style.Font.Italic).IsTrue();
            await Assert.That(ws.Cell(column + "4").IsEmpty()).IsTrue();
        }

        await Assert.That(ws.Cell("D3").Value).IsEqualTo((XLCellValue)2);
    }

    [Test]
    public async Task Inserted_rows_take_the_style_of_each_cell_above_them()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("B1").Style.Font.Bold = true;
        ws.Cell("E1").Style.Font.Italic = true;
        ws.Cell("C2").Value = 2;

        ws.Row(2).InsertRowsAbove(2);

        foreach (var row in new[] { 2, 3 })
        {
            await Assert.That(ws.Cell(row, 2).Style.Font.Bold).IsTrue();
            await Assert.That(ws.Cell(row, 3).Style.Font.Bold).IsFalse();
            await Assert.That(ws.Cell(row, 5).Style.Font.Italic).IsTrue();
        }

        await Assert.That(ws.Cell("C4").Value).IsEqualTo((XLCellValue)2);
    }

    [Test]
    public async Task A_cell_without_a_style_of_its_own_gives_the_one_of_its_row()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = 1;
        ws.Row(2).Style.Font.Bold = true;
        ws.Cell("A3").Value = 3;

        ws.Column(2).InsertColumnsBefore(1);

        await Assert.That(ws.Cell("B2").Style.Font.Bold).IsTrue();
        await Assert.That(ws.Cell("B3").Style.Font.Bold).IsFalse();
    }

    [Test]
    public async Task A_merged_range_in_the_line_before_counts_as_used()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Column(1).Style.Font.Bold = true;
        ws.Range("A3:A5").Merge(false);

        ws.Range("B1:B10").InsertColumnsBefore(1);

        await Assert.That(ws.Cell("B3").Style.Font.Bold).IsTrue();
        await Assert.That(ws.Cell("B5").Style.Font.Bold).IsTrue();
        await Assert.That(ws.Cell("B2").Style.Font.Bold).IsFalse();
        await Assert.That(ws.Cell("B6").Style.Font.Bold).IsFalse();
    }
}
