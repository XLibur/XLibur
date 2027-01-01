using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.Tables;

/// <summary>
/// A table created where another table was is a new table, and no other table changes (#1597).
/// </summary>
public class TableAtOldAddressTests
{
    /// <summary>Each way to move the table <c>First</c> away from <c>C6:D9</c>, and where it is then.</summary>
    public static IEnumerable<Func<(Action<IXLWorksheet>, string)>> Moves()
    {
        yield return () => (ws => ws.Rows(1, 4).Delete(), "C2:D5");
        yield return () => (ws => ws.Row(1).InsertRowsAbove(4), "C10:D13");
        yield return () => (ws => ws.Columns("A:B").Delete(), "A6:B9");
        yield return () => (ws => ws.Column(1).InsertColumnsBefore(2), "E6:F9");
        yield return () => (ws => ws.Range("C1:D4").Delete(XLShiftDeletedCells.ShiftCellsUp), "C2:D5");
        yield return () => (ws => ws.Table("First").Resize("C20:D23"), "C20:D23");
    }

    [Test]
    [MethodDataSource(nameof(Moves))]
    public async Task NewTableDoesNotReplaceTheOneThatMoved(Action<IXLWorksheet> move, string movedTo)
    {
        foreach (var insertsData in new[] { false, true })
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet("Sheet");
            Fill(ws, 20);
            Fill(ws, 6);
            var first = ws.Range("C6:D9").CreateTable("First");
            var reader = wb.AddWorksheet("Other").Cell("A1");
            reader.FormulaA1 = "SUM(First[b])";
            move(ws);
            await Assert.That(first.RangeAddress.ToString()).IsEqualTo(movedTo);

            IXLTable second;
            if (insertsData)
            {
                second = ws.Cell("C6").InsertTable(Enumerable.Range(1, 3).Select(i => new { a = i, b = i }), "Second");
            }
            else
            {
                Fill(ws, 6);
                second = ws.Range("C6:D9").CreateTable("Second");
            }

            await Assert.That(second).IsNotSameReferenceAs(first);
            await Assert.That(Describe(ws)).IsEqualTo($"First {movedTo}, Second C6:D9");
            await Assert.That(reader.FormulaA1).IsEqualTo("SUM(First[b])");
            await Assert.That(reader.Value).IsEqualTo(60);

            // Both still move with their cells.
            var top = first.RangeAddress.FirstAddress.RowNumber;
            ws.Row(1).InsertRowsAbove(1);
            await Assert.That(second.RangeAddress.ToString()).IsEqualTo("C7:D10");
            await Assert.That(first.RangeAddress.FirstAddress.RowNumber).IsEqualTo(top + 1);
        }
    }

    [Test]
    public async Task NewTableHasNoSettingsOfARemovedOne()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet");
        Fill(ws, 6);
        ws.Range("C6:D9").CreateTable("First");
        var first = ws.Table("First");
        ws.Row(9).Delete();
        first.ShowTotalsRow = true;
        first.Theme = XLTableTheme.TableStyleDark3;
        await Assert.That(first.RangeAddress.ToString()).IsEqualTo("C6:D9");
        ws.Tables.Remove("First");
        Fill(ws, 6);

        var second = ws.Range("C6:D9").CreateTable("Second");

        await Assert.That(second).IsNotSameReferenceAs(first);
        await Assert.That(second.ShowTotalsRow).IsFalse();
        await Assert.That(second.Theme).IsEqualTo(XLTableTheme.TableStyleMedium2);
        await Assert.That(first.Name).IsEqualTo("First");
        await Assert.That(Describe(ws)).IsEqualTo("Second C6:D9");
    }

    /// <summary>A table that is off its sheet moves with the cells, so it is right when it is added again.</summary>
    [Test]
    public async Task RemovedTableMovesAndCanBeAddedAgain()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet");
        Fill(ws, 6);
        var table = ws.Range("C6:D9").CreateTable("First");

        ws.Tables.Remove("First");
        ws.Row(1).InsertRowsAbove(2);
        ws.Tables.Add(table);

        await Assert.That(Describe(ws)).IsEqualTo("First C8:D11");
    }

    [Test]
    public async Task AsTableAddsNoTable()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet");
        Fill(ws, 6);

        var first = ws.Range("C6:D9").AsTable("First");
        var second = ws.Range("C6:D9").AsTable("Second");
        ws.Row(1).InsertRowsAbove(1);

        await Assert.That(ws.Tables.Count()).IsEqualTo(0);
        await Assert.That($"{first.Name} {first.RangeAddress}").IsEqualTo("First C7:D10");
        await Assert.That($"{second.Name} {second.RangeAddress}").IsEqualTo("Second C7:D10");
    }

    private static string Describe(IXLWorksheet ws)
        => string.Join(", ", ws.Tables.OrderBy(t => t.Name).Select(t => $"{t.Name} {t.RangeAddress}"));

    private static void Fill(IXLWorksheet ws, int row)
        => ws.Cell(row, 3).InsertData(new object[]
        {
            new object[] { "a", "b" }, new object[] { 1, 10 }, new object[] { 2, 20 }, new object[] { 3, 30 },
        });
}
