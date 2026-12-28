using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.Tables;

/// <summary>
/// A table goes with its cells. It used to stay on the sheet without an address, and the next save
/// threw (#1570).
/// </summary>
public class DeletedTableTests
{
    public static IEnumerable<(string, Action<IXLWorksheet>)> Deletes()
    {
        yield return ("rows", ws => ws.Rows(1, 3).Delete());
        yield return ("separate rows", ws => ws.Rows("1,2,3,6").Delete());
        yield return ("rows from the bottom", ws => { for (var row = 3; row > 0; row--) ws.Row(row).Delete(); });
        yield return ("column", ws => ws.Column("F").Delete());
        yield return ("columns", ws => ws.Columns("E:G").Delete());
        yield return ("table, shift up", ws => ws.Table("T").Delete(XLShiftDeletedCells.ShiftCellsUp));
        yield return ("table, shift left", ws => ws.Table("T").Delete(XLShiftDeletedCells.ShiftCellsLeft));
        yield return ("larger range", ws => ws.Range("E1:G5").Delete(XLShiftDeletedCells.ShiftCellsLeft));
        yield return ("rows, with an array formula", ws =>
        {
            ws.Range("K10:K11").FormulaArrayA1 = "{1;2}";
            ws.Rows(1, 3).Delete();
        });
    }

    [Test]
    [MethodDataSource(nameof(Deletes))]
    public async Task TableGoesWithItsCells(string name, Action<IXLWorksheet> delete)
    {
        foreach (var isLoaded in new[] { false, true })
        {
            using var wb = CreateWorkbook(isLoaded);
            var ws = wb.Worksheet("Sheet");
            _ = ws.Cell("H9").Value;

            delete(ws);

            await Assert.That(ws.Tables.Select(t => t.Name)).IsEquivalentTo(["Other"]).Because(name);
            using var ms = new MemoryStream();
            wb.SaveAs(ms, validate: true);
            using var saved = new XLWorkbook(ms);
            var table = saved.Worksheet("Sheet").Tables.Single();
            await Assert.That(table.Name).IsEqualTo("Other").Because(name);
            await Assert.That(table.DataRange!.FirstCell().GetText()).IsEqualTo("b").Because(name);
        }
    }

    [Test]
    public async Task FormulaOfADeletedTableIsCalculatedAgain()
    {
        using var wb = CreateWorkbook(isLoaded: false);
        var ws = wb.Worksheet("Sheet");
        ws.Cell("M20").FormulaA1 = "SUM(T[v])";
        await Assert.That(ws.Cell("M20").Value).IsEqualTo((XLCellValue)5);

        ws.Range("F1:F3").Delete(XLShiftDeletedCells.ShiftCellsUp);

        await Assert.That(ws.Cell("M20").Value.IsError).IsTrue();
    }

    [Test]
    public async Task NameOfADeletedTableCanBeUsedAgain()
    {
        using var wb = CreateWorkbook(isLoaded: false);
        var ws = wb.Worksheet("Sheet");
        ws.Column("F").Delete();

        ws.Cell("S1").Value = "v";
        ws.Cell("S2").Value = 7;
        ws.Range("S1:S2").CreateTable("T");
        ws.Cell("M20").FormulaA1 = "SUM(T[v])";

        await Assert.That(ws.Cell("M20").Value).IsEqualTo((XLCellValue)7);
    }

    [Test]
    [Arguments(true)]
    [Arguments(false)]
    public async Task EveryTableGoesWithAllCellsOfTheSheet(bool deletesRows)
    {
        using var wb = CreateWorkbook(isLoaded: true);
        var ws = wb.Worksheet("Sheet");

        if (deletesRows)
            ws.Rows().Delete();
        else
            ws.Columns().Delete();

        await Assert.That(ws.Tables.Count()).IsEqualTo(0);
        using var ms = new MemoryStream();
        wb.SaveAs(ms, validate: true);
        using var saved = new XLWorkbook(ms);
        await Assert.That(saved.Worksheet("Sheet").Tables.Count()).IsEqualTo(0);
    }

    [Test]
    public async Task RenameOfADeletedTableDoesNotBringItBack()
    {
        using var wb = CreateWorkbook(isLoaded: false);
        var ws = wb.Worksheet("Sheet");
        var table = ws.Table("T");
        ws.Column("F").Delete();

        table.Name = "U";

        await Assert.That(ws.Tables.Select(t => t.Name)).IsEquivalentTo(["Other"]);
    }

    [Test]
    public async Task TableThatKeepsACellStays()
    {
        using var wb = CreateWorkbook(isLoaded: false);
        var ws = wb.Worksheet("Sheet");

        ws.Rows(2, 3).Delete();

        await Assert.That(ws.Table("T").RangeAddress.ToString()).IsEqualTo("F1:F1");
    }

    /// <summary>A column keeps its totals function when the totals row is turned off (#1571).</summary>
    [Test]
    public async Task TableWithATotalsFunctionAndNoTotalsRowCanBeRenamed()
    {
        using var wb = CreateWorkbook(isLoaded: false);
        var ws = wb.Worksheet("Sheet");
        var table = ws.Table("T");
        table.ShowTotalsRow = true;
        table.Field("v").TotalsRowFunction = XLTotalsRowFunction.Sum;
        table.ShowTotalsRow = false;

        table.Name = "U";

        await Assert.That(table.Name).IsEqualTo("U");
        await Assert.That(ws.Tables.Select(t => t.Name)).IsEquivalentTo(["U", "Other"]);
        await Assert.That(ws.Cell("F4").IsEmpty()).IsTrue();
        using var ms = new MemoryStream();
        wb.SaveAs(ms, validate: true);
    }

    [Test]
    public async Task RenameUpdatesTheFormulaOfAShownTotalsRow()
    {
        using var wb = CreateWorkbook(isLoaded: false);
        var ws = wb.Worksheet("Sheet");
        var table = ws.Table("T");
        table.Field("v").Name = "v 1";
        table.ShowTotalsRow = true;
        table.Field("v 1").TotalsRowFunction = XLTotalsRowFunction.Sum;

        table.Name = "U";

        await Assert.That(ws.Cell("F4").FormulaA1).IsEqualTo("SUBTOTAL(109,U[[v 1]])");
        await Assert.That(ws.Cell("F4").Value).IsEqualTo((XLCellValue)5);
    }

    private static XLWorkbook CreateWorkbook(bool isLoaded)
    {
        var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet");
        ws.Cell("F1").Value = "v";
        ws.Cell("F2").Value = 2;
        ws.Cell("F3").Value = 3;
        ws.Range("F1:F3").CreateTable("T");
        ws.Cell("H8").Value = "w";
        ws.Cell("H9").Value = "b";
        ws.Range("H8:H9").CreateTable("Other");
        if (!isLoaded)
            return wb;

        using (wb)
        {
            var ms = new MemoryStream();
            wb.SaveAs(ms);
            return new XLWorkbook(ms);
        }
    }
}
