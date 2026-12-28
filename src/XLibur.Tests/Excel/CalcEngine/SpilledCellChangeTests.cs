using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>
/// A value put in a spilled cell stays, and the formula shows <c>#SPILL!</c>, as in Excel. The next
/// calculation of the formula used to write over such a value (#1567).
/// </summary>
public class SpilledCellChangeTests
{
    private const string Text = "text";

    public static IEnumerable<(string, string, Action<IXLWorksheet>)> BlockingChanges()
    {
        yield return ("cell value", "50,", ws => ws.Cell("E2").Value = 50);
        yield return ("last cell value", ",50", ws => ws.Cell("E3").Value = 50);
        yield return ("sheet value", "50,", ws => ws.SetCellValue(2, 5, 50));
        yield return ("cell formula", "2,", ws => ws.Cell("E2").FormulaA1 = "1+1");
        yield return ("cell array formula", "9,", ws => ws.Range("E2:E2").FormulaArrayA1 = "9");
        yield return ("new rich text", "2text,", ws => ws.Cell("E2").CreateRichText().AddText(Text));
        yield return ("rich text edit", "2text,", ws => ws.Cell("E2").GetRichText().AddText(Text));
        yield return ("cell copy", "90,", ws => ws.Cell("H9").CopyTo(ws.Cell("E2")));
        yield return ("range value", "50,50", ws => ws.Range("E2:F9").Value = 50);
        yield return ("insert data", "7,8", ws => ws.Cell("E2").InsertData(new[] { 7, 8 }));
    }

    [Test]
    [MethodDataSource(nameof(BlockingChanges))]
    public async Task ChangeOfASpilledCellStaysAndBlocksTheSpill(string name, string expected, Action<IXLWorksheet> change)
    {
        foreach (var hasTree in new[] { false, true })
        {
            using var wb = new XLWorkbook();
            var ws = CreateSheet(wb);
            ws.Cell("G1").FormulaA1 = "COUNT(E1:E3)";
            ws.Cell("G2").FormulaA1 = "ISERROR(E1)";
            ws.Cell("G3").FormulaA1 = "E3&\"\"";
            wb.RecalculateAllFormulas();
            if (hasTree)
                ws.Cell("Z99").Value = 1;

            change(ws);

            // Read before the array formula is, so the readers have to know that it changed.
            await Assert.That(ws.Cell("G2").Value).IsEqualTo((XLCellValue)true).Because(name);
            await Assert.That(ws.Cell("G3").GetText()).IsEqualTo(expected.Split(',')[1]).Because(name);
            var numbers = expected.Split(',').Count(v => double.TryParse(v, out _));
            await Assert.That(ws.Cell("G1").Value).IsEqualTo((XLCellValue)numbers).Because(name);
            await Assert.That(Values(ws, "E1:E3")).IsEqualTo("#SPILL!," + expected).Because(name);

            wb.RecalculateAllFormulas();
            await Assert.That(Values(ws, "E1:E3")).IsEqualTo("#SPILL!," + expected).Because(name);
        }
    }

    [Test]
    public async Task ClearedSpilledCellGetsItsValueBack()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("G1").FormulaA1 = "SUM(E2:E2)";
        ws.Cell("G2").FormulaA1 = "E2+100";
        ws.Cell("G3").FormulaA1 = "COUNTIF(E2:E3,2)";
        wb.RecalculateAllFormulas();

        ws.Cell("E2").Clear();

        await Assert.That(Values(ws, "G1:G3")).IsEqualTo("2,102,1");
        await Assert.That(Values(ws, "E1:E3")).IsEqualTo("1,2,3");
    }

    [Test]
    [Arguments("SUM(E2:E3)", 5)]
    [Arguments("E3+100", 103)]
    [Arguments("COUNTIF(E2:E3,3)", 1)]
    [Arguments("COUNTBLANK(E2:E3)", 0)]
    [Arguments("SUMPRODUCT(E2:E3*1)", 5)]
    [Arguments("MATCH(3,E2:E3,0)", 2)]
    [Arguments("SUBTOTAL(9,E2:E3)", 5)]
    [Arguments("AGGREGATE(9,4,E2:E3)", 5)]
    public async Task FormulaSpillsAgainWhenItsCellsAreCleared(string reader, double expected)
    {
        foreach (var recalculateAll in new[] { false, true })
        {
            using var wb = new XLWorkbook();
            var ws = CreateSheet(wb);
            ws.Cell("A1").FormulaA1 = reader;
            wb.RecalculateAllFormulas();

            ws.Cell("E2").Value = 50;
            _ = ws.Cell("A1").Value;
            await Assert.That(ws.Cell("E1").Value).IsEqualTo(XLError.SpillRange);
            _ = ws.Cell("A1").Value;

            ws.Cell("E2").Clear();
            if (recalculateAll)
                wb.RecalculateAllFormulas();

            // Read first: it has to calculate the array formula, whose cells are all empty now.
            await Assert.That(ws.Cell("A1").Value).IsEqualTo((XLCellValue)expected);
            await Assert.That(Values(ws, "E1:E3")).IsEqualTo("1,2,3");
        }
    }

    [Test]
    public async Task ValuePutInAndTakenOutBeforeACalculationLeavesTheSpill()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("A1").FormulaA1 = "SUM(E2:E3)";
        wb.RecalculateAllFormulas();

        ws.Cell("E2").Value = 50;
        ws.Cell("E2").Value = Blank.Value;

        await Assert.That(ws.Cell("A1").Value).IsEqualTo((XLCellValue)5);
        await Assert.That(Values(ws, "E1:E3")).IsEqualTo("1,2,3");
    }

    [Test]
    public async Task FormulaStaysBlockedUntilTheLastBlockingCellIsCleared()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);

        ws.Cell("E2").Value = 50;
        ws.Cell("E3").Value = 60;
        await Assert.That(Values(ws, "E1:E3")).IsEqualTo("#SPILL!,50,60");

        ws.Cell("E2").Clear();
        await Assert.That(Values(ws, "E1:E3")).IsEqualTo("#SPILL!,,60");

        ws.Cell("E3").Clear();
        await Assert.That(Values(ws, "E1:E3")).IsEqualTo("1,2,3");
    }

    [Test]
    public async Task FormulaThatReadsTheCellInItsWayIsNotACycle()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet");
        ws.Cell("E2").Value = 3;
        ws.Cell("G1").FormulaA1 = "SUM(E2:E4)";
        ws.Cell("E1").SetDynamicFormulaA1("SEQUENCE(G1)");
        await Assert.That(ws.Cell("E1").Value).IsEqualTo(XLError.SpillRange);

        ws.Cell("E2").Value = 4;

        await Assert.That(ws.Cell("G1").Value).IsEqualTo((XLCellValue)4);
        await Assert.That(ws.Cell("E1").Value).IsEqualTo(XLError.SpillRange);
    }

    [Test]
    public async Task BlockedFormulaOfALoadedFileSpillsWhenItsCellsAreCleared()
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = CreateSheet(wb);
            ws.Cell("E2").Value = 50;
            wb.RecalculateAllFormulas();
            wb.SaveAs(ms);
        }

        using var loaded = new XLWorkbook(ms);
        var sheet = loaded.Worksheet("Sheet");
        await Assert.That(Values(sheet, "E1:E3")).IsEqualTo("#SPILL!,50,");

        sheet.Cell("E2").Clear();

        await Assert.That(Values(sheet, "E1:E3")).IsEqualTo("1,2,3");
    }

    [Test]
    public async Task ValueNextToABlockedFormulaDoesNotMarkItDirty()
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = CreateSheet(wb);
            ws.Cell("E2").Value = 50;
            wb.RecalculateAllFormulas();
            wb.SaveAs(ms);
        }

        // The file does not have the size of the result, so any empty cell could be in its area.
        using var loaded = new XLWorkbook(ms);
        var sheet = loaded.Worksheet("Sheet");
        sheet.Cell("F9").Value = 1;
        await Assert.That(sheet.Cell("E1").NeedsRecalculation).IsFalse();

        sheet.Cell("E1").InvalidateFormula();
        _ = sheet.Cell("E1").Value;

        // It is known after a calculation.
        sheet.Cell("F9").Clear();
        await Assert.That(sheet.Cell("E1").NeedsRecalculation).IsFalse();
    }

    [Test]
    public async Task SpillOfALoadedFileIsBlockedByANewValue()
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            CreateSheet(wb);
            wb.SaveAs(ms);
        }

        using var loaded = new XLWorkbook(ms);
        var sheet = loaded.Worksheet("Sheet");
        sheet.Cell("E2").Value = 50;

        using var saved = new MemoryStream();
        loaded.SaveAs(saved, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        using var again = new XLWorkbook(saved);
        await Assert.That(Values(again.Worksheet("Sheet"), "E1:E3")).IsEqualTo("#SPILL!,50,");
    }

    [Test]
    public async Task RichTextOfASpilledCellThatChangedCannotBeEdited()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        var richText = ws.Cell("E2").GetRichText();
        ws.Cell("E2").Value = 50;

        await Assert.That(() => richText.AddText(Text)).Throws<InvalidOperationException>();
        await Assert.That(ws.Cell("E2").Value).IsEqualTo((XLCellValue)50);
    }

    [Test]
    public async Task RenameOfASheetTheFormulaReadsLeavesTheSpill()
    {
        using var wb = new XLWorkbook();
        var data = wb.AddWorksheet("Data");
        data.Cell("A1").InsertData(new[] { 1, 2, 3 });
        var ws = wb.AddWorksheet("Sheet");
        ws.Cell("E1").SetDynamicFormulaA1("Data!A1:A3");
        wb.RecalculateAllFormulas();

        data.Name = "New";
        await Assert.That(Values(ws, "E1:E3")).IsEqualTo("1,2,3");

        wb.RecalculateAllFormulas();
        await Assert.That(Values(ws, "E1:E3")).IsEqualTo("1,2,3");
    }

    [Test]
    public async Task SortThatMovesNothingLeavesTheSpill()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("D1").InsertData(new[] { 1, 2, 3 });

        ws.Range("D1:E3").Sort(1);
        wb.RecalculateAllFormulas();

        await Assert.That(Values(ws, "E1:E3")).IsEqualTo("1,2,3");
    }

    [Test]
    public async Task DataNextToTheSpillLeavesIt()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);

        // The second row has one value, so nothing is written to E3.
        ws.Cell("D3").InsertData(new[] { new[] { 7 }, new[] { 8, 9 } });
        wb.RecalculateAllFormulas();

        await Assert.That(Values(ws, "D1:E4")).IsEqualTo(",1,,2,7,3,8,9");
    }

    [Test]
    public async Task TwoFormulasBlockedByOneCellDoNotShareIt()
    {
        foreach (var first in new[] { "E1", "D2" })
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet("Sheet");
            ws.Cell("E2").Value = 50;
            ws.Cell("E1").SetDynamicFormulaA1("{1;2;3}");
            ws.Cell("D2").SetDynamicFormulaA1("{7,8,9}");
            wb.RecalculateAllFormulas();
            await Assert.That(Values(ws, "D1:F3")).IsEqualTo(",#SPILL!,,#SPILL!,50,,,,");

            ws.Cell("E2").Clear();
            _ = ws.Cell(first).Value;
            wb.RecalculateAllFormulas();

            // The formula that is calculated first takes the cells.
            var expected = first == "E1" ? ",1,,#SPILL!,2,,,3," : ",#SPILL!,,7,8,9,,,";
            await Assert.That(Values(ws, "D1:F3")).IsEqualTo(expected).Because(first);
        }
    }

    [Test]
    public async Task EditAfterRowsMovedFindsTheSpill()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Row(1).InsertRowsAbove(2);

        ws.Cell("E4").Value = 50;

        await Assert.That(Values(ws, "E1:E5")).IsEqualTo(",,#SPILL!,50,");
    }

    [Test]
    public async Task ReadOfRichTextInASpilledCellIsNotAChange()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);

        await Assert.That(ws.Cell("E2").GetRichText().Text).IsEqualTo("2");
        await Assert.That(ws.Cell("E2").Value).IsEqualTo((XLCellValue)2);
        ws.Cell("E1").InvalidateFormula();

        await Assert.That(Values(ws, "E1:E3")).IsEqualTo("1,2,3");
    }

    [Test]
    public async Task ReplacedFormulaIsNotAskedForByAReaderOfItsCells()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet");
        ws.Cell("A1").Value = 3;
        ws.Cell("E1").SetDynamicFormulaA1("SEQUENCE(A1)");
        ws.Cell("G1").FormulaA1 = "SUM(E2:E9)";
        wb.RecalculateAllFormulas();

        ws.Cell("A1").Value = 2;
        ws.Cell("E1").Value = 9;
        ws.Cell("E3").Value = 10;
        wb.RecalculateAllFormulas();

        await Assert.That(ws.Cell("E1").Value).IsEqualTo((XLCellValue)9);
        await Assert.That(ws.Cell("G1").Value).IsEqualTo((XLCellValue)10);
    }

    private static IXLWorksheet CreateSheet(XLWorkbook wb)
    {
        var ws = wb.AddWorksheet("Sheet");
        ws.Cell("E1").SetDynamicFormulaA1("{1;2;3}");
        ws.Cell("H9").Value = 90;
        wb.RecalculateAllFormulas();
        return ws;
    }

    private static string Values(IXLWorksheet ws, string range)
        => string.Join(',', ws.Range(range).Cells().Select(c => c.Value.ToString()));
}
