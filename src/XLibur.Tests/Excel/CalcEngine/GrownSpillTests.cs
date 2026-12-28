using System.IO;
using System.Linq;
using System.Threading.Tasks;
using XLibur.Excel;
using XLibur.Excel.CalcEngine.Exceptions;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>
/// A read gives the value a full recalculation would give, also when a dynamic-array formula fills cells
/// it did not fill before. Formulas that read such a cell kept what they made of the empty cell, and a
/// direct read of a spilled cell did not calculate the formula (#1574).
/// </summary>
public class GrownSpillTests
{
    [Test]
    [Arguments(true)]
    [Arguments(false)]
    public async Task ReaderOfANewCellIsCalculatedAgain(bool readsAnchorFirst)
    {
        using var wb = new XLWorkbook();
        var ws = CreateGrowing(wb, "E3+100");

        ws.Cell("A1").Value = 3;
        if (readsAnchorFirst)
        {
            await Assert.That(ws.Cell("E1").Value).IsEqualTo((XLCellValue)1);
            await Assert.That(ws.Cell("H1").NeedsRecalculation).IsTrue();
        }

        await Assert.That(ws.Cell("H1").Value).IsEqualTo((XLCellValue)103);
    }

    [Test]
    [Arguments("SUM(E1:E9)", 6)]
    [Arguments("SUM(E:E)", 6)]
    [Arguments("COUNTA(E2:E9)", 2)]
    [Arguments("COUNTBLANK(E1:E4)", 1)]
    [Arguments("E3+E1", 4)]
    [Arguments("IFERROR(VLOOKUP(3,E:E,1,FALSE),-1)", 3)]
    [Arguments("IFERROR(MATCH(3,E1:E9,0),-1)", 3)]
    [Arguments("SUMIF(E1:E9,\">1\")", 5)]
    [Arguments("SUMPRODUCT(E1:E3*1)", 6)]
    public async Task ReadersSeeTheNewCells(string formula, double expected)
    {
        foreach (var recalculates in new[] { false, true })
        {
            using var wb = new XLWorkbook();
            var ws = CreateGrowing(wb, formula);
            ws.Cell("I1").FormulaA1 = "H1*2";
            wb.RecalculateAllFormulas();

            ws.Cell("A1").Value = 3;
            if (recalculates)
                wb.RecalculateAllFormulas();

            await Assert.That(ws.Cell("I1").Value).IsEqualTo((XLCellValue)(expected * 2));
            await Assert.That(ws.Cell("H1").Value).IsEqualTo((XLCellValue)expected);
        }
    }

    [Test]
    public async Task FirstCalculationGivesTheSameInAnyOrder()
    {
        foreach (var recalculates in new[] { false, true })
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet("Sheet");
            ws.Cell("H1").FormulaA1 = "E3+100";
            ws.Cell("H2").FormulaA1 = "H1+1";
            ws.Cell("E1").SetDynamicFormulaA1("SEQUENCE(COUNTA(B1:B9))");
            ws.Cell("B1").SetDynamicFormulaA1("SEQUENCE(COUNTA(A1:A9))");
            ws.Cell("A1").SetDynamicFormulaA1("SEQUENCE(3)");
            if (recalculates)
                wb.RecalculateAllFormulas();

            await Assert.That(ws.Cell("H2").Value).IsEqualTo((XLCellValue)104);
            await Assert.That(ws.Cell("E3").Value).IsEqualTo((XLCellValue)3);
        }
    }

    [Test]
    public async Task ReaderOnAnotherSheetAndThroughANameIsCalculatedAgain()
    {
        using var wb = new XLWorkbook();
        var ws = CreateGrowing(wb, "SUM(Numbers)");
        wb.DefinedNames.Add("Numbers", "Sheet!$E$1:$E$9");
        var other = wb.AddWorksheet("Other");
        other.Cell("A1").FormulaA1 = "Sheet!E3+Sheet!H1";
        wb.RecalculateAllFormulas();

        ws.Cell("A1").Value = 3;

        await Assert.That(other.Cell("A1").Value).IsEqualTo((XLCellValue)9);
        await Assert.That(wb.Evaluate("Sheet!E3")).IsEqualTo((XLCellValue)3);
    }

    [Test]
    public async Task ReadOfASpilledCellCalculatesTheFormula()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet");
        ws.Cell("A1").Value = 1;
        ws.Cell("E1").SetDynamicFormulaA1("{1;2;3}*A1");
        await Assert.That(ws.Cell("E2").Value).IsEqualTo((XLCellValue)2);

        ws.Cell("A1").Value = 10;
        await Assert.That(ws.Cell("E2").Value).IsEqualTo((XLCellValue)20);

        ws.Cell("A1").Value = 100;
        await Assert.That(ws.Cell("E3").GetFormattedString()).IsEqualTo("300");

        ws.Cell("A1").Value = 7;
        await Assert.That(ws.Evaluate("E3")).IsEqualTo((XLCellValue)21);

        ws.Row(1).InsertRowsAbove(1);
        ws.Cell("A2").Value = 5;
        await Assert.That(ws.Cell("E4").Value).IsEqualTo((XLCellValue)15);
    }

    [Test]
    public async Task ReadOfASpilledCellFailsAsTheFormulaDoes()
    {
        using var wb = new XLWorkbook();
        var ws = CreateGrowing(wb, "1+1");
        ws.Cell("A1").Value = 3;
        await Assert.That(ws.Cell("E3").Value).IsEqualTo((XLCellValue)3);

        ws.Cell("A1").FormulaA1 = "E2";

        await Assert.That(() => ws.Cell("E1").Value).Throws<XLCircularReferenceException>();
        await Assert.That(() => ws.Cell("E3").Value).Throws<XLCircularReferenceException>();
        await Assert.That(ws.Cell("B7").Value).IsEqualTo((XLCellValue)Blank.Value);
        await Assert.That(ws.Cell("H1").Value).IsEqualTo((XLCellValue)2);
    }

    [Test]
    public async Task ArrayWhoseSizeDependsOnItsNewCellsIsACycle()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet");
        ws.Cell("H1").FormulaA1 = "COUNT(E2:E9)+2";
        ws.Cell("E1").SetDynamicFormulaA1("SEQUENCE(H1)");
        ws.Cell("K1").FormulaA1 = "5+5";

        await Assert.That(() => ws.Cell("H1").Value).Throws<XLCircularReferenceException>();
        wb.RecalculateAllFormulas();
        await Assert.That(ws.Cell("K1").Value).IsEqualTo((XLCellValue)10);
    }

    [Test]
    public async Task BlockedFormulaOfALoadedFileSpillsAndItsReaderFollows()
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = CreateGrowing(wb, "SUM(E2:E9)");
            ws.Cell("A1").Value = 4;
            ws.Cell("E3").Value = 50;
            wb.RecalculateAllFormulas();
            await Assert.That(ws.Cell("E1").Value).IsEqualTo(XLError.SpillRange);
            wb.SaveAs(ms);
        }

        using var loaded = new XLWorkbook(ms);
        var sheet = loaded.Worksheet("Sheet");
        await Assert.That(sheet.Cell("H1").Value).IsEqualTo((XLCellValue)50);

        sheet.Cell("E3").Clear();

        await Assert.That(sheet.Cell("H1").Value).IsEqualTo((XLCellValue)9);
    }

    [Test]
    public async Task SaveThatCalculatesFormulasWritesTheNewCells()
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var first = wb.AddWorksheet("First");
            first.Cell("A1").FormulaA1 = "Sheet!E3+100";
            var ws = CreateGrowing(wb, "E3+100");
            ws.Cell("A1").Value = 3;
            wb.SaveAs(ms, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        }

        using var loaded = new XLWorkbook(ms);
        await Assert.That(loaded.Worksheet("First").Cell("A1").CachedValue).IsEqualTo((XLCellValue)103);
        await Assert.That(loaded.Worksheet("Sheet").Cell("H1").CachedValue).IsEqualTo((XLCellValue)103);
        await Assert.That(loaded.Worksheet("Sheet").Cell("E3").CachedValue).IsEqualTo((XLCellValue)3);
    }

    [Test]
    public async Task FormulaOfADeletedSheetDoesNotFailOtherReads()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet");
        ws.Cell("A1").Value = 3;
        ws.Cell("L1").SetDynamicFormulaA1("SEQUENCE(L1)");
        var deleted = wb.AddWorksheet("Deleted");
        deleted.Delete();
        _ = ws.Cell("A1").Value;

        deleted.Cell("A1").SetDynamicFormulaA1("SEQUENCE(2)");

        await Assert.That(ws.Cell("A1").Value).IsEqualTo((XLCellValue)3);
    }

    [Test]
    public async Task FailedFormulaDoesNotFailOtherReads()
    {
        using var wb = new XLWorkbook();
        var ws = CreateGrowing(wb, "E3+100");
        ws.Cell("L1").SetDynamicFormulaA1("SEQUENCE(L1)");
        ws.Cell("A1").Value = 3;

        await Assert.That(ws.Cell("H1").Value).IsEqualTo((XLCellValue)103);
        await Assert.That(ws.Cell("E2").Value).IsEqualTo((XLCellValue)2);
        await Assert.That(() => ws.Cell("L1").Value).Throws<XLCircularReferenceException>();
    }

    [Test]
    public async Task InvalidatedFormulaIsCalculatedByAReadOfItsCells()
    {
        using var wb = new XLWorkbook();
        var ws = CreateGrowing(wb, "1");
        ws.Cell("E1").InvalidateFormula();

        _ = ws.Cell("B2").Value;

        await Assert.That(ws.Cell("E1").NeedsRecalculation).IsFalse();
    }

    private static IXLWorksheet CreateGrowing(XLWorkbook wb, string reader)
    {
        var ws = wb.AddWorksheet("Sheet");
        ws.Cell("A1").Value = 1;
        ws.Cell("H1").FormulaA1 = reader;
        ws.Cell("E1").SetDynamicFormulaA1("SEQUENCE(A1)");
        wb.RecalculateAllFormulas();
        return ws;
    }
}
