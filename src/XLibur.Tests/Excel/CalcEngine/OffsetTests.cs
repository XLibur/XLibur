using System.Threading.Tasks;
using XLibur.Excel;
using XLibur.Excel.CalcEngine;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>
/// OFFSET in dynamic array formulas, which the conformance corpus does not record, and the
/// recalculation of a formula that reads cells through OFFSET or INDIRECT (#1363). The expected
/// values are from Excel 16.0.20625, with A1:A5 = 1..5,
/// B1:B5 = 10..50 and C1:C5 = 100..500.
/// </summary>
public class OffsetTests
{
    private static IXLWorksheet NewSheet(out XLWorkbook wb)
    {
        wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        for (var row = 1; row <= 5; ++row)
        {
            ws.Cell(row, 1).Value = row;
            ws.Cell(row, 2).Value = 10 * row;
            ws.Cell(row, 3).Value = 100 * row;
        }

        return ws;
    }

    [Test]
    [Arguments("SUM(OFFSET(A1,{0,1,2},0))", 6d)]
    [Arguments("SUM(OFFSET(A1,ROW(A1:A3)-1,0))", 6d)]
    [Arguments("SUM(OFFSET(A1,{0;1},0,1,2))", 3d)]
    [Arguments("SUM(OFFSET(A1,{1},0,2))", 2d)]
    [Arguments("MAX(OFFSET(A1,{0,1,2},0))", 3d)]
    [Arguments("AVERAGE(OFFSET(A1,{0,1,2},1))", 20d)]
    [Arguments("SUM(OFFSET(INDIRECT({\"A1\",\"B1\"}),1,0))", 22d)]
    [Arguments("TYPE(OFFSET(A1,{0,1},0))", 64d)]
    [Arguments("SUMPRODUCT(SUBTOTAL(9,OFFSET(A1,{0;1;2},0,1,2)))", 66d)]
    public async Task DynamicFormula_LiftedOverAnArray_GivesAReferenceForEachElement(string formula, double expected)
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("M10").SetDynamicFormulaA1(formula);

            await Assert.That(ws.Cell("M10").Value).IsEqualTo(expected);
        }
    }

    [Test]
    public async Task DynamicFormula_SpillsTheCellsOfTheRange()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("M10").SetDynamicFormulaA1("OFFSET(A1,0,0,2,2)");

            await Assert.That(ws.Cell("M10").Value).IsEqualTo(1);
            await Assert.That(ws.Cell("N10").Value).IsEqualTo(10);
            await Assert.That(ws.Cell("M11").Value).IsEqualTo(2);
            await Assert.That(ws.Cell("N11").Value).IsEqualTo(20);
            await Assert.That(ws.Cell("M12").Value.IsBlank).IsTrue();
        }
    }

    [Test]
    [Arguments("SUM(OFFSET(A1,0,0,3,1))")]
    [Arguments("SUM(INDIRECT(\"A1:A3\"))")]
    public async Task ChangingACellTheRangeCovers_RecalculatesTheFormula(string formula)
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").FormulaA1 = formula;
            await Assert.That(ws.Cell("K1").Value).IsEqualTo(6);

            ws.Cell("A3").Value = 30;

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(33);
        }
    }

    [Test]
    public async Task ChangingTheOffset_MovesTheRange()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("J1").Value = 1;
            ws.Cell("K1").FormulaA1 = "OFFSET(A1,J1,1)";
            await Assert.That(ws.Cell("K1").Value).IsEqualTo(20);

            ws.Cell("J1").Value = 3;

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(40);
        }
    }

    [Test]
    public async Task CalledWithoutAGrid_IsNoValue_AsItHasNoReference()
    {
        var invoked = new XLFunctionLibrary().TryInvoke("OFFSET", [1, 1, 1], out var result);

        await Assert.That(invoked).IsTrue();
        await Assert.That(result).IsEqualTo(XLError.IncompatibleValue);
    }

    [Test]
    public async Task RecalculatingTheWorkbook_ReadsTheCellsTheRangeCovers()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").FormulaA1 = "OFFSET(A1,2,2)";
            ws.Cell("C3").FormulaA1 = "A1*7";
            ws.Cell("K2").FormulaA1 = "K1+1";

            wb.RecalculateAllFormulas();

            await Assert.That(ws.Cell("K1").CachedValue).IsEqualTo(7);
            await Assert.That(ws.Cell("K2").CachedValue).IsEqualTo(8);
        }
    }
}
