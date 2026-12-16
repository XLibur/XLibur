using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>
/// TAKE, DROP and XLOOKUP of a range return a reference (#1306), in a dynamic array formula and an
/// array formula as in the normal formulas of the conformance corpus. The expected values are from
/// Excel 16.0.20625.
/// </summary>
public class ReferenceResultTests
{
    private static IXLWorksheet NewSheet(out XLWorkbook wb)
    {
        wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        ws.Cell("A1").Value = 1;
        ws.Cell("A2").Value = 2;
        ws.Cell("A3").Value = 3;
        ws.Cell("B1").Value = 10;
        ws.Cell("B2").Value = 20;
        ws.Cell("B3").Value = 30;
        return ws;
    }

    [Test]
    [Arguments("ISREF(TAKE(A1:A3,1))", true)]
    [Arguments("ISREF(TAKE(A1:A3,5))", true)]
    [Arguments("ISREF(DROP(A1:B3,,1))", true)]
    [Arguments("ISREF(TAKE(TAKE(A1:B3,2),1))", true)]
    [Arguments("ISREF(TAKE({1;2;3},1))", false)]
    [Arguments("ISREF(XLOOKUP(2,A1:A3,B1:B3))", true)]
    [Arguments("ISREF(XLOOKUP(2,{1;2;3},B1:B3))", true)]
    [Arguments("ISREF(XLOOKUP(10,A1:B1,A2:B3))", true)]
    public async Task DynamicFormula_ASliceOfARangeIsAReference(string formula, bool expected)
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").SetDynamicFormulaA1(formula);

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(expected);
        }
    }

    [Test]
    [Arguments("ROW(TAKE(A1:A3,-1))", 3d)]
    [Arguments("ROW(DROP(A1:A3,2))", 3d)]
    [Arguments("COLUMN(TAKE(A1:B3,-2,-1))", 2d)]
    [Arguments("COLUMN(XLOOKUP(2,A1:A3,B1:B3))", 2d)]
    [Arguments("COLUMN(XLOOKUP(10,A1:B1,A1:B3))", 2d)]
    [Arguments("COUNTIF(TAKE(A1:A3,2),\">0\")", 2d)]
    [Arguments("SUMIF(DROP(A1:B3,1),\">1\")", 55d)]
    [Arguments("SUBTOTAL(9,DROP(A1:B3,1))", 55d)]
    public async Task ArrayFormula_AFunctionOfReferencesTakesTheSlice(string formula, double expected)
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").AsRange().FormulaArrayA1 = formula;

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(expected);
        }
    }

    [Test]
    public async Task DynamicFormula_SpillsTheCellsOfTheSlice()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").SetDynamicFormulaA1("DROP(A1:A3,1)");

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(2);
            await Assert.That(ws.Cell("K2").Value).IsEqualTo(3);
            await Assert.That(ws.Cell("K3").Value.IsBlank).IsTrue();
        }
    }

    [Test]
    [Arguments("TAKE(A1:B3,1,{1,2})", "L1")]
    [Arguments("DROP(A1:B3,{1;2},1)", "K2")]
    public async Task DynamicFormula_ASliceForEachElementIsNoValue(string formula, string secondCell)
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").SetDynamicFormulaA1(formula);

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(XLError.IncompatibleValue);
            await Assert.That(ws.Cell(secondCell).Value).IsEqualTo(XLError.IncompatibleValue);
        }
    }

    [Test]
    public async Task DynamicFormula_AnEmptySliceForAnElementKeepsItsError()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").SetDynamicFormulaA1("DROP(A1:B3,,{1;2})");

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(XLError.IncompatibleValue);
            await Assert.That(ws.Cell("K2").Value).IsEqualTo(XLError.Calc);
        }
    }

    [Test]
    [Arguments("TYPE(INDEX({1,2},2))", 1d)]
    [Arguments("TYPE(INDEX(A1:B1+0,1))", 1d)]
    [Arguments("TYPE(INDEX({1;2},1))", 64d)]
    [Arguments("TYPE(INDEX({1,2},0))", 64d)]
    public async Task DynamicFormula_OneIndexIntoOneRowIsAValue(string formula, double expected)
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").SetDynamicFormulaA1(formula);

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(expected);
        }
    }
}
