using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>
/// An argument that is an array of one element, <c>{1}</c>, where a function takes a single value
/// (#1222). The expected values are from Excel 16.0.20527.
/// </summary>
public class ArrayOfOneArgumentTests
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
        ws.Cell("C1").Value = 45000;
        return ws;
    }

    [Test]
    [Arguments("SUM(INDEX(A1:B3,0,{1}))", 1d)]
    [Arguments("ROWS(INDEX(A1:B3,0,{1}))", 1d)]
    [Arguments("SUM(INDEX(A1:B3,{1},0))", 1d)]
    [Arguments("SUM(INDEX(A1:B3,0,{1}+0))", 1d)]
    [Arguments("SUM(INDEX(A1:B3,0,SEQUENCE(1)))", 1d)]
    [Arguments("SUM(INDEX({1,2;3,4},0,{1}))", 1d)]
    [Arguments("SUM(INDIRECT({\"A1:A3\"}))", 1d)]
    [Arguments("EDATE(INDEX(C1:C3,0,{1}),1)", 45031d)]
    [Arguments("TYPE(SIN({1}))", 64d)]
    public async Task DynamicFormula_CallsTheFunctionForTheOneElement_AndKeepsTheTopLeftValue(string formula, double expected)
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").SetDynamicFormulaA1(formula);

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(expected);
        }
    }

    [Test]
    public async Task DynamicFormula_ReferenceTheFunctionReturns_IsAValue()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").SetDynamicFormulaA1("ISREF(INDEX(A1:B3,0,{1}))");
            ws.Cell("L1").SetDynamicFormulaA1("INDEX(INDEX(A1:B3,0,{1}),2)");

            await Assert.That(ws.Cell("K1").GetBoolean()).IsFalse();
            await Assert.That(ws.Cell("L1").Value).IsEqualTo(XLError.CellReference);
        }
    }

    [Test]
    public async Task DynamicFormula_DoesNotSpillTheRangeTheFunctionReturns()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").SetDynamicFormulaA1("INDEX(A1:B3,0,{1})");

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(1);
            await Assert.That(ws.Cell("K2").Value.IsBlank).IsTrue();
        }
    }

    [Test]
    public async Task DynamicFormula_WithASingleValue_SpillsTheRangeTheFunctionReturns()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").SetDynamicFormulaA1("INDEX(A1:B3,0,1)");

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(1);
            await Assert.That(ws.Cell("K3").Value).IsEqualTo(3);
        }
    }

    [Test]
    [Arguments("SUM(INDEX(A1:B3,0,{1}))", 6d)]
    [Arguments("ROWS(INDEX(A1:B3,0,{1}))", 3d)]
    [Arguments("INDEX(INDEX(A1:B3,0,{1}),2)", 2d)]
    [Arguments("SUM(INDEX({1,2;3,4},0,{1}))", 4d)]
    public async Task ArrayFormula_KeepsTheWholeResult(string formula, double expected)
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Range("K1").FormulaArrayA1 = formula;

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(expected);
        }
    }
}
