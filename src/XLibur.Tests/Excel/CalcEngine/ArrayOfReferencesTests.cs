using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>
/// INDIRECT lifted over an array of range texts gives an array of references, and a function that
/// takes only a reference runs once for each (#1267). The expected values are from Excel 16.0.20527.
/// </summary>
public class ArrayOfReferencesTests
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
    [Arguments("SUM(SUMIF(INDIRECT({\"A1:A3\";\"B1:B3\"}),\">1\"))", 65d)]
    [Arguments("SUMPRODUCT(SUMIF(INDIRECT({\"A1:A3\";\"B1:B3\"}),\">1\"))", 65d)]
    [Arguments("SUM(COUNTIF(INDIRECT({\"A1:A3\";\"B1:B3\"}),\">1\"))", 5d)]
    [Arguments("SUM(SUBTOTAL(9,INDIRECT({\"A1:A3\";\"B1:B3\"})))", 66d)]
    [Arguments("SUM(SUMIFS(A1:A3,INDIRECT({\"A1:A3\";\"B1:B3\"}),\">1\"))", 11d)]
    [Arguments("SUM(SUMIF(INDIRECT({\"A1:A3\",\"B1:B3\"}),{\">1\";\">20\"}))", 95d)]
    [Arguments("SUM(SUM(INDIRECT({\"A1:A3\";\"B1:B3\"})))", 11d)]
    public async Task DynamicFormula_RunsTheFunctionForEachReference(string formula, double expected)
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").SetDynamicFormulaA1(formula);

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(expected);
        }
    }

    [Test]
    [Arguments("SUM(INDIRECT({\"A1\";\"B2\"}))", 21d)]
    [Arguments("AVERAGE(INDIRECT({\"A1\";\"B2\"}))", 10.5d)]
    [Arguments("NPV(0,INDIRECT({\"A1\";\"B2\"}))", 21d)]
    [Arguments("SUM(FREQUENCY(INDIRECT({\"A1\";\"B2\"}),5))", 2d)]
    [Arguments("SUM(N(INDIRECT({\"A1\";\"B2\"})))", 21d)]
    [Arguments("COUNT(INDIRECT({\"A1\";\"B2\"}))", 0d)]
    [Arguments("SUMPRODUCT(INDIRECT({\"A1\";\"B2\"}))", 0d)]
    [Arguments("SUM(ISERROR(INDIRECT({\"A1\";\"B2\"}))+0)", 2d)]
    public async Task DynamicFormula_OnlySomeFunctionsReadTheCellOfEachReference(string formula, double expected)
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").SetDynamicFormulaA1(formula);

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(expected);
        }
    }

    [Test]
    [Arguments("MATCH(1,INDIRECT({\"A1\";\"B2\"}),0)", XLError.NoValueAvailable)]
    [Arguments("MEDIAN(INDIRECT({\"A1\";\"B2\"}))", XLError.IncompatibleValue)]
    [Arguments("HARMEAN(INDIRECT({\"A1\";\"B2\"}))", XLError.IncompatibleValue)]
    [Arguments("CONCAT(INDIRECT({\"A1\";\"B2\"}))", XLError.IncompatibleValue)]
    [Arguments("SUM(INDIRECT({\"A1\";\"B2\"})+0)", XLError.IncompatibleValue)]
    public async Task DynamicFormula_AnyOtherFunctionReadsAReferenceAsNoValue(string formula, XLError expected)
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").SetDynamicFormulaA1(formula);

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(expected);
        }
    }

    [Test]
    public async Task DynamicFormula_SpillsNoValueForEachReference()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").SetDynamicFormulaA1("INDIRECT({\"A1\";\"B2\"})");

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(XLError.IncompatibleValue);
            await Assert.That(ws.Cell("K2").Value).IsEqualTo(XLError.IncompatibleValue);
        }
    }

    [Test]
    public async Task DynamicFormula_RankRunsForEachReference()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").SetDynamicFormulaA1("RANK(1,INDIRECT({\"A1\";\"B2\";\"A3\"}))");

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(1);
            await Assert.That(ws.Cell("K2").Value).IsEqualTo(XLError.NoValueAvailable);
            await Assert.That(ws.Cell("K3").Value).IsEqualTo(XLError.NoValueAvailable);
        }
    }

    [Test]
    public async Task DynamicFormula_SpillsAResultForEachReference()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").SetDynamicFormulaA1("SUMIF(INDIRECT({\"A1:A3\";\"B1:B3\"}),{\">1\",\">2\"})");

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(5);
            await Assert.That(ws.Cell("L1").Value).IsEqualTo(3);
            await Assert.That(ws.Cell("K2").Value).IsEqualTo(60);
            await Assert.That(ws.Cell("L2").Value).IsEqualTo(60);
        }
    }

    [Test]
    public async Task DynamicFormula_APositionPastTheLastReferenceIsNotAvailable()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").SetDynamicFormulaA1("COUNTIF(INDIRECT({\"A1:A3\";\"B1:B3\"}),{\">1\";\">2\";\">3\"})");

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(2);
            await Assert.That(ws.Cell("K2").Value).IsEqualTo(3);
            await Assert.That(ws.Cell("K3").Value).IsEqualTo(XLError.NoValueAvailable);
        }
    }

    [Test]
    public async Task DynamicFormula_AnInvalidReferenceIsItsOwnElement()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").SetDynamicFormulaA1("SUMIF(INDIRECT({\"A1:A3\";\"zz zz\"}),\">1\")");

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(5);
            await Assert.That(ws.Cell("K2").Value).IsEqualTo(XLError.CellReference);
        }
    }
}
