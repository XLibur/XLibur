using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>
/// An array given to a function that returns an array, where the function takes a single value
/// (#1270). Excel calls the function once for each element and keeps the top-left value of each
/// result. The expected values are from Excel 16.0.20527.
/// </summary>
public class SpillingFunctionLiftTests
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
        ws.Cell("E1").Value = 2;
        ws.Cell("E2").Value = 3;
        return ws;
    }

    [Test]
    [Arguments("ROWS(SEQUENCE({3}))", 1d)]
    [Arguments("SUM(SEQUENCE({3}))", 1d)]
    [Arguments("COLUMNS(SEQUENCE(2,{3}))", 1d)]
    [Arguments("ROWS(TEXTSPLIT({\"1,2\"},,\",\"))", 1d)]
    [Arguments("COLUMNS(TEXTSPLIT(\"1,,2\",\",\",,{TRUE}))", 1d)]
    [Arguments("ROWS(MAKEARRAY({2},2,LAMBDA(r,c,r)))", 1d)]
    [Arguments("ROWS(MAKEARRAY(2,{2},LAMBDA(r,c,c)))", 1d)]
    [Arguments("ROWS(EXPAND({1,2},{3}))", 1d)]
    [Arguments("ROWS(TAKE({1;2;3},{2}))", 1d)]
    [Arguments("ROWS(DROP(A1:A3,{1}))", 1d)]
    [Arguments("ROWS(SORT(A1:B3,1,1,{FALSE}))", 1d)]
    [Arguments("ROWS(UNIQUE({1;1;2},{FALSE}))", 1d)]
    [Arguments("ROWS(TOCOL(A1:B3,{0}))", 1d)]
    [Arguments("ROWS(WRAPROWS({1,2,3,4},{2}))", 1d)]
    [Arguments("COLUMNS(WRAPCOLS({1,2,3,4},{2}))", 1d)]
    [Arguments("COLUMNS(XLOOKUP({2},A1:A3,A1:B3))", 1d)]
    public async Task DynamicFormula_LiftsOverAnArrayOfOneElement(string formula, double expected)
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").SetDynamicFormulaA1(formula);

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(expected);
        }
    }

    [Test]
    [Arguments("SUM(SEQUENCE({2;3}))", 2d)]
    [Arguments("INDEX(SEQUENCE(3,1,{10;20}),2)", 20d)]
    [Arguments("SUM(XLOOKUP({2;3},A1:A3,B1:B3))", 50d)]
    [Arguments("SUM(XMATCH({2;3},A1:A3))", 5d)]
    [Arguments("ROWS(SEQUENCE({2;3}))", 2d)]
    [Arguments("COLUMNS(SEQUENCE({2;3},{2,3}))", 2d)]
    public async Task DynamicFormula_LiftsOverALargerArray(string formula, double expected)
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").SetDynamicFormulaA1(formula);

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(expected);
        }
    }

    [Test]
    [Arguments("SEQUENCE({2;3})", 1d, 1d)]
    [Arguments("SEQUENCE(E1:E2)", 1d, 1d)]
    [Arguments("SEQUENCE(3,1,{10;20})", 10d, 20d)]
    [Arguments("XLOOKUP({2;3},A1:A3,B1:B3)", 20d, 30d)]
    [Arguments("XLOOKUP(A2:A3,A1:A3,B1:B3)", 20d, 30d)]
    [Arguments("XMATCH({2;3},A1:A3)", 2d, 3d)]
    public async Task DynamicFormula_SpillsTheTopLeftValueOfEachResult(string formula, double first, double second)
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").SetDynamicFormulaA1(formula);

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(first);
            await Assert.That(ws.Cell("K2").Value).IsEqualTo(second);
            await Assert.That(ws.Cell("K3").Value.IsBlank).IsTrue();
            await Assert.That(ws.Cell("L1").Value.IsBlank).IsTrue();
        }
    }

    [Test]
    public async Task DynamicFormula_TextSplitOverTwoTexts_KeepsTheFirstPieceOfEach()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").SetDynamicFormulaA1("TEXTSPLIT({\"1,2\";\"3,4\"},\",\")");

            await Assert.That(ws.Cell("K1").Value).IsEqualTo("1");
            await Assert.That(ws.Cell("K2").Value).IsEqualTo("3");
            await Assert.That(ws.Cell("L1").Value.IsBlank).IsTrue();
        }
    }

    [Test]
    [Arguments("COLUMNS(TEXTSPLIT(\"1,2;3\",{\",\",\";\"}))", 3d)]
    [Arguments("ROWS(TEXTSPLIT(\"1,2;3\",\",\",{\";\"}))", 2d)]
    [Arguments("COLUMNS(CHOOSECOLS(A1:B3,{1,2}))", 2d)]
    [Arguments("ROWS(SEQUENCE(E1))", 2d)]
    [Arguments("ROWS(TRANSPOSE({1,2,3}))", 3d)]
    public async Task DynamicFormula_DoesNotLiftOverAParameterThatTakesAnArray(string formula, double expected)
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").SetDynamicFormulaA1(formula);

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(expected);
        }
    }

    [Test]
    public async Task DynamicFormula_TextSplitWithBothDelimitersWrittenEmpty_IsValueError()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").SetDynamicFormulaA1("TEXTSPLIT(\"a\",,)");

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(XLError.IncompatibleValue);
        }
    }

    [Test]
    public async Task DynamicFormula_XLookupReturnsIfNotFoundWhole()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").SetDynamicFormulaA1("XLOOKUP(2,A1:A3,B1:B3,{\"z\";\"w\"})");

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(20);
            await Assert.That(ws.Cell("K2").Value.IsBlank).IsTrue();
        }
    }

    [Test]
    [Arguments("ROWS(SEQUENCE({3}))", 3d)]
    [Arguments("SUM(SEQUENCE({3}))", 6d)]
    [Arguments("COLUMNS(SEQUENCE(2,{3}))", 3d)]
    [Arguments("ROWS(TEXTSPLIT({\"1,2\"},,\",\"))", 2d)]
    [Arguments("ROWS(TAKE({1;2;3},{2}))", 2d)]
    public async Task ArrayFormula_KeepsTheWholeResultForAnArrayOfOneElement(string formula, double expected)
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Range("K1").FormulaArrayA1 = formula;

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(expected);
        }
    }

    [Test]
    [Arguments("TAKE(A1:A3,{3})")]
    [Arguments("TAKE(A1,{1})")]
    [Arguments("TAKE(A1:B3,1,{1})")]
    [Arguments("TAKE(IF(1,A1:A3),{1})")]
    [Arguments("DROP(A1:A3,{2})")]
    [Arguments("DROP(A1:B3,{2},{1})")]
    public async Task DynamicFormula_TakeAndDropLiftedOverAReference_AreValueError(string formula)
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").SetDynamicFormulaA1(formula);

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(XLError.IncompatibleValue);
            await Assert.That(ws.Cell("K2").Value.IsBlank).IsTrue();
        }
    }

    [Test]
    [Arguments("TAKE(A1:B3,{1;2})", XLError.IncompatibleValue, XLError.IncompatibleValue)]
    [Arguments("TAKE(A1:A3,E1:E2)", XLError.IncompatibleValue, XLError.IncompatibleValue)]
    [Arguments("DROP(A1:A3,{1;2})", XLError.IncompatibleValue, XLError.IncompatibleValue)]
    [Arguments("TAKE(A1:A3,{#N/A;1})", XLError.NoValueAvailable, XLError.IncompatibleValue)]
    [Arguments("DROP(A1:A3,{2;1})", XLError.IncompatibleValue, XLError.IncompatibleValue)]
    [Arguments("TAKE(A1:B3,,{1;2})", XLError.IncompatibleValue, XLError.IncompatibleValue)]
    [Arguments("TAKE(A1:B3,1,{1;2})", XLError.IncompatibleValue, XLError.IncompatibleValue)]
    [Arguments("DROP(A1:B3,{1;2},1)", XLError.IncompatibleValue, XLError.IncompatibleValue)]
    public async Task DynamicFormula_TakeAndDropLiftedOverAReference_GiveTheErrorOfEachElement(string formula, XLError first, XLError second)
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").SetDynamicFormulaA1(formula);

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(first);
            await Assert.That(ws.Cell("K2").Value).IsEqualTo(second);
            await Assert.That(ws.Cell("K3").Value.IsBlank).IsTrue();
        }
    }

    [Test]
    [Arguments("TAKE(A1:A3+0,{1})", 1d)]
    [Arguments("TAKE(A1:A3,E1)", 1d)]
    [Arguments("ROWS(TAKE(A1:A3,{1;2}))", 2d)]
    public async Task DynamicFormula_TakeOverAnArrayOrNotLifted_KeepsItsValue(string formula, double expected)
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").SetDynamicFormulaA1(formula);

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(expected);
        }
    }

    [Test]
    [Arguments("TAKE(A1:B3,{1;2})", 1d)]
    [Arguments("DROP(A1:A3,{1;2})", 2d)]
    [Arguments("TAKE(A1:A3,{1})", 1d)]
    public async Task ArrayFormula_TakeAndDropOverAReference_KeepTheirValue(string formula, double expected)
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Range("K1").FormulaArrayA1 = formula;

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(expected);
        }
    }

    [Test]
    public async Task DynamicFormula_SortByOverAnArrayOfOneOrder_KeepsTheTopLeftValue()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").SetDynamicFormulaA1("SORTBY(A1:A3,B1:B3,{-1})");

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(3);
            await Assert.That(ws.Cell("K2").Value.IsBlank).IsTrue();
        }
    }

    [Test]
    [Arguments("ROWS(SORTBY(A1:A3,B1:B3,{-1;1}))", 2d)]
    [Arguments("COLUMNS(SORTBY(A1:A3,B1:B3,{-1,1}))", 2d)]
    [Arguments("ROWS(SORTBY(A1:A3,B1:B3,{-1;1;-1;1}))", 4d)]
    [Arguments("SORTBY(A1:A3,B1:B3,{-1;1})", 3d)]
    [Arguments("SORTBY(A1:A3,B1:B3,-1,A1:A3,{1;-1})", 3d)]
    public async Task DynamicFormula_SortByLiftsOverSortOrder(string formula, double expected)
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").SetDynamicFormulaA1(formula);

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(expected);
        }
    }

    [Test]
    public async Task DynamicFormula_SortByOverARangeOfInvalidOrders_IsValueErrorForEach()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").SetDynamicFormulaA1("SORTBY(A1:A3,B1:B3,E1:E2)");

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(XLError.IncompatibleValue);
            await Assert.That(ws.Cell("K2").Value).IsEqualTo(XLError.IncompatibleValue);
            await Assert.That(ws.Cell("K3").Value.IsBlank).IsTrue();
        }
    }

    [Test]
    [Arguments("TEXTSPLIT(\"a\",Z1)")]
    [Arguments("TEXTSPLIT(\"a,b\",Z1,\",\")")]
    [Arguments("TEXTSPLIT(\"1,2;3\",\",\",\";\",,,{\"p\"})")]
    [Arguments("EXPAND(1,{2},2,{\"p\"})")]
    [Arguments("EXPAND(1,2,2,{\"p\"})")]
    [Arguments("TEXTSPLIT(\"a,b\",E1:E3)")]
    [Arguments("TAKE(,1)")]
    public async Task DynamicFormula_TextSplitAndExpandRejectAnArgumentExcelRejects(string formula)
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").SetDynamicFormulaA1(formula);

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(XLError.IncompatibleValue);
            await Assert.That(ws.Cell("K2").Value.IsBlank).IsTrue();
            await Assert.That(ws.Cell("L1").Value.IsBlank).IsTrue();
        }
    }

    [Test]
    [Arguments("TAKE(5,1)", 5d)]
    [Arguments("ROWS(EXPAND(1,2,2))", 2d)]
    [Arguments("XLOOKUP(1,1,2)", 2d)]
    public async Task DynamicFormula_ReadsASingleValueAsAnArrayOfOne(string formula, double expected)
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").SetDynamicFormulaA1(formula);

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(expected);
        }
    }

    [Test]
    public async Task DynamicFormula_ExpandLiftedWithAnArrayPadding_IsValueErrorForEach()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").SetDynamicFormulaA1("EXPAND(1,{2;3},2,{\"p\"})");

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(XLError.IncompatibleValue);
            await Assert.That(ws.Cell("K2").Value).IsEqualTo(XLError.IncompatibleValue);
        }
    }

    [Test]
    public async Task DynamicFormula_TextSplitPadsWithACellAndNotWithARange()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("H1").Value = "p";
            ws.Cell("H2").Value = "q";
            ws.Cell("K1").SetDynamicFormulaA1("TEXTSPLIT(\"1,2;3\",\",\",\";\",,,H1)");
            ws.Cell("K5").SetDynamicFormulaA1("TEXTSPLIT(\"1,2;3\",\",\",\";\",,,H1:H2)");

            await Assert.That(ws.Cell("K1").Value).IsEqualTo("1");
            await Assert.That(ws.Cell("L2").Value).IsEqualTo("p");
            await Assert.That(ws.Cell("K5").Value).IsEqualTo(XLError.IncompatibleValue);
            await Assert.That(ws.Cell("L5").Value.IsBlank).IsTrue();
        }
    }

    [Test]
    public async Task ArrayFormula_OverARange_LiftsOverALargerArray()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Range("K1:K3").FormulaArrayA1 = "SEQUENCE(3,1,{10;20})";

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(10);
            await Assert.That(ws.Cell("K2").Value).IsEqualTo(20);
            await Assert.That(ws.Cell("K3").Value).IsEqualTo(XLError.NoValueAvailable);
        }
    }
}
