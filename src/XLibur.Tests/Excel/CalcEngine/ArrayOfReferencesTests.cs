using System;
using System.Linq;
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
        ws.Cell("C1").Value = true;
        ws.Cell("C2").Value = -5;
        ws.Cell("C3").Value = "x";
        return ws;
    }

    private static XLCellValue DynamicValue(string formula)
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").SetDynamicFormulaA1(formula);
            return ws.Cell("K1").Value;
        }
    }

    /// <summary>The value of a normal formula in K1, with <c>t</c> for the array of A1:B1 and A1:B2.</summary>
    private static XLCellValue NormalValue(string formula)
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").FormulaA1 = formula.Replace("(t", "(TAKE(A1:B3,N(IF(1,{1;2})))").Replace("x,t,", "x,TAKE(A1:B3,N(IF(1,{1;2}))),");
            return ws.Cell("K1").Value;
        }
    }

    private static XLCellValue[] Spill(string formula, int count)
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("K1").SetDynamicFormulaA1(formula);
            return Enumerable.Range(1, count).Select(row => ws.Cell(row, "K").Value).ToArray();
        }
    }

    /// <summary>
    /// A function that reshapes an array passes on each reference in it, so SUM still reads the
    /// cell of each (#1374). Excel 16.0.20625.
    /// </summary>
    [Test]
    [Arguments("SUM(VSTACK(INDIRECT({\"A1\";\"B2\"})))", 21d)]
    [Arguments("SUM(HSTACK(INDIRECT({\"A1\";\"B2\"})))", 21d)]
    [Arguments("SUM(VSTACK(INDIRECT({\"A1\";\"B2\"}),5))", 26d)]
    [Arguments("SUM(VSTACK(INDIRECT({\"A1\";\"B2\"}),INDIRECT({\"A3\"})))", 24d)]
    [Arguments("SUM(TAKE(INDIRECT({\"A1\";\"B2\"}),-1))", 20d)]
    [Arguments("SUM(TAKE(INDIRECT({\"A1:A3\";\"B2\"}),1))", 1d)]
    [Arguments("SUM(DROP(INDIRECT({\"A1\";\"B2\"}),1))", 20d)]
    [Arguments("SUM(TOCOL(INDIRECT({\"A1\";\"B2\"})))", 21d)]
    [Arguments("SUM(TOROW(INDIRECT({\"A1\";\"B2\"})))", 21d)]
    [Arguments("ROWS(TOCOL(INDIRECT({\"A1\";\"J2\"}),1))", 2d)]
    [Arguments("ROWS(TOCOL(INDIRECT({\"A1\";\"zz zz\"}),2))", 1d)]
    [Arguments("SUM(CHOOSEROWS(INDIRECT({\"A1\";\"B2\"}),2,1,2))", 41d)]
    [Arguments("SUM(CHOOSECOLS(INDIRECT({\"A1\";\"B2\"}),1))", 21d)]
    [Arguments("SUM(FILTER(INDIRECT({\"A1\";\"B2\"}),{TRUE;FALSE}))", 1d)]
    [Arguments("SUM(TRANSPOSE(INDIRECT({\"A1\";\"B2\"})))", 21d)]
    [Arguments("SUM(EXPAND(INDIRECT({\"A1\";\"B2\"}),3,1,0))", 21d)]
    [Arguments("SUM(SORT(VSTACK(INDIRECT({\"A1\";\"B2\"}))))", 21d)]
    [Arguments("SUM(LET(x,INDIRECT({\"A1\";\"B2\"}),x))", 21d)]
    [Arguments("SUM(N(VSTACK(INDIRECT({\"A1\";\"B2\"}))))", 21d)]
    [Arguments("MAX(VSTACK(INDIRECT({\"A1\";\"B2\"})))", 20d)]
    [Arguments("SUMPRODUCT(VSTACK(INDIRECT({\"A1\";\"B2\"})))", 0d)]
    [Arguments("COUNT(VSTACK(INDIRECT({\"A1\";\"B2\"})))", 0d)]
    [Arguments("COUNTA(VSTACK(INDIRECT({\"A1\";\"B2\"})))", 2d)]
    [Arguments("SUM(ISERROR(VSTACK(INDIRECT({\"A1\";\"B2\"})))+0)", 2d)]
    [Arguments("SUM(IFERROR(VSTACK(INDIRECT({\"A1\";\"B2\"})),7))", 14d)]
    [Arguments("SUM(INDEX(SORT(VSTACK(INDIRECT({\"B2\";\"A1\"}),5)),1))", 5d)]
    [Arguments("SUM(INDEX(SORT(VSTACK(INDIRECT({\"B2\";\"A1\"}),5),,-1),1))", 20d)]
    [Arguments("COUNT(SORT(VSTACK(INDIRECT({\"B2\";\"A1\"}),5)))", 1d)]
    [Arguments("SUM(INDEX(SORT(VSTACK(INDIRECT({\"B2\";\"A1\"}),TRUE)),1))", 0d)]
    [Arguments("SUM(INDEX(SORT(VSTACK(INDIRECT({\"B2\";\"A1\";\"C2\"}))),1))", 1d)]
    [Arguments("SUM(INDEX(SORT(TAKE(INDIRECT({\"B2\";\"A1\"}),2)),1))", 1d)]
    [Arguments("SUM(INDEX(SORTBY({1;2;3},VSTACK(INDIRECT({\"B2\";\"A1\"}),5)),1))", 3d)]
    [Arguments("ROWS(UNIQUE(VSTACK(INDIRECT({\"A1\";\"B2\"}),1)))", 3d)]
    [Arguments("ROWS(UNIQUE(VSTACK(INDIRECT({\"A1\";\"A1\"}))))", 1d)]
    public async Task DynamicFormula_ReshapingPassesOnEachReference(string formula, double expected)
    {
        await Assert.That(DynamicValue(formula)).IsEqualTo(expected);
    }

    [Test]
    [Arguments("SUM(HSTACK(INDIRECT({\"A1\";\"B2\"}),INDIRECT({\"A3\"})))", XLError.NoValueAvailable)]
    [Arguments("MEDIAN(VSTACK(INDIRECT({\"A1\";\"B2\"})))", XLError.IncompatibleValue)]
    [Arguments("CONCAT(VSTACK(INDIRECT({\"A1\";\"B2\"})))", XLError.IncompatibleValue)]
    [Arguments("SUM(VSTACK(INDIRECT({\"A1\";\"B2\"}))+0)", XLError.IncompatibleValue)]
    [Arguments("SUM(INDEX(SORT(VSTACK(INDIRECT({\"B2\";\"A1\"}),{#N/A})),3))", XLError.NoValueAvailable)]
    public async Task DynamicFormula_ReshapedReferenceIsStillNoValue(string formula, XLError expected)
    {
        await Assert.That(DynamicValue(formula)).IsEqualTo(expected);
    }

    /// <summary>
    /// MAP, SCAN, REDUCE pass each reference to the <c>LAMBDA</c>, and BYROW and BYCOL a row of
    /// references. INDEX and XLOOKUP give the reference they pick (#1374). Excel 16.0.20625.
    /// </summary>
    [Test]
    [Arguments("SUM(MAP(INDIRECT({\"A1\";\"B2\"}),LAMBDA(x,x)))", 21d)]
    [Arguments("SUM(MAP(INDIRECT({\"A1\";\"B2\"}),LAMBDA(x,ISREF(x)+0)))", 2d)]
    [Arguments("SUM(MAP(INDIRECT({\"A1:A3\";\"B1:B3\"}),LAMBDA(x,ROWS(x))))", 6d)]
    [Arguments("SUM(MAP(INDIRECT({\"A1:A3\";\"B1:B3\"}),LAMBDA(x,SUM(x))))", 66d)]
    [Arguments("SUM(MAP(INDIRECT({\"A1\";\"B2\"}),LAMBDA(x,x*2)))", 42d)]
    [Arguments("SUM(MAP(INDIRECT({\"A1\";\"B2\"}),{1;2},LAMBDA(x,y,ISREF(x)+ISREF(y))))", 2d)]
    [Arguments("COUNT(MAP(INDIRECT({\"A1\";\"B2\"}),LAMBDA(x,x)))", 2d)]
    [Arguments("SUM(MAP(VSTACK(INDIRECT({\"A1\";\"B2\"})),LAMBDA(x,x)))", 21d)]
    [Arguments("SUM(SCAN(0,INDIRECT({\"A1\";\"B2\"}),LAMBDA(a,x,a+x)))", 22d)]
    [Arguments("SUM(SCAN(0,INDIRECT({\"A1\";\"B2\"}),LAMBDA(a,x,ISREF(x)+0)))", 2d)]
    [Arguments("COUNT(SCAN(0,INDIRECT({\"A1\";\"B2\"}),LAMBDA(a,x,x)))", 2d)]
    [Arguments("REDUCE(0,INDIRECT({\"A1\";\"B2\"}),LAMBDA(a,x,a+ISREF(x)))", 2d)]
    [Arguments("REDUCE(0,INDIRECT({\"A1\";\"B2\"}),LAMBDA(a,x,a+x))", 21d)]
    [Arguments("SUM(BYROW(INDIRECT({\"A1\";\"B2\"}),LAMBDA(r,ISREF(r)+0)))", 0d)]
    [Arguments("SUM(BYROW(INDIRECT({\"A1\",\"B2\"}),LAMBDA(r,SUM(r))))", 21d)]
    [Arguments("SUM(BYROW(INDIRECT({\"A1\",\"B2\"}),LAMBDA(r,COUNT(r))))", 0d)]
    [Arguments("SUM(BYCOL(INDIRECT({\"A1\",\"B2\"}),LAMBDA(c,SUM(c))))", 21d)]
    [Arguments("INDEX(INDIRECT({\"A1\";\"B2\"}),2,1)", 20d)]
    [Arguments("SUM(INDEX(INDIRECT({\"A1:A3\";\"B1:B3\"}),2,1))", 60d)]
    [Arguments("ROWS(INDEX(INDIRECT({\"A1:A3\";\"B1:B3\"}),2,1))", 3d)]
    [Arguments("SUM(ROW(INDEX(INDIRECT({\"A1\";\"B2\"}),2,1)))", 2d)]
    [Arguments("SUM(INDEX(INDIRECT({\"A1\";\"B2\"}),{1;2},1))", 21d)]
    [Arguments("SUM(INDEX(INDIRECT({\"A1\";\"B2\"}),{2;1},{1;1}))", 21d)]
    [Arguments("COUNT(INDEX(INDIRECT({\"A1\";\"B2\"}),{1;2},1))", 0d)]
    [Arguments("SUM(INDEX(INDIRECT({\"A1\";\"B2\"}),0,1))", 21d)]
    [Arguments("SUM(INDEX(INDIRECT({\"A1\";\"B2\"}),0,0))", 21d)]
    [Arguments("COUNT(INDEX(INDIRECT({\"A1\";\"B2\"}),0,1))", 0d)]
    [Arguments("SUM(INDEX(INDIRECT({\"A1\",\"B2\"}),1,2))", 20d)]
    [Arguments("SUM(INDEX(INDIRECT({\"A1\";\"B2\"}),2,0))", 20d)]
    [Arguments("SUM(INDEX(VSTACK(INDIRECT({\"A1\";\"B2\"}),5),2,1))", 20d)]
    [Arguments("SUM(INDEX(VSTACK(INDIRECT({\"A1\";\"B2\"}),5),3,1))", 5d)]
    [Arguments("SUM(XLOOKUP(2,{1;2},INDIRECT({\"A1\";\"B2\"})))", 20d)]
    [Arguments("SUM(XLOOKUP({1;2},{1;2},INDIRECT({\"A1\";\"B2\"})))", 21d)]
    [Arguments("COUNT(XLOOKUP({1;2},{1;2},INDIRECT({\"A1\";\"B2\"})))", 0d)]
    [Arguments("SUM(ROW(INDIRECT({\"A1:A3\";\"B2\"})))", 3d)]
    [Arguments("SUM(COLUMN(INDIRECT({\"A1:A3\";\"B2\"})))", 3d)]
    [Arguments("SUM(COLUMN(INDIRECT({\"A1\",\"B2\"})))", 3d)]
    [Arguments("SUM(ROW(TAKE(INDIRECT({\"A2\";\"B3\"}),1)))", 2d)]
    public async Task DynamicFormula_PassesOnTheReferenceItPicks(string formula, double expected)
    {
        await Assert.That(DynamicValue(formula)).IsEqualTo(expected);
    }

    /// <summary>
    /// In a normal formula the <c>LAMBDA</c> of BYROW reads the one range a row holds, whole, where it
    /// reads one value, and a <c>LAMBDA</c> no such function calls reads its top-left cell (#1507). The
    /// array holds A1:B1 and A1:B2. Excel 16.0.20625.
    /// </summary>
    [Test]
    [Arguments("SUM(BYROW(t,LAMBDA(x,SUM(x+0))))", 44d)]
    [Arguments("SUM(BYROW(t,LAMBDA(x,TYPE(x))))", 128d)]
    [Arguments("SUM(BYROW(t,LAMBDA(x,SUM(IFERROR(x,99)))))", 44d)]
    [Arguments("SUM(BYROW(t,LAMBDA(x,SUM(IFERROR(x+0,99)))))", 44d)]
    [Arguments("SUM(BYROW(t,LAMBDA(x,SUM(IFERROR(x,A1:A3)))))", 2d)]
    [Arguments("SUM(BYROW(t,LAMBDA(x,SUM(LET(z,x+0,z+1)))))", 50d)]
    [Arguments("SUM(BYROW(t,LAMBDA(x,SUM(SUMIF(@x,\">0\")))))", 44d)]
    [Arguments("SUM(BYROW(t,LAMBDA(x,SUMPRODUCT(x))))", 0d)]
    [Arguments("SUM(BYROW(t,LAMBDA(x,ROW(x)*1)))", 2d)]
    [Arguments("SUM(LAMBDA(x,x+0)(t))", 1d)]
    [Arguments("SUM(LAMBDA(x,SUM(@x))(t))", 11d)]
    [Arguments("SUM(LET(x,t,SUM(IFERROR(x,99))))", 99d)]
    public async Task Formula_LambdaReadsTheRangeOfARow(string formula, double expected)
    {
        await Assert.That(NormalValue(formula)).IsEqualTo(expected);
    }

    [Test]
    [Arguments("SUM(BYROW(t,LAMBDA(x,x+0)))", XLError.Calc)]
    [Arguments("SUM(BYROW(t,LAMBDA(x,ABS(x))))", XLError.Calc)]
    [Arguments("SUM(BYROW(t,LAMBDA(x,ISERROR(x))))", XLError.Calc)]
    [Arguments("SUM(BYCOL(t,LAMBDA(x,INDEX(x,1))))", XLError.Calc)]
    [Arguments("SUM(BYROW(t,LAMBDA(x,SUM(TAKE(x,1)+0))))", XLError.IncompatibleValue)]
    [Arguments("SUM(LET(x,t,SUM(x+0)))", XLError.IncompatibleValue)]
    public async Task Formula_LambdaOfManyValuesIsAnError(string formula, XLError expected)
    {
        await Assert.That(NormalValue(formula)).IsEqualTo(expected);
    }

    /// <summary>
    /// A body that is only ROW or COLUMN is an error for the whole result where the text does not show that
    /// the argument is one cell, and a number in parentheses or in an operation (#1507). Excel 16.0.20625.
    /// </summary>
    [Test]
    [Arguments("SUM(BYROW(A1:B2,LAMBDA(x,ROW(x))))", XLError.IncompatibleValue)]
    [Arguments("SUM(MAP(A1:A2,LAMBDA(x,COLUMN(x))))", XLError.IncompatibleValue)]
    [Arguments("SUM(BYROW(A1:B2,LAMBDA(x,ROW(INDEX(x,1)))))", XLError.IncompatibleValue)]
    [Arguments("SUM(REDUCE(0,A1:A2,LAMBDA(a,x,ROW(x))))", XLError.Calc)]
    [Arguments("SUM(SCAN(0,A1:A2,LAMBDA(a,x,ROW(x))))", XLError.Calc)]
    [Arguments("SUM(MAKEARRAY(2,1,LAMBDA(r,c,ROW(A1:A3))))", XLError.Calc)]
    public async Task Formula_BodyOfOnlyRowIsAnError(string formula, XLError expected)
    {
        await Assert.That(NormalValue(formula)).IsEqualTo(expected);
    }

    [Test]
    [Arguments("SUM(BYROW(A1:B2,LAMBDA(x,(ROW(x)))))", 3d)]
    [Arguments("SUM(BYROW(A1:B2,LAMBDA(x,-ROW(x))))", -3d)]
    [Arguments("SUM(BYROW(A1:B2,LAMBDA(x,ROW(A2))))", 4d)]
    [Arguments("SUM(BYROW(A1:B2,LAMBDA(x,ROW(INDEX(x,1,1)))))", 3d)]
    [Arguments("SUM(MAP(A1:A2,LAMBDA(x,ROW(@x))))", 3d)]
    public async Task Formula_RowInABodyIsANumber(string formula, double expected)
    {
        await Assert.That(NormalValue(formula)).IsEqualTo(expected);
    }

    /// <summary>Excel writes no <c>@</c> in a <c>LAMBDA</c> a defined name holds (#1507). Excel 16.0.20625.</summary>
    [Test]
    public async Task Formula_LambdaInADefinedNameHasNoIntersection()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            wb.DefinedNames.Add("RowFn", "=LAMBDA(x,ROW(x))");
            wb.DefinedNames.Add("AddFn", "=LAMBDA(x,SUM(x+0))");
            ws.Cell("K1").FormulaA1 = "SUM(BYROW(A1:B2,RowFn))";
            ws.Cell("K2").FormulaA1 = "SUM(BYROW(TAKE(A1:B3,N(IF(1,{1;2}))),AddFn))";

            await Assert.That(ws.Cell("K1").Value).IsEqualTo(3);
            await Assert.That(ws.Cell("K2").Value).IsEqualTo(XLError.IncompatibleValue);
        }
    }

    [Test]
    public async Task DynamicFormula_BodyOfOnlyRowIsANumberForEachRow()
    {
        await Assert.That(DynamicValue("SUM(BYROW(A1:B2,LAMBDA(x,ROW(x))))")).IsEqualTo(3);
    }

    [Test]
    [Arguments("ISREF(INDEX(INDIRECT({\"A1\";\"B2\"}),2,1))")]
    [Arguments("ISREF(XLOOKUP(2,{1;2},INDIRECT({\"A1\";\"B2\"})))")]
    public async Task DynamicFormula_ThePickedElementIsAReference(string formula)
    {
        await Assert.That(DynamicValue(formula) == true).IsTrue();
    }

    [Test]
    [Arguments("MAP(INDIRECT({\"A1:A3\";\"B2\"}),LAMBDA(x,x))", XLError.Calc)]
    [Arguments("SUM(BYROW(INDIRECT({\"A1\";\"B2\"}),LAMBDA(r,r)))", XLError.Calc)]
    [Arguments("INDEX(INDIRECT({\"A1\";\"B2\"}),3,1)", XLError.CellReference)]
    public async Task DynamicFormula_PickedReferenceErrors(string formula, XLError expected)
    {
        await Assert.That(DynamicValue(formula)).IsEqualTo(expected);
    }

    [Test]
    [Arguments("ROW(INDIRECT({\"A1\";\"B2\"}))", 1d, 2d)]
    [Arguments("ROW(INDIRECT({\"A2:A3\";\"B3\"}))", 2d, 3d)]
    [Arguments("MAP(INDIRECT({\"A1\";\"B2\"}),LAMBDA(x,x))", 1d, 20d)]
    [Arguments("EDATE(INDIRECT({\"A1\";\"B2\"}),0)", 1d, 20d)]
    public async Task DynamicFormula_SpillsAValueForEachReference(string formula, double first, double second)
    {
        await Assert.That(Spill(formula, 2)).IsEquivalentTo(new XLCellValue[] { first, second });
    }

    [Test]
    public async Task DynamicFormula_RowOfAnInvalidReferenceIsItsError()
    {
        await Assert.That(Spill("ROW(INDIRECT({\"A1\";\"zz zz\"}))", 2)).IsEquivalentTo(new XLCellValue[] { 1, XLError.CellReference });
    }

    [Test]
    public async Task DynamicFormula_IndexOfAnArrayOfReferencesSpillsTheRangeItPicks()
    {
        await Assert.That(Spill("INDEX(INDIRECT({\"A1:A3\";\"B2\"}),1,1)", 3)).IsEquivalentTo(new XLCellValue[] { 1, 2, 3 });
    }

    /// <summary>
    /// AND, OR and XOR read their arrays in order. A reference in one is <c>#N/A</c>, unless an
    /// element of an array has already decided the result: FALSE for AND, TRUE for OR. An error
    /// given as a single value wins wherever it is (#1374). Excel 16.0.20625.
    /// </summary>
    [Test]
    [Arguments("AND(INDIRECT({\"A1\";\"B2\"}))", XLError.NoValueAvailable)]
    [Arguments("OR(INDIRECT({\"A1\";\"B2\"}))", XLError.NoValueAvailable)]
    [Arguments("XOR(INDIRECT({\"A1\";\"B2\"}))", XLError.NoValueAvailable)]
    [Arguments("AND(INDIRECT({\"J1\";\"J2\"}))", XLError.NoValueAvailable)]
    [Arguments("AND(INDIRECT({\"A1\";\"zz zz\"}))", XLError.NoValueAvailable)]
    [Arguments("AND(INDIRECT({\"zz zz\";\"A1\"}))", XLError.CellReference)]
    [Arguments("AND(INDIRECT({\"A1\"}),1/0)", XLError.DivisionByZero)]
    [Arguments("AND({TRUE;#DIV/0!},INDIRECT({\"A1\"}))", XLError.DivisionByZero)]
    [Arguments("AND(INDIRECT({\"A1\"}),{TRUE;#DIV/0!})", XLError.NoValueAvailable)]
    [Arguments("AND(FALSE,INDIRECT({\"A1\"}))", XLError.NoValueAvailable)]
    [Arguments("AND(INDIRECT({\"A1\"}),FALSE)", XLError.NoValueAvailable)]
    [Arguments("OR(TRUE,INDIRECT({\"A1\"}))", XLError.NoValueAvailable)]
    [Arguments("AND(VSTACK(INDIRECT({\"A1\"}),FALSE))", XLError.NoValueAvailable)]
    [Arguments("AND(VSTACK(FALSE,INDIRECT({\"A1\"})),{#DIV/0!})", XLError.DivisionByZero)]
    [Arguments("AND(VSTACK(HSTACK(TRUE,INDIRECT({\"A1\"})),HSTACK(FALSE,TRUE)))", XLError.NoValueAvailable)]
    [Arguments("OR(VSTACK(FALSE,INDIRECT({\"A1\"})))", XLError.NoValueAvailable)]
    [Arguments("XOR(VSTACK(TRUE,INDIRECT({\"A1\"})))", XLError.NoValueAvailable)]
    [Arguments("AND(A1:A2,INDIRECT({\"A1\"}))", XLError.NoValueAvailable)]
    [Arguments("AND(INDIRECT({\"A1\"}),\"x\")", XLError.NoValueAvailable)]
    [Arguments("AND(INDEX(INDIRECT({\"A1\";\"B2\"}),{1;2},1))", XLError.NoValueAvailable)]
    public async Task DynamicFormula_LogicalFunctionReadsAReferenceAsNotAvailable(string formula, XLError expected)
    {
        await Assert.That(DynamicValue(formula)).IsEqualTo(expected);
    }

    [Test]
    [Arguments("AND(VSTACK(FALSE,INDIRECT({\"A1\"})))", false)]
    [Arguments("AND(VSTACK(FALSE,INDIRECT({\"A1\"})),INDIRECT({\"A1\"}))", false)]
    [Arguments("AND(VSTACK(HSTACK(TRUE,FALSE),HSTACK(INDIRECT({\"A1\"}),TRUE)))", false)]
    [Arguments("AND(VSTACK(\"x\",FALSE,INDIRECT({\"A1\"})))", false)]
    [Arguments("AND(VSTACK(0,INDIRECT({\"A1\"})))", false)]
    [Arguments("OR(VSTACK(1,INDIRECT({\"A1\"})))", true)]
    [Arguments("AND(MAP(INDIRECT({\"A1\";\"B2\"}),LAMBDA(x,x)))", true)]
    public async Task DynamicFormula_LogicalFunctionDecidedBeforeAReferenceSkipsIt(string formula, bool expected)
    {
        await Assert.That(DynamicValue(formula)).IsEqualTo(expected);
    }

    /// <summary>
    /// XNPV and the functions that read two arrays in pairs read a reference as a missing element
    /// (#1373). Inside SUM, a parameter that takes a reference lifts EDATE over each (#1376).
    /// Excel 16.0.20625.
    /// </summary>
    [Test]
    [Arguments("XNPV(0,INDIRECT({\"A1\";\"B2\"}),{1;2})", XLError.NumberInvalid)]
    [Arguments("XNPV(0,{1;2},INDIRECT({\"A1\";\"B2\"}))", XLError.NumberInvalid)]
    [Arguments("SUMX2PY2(VSTACK(INDIRECT({\"A1\";\"B2\"})),{1;1})", XLError.NumberInvalid)]
    [Arguments("CORREL({1;2;3},INDIRECT({\"A1\";\"B2\";\"A2\"}))", XLError.DivisionByZero)]
    public async Task DynamicFormula_PairedArraysReadAReferenceAsMissing(string formula, XLError expected)
    {
        await Assert.That(DynamicValue(formula)).IsEqualTo(expected);
    }

    /// <summary>
    /// XIRR reads a reference to one cell as the value of the cell, in the flows and in the dates,
    /// and a larger reference as #VALUE! (#1391). Excel 16.0.20625 stops its iteration about 1E-8
    /// from the rate, where XLibur's answer is the exact rate: 3 for the third case.
    /// </summary>
    [Test]
    [Arguments("XIRR({-1;1.01},INDIRECT({\"A1\";\"B2\"}))", 0.21064235568046571)]
    [Arguments("XIRR({-1;1.01},VSTACK(INDIRECT({\"A1\";\"B2\"})))", 0.21064235568046571)]
    [Arguments("XIRR(INDIRECT({\"C2\";\"B2\"}),{1;366})", 2.999999976158142)]
    [Arguments("XIRR(INDIRECT({\"C2\";\"A3\";\"A3\"}),INDIRECT({\"A1\";\"B1\";\"B3\"}))", 35.43576984405517)]
    public async Task DynamicFormula_XirrReadsTheCellOfAReference(string formula, double expected)
    {
        var actual = DynamicValue(formula);
        await Assert.That(actual.IsNumber).IsTrue();
        await Assert.That(actual.GetNumber()).IsEqualTo(expected).Within(Math.Abs(expected) * 1e-7);
    }

    [Test]
    [Arguments("XIRR(INDIRECT({\"A1\";\"B2\"}),{1;2})", XLError.NumberInvalid)]
    [Arguments("XIRR(INDIRECT({\"C2\";\"B2\"}),{1;2})", XLError.NumberInvalid)]
    [Arguments("XIRR(INDIRECT({\"A1\";\"B2\"}),{1;#DIV/0!})", XLError.DivisionByZero)]
    [Arguments("XIRR(INDIRECT({\"A1\";\"B2\"}),{1;\"x\"})", XLError.IncompatibleValue)]
    [Arguments("XIRR(INDIRECT({\"C2\";\"C3\"}),{1;2})", XLError.IncompatibleValue)]
    [Arguments("XIRR(INDIRECT({\"C2:C3\";\"B2\"}),{1;2})", XLError.IncompatibleValue)]
    [Arguments("XIRR({-1;2},INDIRECT({\"A1:A2\";\"B2\"}))", XLError.IncompatibleValue)]
    [Arguments("XIRR({-1;2},INDIRECT({\"A1\";\"C3\"}))", XLError.IncompatibleValue)]
    [Arguments("XIRR({-1;2},INDIRECT({\"B2\";\"A1\"}))", XLError.NumberInvalid)]
    [Arguments("XIRR({-1;2},INDIRECT({\"A1\";\"J9\"}))", XLError.NumberInvalid)]
    [Arguments("XIRR({-1;2},INDIRECT({\"A1\";\"zz zz\"}))", XLError.CellReference)]
    public async Task DynamicFormula_XirrReadsTheCellOfAReferenceWithItsErrors(string formula, XLError expected)
    {
        await Assert.That(DynamicValue(formula)).IsEqualTo(expected);
    }

    [Test]
    [Arguments("SUM(EDATE(LET(x,INDIRECT({\"A1\";\"B2\"}),x),0))", 21d)]
    [Arguments("SUM(EDATE(IF(TRUE,INDIRECT({\"A1\";\"B2\"})),0))", 21d)]
    [Arguments("SUM(EDATE(CHOOSE(1,INDIRECT({\"A1\";\"B2\"})),0))", 21d)]
    [Arguments("SUM(EDATE(INDIRECT({\"A1\";\"B2\"}),0))", 21d)]
    public async Task DynamicFormula_ParameterThatTakesAReferenceLiftsOverEach(string formula, double expected)
    {
        await Assert.That(DynamicValue(formula)).IsEqualTo(expected);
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
