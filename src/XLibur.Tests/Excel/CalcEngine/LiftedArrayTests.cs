using System.Linq;
using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>
/// A call lifted over an array that the formula does not reduce, as Excel 16.0.20625 calculates it (#1222).
/// </summary>
public class LiftedArrayTests
{
    [Test]
    [Arguments("UNIQUE(A1:A3,{FALSE;FALSE})", "1|0")]
    [Arguments("SORT(A1:A3,1,1,{TRUE;FALSE})", "1|#VALUE!")]
    [Arguments("SORTBY(A1:A3,A1:A3,{-1;1;-1})", "3|0|0")]
    [Arguments("SORTBY(A1:A3,A1:A3,{5;1;1})", "#VALUE!|1|0")]
    [Arguments("SORTBY(A1:A3,A1:A2,{#N/A;1})", "#N/A|#VALUE!")]
    [Arguments("UNIQUE({1;1},FALSE,{TRUE;TRUE})", "#CALC!|0")]
    [Arguments("UNIQUE(FILTER({1;2},{0;0}),{FALSE;FALSE})", "#CALC!|#CALC!")]
    [Arguments("ISBLANK(UNIQUE(A1:A3,{FALSE;FALSE}))", "FALSE|TRUE")]
    [Arguments("SUM(UNIQUE(INDIRECT({\"A2\";\"A1\"}),{FALSE;FALSE}))", "2")]
    [Arguments("SUM(EXPAND(INDIRECT({\"A2\";\"A1\"}),{3;4},1,7))", "4")]
    [Arguments("INDEX(A1:B3,{1;2},0)+0", "1|2")]
    [Arguments("XLOOKUP({2;3},A1:A3,A1:B3)", "2|3")]
    [Arguments("ABS(OFFSET(A1,{0;1},0))", "#VALUE!|#VALUE!")]
    [Arguments("SUM(OFFSET(A1,{0;1},0):A3)", "#VALUE!")]
    public async Task Dynamic_array_formula(string formula, string expected)
    {
        using var workbook = new XLWorkbook();
        var sheet = AddSheet(workbook);
        sheet.Cell("K1").SetDynamicFormulaA1(formula);
        workbook.RecalculateAllFormulas();

        var shown = Enumerable.Range(1, expected.Split('|').Length).Select(row => Shown(sheet.Cell(row, 11).Value));
        await Assert.That(string.Join('|', shown)).IsEqualTo(expected);
    }

    [Test]
    [Arguments("INDEX(A1:A3,N(IF(1,{1;2;3})))", "1|2|3")]
    [Arguments("INDEX(A1:A3,N(IF(1,{1;2;3})))+ISNA(A1:A3)*0", "#VALUE!|#VALUE!|#VALUE!")]
    [Arguments("N(INDEX(A1:A3,N(IF(1,{1;2;3}))))", "#VALUE!|#VALUE!|#VALUE!")]
    [Arguments("ISERROR(INDEX(A1:A3,N(IF(1,{1;2;3})))+0)", "#VALUE!|#VALUE!|#VALUE!")]
    [Arguments("IFERROR(INDEX(A1:A3,N(IF(1,{1;2;3}))),9)+ISNA(A1:A3)*0", "1|2|3")]
    [Arguments("SUM(INDEX(A1:A3,N(IF(1,{1;2;3})))+0)+ISNA(A1:A3)*0", "6|6|6")]
    [Arguments("ROW(OFFSET(A1,N(IF(1,{0;1;2})),0))", "#VALUE!|#VALUE!|#VALUE!")]
    [Arguments("@INDEX(A1:A3,N(IF(1,{1;2;3})))", "1|1|1")]
    [Arguments("LEFT(\"abc\",{1;2;3})&ISNA(A1:A3)", "aFALSE|abFALSE|abcFALSE")]
    [Arguments("UNIQUE(A1:A3,{\"x\";FALSE;FALSE})", "#VALUE!|1|0")]
    public async Task Array_formula_over_several_cells(string formula, string expected)
    {
        using var workbook = new XLWorkbook();
        var sheet = AddSheet(workbook);
        sheet.Range("K1:K3").FormulaArrayA1 = formula;

        var shown = Enumerable.Range(1, 3).Select(row => Shown(sheet.Cell(row, 11).Value));
        await Assert.That(string.Join('|', shown)).IsEqualTo(expected);
    }

    [Test]
    [Arguments("SUM(INDEX(A1:B3,N(IF(1,{1;2})),0))", "#VALUE!")]
    [Arguments("SUM(INDEX(A1:A3,N(IF(1,{1;2;3}))))", "6")]
    [Arguments("SUM(SORT(A1:A3,1,1,N(IF(1,{0;0}))))", "#VALUE!")]
    [Arguments("SUM(UNIQUE(A1:A3,N(IF(1,{0;0}))))", "1")]
    [Arguments("SUM(OFFSET(A1,N(IF(1,{0;1;2})),0):A3)", "#VALUE!")]
    public async Task Normal_formula(string formula, string expected)
    {
        using var workbook = new XLWorkbook();
        var sheet = AddSheet(workbook);
        sheet.Cell("K1").FormulaA1 = formula;

        await Assert.That(Shown(sheet.Cell("K1").Value)).IsEqualTo(expected);
    }

    private static IXLWorksheet AddSheet(XLWorkbook workbook)
    {
        var sheet = workbook.AddWorksheet();
        for (var row = 1; row <= 3; ++row)
        {
            sheet.Cell(row, 1).Value = row;
            sheet.Cell(row, 2).Value = 10 * row;
        }

        return sheet;
    }

    private static string Shown(XLCellValue value)
        => value.IsBoolean ? value.GetBoolean() ? "TRUE" : "FALSE" : value.ToString();
}
