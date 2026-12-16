using System.Linq;
using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>
/// A dynamic array formula lifts a function that takes only references over an array given to a
/// references-only parameter: an error element is that error, and any other element is
/// <c>#VALUE!</c> (#1390). The expected values are from Excel 16.0.20625, written row by row with
/// <c>;</c> between rows and <c>,</c> between columns. The one-cell array formula cases are in the
/// conformance corpus.
/// </summary>
public class ReferencesOnlyParameterLiftTests
{
    [Test]
    [Arguments("SUBTOTAL(9,LET(r,{#N/A},r))", "#N/A")]
    [Arguments("SUBTOTAL(9,LET(r,{#N/A;1},r))", "#N/A;#VALUE!")]
    [Arguments("SUBTOTAL(9,LET(r,{#DIV/0!},r))", "#DIV/0!")]
    [Arguments("SUBTOTAL(9,IF(TRUE,{#N/A}))", "#N/A")]
    [Arguments("SUBTOTAL(9,CHOOSE(1,{#N/A}))", "#N/A")]
    [Arguments("SUBTOTAL(9,LAMBDA(x,x)({#N/A}))", "#N/A")]
    [Arguments("SUBTOTAL(9,TAKE({#N/A},1))", "#N/A")]
    [Arguments("SUBTOTAL(9,A1:A2,LET(r,{#N/A},r))", "#N/A")]
    [Arguments("SUBTOTAL(9,LET(r,{#N/A},r),A1:A2)", "#N/A")]
    [Arguments("SUBTOTAL(9,LET(r,{1},r))", "#VALUE!")]
    [Arguments("SUBTOTAL(9,LET(r,{TRUE},r))", "#VALUE!")]
    [Arguments("SUBTOTAL(9,LET(r,{\"\"},r))", "#VALUE!")]
    [Arguments("SUBTOTAL({9;1},LET(r,{#N/A;#DIV/0!},r))", "#N/A;#DIV/0!")]
    [Arguments("SUBTOTAL(9,LET(r,{#N/A},r),LET(r,{#DIV/0!;1},r))", "#N/A;#N/A")]
    [Arguments("SUBTOTAL(9,LET(r,{#N/A,#NUM!},r),LET(r,{#DIV/0!;1},r))", "#N/A,#NUM!;#N/A,#NUM!")]
    [Arguments("SUBTOTAL(9,LET(r,{1},r),LET(r,{#N/A},r))", "#VALUE!")]
    [Arguments("SUBTOTAL(9,LET(r,{\"a\"},r),LET(r,{#N/A},r))", "#VALUE!")]
    [Arguments("SUBTOTAL(9,LET(r,{#N/A;1},r),A1:A3)", "#N/A;#VALUE!")]
    [Arguments("SUBTOTAL(9,INDIRECT({\"A1\";\"A2\"}),LET(r,{#N/A;1},r))", "#N/A;#VALUE!")]
    [Arguments("SUM(SUBTOTAL(9,LET(r,{1;2},r)))", "#VALUE!")]
    [Arguments("SUBTOTAL(9,LET(r,{1;2},r),LET(r,{#N/A;#N/A;#N/A},r))", "#VALUE!;#VALUE!;#N/A")]
    [Arguments("SUBTOTAL(9,LET(r,{#DIV/0!;2},r),LET(r,{#N/A;#N/A;#N/A},r))", "#DIV/0!;#VALUE!;#N/A")]
    [Arguments("SUBTOTAL(9,LET(v,VSTACK(INDIRECT({\"A1\"}),5),v))", "1;#VALUE!")]
    [Arguments("SUBTOTAL(9,LET(v,VSTACK(INDIRECT({\"A1\"}),5),v),LET(r,{#N/A;#N/A},r))", "#N/A;#VALUE!")]
    [Arguments("SUBTOTAL(9,LET(v,VSTACK(INDIRECT({\"A1\"}),\"x\"),v),LET(r,{#N/A;#N/A},r))", "#N/A;#VALUE!")]
    [Arguments("SUMIF(LET(v,VSTACK(INDIRECT({\"A1\"}),5),v),1)", "1;#VALUE!")]
    [Arguments("SUMIF(LET(r,{#N/A},r),1)", "#N/A")]
    [Arguments("SUMIF(LET(r,{1;#N/A},r),1)", "#VALUE!;#N/A")]
    [Arguments("SUMIF(IF(TRUE,{#N/A;1}),1)", "#N/A;#VALUE!")]
    [Arguments("SUMIF(A1:A3,1,LET(r,{#N/A},r))", "#N/A")]
    [Arguments("SUMIF(A1:A3,1,LET(r,{1},r))", "#VALUE!")]
    [Arguments("SUMIF(LET(r,{1},r),1)", "#VALUE!")]
    [Arguments("SUMIF(LET(r,{1},r),1,LET(r,{#N/A},r))", "#VALUE!")]
    [Arguments("SUMIF(LET(r,{#DIV/0!},r),1,LET(r,{#N/A},r))", "#DIV/0!")]
    [Arguments("SUMIF(LET(r,{1},r),#DIV/0!,LET(r,{#N/A},r))", "#VALUE!")]
    [Arguments("SUMIF(LET(r,{#N/A},r),#DIV/0!)", "#N/A")]
    [Arguments("COUNTIF(LET(r,{#N/A},r),1)", "#N/A")]
    [Arguments("COUNTIF(LET(r,{1},r),1)", "#VALUE!")]
    [Arguments("COUNTIF(LET(r,{1;#N/A},r),1)", "#VALUE!;#N/A")]
    [Arguments("COUNTIF(IF(TRUE,{#N/A;1}),1)", "#N/A;#VALUE!")]
    [Arguments("COUNTIF(LET(r,{#N/A},r),#DIV/0!)", "#N/A")]
    [Arguments("AVERAGEIF(LET(r,{#N/A},r),1)", "#N/A")]
    [Arguments("AVERAGEIF(LET(r,{1},r),1)", "#VALUE!")]
    [Arguments("AVERAGEIF(A1:A3,1,LET(r,{#N/A},r))", "#N/A")]
    [Arguments("SUMIFS(LET(r,{#N/A},r),A1:A3,1)", "#N/A")]
    [Arguments("SUMIFS(A1:A3,LET(r,{#N/A},r),1)", "#N/A")]
    [Arguments("SUMIFS(A1:A3,LET(r,{1},r),1)", "#VALUE!")]
    [Arguments("SUMIFS(LET(r,{1},r),LET(r,{#N/A},r),1)", "#VALUE!")]
    [Arguments("SUMIFS(LET(r,{#N/A},r),LET(r,{#DIV/0!},r),1)", "#N/A")]
    [Arguments("COUNTIFS(LET(r,{#N/A},r),1)", "#N/A")]
    [Arguments("COUNTIFS(LET(r,{1},r),1)", "#VALUE!")]
    [Arguments("COUNTIFS(LET(r,{1},r),1,LET(r,{#N/A},r),1)", "#VALUE!")]
    [Arguments("COUNTIFS(A1:A3,1,LET(r,{#N/A},r),1)", "#N/A")]
    [Arguments("SUMIFS(A1:A3,A1:A3,1,LET(r,{#N/A},r),1)", "#N/A")]
    [Arguments("COUNTIF(LET(r,{#N/A;#DIV/0!},r),{1,2})", "#N/A,#N/A;#DIV/0!,#DIV/0!")]
    [Arguments("SUMIFS(A1:A3,LET(r,{#N/A;#DIV/0!},r),1,A1:A3,{1,2})", "#N/A,#N/A;#DIV/0!,#DIV/0!")]
    [Arguments("AVERAGEIFS(LET(r,{#N/A},r),A1:A3,1)", "#N/A")]
    [Arguments("MAXIFS(LET(r,{#N/A},r),A1:A3,1)", "#N/A")]
    [Arguments("MINIFS(A1:A3,LET(r,{#N/A},r),1)", "#N/A")]
    [Arguments("COUNTBLANK(LET(r,{#N/A},r))", "#N/A")]
    [Arguments("COUNTBLANK(LET(r,{1},r))", "#VALUE!")]
    [Arguments("RANK(1,LET(r,{#N/A},r))", "#N/A")]
    [Arguments("RANK(1,LET(r,{1},r))", "#VALUE!")]
    [Arguments("RANK.EQ(1,LET(r,{#N/A},r))", "#N/A")]
    [Arguments("RANK.AVG(1,LET(r,{#N/A},r))", "#N/A")]
    [Arguments("RANK(#DIV/0!,LET(r,{#N/A},r))", "#DIV/0!")]
    [Arguments("AREAS(LET(r,{#N/A},r))", "#N/A")]
    [Arguments("AREAS(LET(r,{1},r))", "#VALUE!")]
    [Arguments("CELL(\"row\",LET(r,{#N/A},r))", "#N/A")]
    [Arguments("CELL(\"row\",LET(r,{1},r))", "#VALUE!")]
    [Arguments("CELL(\"bogus\",LET(r,{#N/A},r))", "#N/A")]
    [Arguments("OFFSET(LET(r,{#N/A},r),0,0)", "#N/A")]
    [Arguments("OFFSET(LET(r,{1},r),0,0)", "#VALUE!")]
    [Arguments("OFFSET(LET(r,{#N/A},r),#DIV/0!,0)", "#N/A")]
    [Arguments("ROW(LET(r,{#N/A},r))", "#N/A")]
    [Arguments("ROW(LET(r,{1},r))", "#VALUE!")]
    [Arguments("COLUMN(LET(r,{#N/A},r))", "#N/A")]
    [Arguments("COLUMN(LET(r,{1;2},r))", "#VALUE!;#VALUE!")]
    [Arguments("AGGREGATE(9,0,LET(r,{#N/A},r))", "#VALUE!")]
    [Arguments("AGGREGATE(9,0,LET(r,{#N/A;1},r))", "#VALUE!")]
    [Arguments("AGGREGATE(9,0,IF(TRUE,{#N/A}))", "#VALUE!")]
    public async Task DynamicFormula_LiftsOverAnArrayForReferences(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        ws.Cell("A1").Value = 1;
        ws.Cell("A2").Value = 2;
        ws.Cell("A3").Value = 3;
        ws.Cell("K1").SetDynamicFormulaA1(formula);

        var rows = expected.Split(';');
        var columns = rows[0].Split(',').Length;
        var spill = string.Join(";", Enumerable.Range(1, rows.Length + 1).Select(row =>
            string.Join(",", Enumerable.Range(11, columns + 1).Select(column => ws.Cell(row, column).Value.ToString()))));
        var bounded = string.Join(";", rows.Select(row => row + ",")) + ";" + new string(',', columns);

        await Assert.That(spill).IsEqualTo(bounded);
    }
}
