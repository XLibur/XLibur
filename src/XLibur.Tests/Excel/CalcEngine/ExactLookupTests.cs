using System;
using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>
/// The exact VLOOKUP and HLOOKUP, and MATCH with match type 0, over cells of a sheet (#1485).
/// </summary>
[SetCulture("en-US")]
public class ExactLookupTests
{
    [Test]
    [Arguments("MATCH(1,A1:A5,0)", 1)]
    [Arguments("MATCH(\"1\",A1:A5,0)", 2)]
    [Arguments("MATCH(TRUE,A1:A5,0)", 3)]
    [Arguments("VLOOKUP(1,A1:B5,2,FALSE)", "number")]
    [Arguments("VLOOKUP(\"1\",A1:B5,2,FALSE)", "text")]
    [Arguments("VLOOKUP(TRUE,A1:B5,2,FALSE)", "logical")]
    [Arguments("VLOOKUP(0,A1:B5,2,FALSE)", "zero")]
    [Arguments("MATCH(0,A1:A5,0)", 5)]
    public async Task A_value_matches_only_a_cell_of_its_type(string formula, object expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = 1;
        ws.Cell("A2").Value = "1";
        ws.Cell("A3").Value = true;
        ws.Cell("A5").Value = 0;
        ws.Cell("B1").Value = "number";
        ws.Cell("B2").Value = "text";
        ws.Cell("B3").Value = "logical";
        ws.Cell("B4").Value = "blank";
        ws.Cell("B5").Value = "zero";

        await Assert.That(ws.Evaluate(formula)).IsEqualTo(ExpectedCellValue.From(expected));
    }

    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task A_date_cell_matches_its_serial_in_the_workbook_date_system(bool use1904)
    {
        using var wb = new XLWorkbook();
        wb.Use1904DateSystem = use1904;
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = new DateTime(2024, 1, 1);
        ws.Cell("A2").Value = new DateTime(2024, 1, 2);
        ws.Cell("A3").FormulaA1 = "DATE(2024,1,3)";
        ws.Cell("B1").Value = "first";
        ws.Cell("B2").Value = "second";
        ws.Cell("B3").Value = "third";

        await Assert.That(ws.Evaluate("MATCH(DATE(2024,1,2),A1:A3,0)")).IsEqualTo(2);
        await Assert.That(ws.Evaluate("VLOOKUP(DATE(2024,1,2),A1:B3,2,FALSE)")).IsEqualTo("second");
        await Assert.That(ws.Evaluate("MATCH(DATE(2024,1,3),A1:A3,0)")).IsEqualTo(3);
        await Assert.That(ws.Evaluate("MATCH(A2,A1:A3,0)")).IsEqualTo(2);
    }

    [Test]
    [Arguments("MATCH(\"p2\",A1:A4,0)", 2)]
    [Arguments("VLOOKUP(\"p2\",A1:B4,2,FALSE)", 20)]
    [Arguments("MATCH(\"P3\",A1:A4,0)", 3)]
    public async Task Text_matches_case_insensitively_and_the_first_match_wins(string formula, int expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = "P1";
        ws.Cell("A2").Value = "P2";
        ws.Cell("A3").Value = "p3";
        ws.Cell("A4").Value = "p2";
        ws.Cell("B1").Value = 10;
        ws.Cell("B2").Value = 20;
        ws.Cell("B3").Value = 30;
        ws.Cell("B4").Value = 40;

        await Assert.That(ws.Evaluate(formula)).IsEqualTo(expected);
    }

    [Test]
    [Arguments("MATCH(\"a~b\",A1:A3,0)", 2)] // MATCH reads its target as a wildcard: ~b is b
    [Arguments("VLOOKUP(\"a~b\",A1:B3,2,FALSE)", 3)] // ~ before no wildcard char is plain text
    [Arguments("MATCH(\"x*\",A1:A3,0)", XLError.NoValueAvailable)]
    [Arguments("MATCH(\"a?b\",A1:A3,0)", 3)]
    [Arguments("VLOOKUP(\"A*\",A1:B3,2,FALSE)", 1)]
    public async Task Wildcards_apply_where_Excel_applies_them(string formula, object expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = "a";
        ws.Cell("A2").Value = "ab";
        ws.Cell("A3").Value = "a~b";
        ws.Cell("B1").Value = 1;
        ws.Cell("B2").Value = 2;
        ws.Cell("B3").Value = 3;

        await Assert.That(ws.Evaluate(formula)).IsEqualTo(ExpectedCellValue.From(expected));
    }

    [Test]
    [Arguments("MATCH(\"1\",A1:A2,0)", 2)] // A text target that parses to a number matches the text "1.0"
    [Arguments("MATCH(\">1\",A1:A2,0)", XLError.NoValueAvailable)] // ...and a comparison never meets a text cell as a number
    [Arguments("MATCH(\"#N/A\",A1:A2,0)", XLError.NoValueAvailable)]
    public async Task A_text_target_that_is_not_plain_text_keeps_the_criteria_rules(string formula, object expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = "#N/A";
        ws.Cell("A2").Value = "1.0";

        await Assert.That(ws.Evaluate(formula)).IsEqualTo(ExpectedCellValue.From(expected));
    }

    [Test]
    public async Task Errors_and_blanks_in_the_range_are_skipped()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = XLError.DivisionByZero;
        ws.Cell("A3").Value = 0;
        ws.Cell("A4").Value = "";
        ws.Cell("B3").Value = "zero";
        ws.Cell("B4").Value = "empty";

        await Assert.That(ws.Evaluate("MATCH(0,A1:A4,0)")).IsEqualTo(3);
        await Assert.That(ws.Evaluate("VLOOKUP(A2,A1:B4,2,FALSE)")).IsEqualTo("zero");
        await Assert.That(ws.Evaluate("VLOOKUP(\"\",A1:B4,2,FALSE)")).IsEqualTo("empty");
    }

    [Test]
    public async Task A_date_and_a_time_match_their_serial()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = new DateTime(2024, 3, 5);
        ws.Cell("A2").Value = TimeSpan.FromHours(6);
        ws.Cell("B1").Value = "date";
        ws.Cell("B2").Value = "time";

        await Assert.That(ws.Evaluate("MATCH(DATE(2024,3,5),A1:A2,0)")).IsEqualTo(1);
        await Assert.That(ws.Evaluate("VLOOKUP(0.25,A1:B2,2,FALSE)")).IsEqualTo("time");
    }

    [Test]
    public async Task A_row_is_searched_across()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = "x";
        ws.Cell("B1").Value = 2;
        ws.Cell("C1").Value = "Y";
        ws.Cell("C2").Value = "found";

        await Assert.That(ws.Evaluate("MATCH(\"y\",A1:C1,0)")).IsEqualTo(3);
        await Assert.That(ws.Evaluate("MATCH(2,A1:C1,0)")).IsEqualTo(2);
        await Assert.That(ws.Evaluate("HLOOKUP(\"y\",A1:C2,2,FALSE)")).IsEqualTo("found");
    }

    [Test]
    public async Task A_lookup_sees_the_range_change_between_recalculations()
    {
        using var wb = new XLWorkbook();
        var products = wb.AddWorksheet("Products");
        var orders = wb.AddWorksheet("Orders");
        products.Cell("A1").Value = "P1";
        products.Cell("A2").Value = "P2";
        products.Cell("B1").Value = 10;
        products.Cell("B2").Value = 20;
        orders.Cell("A1").Value = "P2";
        orders.Cell("B1").FormulaA1 = "VLOOKUP(A1,Products!A1:B3,2,FALSE)";
        orders.Cell("C1").FormulaA1 = "MATCH(A1,Products!A1:A3,0)";
        wb.RecalculateAllFormulas();
        await Assert.That(orders.Cell("B1").CachedValue).IsEqualTo(20);
        await Assert.That(orders.Cell("C1").CachedValue).IsEqualTo(2);

        products.Cell("A1").Value = "P2";
        products.Cell("B1").Value = 11;
        wb.RecalculateAllFormulas();
        await Assert.That(orders.Cell("B1").CachedValue).IsEqualTo(11);
        await Assert.That(orders.Cell("C1").CachedValue).IsEqualTo(1);

        products.Cell("A1").Value = "P1";
        products.Cell("A2").Value = 2;
        products.Cell("A3").Value = "p2";
        products.Cell("B3").Value = 30;
        wb.RecalculateAllFormulas();
        await Assert.That(orders.Cell("B1").CachedValue).IsEqualTo(30);
        await Assert.That(orders.Cell("C1").CachedValue).IsEqualTo(3);
    }

    [Test]
    public async Task A_lookup_reads_formulas_in_the_range_after_they_calculate()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("D1").Value = "a";
        ws.Cell("A1").FormulaA1 = "D1&\"1\"";
        ws.Cell("A2").FormulaA1 = "D1&\"2\"";
        ws.Cell("A3").Value = "b2";
        ws.Cell("B1").Value = 1;
        ws.Cell("B2").Value = 2;
        ws.Cell("B3").Value = 3;
        ws.Cell("E1").FormulaA1 = "MATCH(\"b2\",A1:A3,0)";
        ws.Cell("E2").FormulaA1 = "VLOOKUP(\"b2\",A1:B3,2,FALSE)";
        wb.RecalculateAllFormulas();
        await Assert.That(ws.Cell("E1").CachedValue).IsEqualTo(3);
        await Assert.That(ws.Cell("E2").CachedValue).IsEqualTo(3);

        ws.Cell("D1").Value = "b";
        wb.RecalculateAllFormulas();
        await Assert.That(ws.Cell("E1").CachedValue).IsEqualTo(2);
        await Assert.That(ws.Cell("E2").CachedValue).IsEqualTo(2);

        ws.Cell("D1").Value = "c";
        await Assert.That(ws.Cell("E1").Value).IsEqualTo(3);
        await Assert.That(ws.Cell("E2").Value).IsEqualTo(3);
    }

    [Test]
    public async Task A_lookup_reads_a_spilled_range_after_its_anchor_calculates()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("C1").Value = 1;
        ws.Cell("A1").SetDynamicFormulaA1("SEQUENCE(3)*C1");
        ws.Cell("E1").FormulaA1 = "MATCH(6,A1:A3,0)";
        ws.Cell("E2").FormulaA1 = "IFERROR(MATCH(3,A1:A3,0),0)";
        wb.RecalculateAllFormulas();
        await Assert.That(ws.Cell("E1").CachedValue).IsEqualTo(XLError.NoValueAvailable);
        await Assert.That(ws.Cell("E2").CachedValue).IsEqualTo(3);

        ws.Cell("C1").Value = 2;
        wb.RecalculateAllFormulas();
        await Assert.That(ws.Cell("E1").CachedValue).IsEqualTo(3);
        await Assert.That(ws.Cell("E2").CachedValue).IsEqualTo(0);
    }
}
