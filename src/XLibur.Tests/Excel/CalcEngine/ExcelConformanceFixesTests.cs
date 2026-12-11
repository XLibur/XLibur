using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>
/// Behaviour the Excel conformance corpus (spec 59) showed XLibur getting wrong. Each expected value
/// is what Excel returned when the corpus was recorded.
/// </summary>
[SetCulture("en-US")]
public class ExcelConformanceFixesTests
{
    [Test]
    [Arguments("SUM(9E307,9E307)")]
    [Arguments("PRODUCT(1E200,1E200)")]
    [Arguments("9E307*10")]
    [Arguments("DEGREES(9E307)")]
    [Arguments("AVERAGE(9E307,9E307)")]
    public async Task Overflow_to_infinity_is_a_number_error(string formula)
    {
        await Assert.That(XLWorkbook.EvaluateExpr(formula)).IsEqualTo(XLError.NumberInvalid);
    }

    [Test]
    public async Task An_overflowed_value_is_not_a_number_and_reaches_the_iferror_fallback()
    {
        await Assert.That((bool)XLWorkbook.EvaluateExpr("ISNUMBER(9E307*10)")).IsFalse();
        await Assert.That(XLWorkbook.EvaluateExpr("IFERROR(9E307*10,\"x\")")).IsEqualTo("x");
    }

    [Test]
    public async Task Radians_and_median_do_not_overflow_in_an_intermediate_step()
    {
        await Assert.That((double)XLWorkbook.EvaluateExpr("RADIANS(9E307)")).IsEqualTo(1.5707963267948965E+306);
        await Assert.That((double)XLWorkbook.EvaluateExpr("MEDIAN(9E307,9E307)")).IsEqualTo(9E307);
    }

    [Test]
    [Arguments("ROUNDUP(2.345,5)", 2.345)]
    [Arguments("ROUNDUP(2.345,\"5\")", 2.345)]
    [Arguments("ROUNDUP(2.345,2)", 2.35)]
    [Arguments("ROUNDUP(-2.341,2)", -2.35)]
    [Arguments("ROUNDUP(1234.5678,-2)", 1300)]
    [Arguments("ROUNDUP(9E307,2)", 9E307)]
    [Arguments("ROUNDUP(2.345,1000000)", 2.345)]
    [Arguments("ROUNDUP(1E-300,2)", 0.01)]
    [Arguments("ROUNDDOWN(0.29,2)", 0.29)]
    [Arguments("ROUNDDOWN(1234.5678,-2)", 1200)]
    [Arguments("ROUNDDOWN(9E307,2)", 9E307)]
    [Arguments("TRUNC(8.9,2.5)", 8.9)]
    [Arguments("TRUNC(8.9)", 8)]
    [Arguments("TRUNC(-8.97,1)", -8.9)]
    [Arguments("TRUNC(8.9,1000000)", 8.9)]
    public async Task Rounding_towards_a_direction_works_on_the_decimal_form_of_the_value(string formula, double expected)
    {
        await Assert.That((double)XLWorkbook.EvaluateExpr(formula)).IsEqualTo(expected);
    }

    [Test]
    [Arguments("BIN2DEC(\"\")", 0)]
    [Arguments("HEX2DEC(\"\")", 0)]
    [Arguments("OCT2DEC(\"\")", 0)]
    public async Task An_empty_string_converts_to_zero(string formula, double expected)
    {
        await Assert.That((double)XLWorkbook.EvaluateExpr(formula)).IsEqualTo(expected);
    }

    [Test]
    [Arguments("BIN2DEC(\" \")")]
    [Arguments("BIN2DEC(\"-1.5\")")]
    [Arguments("HEX2DEC(\"-1.5\")")]
    [Arguments("OCT2DEC(\"-1.5\")")]
    [Arguments("HEX2BIN(\"-1.5\")")]
    [Arguments("BIN2HEX(\"-1.5\")")]
    public async Task A_minus_sign_or_only_spaces_in_a_base_conversion_is_a_number_error(string formula)
    {
        await Assert.That(XLWorkbook.EvaluateExpr(formula)).IsEqualTo(XLError.NumberInvalid);
    }

    [Test]
    [Arguments("DEC2BIN(A1:A3)")]
    [Arguments("EDATE(A1:A3,1)")]
    [Arguments("ERF(A1:A3)")]
    public async Task A_multi_cell_range_gives_value_error_in_a_cell_and_in_an_array_formula(string formula)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = 1;
        ws.Cell("A2").Value = 2;
        ws.Cell("A3").Value = 3;

        ws.Cell("K1").FormulaA1 = formula;
        ws.Cell("K6").FormulaA1 = formula;
        ws.Range("M1:M3").FormulaArrayA1 = formula;

        await Assert.That(ws.Cell("K1").Value).IsEqualTo(XLError.IncompatibleValue);
        await Assert.That(ws.Cell("K6").Value).IsEqualTo(XLError.IncompatibleValue);
        await Assert.That(ws.Cell("M2").Value).IsEqualTo(XLError.IncompatibleValue);
    }

    [Test]
    public async Task A_single_cell_range_and_ordinary_math_functions_are_unchanged()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = 1;
        ws.Cell("A2").Value = 2;
        ws.Cell("A3").Value = 3;
        ws.Cell("K1").FormulaA1 = "DEC2BIN(A2:A2)";
        ws.Range("M1:M3").FormulaArrayA1 = "SIN(A1:A3)";

        await Assert.That(ws.Cell("K1").Value).IsEqualTo("10");
        await Assert.That(ws.Cell("M3").Value.GetNumber()).IsEqualTo(System.Math.Sin(3));
    }

    [Test]
    public async Task An_array_constant_still_lifts_a_strict_function_in_an_array_formula()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("K1:M1").FormulaArrayA1 = "DEC2BIN({1,2,3})";

        await Assert.That(ws.Cell("K1").Value).IsEqualTo("1");
        await Assert.That(ws.Cell("L1").Value).IsEqualTo("10");
        await Assert.That(ws.Cell("M1").Value).IsEqualTo("11");
    }

    [Test]
    [Arguments("RATE(10,-100,0)")]
    [Arguments("RATE(10,-100,0.5)")]
    [Arguments("RATE(10,1E15,800)")]
    public async Task A_rate_at_or_below_minus_one_is_a_number_error(string formula)
    {
        await Assert.That(XLWorkbook.EvaluateExpr(formula)).IsEqualTo(XLError.NumberInvalid);
    }

    [Test]
    public async Task A_rate_with_no_root_above_minus_one_is_a_number_error()
    {
        await Assert.That(XLWorkbook.EvaluateExpr("RATE(10,1E-10,800)")).IsEqualTo(XLError.NumberInvalid);
    }

    [Test]
    [Arguments("RATE(12,-100,1200)", 0d)]
    [Arguments("RATE(4,-250,1000)", 0d)]
    [Arguments("RATE(4,-250,1000,0,1)", 0d)]
    [Arguments("RATE(360,-1000,360000)", 0d)]
    [Arguments("RATE(10,-1000,10000,0,0,0.5)", 0d)]
    [Arguments("RATE(60,-1000,60000,0,0,0.01)", 0d)]
    [Arguments("RATE(12,-100,1199.9999)", 1.2820513584333892e-08)]
    [Arguments("RATE(12,-100,1200.0001)", -1.2820512050255435e-08)]
    [Arguments("RATE(360,-1000,359999)", 1.5389379147213583e-08)]
    public async Task A_rate_near_zero_is_solved(string formula, double root)
    {
        await Assert.That((double)XLWorkbook.EvaluateExpr(formula)).IsEqualTo(root).Within(1e-15);
    }

    [Test]
    [Arguments("RATE(10,0,800)", -0.999998742518659)]
    [Arguments("RATE(10,0,800,0,0,-0.5)", -0.9999987245009726)]
    [Arguments("RATE(10,0,800,0,0,0.5)", -0.9999987194570075)]
    public async Task A_multiple_root_at_minus_one_gives_the_rate_where_excel_iteration_stops(string formula, double excel)
    {
        await Assert.That((double)XLWorkbook.EvaluateExpr(formula)).IsEqualTo(excel).Within(1e-15);
    }

    [Test]
    public async Task A_typical_loan_rate_is_accurate_to_the_last_digits()
    {
        await Assert.That((double)XLWorkbook.EvaluateExpr("RATE(360,-1073.64,200000)")).IsEqualTo(0.004166644536345542).Within(1e-17);
    }

    private static readonly double IrrOfMinus100_50_70 = (50 + System.Math.Sqrt(30500)) / 200 - 1;

    [Test]
    [Arguments(1e6)]
    [Arguments(1)]
    [Arguments(1e-3)]
    public async Task Irr_is_accurate_at_any_cash_flow_scale(double scale)
    {
        var ws = CashFlows(out var wb, -100 * scale, 50 * scale, 70 * scale);
        using (wb)
            await Assert.That((double)ws.Evaluate("IRR(A1:A3)")).IsEqualTo(IrrOfMinus100_50_70).Within(1e-15);
    }

    [Test]
    [Arguments("5")]
    [Arguments("1E15")]
    public async Task Irr_finds_the_root_when_newton_from_the_guess_fails(string guess)
    {
        var ws = CashFlows(out var wb, -100, 50, 70);
        using (wb)
            await Assert.That((double)ws.Evaluate($"IRR(A1:A3,{guess})")).IsEqualTo(IrrOfMinus100_50_70).Within(1e-15);
    }

    [Test]
    [Arguments("-1")]
    [Arguments("-2")]
    [Arguments("1E16")]
    [Arguments("9E307")]
    public async Task An_irr_guess_outside_the_range_excel_accepts_is_a_value_error(string guess)
    {
        var ws = CashFlows(out var wb, -100, 50, 70);
        using (wb)
            await Assert.That(ws.Evaluate($"IRR(A1:A3,{guess})")).IsEqualTo(XLError.IncompatibleValue);
    }

    [Test]
    [Arguments("-0.999999")]
    [Arguments("9E15")]
    public async Task An_irr_guess_just_inside_the_range_excel_accepts_is_solved(string guess)
    {
        var ws = CashFlows(out var wb, -100, 50, 70);
        using (wb)
            await Assert.That((double)ws.Evaluate($"IRR(A1:A3,{guess})")).IsEqualTo(IrrOfMinus100_50_70).Within(1e-15);
    }

    [Test]
    public async Task Irr_of_all_zero_cash_flows_is_a_number_error()
    {
        using var wb = new XLWorkbook();
        await Assert.That(wb.AddWorksheet().Evaluate("IRR({0,0,0})")).IsEqualTo(XLError.NumberInvalid);
    }

    /// <summary>
    /// Measured in Excel. Its own results are off the exact root by up to 2e-12, hence the tolerance.
    /// </summary>
    [Test]
    [Arguments("IRR({-100,0,1})", -0.9)]
    [Arguments("IRR({-100,0,0,1})", -0.784556530996812)]
    [Arguments("IRR({-100,0,0,0,1})", -0.683772233983153)]
    [Arguments("IRR({-100,0,0,0,0,1})", -0.601892829446659)]
    [Arguments("IRR({-100,0,0,0,0,0,1})", -0.53584111663868)]
    [Arguments("IRR({-100,50,70},-0.9)", 0.123212459828647)]
    [Arguments("IRR({-100,50,70},-0.99)", 0.123212459828649)]
    [Arguments("IRR({-100,50,70},-0.999)", 0.123212459828649)]
    [Arguments("IRR({-100,50,70},-0.9999)", 0.123212459828427)]
    [Arguments("IRR({-100,50,70},-0.99999)", 0.123212459828641)]
    [Arguments("IRR({-100,50,70},-0.9999999)", 0.123212459828649)]
    [Arguments("IRR({-100,50,70},-0.99999999)", 0.123212459827061)]
    [Arguments("IRR({-100,50,70},-0.999999999)", 0.123212459828576)]
    [Arguments("IRR({-70000,12000,15000})", -0.443506941334328)]
    [Arguments("IRR({-100,1})", -0.99)]
    public async Task Irr_stays_above_a_rate_of_minus_one_hundred_percent(string formula, double excel)
    {
        using var wb = new XLWorkbook();
        await Assert.That((double)wb.AddWorksheet().Evaluate(formula)).IsEqualTo(excel).Within(1e-11);
    }

    [Test]
    [Arguments("IRR({-100,0,0,0,0,0,0,1})")]
    [Arguments("IRR({-100,0,0,0,0,0,0,0,1})")]
    [Arguments("IRR({-100,0,0,0,0,0,0,0,0,1})")]
    [Arguments("IRR({-100,0,0,0,0,0,0,0,0,0,0,1})")]
    [Arguments("IRR({-100,0,0,0,0,0,0,0,0,0,0,0,1})")]
    [Arguments("IRR({-100,0,0,0,0,0,0,0,0,0,0,0,0,1})")]
    [Arguments("IRR({-100,0,0,0,0,0,0,0,0,0,0,0,0,0,1})")]
    public async Task Irr_that_excel_iteration_does_not_reach_from_the_default_guess_is_a_number_error(string formula)
    {
        using var wb = new XLWorkbook();
        await Assert.That(wb.AddWorksheet().Evaluate(formula)).IsEqualTo(XLError.NumberInvalid);
    }

    [Test]
    public async Task Irr_that_excel_iteration_does_not_reach_is_a_number_error()
    {
        using var wb = new XLWorkbook();
        await Assert.That(wb.AddWorksheet().Evaluate("IRR({-100,0,0,0,0,0,0,0,0,0,1})")).IsEqualTo(XLError.NumberInvalid);
    }

    [Test]
    public async Task Rate_that_is_zero_at_every_rate_is_a_number_error()
    {
        using var wb = new XLWorkbook();
        await Assert.That(wb.AddWorksheet().Evaluate("RATE(0,-100,0)")).IsEqualTo(XLError.NumberInvalid);
    }

    [Test]
    [Arguments("-1")]
    [Arguments("-1.5")]
    public async Task A_rate_guess_at_or_below_minus_one_is_a_value_error(string guess)
    {
        using var wb = new XLWorkbook();
        await Assert.That(wb.AddWorksheet().Evaluate($"RATE(10,-100,1000,0,0,{guess})")).IsEqualTo(XLError.IncompatibleValue);
    }

    [Test]
    [Arguments("XIRR({-1E-12,2E-12},{0,365})")]
    [Arguments("XIRR({-1E-12,2E-12},{0,365},1E15)")] // Newton fails from this guess, so bisection solves it.
    public async Task Xirr_of_tiny_cash_flows_is_solved(string formula)
    {
        using var wb = new XLWorkbook();
        await Assert.That((double)wb.AddWorksheet().Evaluate(formula)).IsEqualTo(1d).Within(1e-9);
    }

    private static IXLWorksheet CashFlows(out XLWorkbook wb, params double[] flows)
    {
        wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        for (var i = 0; i < flows.Length; i++)
            ws.Cell(i + 1, 1).Value = flows[i];

        return ws;
    }
}
