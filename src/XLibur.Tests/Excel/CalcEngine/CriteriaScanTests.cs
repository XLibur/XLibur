using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>
/// The criteria functions (<c>SUMIFS</c>, <c>COUNTIFS</c>, <c>AVERAGEIFS</c>, <c>MAXIFS</c>,
/// <c>MINIFS</c>, <c>SUMIF</c>, <c>COUNTIF</c>, <c>AVERAGEIF</c>) scan their criteria ranges cell by
/// cell (#1484). These pin the cells a scan must see.
/// </summary>
public class CriteriaScanTests
{
    private const double Tolerance = 1e-9;

    private static readonly string[] Formulas =
    [
        "SUMIFS(Data!B1:B6, Data!A1:A6, \"x\")",
        "COUNTIFS(Data!A1:A6, \"x\")",
        "AVERAGEIFS(Data!B1:B6, Data!A1:A6, \"x\", Data!B1:B6, \">1\")",
        "MAXIFS(Data!B1:B6, Data!A1:A6, \"y\")",
        "MINIFS(Data!B1:B6, Data!A1:A6, \"x\")",
        "SUMIF(Data!A1:A6, \"x\", Data!B1:B6)",
        "COUNTIF(Data!A1:A6, \"y\")",
        "AVERAGEIF(Data!A1:A6, \"y\", Data!B1:B6)",
    ];

    [Test]
    public async Task Criteria_range_values_changed_between_recalculations_are_read_again()
    {
        using var wb = new XLWorkbook();
        var data = wb.AddWorksheet("Data");
        string[] categories = ["x", "y", "x", "", "y", "x"];
        for (var i = 0; i < categories.Length; i++)
        {
            data.Cell(i + 1, 1).Value = categories[i];
            data.Cell(i + 1, 2).Value = i + 1;
        }

        data.Cell("E1").Value = 1;
        data.Cell("A4").FormulaA1 = "IF(E1>0,\"x\",\"y\")";

        var summary = wb.AddWorksheet("Summary");
        for (var i = 0; i < Formulas.Length; i++)
            summary.Cell(i + 1, 1).FormulaA1 = Formulas[i];

        wb.RecalculateAllFormulas();
        await AssertResults(summary, [14, 4, 13d / 3, 5, 1, 14, 2, 3.5]);

        // A plain value, a formula's result and an amount all change before the next recalculation.
        data.Cell("E1").Value = 0;
        data.Cell("B1").Value = 10;
        data.Cell("A6").Value = "y";

        wb.RecalculateAllFormulas();
        await AssertResults(summary, [13, 2, 6.5, 6, 3, 13, 4, 4.25]);
    }

    private static async Task AssertResults(IXLWorksheet summary, double[] expected)
    {
        for (var i = 0; i < expected.Length; i++)
        {
            var cell = summary.Cell(i + 1, 1);
            await Assert.That(cell.CachedValue.GetNumber()).IsEqualTo(expected[i]).Within(Tolerance);
        }
    }

    [Test]
    public async Task Whole_column_criteria_ranges_on_another_sheet_see_a_cell_far_below_the_data()
    {
        using var wb = new XLWorkbook();
        var data = wb.AddWorksheet("Data");
        foreach (var row in new[] { 1, 2, 50_000 })
        {
            data.Cell(row, 1).Value = "x";
            data.Cell(row, 2).Value = row;
        }

        var ws = wb.AddWorksheet("Summary");
        ws.Cell("A1").FormulaA1 = "SUMIFS(Data!B:B, Data!A:A, \"x\")";
        ws.Cell("A2").FormulaA1 = "COUNTIFS(Data!A:A, \"x\", Data!B:B, \">1\")";
        ws.Cell("A3").FormulaA1 = "MAXIFS(Data!B:B, Data!A:A, \"x\")";

        await Assert.That(ws.Cell("A1").Value).IsEqualTo(50_003);
        await Assert.That(ws.Cell("A2").Value).IsEqualTo(2);
        await Assert.That(ws.Cell("A3").Value).IsEqualTo(50_000);
    }

    [Test]
    [Arguments("COUNTIFS(A1:A40, \"\", B1:B40, \">0\")", 16)]
    [Arguments("COUNTIFS(A1:A40, \"=\", B1:B40, \"<>\")", 8)]
    [Arguments("COUNTIFS(B1:B40, \">0\", A1:A40, \"<>x\")", 24)]
    [Arguments("SUMIFS(B1:B40, A1:A40, \"<>x\", A1:A40, \"<>y\")", 320)]
    [Arguments("COUNTIF(A1:A40, \"\")", 20)]
    [Arguments("COUNTIF(A1:A40, \"<>\")", 30)]
    [Arguments("SUMIF(A1:A40, \"<>y\", B1:B40)", 480)]
    public async Task Criteria_that_match_blank_cells_see_the_empty_cells(string formula, double expected)
    {
        // Row i: A is empty when i % 4 == 0, "x" when 1, empty text when 2 and "y" when 3.
        // B is i, except that it is empty when i % 5 == 0.
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        for (var i = 1; i <= 40; i++)
        {
            switch (i % 4)
            {
                case 1: ws.Cell(i, 1).Value = "x"; break;
                case 2: ws.Cell(i, 1).Value = ""; break;
                case 3: ws.Cell(i, 1).Value = "y"; break;
            }

            if (i % 5 != 0)
                ws.Cell(i, 2).Value = i;
        }

        await Assert.That((double)ws.Evaluate(formula)).IsEqualTo(expected);
    }

    [Test]
    [Arguments("SUM(B1:B300)", 2315)]
    [Arguments("SUMIFS(B1:B300, A1:A300, \"x\")", 2315)]
    [Arguments("COUNTIF(A1:A300, \"x\")", 33)]
    [Arguments("COUNTIFS(A1:A300, \"x\", B1:B300, \">=150\")", 12)]
    [Arguments("SUM(D1:BC3)", 1155)]
    [Arguments("COUNTIF(D1:BC3, \">0\")", 8)]
    public async Task Used_cells_after_a_long_run_of_empty_cells_are_read(string formula, double expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();

        // Column runs: rows 1-20, 100, 150-160 and 300.
        for (var row = 1; row <= 300; row++)
        {
            if (row <= 20 || row == 100 || row is >= 150 and <= 160 || row == 300)
            {
                ws.Cell(row, 1).Value = "x";
                ws.Cell(row, 2).Value = row;
            }
        }

        // A wide area D1:BC3 with gaps inside a row and across rows.
        for (var column = 4; column <= 8; column++)
            ws.Cell(1, column).Value = column - 3;

        ws.Cell(1, 43).Value = 40;
        ws.Cell(2, 6).Value = 100;
        ws.Cell(3, 29).Value = 1000;

        await Assert.That((double)ws.Evaluate(formula)).IsEqualTo(expected);
    }

    private static XLWorkbook CreateSpillWorkbook(out IXLWorksheet ws)
    {
        var wb = new XLWorkbook();
        ws = wb.AddWorksheet();
        string[] categories = ["no", "x", "x", "x", "x"];
        for (var i = 0; i < categories.Length; i++)
            ws.Cell(i + 1, 1).Value = categories[i];

        // B1 spills 1 to 5 into B1:B5. It has never been calculated, so its footprint is unknown.
        ws.Cell("B1").SetDynamicFormulaA1("SEQUENCE(5)");
        ws.Cell("C1").FormulaA1 = "COUNTIFS(A1:A5, \"x\", B1:B5, \">2\")";
        ws.Cell("C2").FormulaA1 = "SUMIFS(B1:B5, A1:A5, \"x\", B1:B5, \">0\")";
        return wb;
    }

    [Test]
    public async Task A_dirty_spill_in_a_criteria_range_is_seen_on_demand()
    {
        using var wb = CreateSpillWorkbook(out var ws);

        await Assert.That(ws.Cell("C1").Value).IsEqualTo(3);
        await Assert.That(ws.Cell("C2").Value).IsEqualTo(14);
    }

    [Test]
    public async Task A_dirty_spill_in_a_criteria_range_is_seen_by_a_recalculation()
    {
        using var wb = CreateSpillWorkbook(out var ws);

        wb.RecalculateAllFormulas();

        await Assert.That(ws.Cell("C1").CachedValue).IsEqualTo(3);
        await Assert.That(ws.Cell("C2").CachedValue).IsEqualTo(14);
    }

    [Test]
    public async Task A_dirty_spill_in_a_criteria_range_is_seen_by_evaluate()
    {
        using var wb = CreateSpillWorkbook(out var ws);

        await Assert.That(ws.Evaluate("COUNTIFS(A1:A5, \"x\", B1:B5, \">2\")")).IsEqualTo(3);
        await Assert.That(ws.Evaluate("SUMIFS(B1:B5, A1:A5, \"x\", B1:B5, \">0\")")).IsEqualTo(14);
    }
}
