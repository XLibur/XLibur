using System;
using System.Collections.Generic;
using System.IO;
using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>
/// The formulas that read the cells of a new array formula are calculated again, as they are when a
/// cell gets a value or a formula (#1563).
/// </summary>
public class ArrayFormulaChangeTests
{
    /// <summary>What <c>E1:E3</c> holds before the array formula <c>{4;5;6}</c> takes its place.</summary>
    private static readonly Dictionary<string, Action<IXLRange>> Before = new()
    {
        ["nothing"] = _ => { },
        ["values"] = range => range.Value = 1,
        ["formulas"] = range => range.FormulaA1 = "1+0",
        ["an array formula"] = range => range.FormulaArrayA1 = "{1;2;3}",
        ["a smaller array formula"] = range => range.Worksheet.Range("E1:E2")!.FormulaArrayA1 = "{1;2}",
        ["a spilled formula"] = range => range.FirstCell()!.SetDynamicFormulaA1("{1;2;3}"),
    };

    public static IEnumerable<string> BeforeNames() => Before.Keys;

    [Test]
    [MethodDataSource(nameof(BeforeNames))]
    public async Task Formulas_follow_an_array_formula_set_over(string before)
    {
        using var wb = new XLWorkbook();
        var sheet = CreateReaders(wb);
        Before[before](sheet.Range("E1:E3")!);
        wb.RecalculateAllFormulas();

        sheet.Range("E1:E3")!.FormulaArrayA1 = "{4;5;6}";

        await AssertReaders(wb, sum: 15, last: 6);
    }

    /// <summary>An edit has built the dependency tree, which the array formula is added to.</summary>
    [Test]
    public async Task Formulas_follow_an_array_formula_set_after_an_edit()
    {
        using var wb = new XLWorkbook();
        var sheet = CreateReaders(wb);
        wb.RecalculateAllFormulas();
        sheet.Cell("A1").Value = 2;
        await Assert.That(wb.CalcEngine.HasDependencyTree).IsTrue();

        sheet.Range("E1:E3")!.FormulaArrayA1 = "A1*{1;2;3}";
        await AssertReaders(wb, sum: 12, last: 6);

        sheet.Cell("A1").Value = 10;
        await AssertReaders(wb, sum: 60, last: 30);
    }

    /// <summary>The steps of the issue.</summary>
    [Test]
    public async Task Formulas_follow_an_array_formula_in_one_cell()
    {
        using var wb = new XLWorkbook();
        var sheet = CreateReaders(wb);
        wb.RecalculateAllFormulas();

        sheet.Range("E3:E3")!.FormulaArrayA1 = "2+3";

        await AssertReaders(wb, sum: 5, last: 5);
    }

    /// <summary>The formulas of a loaded file are clean, with the values the file has.</summary>
    [Test]
    public async Task Formulas_of_a_loaded_workbook_follow_a_new_array_formula()
    {
        using var stream = new MemoryStream();
        using (var saved = new XLWorkbook())
        {
            CreateReaders(saved);
            saved.SaveAs(stream, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        }

        stream.Position = 0;
        using var wb = new XLWorkbook(stream);
        var sheet = wb.Worksheet("Sheet");
        await Assert.That(sheet.Cell("G1").NeedsRecalculation).IsFalse();

        sheet.Range("E1:E3")!.FormulaArrayA1 = "{4;5;6}";

        await AssertReaders(wb, sum: 15, last: 6);
    }

    /// <summary>A save keeps the cells of a sheet whose formulas are clean (#720).</summary>
    [Test]
    public async Task Formulas_that_read_other_cells_stay_clean()
    {
        using var wb = new XLWorkbook();
        var sheet = CreateReaders(wb);
        sheet.Cell("H1").FormulaA1 = "E4+D1";
        wb.RecalculateAllFormulas();

        sheet.Range("E1:E3")!.FormulaArrayA1 = "{4;5;6}";

        await Assert.That(sheet.Cell("H1").NeedsRecalculation).IsFalse();
    }

    /// <summary>
    /// <c>G1</c> reads the whole range, <c>G2</c> reads it through <c>G1</c>, and <c>Other!A1</c> reads
    /// its last cell, which does not hold the text of the formula.
    /// </summary>
    private static IXLWorksheet CreateReaders(XLWorkbook wb)
    {
        var sheet = wb.AddWorksheet("Sheet");
        sheet.Cell("G1").FormulaA1 = "SUM(E1:E3)";
        sheet.Cell("G2").FormulaA1 = "G1+1";
        wb.AddWorksheet("Other").Cell("A1").FormulaA1 = "Sheet!E3*2";
        return sheet;
    }

    private static async Task AssertReaders(XLWorkbook wb, double sum, double last)
    {
        await Assert.That(wb.Worksheet("Other").Cell("A1").Value).IsEqualTo(last * 2);
        await Assert.That(wb.Worksheet("Sheet").Cell("G2").Value).IsEqualTo(sum + 1);
        await Assert.That(wb.Worksheet("Sheet").Cell("G1").Value).IsEqualTo(sum);
    }
}
