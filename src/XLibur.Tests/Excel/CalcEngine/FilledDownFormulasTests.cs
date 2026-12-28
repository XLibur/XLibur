using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Threading.Tasks;
using XLibur.Excel;
using XLibur.Excel.CalcEngine;
using XLibur.Excel.Coordinates;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>
/// A formula filled down, stored in full in each cell, is parsed once for all its cells (#1558). Each
/// cell must get what its own A1 text gives.
/// </summary>
public class FilledDownFormulasTests
{
    private const int FirstRow = 3;
    private const int LastRow = 8;

    /// <summary>Formulas that share one tree. <c>{0}</c> is the row, and the others are rows near it.</summary>
    public static IEnumerable<string> Shared()
    {
        yield return "A{0}*B{0}";
        yield return "SUM(A{1}:B{2})";
        yield return "SUM(B{2}:A{1})";
        yield return "SUM(A$1:A{0})+$B$1";
        yield return "SUM(A:A)+A{0}";
        yield return "SUM({0}:{0} A:B)";
        yield return "SUM(A{0}:B{0},(A{1},B{2}))";
        yield return "INDEX(A{0}:B{0},1,2)";
        yield return "Data!A{0}*2+!A{0}";
        yield return "SUM(Data:Other!A{0})";
        yield return "'Data'!B{0}&\"A1\"";
        yield return "IF(A{0}>10,\"high\",\"low\")";
        yield return "A{0}*Rate";
        yield return "OFFSET(A{0},1,1)";
        yield return "ROW()+COLUMN()+ROW(A{0})";
        yield return "IFERROR(A{0}/0,#REF!)";
        yield return "A{0}+#REF!";
        yield return "LET(r,2,r*A{0})";
        yield return "LET(rc,2,rc*A{0})";
    }

    [Test]
    [MethodDataSource(nameof(Shared))]
    public async Task Each_cell_evaluates_as_its_own_A1_text_does(string format)
    {
        using var wb = Fill(format);
        var sheet = (XLWorksheet)wb.Worksheet("Sheet1");

        await AssertValuesOfOwnText(wb, sheet, FirstRow, LastRow);
        foreach (var cell in Cells(sheet, FirstRow + 2, LastRow))
            await Assert.That(cell.Formula!.TryGetShared(cell.SheetPoint, out _)).IsTrue();
    }

    [Test]
    [MethodDataSource(nameof(Shared))]
    public async Task Each_cell_gets_the_precedents_of_its_own_A1_text(string format)
    {
        using var wb = Fill(format);
        var tree = DependencyTree.CreateFrom(wb);

        await AssertPrecedentsOfOwnText(wb, tree, FirstRow, LastRow);
    }

    /// <summary>
    /// A row inserted in the middle of the cells gives each of them new text, or moves it. The formulas
    /// above and below the row no longer all have the same offsets.
    /// </summary>
    [Test]
    [MethodDataSource(nameof(Shared))]
    public async Task Each_cell_reads_its_new_text_after_a_row_insert_and_a_delete(string format)
    {
        using var wb = Fill(format);
        var sheet = (XLWorksheet)wb.Worksheet("Sheet1");
        wb.RecalculateAllFormulas();

        sheet.Row(FirstRow + 2).InsertRowsAbove(1);
        await AssertValuesOfOwnText(wb, sheet, FirstRow, LastRow + 1);
        await AssertPrecedentsOfOwnText(wb, DependencyTree.CreateFrom(wb), FirstRow, LastRow + 1);

        sheet.Row(FirstRow + 1).Delete();
        await AssertValuesOfOwnText(wb, sheet, FirstRow, LastRow);
        await AssertPrecedentsOfOwnText(wb, DependencyTree.CreateFrom(wb), FirstRow, LastRow);
    }

    [Test]
    public async Task All_cells_after_the_second_evaluate_one_tree()
    {
        using var wb = Fill("A{0}*B{0}");
        wb.RecalculateAllFormulas();

        var cells = Cells(wb.Worksheet("Sheet1"), FirstRow, LastRow).ToList();
        await Assert.That(cells.Take(2).All(c => c.Formula!.HasAst)).IsTrue();

        var trees = cells.Skip(2).Select(c => c.Formula!.GetAst(wb.CalcEngine, c.SheetPoint)).Distinct();
        await Assert.That(trees).HasSingleItem();
        await Assert.That(cells.Skip(2).Any(c => c.Formula!.HasAst)).IsFalse();
    }

    /// <summary>The cells of a loaded shared formula find each other again after their text changed.</summary>
    [Test]
    public async Task Cells_share_a_tree_again_after_a_row_insert()
    {
        using var wb = Fill("A{0}*B{0}");
        wb.RecalculateAllFormulas();

        wb.Worksheet("Sheet1").Row(1).InsertRowsAbove(1);
        wb.RecalculateAllFormulas();

        var trees = Cells(wb.Worksheet("Sheet1"), FirstRow + 3, LastRow + 1)
            .Select(c => c.Formula!.GetAst(wb.CalcEngine, c.SheetPoint)).Distinct();
        await Assert.That(trees).HasSingleItem();
    }

    /// <summary>The third cell, in row 4, does not hold the formula of the two cells above it.</summary>
    [Test]
    [Arguments("A{0}*2", "A3*2")]
    [Arguments("A{0}*2", "$A4*2")]
    [Arguments("A{0}*2", "A$4*2")]
    [Arguments("A{0}*2", "A4*3")]
    [Arguments("A{0}*2", "B4*2")]
    [Arguments("SUM(A{0}:B{0})", "SUM(A4,B4)")]
    [Arguments("\"A4\"&A{0}", "\"A5\"&A4")]
    [Arguments("Data!A{0}", "Other!A4")]
    [Arguments("!A{0}", "!A3")]
    [Arguments("[@Value]*2+A{0}", "[@Value]*3+A4")]
    public async Task Formulas_that_differ_do_not_share(string format, string third)
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet("Sheet1");
        wb.AddWorksheet("Data");
        wb.AddWorksheet("Other");
        sheet.Cell("E2").FormulaA1 = string.Format(format, 2);
        sheet.Cell("E3").FormulaA1 = string.Format(format, 3);
        sheet.Cell("E4").FormulaA1 = third;
        sheet.Cell("E5").FormulaA1 = string.Format(format, 5);
        foreach (var cell in sheet.Range("E2:E5").Cells())
        {
            var formula = ((XLCell)cell).Formula!;
            formula.TryShare(wb.CalcEngine, ((XLCell)cell).SheetPoint, out _);
        }

        await Assert.That(((XLCell)sheet.Cell("E4")).Formula!.TryGetShared(new Point(4, 5), out _)).IsFalse();
        await Assert.That(((XLCell)sheet.Cell("E5")).Formula!.TryGetShared(new Point(5, 5), out _)).IsTrue();
    }

    /// <summary>
    /// Formulas that no other cell holds stop being looked up for a while. The cells of a formula filled
    /// down after them find each other all the same.
    /// </summary>
    [Test]
    public async Task Cells_share_a_tree_after_many_formulas_that_do_not()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet("Sheet1");
        for (var row = 1; row <= 10_000; row++)
            _ = wb.CalcEngine.FilledDown.TryFind($"A{row}*{row}", new Point(row, 2), out _);

        var found = 0;
        for (var row = 1; row <= 20_000; row++)
        {
            if (wb.CalcEngine.FilledDown.TryFind($"A{row}*2", new Point(row, 2), out _))
                found++;
        }

        await Assert.That(found).IsGreaterThan(5_000);
    }

    /// <summary>Cells are read row by row, so each formula has to outlast one row of the others.</summary>
    [Test]
    public async Task Formulas_filled_down_side_by_side_share()
    {
        using var wb = new XLWorkbook();
        var found = 0;
        for (var row = 1; row <= 102; row++)
        {
            for (var column = 2; column <= 51; column++)
            {
                if (wb.CalcEngine.FilledDown.TryFind($"$A{row}*{column}", new Point(row, column), out _))
                    found++;
            }
        }

        // The hash of a text differs in each process, so some formulas can still be unlucky.
        await Assert.That(found).IsGreaterThan(50 * 100 * 3 / 4);
    }

    /// <summary>
    /// <c>LOG10(100)</c> is the function, and <c>LOG11(100)</c>, the same offsets one row down, calls a
    /// cell.
    /// </summary>
    [Test]
    public async Task A_cell_called_as_a_function_does_not_share_with_LOG10()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet("Sheet1");
        for (var row = 9; row <= 12; row++)
            sheet.Cell(row, 1).FormulaA1 = $"LOG{row}(100)";

        await Assert.That(sheet.Cell("A9").Value).IsEqualTo(XLError.CellReference);
        await Assert.That(sheet.Cell("A10").Value).IsEqualTo(2);
        await Assert.That(sheet.Cell("A11").Value).IsEqualTo(XLError.CellReference);
        await Assert.That(sheet.Cell("A12").Value).IsEqualTo(XLError.CellReference);
    }

    /// <summary>Each cell of an array formula reads the tree of the array, and it has no group.</summary>
    [Test]
    public async Task An_array_formula_does_not_share()
    {
        using var wb = Fill("SUM(A{0}*B{0})");
        var sheet = wb.Worksheet("Sheet1");
        sheet.Range("E3:E3").FormulaArrayA1 = "SUM(A3*B3)";
        sheet.Range("E4:E4").FormulaArrayA1 = "SUM(A4*B4)";
        wb.RecalculateAllFormulas();

        var formula = ((XLCell)sheet.Cell("E4")).Formula!;
        await Assert.That(formula.TryGetShared(new Point(4, 5), out _)).IsFalse();
        await Assert.That(sheet.Cell("E4").Value).IsEqualTo(sheet.Cell("C4").Value);
    }

    /// <summary>ADR 0003: a save writes back the shared formulas of the file, and makes no new ones.</summary>
    [Test]
    public async Task A_save_writes_each_formula_in_full()
    {
        using var wb = Fill("A{0}*B{0}");
        wb.RecalculateAllFormulas();

        using var package = new MemoryStream();
        wb.SaveAs(package);

        using var zip = new ZipArchive(package, ZipArchiveMode.Read);
        using var reader = new StreamReader(zip.GetEntry("xl/worksheets/sheet1.xml")!.Open());
        var xml = await reader.ReadToEndAsync();
        await Assert.That(xml).Contains($"A{LastRow}*B{LastRow}");
        await Assert.That(xml).DoesNotContain("t=\"shared\"");
    }

    private static XLWorkbook Fill(string format)
    {
        var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet("Sheet1");
        var data = wb.AddWorksheet("Data");
        var other = wb.AddWorksheet("Other");
        wb.DefinedNames.Add("Rate", "Data!$A$1");
        for (var row = 1; row <= LastRow + 3; row++)
        {
            sheet.Cell(row, 1).Value = row * 3;
            sheet.Cell(row, 2).Value = row * 5 + 1;
            data.Cell(row, 1).Value = row * 7;
            data.Cell(row, 2).Value = row * 11;
            other.Cell(row, 1).Value = row * 13;
        }

        for (var row = FirstRow; row <= LastRow; row++)
            sheet.Cell(row, 3).FormulaA1 = string.Format(format, row, row - 1, row + 1);

        return wb;
    }

    private static IEnumerable<XLCell> Cells(IXLWorksheet sheet, int firstRow, int lastRow)
        => Enumerable.Range(firstRow, lastRow - firstRow + 1)
            .Select(row => (XLCell)sheet.Cell(row, 3))
            .Where(cell => cell.HasFormula);

    private static async Task AssertValuesOfOwnText(XLWorkbook wb, XLWorksheet sheet, int firstRow, int lastRow)
    {
        var cells = Cells(sheet, firstRow, lastRow).ToList();
        var values = cells.Select(cell => cell.Value).ToList();
        for (var i = 0; i < cells.Count; i++)
        {
            var ownText = wb.CalcEngine.EvaluateFormula(cells[i].FormulaA1, wb, sheet, cells[i].SheetPoint).ToCellValue();
            await Assert.That(values[i]).IsEqualTo(ownText).Because($"{cells[i].Address} holds {cells[i].FormulaA1}");
        }
    }

    private static async Task AssertPrecedentsOfOwnText(XLWorkbook wb, DependencyTree tree, int firstRow, int lastRow)
    {
        foreach (var cell in Cells(wb.Worksheet("Sheet1"), firstRow, lastRow))
        {
            // A new formula has no group and no tree, so its precedents come from the text.
            var formula = XLCellFormula.NormalA1(cell.FormulaA1);
            var area = new SheetArea("Sheet1", new Area(cell.SheetPoint, cell.SheetPoint));
            await Assert.That(tree.GetKeptPrecedents(cell.Formula!))
                .IsEquivalentTo(tree.GetPrecedents(area, formula, wb).Areas)
                .Because($"{cell.Address} holds {cell.FormulaA1}");
        }
    }
}
