using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>
/// A formula with a structured reference is calculated again when a change to a table changes the cells
/// the reference covers, and from then on it follows the cells it covers now (#1564).
/// </summary>
public class TableChangeTests
{
    /// <summary>
    /// Each way to change what <c>SUM(T[v])</c> is. A rename does not: the formula gets the new name, as in
    /// Excel (#1587). Nor does a remove: the formula gets the cells the table had (#1594). The table starts as <c>F1:G3</c> with the columns
    /// <c>v</c> (2, 3) and <c>w</c> (20, 30). Below it are 4 and 40, and 5 and 50.
    /// </summary>
    private static readonly Dictionary<string, (Action<IXLWorksheet> Change, XLCellValue Expected, string Edited)> Changes = new()
    {
        ["Resize"] = (sheet => sheet.Table("T").Resize(sheet.Range("F1:G5")!), 14, "F5"),
        ["Resize to fewer rows"] = (sheet => sheet.Table("T").Resize("F1:G2"), 2, "F2"),
        ["Rename"] = (sheet => sheet.Table("T").Name = "Other", 5, "F2"),
        ["Remove"] = (sheet => sheet.Tables.Remove("T"), 5, "F2"),
        ["Remove by index"] = (sheet => sheet.Tables.Remove(0), 5, "F2"),
        ["Delete the cells"] = (sheet => sheet.Table("T").Delete(XLShiftDeletedCells.ShiftCellsUp), XLError.CellReference, "F2"),
        ["Remove and create"] = (sheet =>
        {
            sheet.Tables.Remove("T");
            sheet.Range("F1:G4")!.CreateTable("T");
        }, 5, "F2"),
        ["Another table takes the name"] = (sheet =>
        {
            sheet.Table("T").Name = "Other";
            sheet.Cell("I1").InsertTable(new[] { new { v = 7 }, new { v = 8 } }, "New").Name = "T";
        }, 5, "F2"),
        ["Rename the column"] = (sheet => sheet.Table("T").Field("v").Name = "x", 5, "F2"),
        ["Set the header cell"] = (sheet => sheet.Cell("F1").Value = "x", 5, "F2"),
        ["Swap the headers"] = (sheet =>
        {
            sheet.Cell("G1").Value = "x";
            sheet.Cell("F1").Value = "w";
            sheet.Cell("G1").Value = "v";
        }, 5, "F2"),
        ["Set a header to a number"] = (sheet =>
        {
            sheet.Tables.Remove("T");
            sheet.Cell("G1").Value = 2026;
            sheet.Range("F1:G4")!.CreateTable("T");
        }, 5, "F2"),
        ["Hide the header row"] = (sheet => sheet.Table("T").ShowHeaderRow = false, 5, "F2"),
        ["Show the totals row"] = (sheet => sheet.Table("T").ShowTotalsRow = true, 5, "F3"),
    };

    public static IEnumerable<(string, bool)> ChangeCases() =>
        from change in Changes.Keys
        from hasTree in new[] { false, true }
        select (change, hasTree);

    [Test]
    [MethodDataSource(nameof(ChangeCases))]
    public async Task Formulas_follow_a_changed_table(string change, bool hasTree)
    {
        using var wb = CreateWorkbook();
        var sheet = wb.Worksheet("Data");
        var reader = wb.Worksheet("Sheet");
        sheet.Range("F1:G3")!.CreateTable("T");
        reader.Cell("B1").FormulaA1 = "SUM(T[v])";
        reader.Cell("C1").FormulaA1 = "B1+1";
        reader.Cell("D1").FormulaA1 = "Total+0";
        wb.DefinedNames.Add("Total", "SUM(T[v])");
        wb.RecalculateAllFormulas();
        await Assert.That(reader.Cell("C1").Value).IsEqualTo(6);
        if (hasTree)
            reader.Cell("A1").Value = 1;

        await Assert.That(wb.CalcEngine.HasDependencyTree).IsEqualTo(hasTree);

        var (action, expected, edited) = Changes[change];
        action(sheet);
        await AssertReaders(expected);

        // An edit of a cell the reference covers now.
        wb.RecalculateAllFormulas();
        var old = sheet.Cell(edited).GetDouble();
        sheet.Cell(edited).Value = old + 100;
        await AssertReaders(expected.IsError ? expected : expected.GetNumber() + 100);

        async Task AssertReaders(XLCellValue sum)
        {
            await Assert.That(reader.Cell("B1").Value).IsEqualTo(sum);
            await Assert.That(reader.Cell("C1").Value).IsEqualTo(sum.IsError ? sum : sum.GetNumber() + 1);
            await Assert.That(reader.Cell("D1").Value).IsEqualTo(sum);
        }
    }

    [Test]
    [Arguments("SUM(T[v])")]
    [Arguments("LET(q,T[v],SUM(q))")]
    public async Task A_formula_gets_its_value_when_a_missing_table_is_created(string formula)
    {
        using var wb = CreateWorkbook();
        var sheet = wb.Worksheet("Data");
        var reader = wb.Worksheet("Sheet");
        reader.Cell("B1").FormulaA1 = formula;
        await Assert.That(reader.Cell("B1").Value).IsEqualTo(XLError.CellReference);

        sheet.Range("F1:G3")!.CreateTable("T");
        await Assert.That(reader.Cell("B1").Value).IsEqualTo(5);

        sheet.Cell("F2").Value = 100;
        await Assert.That(reader.Cell("B1").Value).IsEqualTo(103);
    }

    /// <summary>A reference without a table name means the table around the formula, if there is one.</summary>
    [Test]
    public async Task A_formula_follows_the_table_it_is_in()
    {
        using var wb = CreateWorkbook();
        var sheet = wb.Worksheet("Data");
        sheet.Cell("H1").Value = "x";
        sheet.Cell("H2").FormulaA1 = "SUM([v])";
        sheet.Range("F1:G3")!.CreateTable("T");
        wb.RecalculateAllFormulas();
        await Assert.That(sheet.Cell("H2").Value).IsEqualTo(XLError.CellReference);

        sheet.Table("T").Resize("F1:H3");
        await Assert.That(sheet.Cell("H2").Value).IsEqualTo(5);

        sheet.Table("T").Resize("F1:H4");
        await Assert.That(sheet.Cell("H2").Value).IsEqualTo(9);

        sheet.Cell("F4").Value = 100;
        await Assert.That(sheet.Cell("H2").Value).IsEqualTo(105);

        sheet.Tables.Remove("T");
        await Assert.That(sheet.Cell("H2").FormulaA1).IsEqualTo("SUM(Data!$F$2:$F$4)");
        await Assert.That(sheet.Cell("H2").Value).IsEqualTo(105);
    }

    /// <summary>A copy joins its sheet before it has its totals row.</summary>
    [Test]
    public async Task Formulas_follow_a_table_copied_to_a_sheet()
    {
        using var wb = CreateWorkbook();
        var sheet = wb.Worksheet("Data");
        var table = sheet.Range("F1:G3")!.CreateTable("T");
        table.ShowTotalsRow = true;
        table.Field("v").TotalsRowFunction = XLTotalsRowFunction.Sum;
        using var target = new XLWorkbook();
        var reader = target.AddWorksheet("Sheet");
        var copies = target.AddWorksheet("Copies");
        reader.Cell("B1").FormulaA1 = "SUM(T[v])";
        reader.Cell("C1").FormulaA1 = "T[[#Totals],[v]]";
        target.RecalculateAllFormulas();

        table.CopyTo(copies);

        await Assert.That(reader.Cell("B1").Value).IsEqualTo(5);
        await Assert.That(reader.Cell("C1").Value).IsEqualTo(5);
    }

    /// <summary>The formulas of a loaded file are clean, with the values the file has.</summary>
    [Test]
    public async Task Formulas_of_a_loaded_workbook_follow_a_changed_table()
    {
        using var stream = new MemoryStream();
        using (var saved = CreateWorkbook())
        {
            saved.Worksheet("Data").Range("F1:G3")!.CreateTable("T");
            saved.Worksheet("Sheet").Cell("B1").FormulaA1 = "SUM(T[v])";
            saved.SaveAs(stream, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        }

        stream.Position = 0;
        using var wb = new XLWorkbook(stream);
        var cell = wb.Worksheet("Sheet").Cell("B1");
        await Assert.That(cell.NeedsRecalculation).IsFalse();

        wb.Table("T").Resize("F1:G5");
        await Assert.That(cell.Value).IsEqualTo(14);
    }

    /// <summary>
    /// A save keeps the cells of a sheet whose formulas are clean (#720), so a table that no formula uses,
    /// one that is not on a sheet, and a change that changes nothing leave every formula clean.
    /// </summary>
    [Test]
    public async Task Formulas_that_do_not_use_the_table_stay_clean()
    {
        using var wb = CreateWorkbook();
        var sheet = wb.Worksheet("Data");
        var reader = wb.Worksheet("Sheet");
        var table = sheet.Range("F1:G3")!.CreateTable("T");
        reader.Cell("B1").FormulaA1 = "SUM(T[v])";
        reader.Cell("C1").FormulaA1 = "SUM(Data!F1:G9)";
        wb.RecalculateAllFormulas();

        sheet.Cell("I1").Value = "v";
        sheet.Range("I1:I3")!.CreateTable("Unused").Resize("I1:I4");
        sheet.Table("Unused").Name = "Unused2";
        sheet.Tables.Remove("Unused2");
        sheet.Range("I1:J3")!.AsTable("Free").Resize("I1:J4");
        table.Name = "t";
        table.Field("v").Name = "v";
        await Assert.That(reader.Cell("B1").NeedsRecalculation).IsFalse();

        table.Resize("F1:G5");
        await Assert.That(reader.Cell("B1").NeedsRecalculation).IsTrue();
        await Assert.That(reader.Cell("C1").NeedsRecalculation).IsFalse();
    }

    /// <summary>
    /// Two equal headers are refused when a formula reads the table, not when the table is created.
    /// </summary>
    [Test]
    public async Task A_table_with_the_same_header_twice_can_be_created()
    {
        using var wb = CreateWorkbook();
        var sheet = wb.Worksheet("Data");
        var reader = wb.Worksheet("Sheet");
        reader.Cell("B1").FormulaA1 = "SUM(T[v])";
        wb.RecalculateAllFormulas();
        reader.Cell("A1").Value = 1;
        sheet.Cell("G1").Value = "v";

        sheet.Range("F1:G3")!.CreateTable("T");
        sheet.Tables.Remove("T");

        // The first of the two columns.
        await Assert.That(reader.Cell("B1").Value).IsEqualTo(5);
    }

    [Test]
    public async Task A_formula_of_a_table_that_went_with_its_cells_is_an_error()
    {
        using var wb = CreateWorkbook();
        var sheet = wb.Worksheet("Data");
        var reader = wb.Worksheet("Sheet");
        var table = sheet.Range("F1:G3")!.CreateTable("T");
        table.Delete(XLShiftDeletedCells.ShiftCellsUp);
        reader.Cell("B1").FormulaA1 = "1+1";
        await Assert.That(reader.Cell("B1").Value).IsEqualTo(2);

        reader.Cell("C1").FormulaA1 = "SUM(T[v])";
        await Assert.That(reader.Cell("C1").Value).IsEqualTo(XLError.CellReference);
    }

    /// <summary>
    /// Tables, cells and formulas change at random, with reads between. Each formula must read as it does
    /// when every formula is calculated again.
    /// </summary>
    [Test]
    [Arguments(1)]
    [Arguments(2)]
    [Arguments(3)]
    [Arguments(4)]
    public async Task Values_agree_with_a_full_calculation_after_random_changes(int seed)
    {
        string[] names = ["T", "U"];
        string[] formulas =
        [
            "SUM(T[v])", "SUM(U[w])", "SUM(T[[#All],[w]])+E1", "ROWS(U[])", "COUNTA(T[#Headers])", "E1+1", "SUM(E1:E4)",
            "SUM(T[v],U[v])", "SUM(Data!F1:G9)",
        ];
        var random = new Random(seed);
        using var wb = CreateWorkbook();
        var data = wb.Worksheet("Data");
        var sheet = wb.Worksheet("Sheet");

        for (var step = 0; step < 400; step++)
        {
            var name = names[random.Next(names.Length)];
            var isDefined = data.Tables.Contains(name);
            // T is in the columns F and G, and U in I and J.
            var area = $"{(name == "T" ? "F1:G" : "I1:J")}{random.Next(3, 9)}";
            switch (random.Next(9))
            {
                case 0 when !isDefined:
                    data.Range(area)!.CreateTable(name);
                    break;
                case 1 when isDefined:
                    data.Tables.Remove(name);
                    break;
                case 2 or 3 when isDefined:
                    data.Table(name).Resize(area);
                    break;
                case 4 when isDefined:
                    var fields = data.Table(name).Fields.ToList();
                    var (first, second) = (fields[0].Name, fields[1].Name);
                    fields[0].Name = "x";
                    fields[1].Name = first;
                    fields[0].Name = second;
                    break;
                case 5 or 6:
                    data.Cell(random.Next(2, 9), random.Next(2) == 0 ? random.Next(6, 8) : random.Next(9, 11)).Value = random.Next(100);
                    break;
                case 7:
                    // Column F reads column E, and a formula in E reads only a table.
                    var formula = formulas[random.Next(formulas.Length)];
                    var column = formula.Contains('E', StringComparison.Ordinal) ? 6 : 5;
                    sheet.Cell(random.Next(1, 5), column).FormulaA1 = formula;
                    break;
                case 8:
                    _ = sheet.Cell(random.Next(1, 5), random.Next(5, 7)).Value;
                    break;
            }

            if (step % 10 != 0)
                continue;

            var cells = sheet.CellsUsed().Where(cell => cell.HasFormula).ToList();
            var values = cells.Select(cell => cell.Value).ToList();
            cells.ForEach(cell => cell.InvalidateFormula());
            wb.RecalculateAllFormulas();
            for (var i = 0; i < cells.Count; i++)
            {
                await Assert.That(values[i]).IsEqualTo(cells[i].Value)
                    .Because($"{cells[i].Address} holds {cells[i].FormulaA1} at step {step}");
            }
        }
    }

    private static XLWorkbook CreateWorkbook()
    {
        var wb = new XLWorkbook();
        wb.AddWorksheet("Sheet");
        var data = wb.AddWorksheet("Data");
        foreach (var column in new[] { 6, 9 })
        {
            data.Cell(1, column).Value = "v";
            data.Cell(1, column + 1).Value = "w";
            for (var row = 2; row <= 5; row++)
            {
                data.Cell(row, column).Value = row;
                data.Cell(row, column + 1).Value = row * 10;
            }
        }

        return wb;
    }
}
