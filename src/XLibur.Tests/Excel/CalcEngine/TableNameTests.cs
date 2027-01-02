using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>
/// The name of a table typed without brackets, as in <c>SUM(Tab)</c>, means the data rows of the table
/// (#1595). It is stored as <c>SUM(Tab[])</c>, as Excel does: in a file, Excel reads <c>SUM(Tab)</c> as
/// <c>#NAME?</c>, and refuses a defined name that refers to <c>Tab</c>. The expected values are those of
/// Excel 16.
/// </summary>
public class TableNameTests
{
    /// <summary>A table <c>Tab</c> with a totals row on <c>Sheet</c>, and an empty sheet <c>Other</c>.</summary>
    private static XLWorkbook CreateWorkbook()
    {
        var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet("Sheet");
        sheet.Cell("B3").InsertData(new object[] { new object[] { "a", "b" }, new object[] { 1, 10 }, new object[] { 2, 20 }, new object[] { 3, 30 } });
        sheet.Range("B3:C6")!.CreateTable("Tab").ShowTotalsRow = true;
        sheet.Cell("B7").Value = 1000;
        wb.AddWorksheet("Other");
        wb.DefinedNames.Add("Nm", "Tab");
        return wb;
    }

    [Test]
    [Arguments("SUM(Tab)", 66)]
    [Arguments("SUM(tab)", 66)]
    [Arguments("ROWS(Tab)", 3)]
    [Arguments("COLUMNS(Tab)", 2)]
    [Arguments("COUNTA(Tab)", 6)]
    [Arguments("AREAS(Tab)", 1)]
    [Arguments("INDEX(Tab,2,2)", 20)]
    [Arguments("SUM(Tab Tab[b])", 60)]
    [Arguments("SUM((Tab,Tab[b]))", 126)]
    [Arguments("SUM(INDEX(Tab,1,2):Tab[b])", 60)]
    [Arguments("SUMIF(Tab,\">10\")", 50)]
    [Arguments("VLOOKUP(2,Tab,2,FALSE)", 20)]
    [Arguments("SUM(Nm)", 66)]
    [Arguments("ROWS(Nm)", 3)]
    [Arguments("SUM(Sheet!Tab)", 66)]
    [Arguments("SUM(Other!Tab)", 66)]
    [Arguments("SUM(Sheet!Tab Tab[b])", 60)]
    [Arguments("LET(Tab,1,SUM(Sheet!Tab)+Tab)", 67)]
    [Arguments("LAMBDA(Tab,SUM(Other!Tab)+Tab)(2)", 68)]
    [Arguments("SUM(INDIRECT(\"Tab\"))", 66)]
    [Arguments("SUM(INDIRECT(\"Sheet!Tab\"))", 66)]
    [Arguments("SUM(INDIRECT(\"Other!Tab\"))", 66)]
    [Arguments("SUM(INDIRECT(\"Nm\"))", 66)]
    [Arguments("LET(Tab,1,Tab+1)", 2)]
    [Arguments("LET(x,Tab,SUM(x))", 66)]
    [Arguments("LET(z,Tab,Tab,5,SUM(z)+Tab)", 71)]
    [Arguments("LAMBDA(Tab,Tab+1)(2)", 3)]
    public async Task Name_is_the_data_rows(string formula, double expected)
    {
        using var wb = CreateWorkbook();
        var cell = wb.Worksheet("Other").Cell("D5");
        cell.FormulaA1 = formula;

        await Assert.That(cell.Value).IsEqualTo(expected);
    }

    [Test]
    public async Task Normal_formula_intersects_the_data_rows()
    {
        using var wb = CreateWorkbook();
        var sheet = wb.Worksheet("Sheet");
        sheet.Cell("J5").FormulaA1 = "Tab";
        sheet.Range("F1:G1")!.Cell(1, 1).Value = "v";
        sheet.Cell("F2").Value = 7;
        sheet.Range("F1:F2")!.CreateTable("One");
        sheet.Cell("J2").FormulaA1 = "One";

        await Assert.That(sheet.Cell("J5").Value).IsEqualTo(XLError.IncompatibleValue);
        await Assert.That(sheet.Cell("J2").Value).IsEqualTo(7);
    }

    [Test]
    public async Task Dynamic_array_formula_spills_the_data_rows()
    {
        using var wb = CreateWorkbook();
        var other = wb.Worksheet("Other");
        other.Cell("D5").SetDynamicFormulaA1("Tab");
        wb.RecalculateAllFormulas();

        await Assert.That(other.Range("D5:E7")!.Cells().Select(c => c.Value))
            .IsEquivalentTo(new XLCellValue[] { 1, 10, 2, 20, 3, 30 });
    }

    [Test]
    public async Task Workbook_expression_reads_the_table()
    {
        using var wb = CreateWorkbook();

        await Assert.That(wb.Evaluate("SUM(Tab)")).IsEqualTo(66);
        await Assert.That(wb.Worksheet("Other").Evaluate("=ROWS(Tab)")).IsEqualTo(3);
        await Assert.That(wb.Evaluate("SUM(Sheet!Tab)")).IsEqualTo(66);
        await Assert.That(wb.Worksheet("Other").Evaluate("ROWS(Sheet!Tab)")).IsEqualTo(3);
    }

    /// <summary>A function named as a value, as in <c>BYROW(A1:B2,SUM)</c>, is the table when there is one.</summary>
    [Test]
    public async Task Table_named_as_a_function_comes_before_the_function()
    {
        using var wb = CreateWorkbook();
        wb.Worksheet("Sheet").Table("Tab").Name = "Product";
        var cell = wb.Worksheet("Other").Cell("D5");
        cell.FormulaA1 = "SUM(Product)";
        wb.DefinedNames.Add("Goods", "Product");
        wb.Worksheet("Other").Cell("D6").FormulaA1 = "ROWS(Goods)";

        await Assert.That(cell.FormulaA1).IsEqualTo("SUM(Product[])");
        await Assert.That(cell.Value).IsEqualTo(66);
        await Assert.That(wb.Worksheet("Other").Cell("D6").Value).IsEqualTo(3);
    }

    [Test]
    public async Task Unknown_name_stays_name_error()
    {
        using var wb = CreateWorkbook();
        var cell = wb.Worksheet("Other").Cell("D5");
        cell.FormulaA1 = "SUM(Nope)";

        await Assert.That(cell.Value).IsEqualTo(XLError.NameNotRecognized);
    }

    [Test]
    [Arguments("SUM(Tab)")]
    [Arguments("SUM(Nm)")]
    [Arguments("LET(x,Tab,SUM(x))")]
    [Arguments("SUM(INDIRECT(\"Nm\"))")]
    public async Task Formula_follows_the_table(string formula)
    {
        using var wb = CreateWorkbook();
        var sheet = wb.Worksheet("Sheet");
        var cell = wb.Worksheet("Other").Cell("D5");
        cell.FormulaA1 = formula;
        wb.RecalculateAllFormulas();

        sheet.Cell("C5").Value = 21;
        await Assert.That(cell.Value).IsEqualTo(67);

        var table = sheet.Table("Tab");
        table.ShowTotalsRow = false;
        table.Resize("B3:C5");
        await Assert.That(cell.Value).IsEqualTo(34);

        table.Name = "New";
        await Assert.That(cell.Value).IsEqualTo(34);

        sheet.Cell("C5").Value = 22;
        await Assert.That(cell.Value).IsEqualTo(35);

        sheet.Row(5).InsertRowsAbove(1);
        sheet.Cell("C5").Value = 100;
        await Assert.That(cell.Value).IsEqualTo(135);

        table.Delete(XLShiftDeletedCells.ShiftCellsUp);
        await Assert.That(cell.Value).IsEqualTo(XLError.CellReference);
    }

    /// <summary>Excel does not read a name typed before there is a table as the table, also when it calculates again.</summary>
    [Test]
    public async Task Name_typed_before_the_table_stays_a_name()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet("Sheet");
        sheet.Cell("A1").Value = "v";
        sheet.Cell("A2").Value = 5;
        sheet.Cell("D1").FormulaA1 = "SUM(Late)";
        sheet.Range("A1:A2")!.CreateTable("Late");
        sheet.Cell("D2").FormulaA1 = "SUM(Late)";

        await Assert.That(sheet.Cell("D1").FormulaA1).IsEqualTo("SUM(Late)");
        await Assert.That(sheet.Cell("D1").Value).IsEqualTo(XLError.NameNotRecognized);
        await Assert.That(sheet.Cell("D2").Value).IsEqualTo(5);
    }

    [Test]
    [Arguments("SUM(Tab)", "SUM(Tab[])")]
    [Arguments("SUM( tab )+1", "SUM( tab[] )+1")]
    [Arguments("SUM(Tab Tab[b],Tab)", "SUM(Tab[] Tab[b],Tab[])")]
    [Arguments("SUM(Tab[])", "SUM(Tab[])")]
    [Arguments("LET(Tab,1,Tab+1)", "_xlfn.LET(_xlpm.Tab,1,_xlpm.Tab+1)")]
    [Arguments("LET(z,Tab,Tab,5,SUM(z)+Tab)", "_xlfn.LET(_xlpm.z,Tab[],_xlpm.Tab,5,SUM(_xlpm.z)+_xlpm.Tab)")]
    [Arguments("LAMBDA(x,x+ROWS(Tab))(1)", "_xlfn.LAMBDA(_xlpm.x,_xlpm.x+ROWS(Tab[]))(1)")]
    [Arguments("\"Tab\"&Tab_x", "\"Tab\"&Tab_x")]
    [Arguments("[1]!Tab+Nope", "[1]!Tab+Nope")]
    [Arguments("SUM(Nm)", "SUM(Nm)")]
    [Arguments("SUM(Sheet!Tab)", "SUM(Tab[])")]
    [Arguments("SUM(other!tab)", "SUM(tab[])")]
    [Arguments("SUM('My Data'!Tab)", "SUM(Tab[])")]
    [Arguments("SUM('It''s'!Tab)", "SUM(Tab[])")]
    [Arguments("SUM(Nope!Tab)", "SUM(Nope!Tab)")]
    [Arguments("SUM(Sheet!Nope)", "SUM(Sheet!Nope)")]
    [Arguments("SUM(Sheet!Tab Tab[b],Sheet!Tab)", "SUM(Tab[] Tab[b],Tab[])")]
    [Arguments("ROWS( Sheet!Tab )", "ROWS( Tab[] )")]
    [Arguments("LET(Tab,1,SUM(Sheet!Tab)+Tab)", "_xlfn.LET(_xlpm.Tab,1,SUM(Tab[])+_xlpm.Tab)")]
    [Arguments("LAMBDA(Tab,SUM(Other!Tab)+Tab)(2)", "_xlfn.LAMBDA(_xlpm.Tab,SUM(Tab[])+_xlpm.Tab)(2)")]
    [Arguments("\"Sheet!Tab\"&ROWS(Sheet!Tab)", "\"Sheet!Tab\"&ROWS(Tab[])")]
    [Arguments("ROWS(Sheet!SUM)", "ROWS(Sheet!SUM)")]
    public async Task Typed_name_gets_the_brackets_of_a_file(string typed, string stored)
    {
        using var wb = CreateWorkbook();
        wb.AddWorksheet("My Data");
        wb.AddWorksheet("It's");
        var other = wb.Worksheet("Other");
        other.Cell("D5").FormulaA1 = typed;
        other.Cell("D6").FormulaR1C1 = typed;
        other.Cell("F5").SetDynamicFormulaA1(typed);
        other.Range("H5:H6")!.FormulaArrayA1 = typed;
        wb.DefinedNames.Add("Typed", typed);

        await Assert.That(other.Cell("D5").FormulaA1).IsEqualTo(stored);
        await Assert.That(other.Cell("D6").FormulaA1).IsEqualTo(stored);
        await Assert.That(other.Cell("F5").FormulaA1).IsEqualTo(stored);
        await Assert.That(other.Cell("H6").FormulaA1.Trim('{', '}')).IsEqualTo(stored);
        await Assert.That(wb.DefinedName("Typed")!.RefersTo).IsEqualTo(stored);
    }

    [Test]
    public async Task Defined_name_has_the_range_of_the_data_rows()
    {
        using var wb = CreateWorkbook();

        await Assert.That(wb.DefinedName("Nm")!.Ranges.Select(r => r.RangeAddress.ToString()!))
            .IsEquivalentTo(new List<string> { "B4:C6" });
        await Assert.That(wb.Range("Nm")!.RangeAddress.ToString()).IsEqualTo("B4:C6");
    }

    /// <summary>The name is copied to a sheet whose table at the same address has another name.</summary>
    [Test]
    public async Task Copied_name_means_the_table_of_the_target_sheet()
    {
        using var wb = CreateWorkbook();
        var sheet = wb.Worksheet("Sheet");
        var other = wb.Worksheet("Other");
        sheet.Range("B3:C7")!.CopyTo(other.Cell("B3"));
        other.Range("B3:C7")!.CreateTable("Second");

        foreach (var (name, formula, expected) in new[]
                 {
                     ("Loc_b", "Tab[b]", "Second[b]"),
                     ("Loc", "Tab", "Second[]"),
                     ("Loc_sum", "SUM(Tab Tab[b])+Nm", "SUM(Second[] Second[b])+Nm"),
                 })
        {
            var copy = sheet.DefinedNames.Add(name, formula).CopyTo(other);
            await Assert.That(copy.RefersTo).IsEqualTo(expected);
        }
    }

    /// <summary>Excel refuses such a name, and XLibur does not.</summary>
    [Test]
    public async Task Defined_name_comes_before_a_table()
    {
        using var wb = CreateWorkbook();
        wb.Worksheet("Other").DefinedNames.Add("Tab", "1");
        var cell = wb.Worksheet("Other").Cell("D5");
        cell.FormulaA1 = "SUM(Tab)";

        await Assert.That(cell.FormulaA1).IsEqualTo("SUM(Tab)");
        await Assert.That(cell.Value).IsEqualTo(1);

        // The name is one of the sheet Other only.
        var onSheet = wb.Worksheet("Sheet").Cell("J5");
        onSheet.FormulaA1 = "SUM(Other!Tab)";
        await Assert.That(onSheet.Value).IsEqualTo(1);
        cell.FormulaA1 = "SUM(Sheet!Tab)";
        await Assert.That(cell.Value).IsEqualTo(66);
    }

    [Test]
    public async Task Value_is_kept_after_save_and_load()
    {
        using var stream = new MemoryStream();
        using (var wb = CreateWorkbook())
        {
            wb.Worksheet("Other").Cell("D5").FormulaA1 = "SUM(Tab)";
            wb.SaveAs(stream);
        }

        stream.Position = 0;
        using var loaded = new XLWorkbook(stream);
        loaded.Worksheet("Sheet").Cell("C4").Value = 11;

        await Assert.That(loaded.Worksheet("Other").Cell("D5").FormulaA1).IsEqualTo("SUM(Tab[])");
        await Assert.That(loaded.Worksheet("Other").Cell("D5").Value).IsEqualTo(67);
    }
}
