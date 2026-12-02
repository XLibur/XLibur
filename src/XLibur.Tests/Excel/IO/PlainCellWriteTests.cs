using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Xml.Linq;
using XLibur.Excel;
using XLibur.Tests.Utils;
using SaveOptions = XLibur.Excel.SaveOptions;

namespace XLibur.Tests.Excel.IO;

/// <summary>
/// A save writes a cell that holds only a number, a date, a duration, a boolean or a shared text
/// straight from its stored entry. These tests hold what the file has for such a cell, and for
/// each kind of cell next to it that must not be written that way.
/// </summary>
public class PlainCellWriteTests
{
    private static readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    [Test]
    [Arguments(1234.5, "1234.5")]
    [Arguments(42d, "42")]
    [Arguments(-7d, "-7")]
    [Arguments(0d, "0")]
    [Arguments(-0d, "-0")]
    [Arguments(2147483647d, "2147483647")]
    [Arguments(2147483648d, "2147483648")]
    [Arguments(-2147483648d, "-2147483648")]
    [Arguments(-2147483649d, "-2147483649")]
    [Arguments(9007199254740994d, "9007199254740994")]
    [Arguments(999999999999999d, "999999999999999")]
    [Arguments(1E+15, "1000000000000000")]
    [Arguments(1E+16, "10000000000000000")]
    [Arguments(1E+17, "1E+17")]
    [Arguments(4.94065645841247E-324, "5E-324")]
    [Arguments(2.2250738585072009E-308, "2.225073858507201E-308")]
    [Arguments(double.MaxValue, "1.7976931348623157E+308")]
    public async Task A_number_cell_holds_the_round_trip_text_of_its_number(double number, string text)
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            wb.AddWorksheet("S").Cell("A1").Value = number;
            wb.SaveAs(ms);
        }

        var cell = SavedCells(ms)["A1"];
        await Assert.That(cell.Attribute("t")).IsNull();
        await Assert.That(cell.Element(Main + "v")!.Value).IsEqualTo(text);

        using var loaded = new XLWorkbook(ms);
        var read = loaded.Worksheet("S").Cell("A1").GetDouble();
        await Assert.That(BitConverter.DoubleToInt64Bits(read)).IsEqualTo(BitConverter.DoubleToInt64Bits(number));
    }

    [Test]
    [Arguments(false, "43831", "43831.5", "0.75")]
    [Arguments(true, "42369", "42369.5", "0.75")]
    public async Task A_date_and_a_duration_cell_hold_their_serial(bool use1904, string day, string noon, string duration)
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            wb.Use1904DateSystem = use1904;
            var ws = wb.AddWorksheet("S");
            ws.Cell("A1").Value = new DateTime(2020, 1, 1);
            ws.Cell("B1").Value = new DateTime(2020, 1, 1, 12, 0, 0);
            ws.Cell("C1").Value = TimeSpan.FromHours(18);
            wb.SaveAs(ms);
        }

        var cells = SavedCells(ms);
        await Assert.That(cells["A1"].Element(Main + "v")!.Value).IsEqualTo(day);
        await Assert.That(cells["B1"].Element(Main + "v")!.Value).IsEqualTo(noon);
        await Assert.That(cells["C1"].Element(Main + "v")!.Value).IsEqualTo(duration);
        foreach (var address in new[] { "A1", "B1", "C1" })
        {
            await Assert.That(cells[address].Attribute("t")).IsNull();
            await Assert.That(cells[address].Attribute("s")).IsNotNull();
        }

        using var loaded = new XLWorkbook(ms);
        var sheet = loaded.Worksheet("S");
        await Assert.That(sheet.Cell("A1").GetDateTime()).IsEqualTo(new DateTime(2020, 1, 1));
        await Assert.That(sheet.Cell("B1").GetDateTime()).IsEqualTo(new DateTime(2020, 1, 1, 12, 0, 0));
        await Assert.That(sheet.Cell("C1").GetTimeSpan()).IsEqualTo(TimeSpan.FromHours(18));
    }

    [Test]
    public async Task A_boolean_and_a_shared_text_cell_hold_their_type_and_value()
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("S");
            ws.Cell("A1").Value = true;
            ws.Cell("B1").Value = false;
            ws.Cell("C1").Value = "first";
            ws.Cell("D1").Value = "second";
            ws.Cell("E1").Value = "first";
            ws.Cell("F1").CreateRichText().AddText("rich").SetBold();
            wb.SaveAs(ms);
        }

        var cells = SavedCells(ms);
        await Assert.That(TypeAndValue(cells["A1"])).IsEqualTo(("b", "1"));
        await Assert.That(TypeAndValue(cells["B1"])).IsEqualTo(("b", "0"));
        await Assert.That(TypeAndValue(cells["C1"])).IsEqualTo(("s", "0"));
        await Assert.That(TypeAndValue(cells["D1"])).IsEqualTo(("s", "1"));
        await Assert.That(TypeAndValue(cells["E1"])).IsEqualTo(("s", "0"));
        await Assert.That(TypeAndValue(cells["F1"])).IsEqualTo(("s", "2"));

        using var loaded = new XLWorkbook(ms);
        var sheet = loaded.Worksheet("S");
        await Assert.That(sheet.Cell("A1").GetBoolean()).IsTrue();
        await Assert.That(sheet.Cell("B1").GetBoolean()).IsFalse();
        await Assert.That(sheet.Cell("D1").GetText()).IsEqualTo("second");
        await Assert.That(sheet.Cell("E1").GetText()).IsEqualTo("first");
        await Assert.That(sheet.Cell("F1").HasRichText).IsTrue();
        await Assert.That(sheet.Cell("F1").GetText()).IsEqualTo("rich");
    }

    [Test]
    public async Task A_formula_cell_keeps_its_formula_whatever_its_value()
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("S");
            ws.Cell("A1").Value = 2;
            ws.Cell("B1").FormulaA1 = "A1*3";
            ws.Cell("C1").FormulaA1 = "\"te\"&\"xt\"";
            ws.Cell("D1").FormulaA1 = "A1>1";
            ws.Cell("E1").FormulaA1 = "1/0";
            ws.Cell("F1").FormulaA1 = "DATE(2020,1,1)";
            ws.Cell("G1").Value = 5;
            wb.SaveAs(ms, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        }

        var cells = SavedCells(ms);
        await Assert.That(FormulaTypeAndValue(cells["B1"])).IsEqualTo(("A1*3", null, "6"));
        await Assert.That(FormulaTypeAndValue(cells["C1"])).IsEqualTo(("\"te\"&\"xt\"", "str", "text"));
        await Assert.That(FormulaTypeAndValue(cells["D1"])).IsEqualTo(("A1>1", "b", "1"));
        await Assert.That(FormulaTypeAndValue(cells["E1"])).IsEqualTo(("1/0", "e", "#DIV/0!"));
        await Assert.That(FormulaTypeAndValue(cells["F1"])).IsEqualTo(("DATE(2020,1,1)", null, "43831"));
        await Assert.That(FormulaTypeAndValue(cells["A1"])).IsEqualTo((null, null, "2"));
        await Assert.That(FormulaTypeAndValue(cells["G1"])).IsEqualTo((null, null, "5"));
    }

    [Test]
    public async Task A_dirty_formula_cell_is_written_without_the_value_it_holds()
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("S");
            ws.Cell("A1").Value = 7;
            ws.Cell("A1").FormulaA1 = "1+1";
            wb.SaveAs(ms, new SaveOptions { EvaluateFormulasBeforeSaving = false });
        }

        var cell = SavedCells(ms)["A1"];
        await Assert.That(cell.Element(Main + "f")!.Value).IsEqualTo("1+1");
        await Assert.That(cell.Element(Main + "v")).IsNull();
    }

    [Test]
    public async Task An_array_formula_keeps_its_formula_in_the_first_cell_and_the_values_in_all()
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("S");
            ws.Range("A1:A3").FormulaArrayA1 = "TRANSPOSE({10,20,30})";
            wb.SaveAs(ms, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        }

        var cells = SavedCells(ms);
        await Assert.That(cells["A1"].Element(Main + "f")!.Attribute("t")!.Value).IsEqualTo("array");
        await Assert.That(cells["A1"].Element(Main + "f")!.Attribute("ref")!.Value).IsEqualTo("A1:A3");
        await Assert.That(cells["A2"].Element(Main + "f")).IsNull();
        await Assert.That(cells.Keys.Order().Select(a => cells[a].Element(Main + "v")!.Value))
            .IsEquivalentTo(["10", "20", "30"]);
    }

    [Test]
    public async Task A_text_a_dynamic_array_spills_is_written_as_a_formula_result()
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("S");
            ws.Cell("A1").SetDynamicFormulaA1("{\"one\";\"two\";3}");
            ws.Cell("B1").Value = "one";
            wb.SaveAs(ms, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        }

        var cells = SavedCells(ms);
        await Assert.That(cells["A1"].Element(Main + "f")!.Attribute("ref")!.Value).IsEqualTo("A1:A3");
        await Assert.That(cells["A1"].Attribute("cm")).IsNotNull();
        await Assert.That(TypeAndValue(cells["A1"])).IsEqualTo(("str", "one"));
        await Assert.That(TypeAndValue(cells["A2"])).IsEqualTo(("str", "two"));
        await Assert.That(cells["A2"].Element(Main + "f")).IsNull();
        await Assert.That(TypeAndValue(cells["A3"])).IsEqualTo((null, "3"));
        await Assert.That(cells["B1"].Attribute("t")!.Value).IsEqualTo("s");
    }

    [Test]
    public async Task A_shared_text_inside_a_spill_range_is_written_as_a_formula_result()
    {
        const string spilled = "<x:c r=\"A2\" t=\"str\"><x:v>two</x:v></x:c>";
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("S");
            ws.Cell("A1").SetDynamicFormulaA1("{\"one\";\"two\"}");
            ws.Cell("B1").Value = "shared";
            wb.SaveAs(ms, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        }

        // A file can hold a spilled text as a shared string, which Excel reads as a cell in the way
        // of the spill.
        await Assert.That(ms.Sheet1Xml()).Contains(spilled);
        ms.RewriteSheet1(xml => xml.Replace(spilled, "<x:c r=\"A2\" t=\"s\"><x:v>0</x:v></x:c>"));

        using var resaved = new MemoryStream();
        using (var loaded = new XLWorkbook(ms))
        {
            await Assert.That(loaded.Worksheet("S").Cell("A2").ShareString).IsTrue();
            loaded.SaveAs(resaved, new SaveOptions { RewriteUnchangedSheets = true });
        }

        var cells = SavedCells(resaved);
        await Assert.That(TypeAndValue(cells["A2"])).IsEqualTo(("str", "shared"));
        await Assert.That(TypeAndValue(cells["B1"])).IsEqualTo(("s", "0"));
    }

    [Test]
    public async Task An_inline_text_an_error_and_a_phonetic_text_are_written_as_their_kind()
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("S");
            ws.Cell("A1").Value = "inline";
            ws.Cell("A1").ShareString = false;
            ws.Cell("B1").CreateRichText().AddText("rich inline").SetItalic();
            ws.Cell("B1").ShareString = false;
            ws.Cell("C1").Value = XLError.DivisionByZero;
            ws.Cell("D1").Value = "phonetic";
            ws.Cell("D1").ShowPhonetic = true;
            ws.Cell("E1").Value = 1.5;
            ws.Cell("E1").ShowPhonetic = true;
            ws.Cell("F1").Style.Font.Bold = true;
            ws.Cell("G1").Value = 2.5;
            wb.SaveAs(ms);
        }

        var cells = SavedCells(ms);
        await Assert.That(cells["A1"].Attribute("t")!.Value).IsEqualTo("inlineStr");
        await Assert.That(cells["A1"].Element(Main + "is")!.Element(Main + "t")!.Value).IsEqualTo("inline");
        await Assert.That(cells["A1"].Element(Main + "v")).IsNull();
        await Assert.That(cells["B1"].Attribute("t")!.Value).IsEqualTo("inlineStr");
        await Assert.That(cells["B1"].Element(Main + "is")!.Element(Main + "r")).IsNotNull();
        await Assert.That(TypeAndValue(cells["C1"])).IsEqualTo(("e", "#DIV/0!"));
        await Assert.That(cells["D1"].Attribute("ph")!.Value).IsEqualTo("1");
        await Assert.That(cells["D1"].Attribute("t")!.Value).IsEqualTo("s");
        await Assert.That(cells["E1"].Attribute("ph")!.Value).IsEqualTo("1");
        await Assert.That(cells["E1"].Element(Main + "v")!.Value).IsEqualTo("1.5");
        await Assert.That(cells["F1"].Attribute("s")).IsNotNull();
        await Assert.That(cells["F1"].HasElements).IsFalse();
        await Assert.That(cells["G1"].Attribute("ph")).IsNull();

        using var loaded = new XLWorkbook(ms);
        var sheet = loaded.Worksheet("S");
        await Assert.That(sheet.Cell("A1").GetText()).IsEqualTo("inline");
        await Assert.That(sheet.Cell("A1").ShareString).IsFalse();
        await Assert.That(sheet.Cell("B1").GetText()).IsEqualTo("rich inline");
        await Assert.That(sheet.Cell("C1").GetError()).IsEqualTo(XLError.DivisionByZero);
        await Assert.That(sheet.Cell("D1").ShowPhonetic).IsTrue();
        await Assert.That(sheet.Cell("E1").ShowPhonetic).IsTrue();
        await Assert.That(sheet.Cell("G1").GetDouble()).IsEqualTo(2.5);
    }

    [Test]
    public async Task A_cell_names_its_column_and_row_at_every_column()
    {
        const int lastRow = 1048576;
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("S");
            for (var column = 1; column <= XLHelper.MaxColumnNumber; column++)
                ws.Cell(9, column).Value = column;

            ws.Cell(lastRow, XLHelper.MaxColumnNumber).Value = true;
            ws.Cell(lastRow, 1).Value = "text";
            wb.SaveAs(ms);
        }

        var cells = SavedCells(ms);
        var wrong = new List<string>();
        for (var column = 1; column <= XLHelper.MaxColumnNumber; column++)
        {
            var address = XLHelper.GetColumnLetterFromNumber(column) + "9";
            if (!cells.TryGetValue(address, out var cell) || cell.Element(Main + "v")!.Value != column.ToString())
                wrong.Add(address);
        }

        await Assert.That(wrong).IsEmpty();
        await Assert.That(cells.Count).IsEqualTo(XLHelper.MaxColumnNumber + 2);
        await Assert.That(TypeAndValue(cells["XFD1048576"])).IsEqualTo(("b", "1"));
        await Assert.That(cells["A1048576"].Attribute("t")!.Value).IsEqualTo("s");
    }

    [Test]
    public async Task Rows_that_follow_each_other_name_their_own_numbers()
    {
        int[] rows = [1, 9, 10, 99, 100, 101, 9999, 10000, 99999, 100000, 999999, 1000000, 1048576];
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("S");
            foreach (var row in rows)
            {
                ws.Cell(row, 1).Value = row;
                ws.Cell(row, 2).FormulaA1 = "1+1";
                ws.Cell(row, 3).Value = "text";
            }

            wb.SaveAs(ms);
        }

        var written = XDocument.Parse(ms.Sheet1Xml()).Descendants(Main + "row")
            .Select(r => r.Attribute("r")!.Value + ":" + string.Join(",", r.Elements(Main + "c").Select(c => c.Attribute("r")!.Value)));
        await Assert.That(written).IsEquivalentTo(rows.Select(r => $"{r}:A{r},B{r},C{r}"));
    }

    private static Dictionary<string, XElement> SavedCells(Stream package)
        => XDocument.Parse(package.Sheet1Xml()).Descendants(Main + "c").ToDictionary(c => c.Attribute("r")!.Value);

    private static (string? Type, string? Value) TypeAndValue(XElement cell)
        => (cell.Attribute("t")?.Value, cell.Element(Main + "v")?.Value);

    private static (string? Formula, string? Type, string? Value) FormulaTypeAndValue(XElement cell)
        => (cell.Element(Main + "f")?.Value, cell.Attribute("t")?.Value, cell.Element(Main + "v")?.Value);
}
