using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>
/// Data or rich text written over a formula takes its place, as a value set through
/// <see cref="IXLCell.Value"/> does. The formula used to stay, and the next calculation wrote its own
/// value over the new one (#1566).
/// </summary>
public class DataOverFormulaTests
{
    /// <summary>The formulas <c>E1:E3</c> holds, which calculate to 1, 2 and 3.</summary>
    private static readonly Dictionary<string, Action<IXLRange>> Formulas = new()
    {
        ["normal formulas"] = range => range.FormulaA1 = "ROW()+0",
        ["an array formula"] = range => range.FormulaArrayA1 = "{1;2;3}",
        ["a spilled formula"] = range => range.FirstCell()!.SetDynamicFormulaA1("{1;2;3}"),
    };

    /// <summary>Each way to write 5, 6 and 7 to <c>E1:E3</c>.</summary>
    private static readonly Dictionary<string, Action<IXLWorksheet>> Inserts = new()
    {
        ["InsertData"] = sheet => sheet.Cell("E1").InsertData(new[] { 5, 6, 7 }),
        ["InsertData transposed"] = sheet => sheet.Cell("E1").InsertData(new[] { new[] { 5, 6, 7 } }, transpose: true),
        ["InsertData of a DataTable"] = sheet => sheet.Cell("E1").InsertData(CreateDataTable()),
        ["InsertTable"] = sheet => sheet.Cell("E1").InsertTable(new[] { 5, 6, 7 }, "Data", createTable: true),
    };

    public static IEnumerable<(string, string)> InsertCases() =>
        from insert in Inserts.Keys
        from formulas in Formulas.Keys
        select (insert, formulas);

    [Test]
    [MethodDataSource(nameof(InsertCases))]
    public async Task Inserted_data_replaces_the_formulas(string insert, string formulas)
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet("Sheet");
        Formulas[formulas](sheet.Range("E1:E3")!);
        sheet.Cell("G1").FormulaA1 = "SUM(E1:E4)";
        wb.RecalculateAllFormulas();
        await Assert.That(sheet.Cell("G1").Value).IsEqualTo(6);

        Inserts[insert](sheet);

        await AssertData(sheet);
        Recalculate(wb);
        await AssertData(sheet);

        using var reloaded = SaveAndLoad(wb);
        Recalculate(reloaded);
        await AssertData(reloaded.Worksheet("Sheet"));

        static async Task AssertData(IXLWorksheet sheet)
        {
            // A table has its header in E1.
            var first = sheet.Tables.Any() ? 2 : 1;
            for (var i = 0; i < 3; i++)
            {
                var cell = sheet.Cell(first + i, 5);
                await Assert.That(cell.HasFormula).IsFalse();
                await Assert.That(cell.Value).IsEqualTo(5 + i);
            }

            await Assert.That(sheet.Cell("G1").Value).IsEqualTo(18);
        }
    }

    /// <summary>A formula next to the data keeps its place.</summary>
    [Test]
    public async Task Formulas_outside_the_inserted_data_stay()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet("Sheet");
        sheet.Range("D1:F4")!.FormulaA1 = "ROW()+0";
        wb.RecalculateAllFormulas();

        sheet.Cell("E1").InsertData(new[] { 5, 6, 7 });

        var kept = sheet.CellsUsed().Where(cell => cell.HasFormula).Select(cell => cell.Address.ToString());
        await Assert.That(kept!).IsEquivalentTo(
            ["D1", "D2", "D3", "D4", "E4", "F1", "F2", "F3", "F4"]);
    }

    /// <summary>
    /// A transposed insert is one column wide for each record. It used to be as wide as a record is
    /// long, so it wrote blanks over the cells next to the data.
    /// </summary>
    [Test]
    public async Task Transposed_data_leaves_the_cells_next_to_it()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet("Sheet");
        sheet.Range("E1:H4")!.FormulaA1 = "1+0";

        var range = sheet.Cell("E1").InsertData(new[] { new[] { 5, 6, 7 }, new[] { 8 } }, transpose: true);

        await Assert.That(range!.RangeAddress.ToString()).IsEqualTo("E1:F3");
        await Assert.That(sheet.Cell("E3").Value).IsEqualTo(7);
        await Assert.That(sheet.Cell("F1").Value).IsEqualTo(8);
        await Assert.That(sheet.Cell("F2").Value).IsEqualTo(Blank.Value);
        await Assert.That(sheet.Range("G1:H4")!.Cells().All(cell => cell.HasFormula)).IsTrue();
        await Assert.That(sheet.Range("E4:F4")!.Cells().All(cell => cell.HasFormula)).IsTrue();
    }

    /// <summary>
    /// The text of a formula's result is written in the cell. Once the formula is gone, the text of
    /// the cell belongs in the shared string table, as other text does.
    /// </summary>
    [Test]
    public async Task Text_inserted_over_a_formula_is_shared()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet("Sheet");
        sheet.Cell("E1").FormulaA1 = "\"a\"";
        wb.RecalculateAllFormulas();

        sheet.Cell("E1").InsertData(new[] { "text" });

        await Assert.That(sheet.Cell("E1").Value).IsEqualTo("text");
        await Assert.That(sheet.Cell("E1").ShareString).IsTrue();
    }

    [Test]
    public async Task Table_data_replaces_the_formulas_of_its_columns()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet("Sheet");
        var table = sheet.Cell("A1").InsertTable(new[] { new { X = 1, Y = 1, Z = 1 }, new { X = 2, Y = 2, Z = 2 } });
        sheet.Range("B2:C3")!.FormulaR1C1 = "RC1*10";
        wb.RecalculateAllFormulas();

        table.ReplaceData(new[] { new { X = 3, Y = 33 }, new { X = 4, Y = 44 } });
        Recalculate(wb);

        await Assert.That(sheet.Cell("B2").Value).IsEqualTo(33);
        await Assert.That(sheet.Cell("B3").Value).IsEqualTo(44);
        await Assert.That(sheet.Cell("C2").Value).IsEqualTo(30);
        await Assert.That(sheet.Cell("C3").Value).IsEqualTo(40);
    }

    /// <summary>
    /// The array formula and the spilled one take one cell: what an edit of one cell of a larger one
    /// does is a question of its own (#1567).
    /// </summary>
    [Test]
    [Arguments("normal")]
    [Arguments("array")]
    [Arguments("dynamic")]
    public async Task A_new_rich_text_replaces_the_formula(string kind)
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet("Sheet");
        if (kind == "normal")
            sheet.Cell("E1").FormulaA1 = "1+0";
        else if (kind == "array")
            sheet.Range("E1:E1")!.FormulaArrayA1 = "1+0";
        else
            sheet.Cell("E1").SetDynamicFormulaA1("1+0");

        sheet.Cell("G1").FormulaA1 = "E1&\"!\"";
        wb.RecalculateAllFormulas();

        sheet.Cell("E1").CreateRichText().AddText("x").SetBold();

        await AssertRichText(wb);
        Recalculate(wb);
        await AssertRichText(wb);

        static async Task AssertRichText(XLWorkbook wb)
        {
            var cell = wb.Worksheet("Sheet").Cell("E1");
            await Assert.That(cell.HasFormula).IsFalse();
            await Assert.That(cell.HasRichText).IsTrue();
            await Assert.That(cell.Value).IsEqualTo("1x");
            await Assert.That(wb.Worksheet("Sheet").Cell("G1").Value).IsEqualTo("1x!");
        }
    }

    /// <summary>The rich text takes the value the formula has now, not the one it had last.</summary>
    [Test]
    public async Task A_new_rich_text_starts_with_the_calculated_value()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet("Sheet");
        sheet.Cell("A1").Value = 1;
        sheet.Cell("E1").FormulaA1 = "A1+1";
        wb.RecalculateAllFormulas();
        sheet.Cell("A1").Value = 5;

        sheet.Cell("E1").CreateRichText();

        await Assert.That(sheet.Cell("E1").HasFormula).IsFalse();
        await Assert.That(sheet.Cell("E1").Value).IsEqualTo("6");
    }

    /// <summary>A rich text makes the value of its cell a text, before any text is added to it.</summary>
    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task Formulas_follow_a_value_turned_into_rich_text(bool create)
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet("Sheet");
        sheet.Cell("E1").Value = 5;
        sheet.Cell("G1").FormulaA1 = "ISTEXT(E1)";
        wb.RecalculateAllFormulas();

        _ = create ? sheet.Cell("E1").CreateRichText() : sheet.Cell("E1").GetRichText();

        await Assert.That(sheet.Cell("E1").Value).IsEqualTo("5");
        await Assert.That(sheet.Cell("G1").Value).IsEqualTo(true);
    }

    /// <summary>To ask for the rich text is a read, so the formula goes only when the text changes.</summary>
    [Test]
    public async Task Formula_stays_until_the_rich_text_read_from_its_cell_changes()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet("Sheet");
        sheet.Cell("E1").FormulaA1 = "\"a\"&\"b\"";
        wb.RecalculateAllFormulas();

        var richText = sheet.Cell("E1").GetRichText();
        await Assert.That(sheet.Cell("E1").HasFormula).IsTrue();

        richText.AddText("c");
        Recalculate(wb);

        await Assert.That(sheet.Cell("E1").HasFormula).IsFalse();
        await Assert.That(sheet.Cell("E1").Value).IsEqualTo("abc");
    }

    /// <summary>
    /// A file can hold a formula whose result is a rich text. Its runs are written with the calls an
    /// edit uses, and the formula stays.
    /// </summary>
    [Test]
    public async Task A_loaded_formula_with_a_rich_text_result_stays()
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var cell = wb.AddWorksheet("Sheet").Cell("E1");
            cell.CreateRichText().AddText("a").SetBold();
            cell.GetRichText().AddText("b");
            wb.SaveAs(stream);
        }

        AddFormula(stream, "E1", "\"a\"&amp;\"b\"");

        using var loaded = new XLWorkbook(stream);
        var formulaCell = loaded.Worksheet("Sheet").Cell("E1");
        await Assert.That(formulaCell.FormulaA1).IsEqualTo("\"a\"&\"b\"");
        await Assert.That(formulaCell.Value).IsEqualTo("ab");
    }

    private static void AddFormula(MemoryStream stream, string address, string formulaXml)
    {
        using var zip = new System.IO.Compression.ZipArchive(stream, System.IO.Compression.ZipArchiveMode.Update, leaveOpen: true);
        var entry = zip.Entries.Single(e => e.FullName.StartsWith("xl/worksheets/", StringComparison.Ordinal) && e.Name.EndsWith(".xml", StringComparison.Ordinal));
        string xml;
        using (var reader = new StreamReader(entry.Open()))
            xml = reader.ReadToEnd();

        var start = xml.IndexOf($"r=\"{address}\"", StringComparison.Ordinal);
        var content = xml.IndexOf('>', start) + 1;
        var name = entry.FullName;
        entry.Delete();
        using var writer = new StreamWriter(zip.CreateEntry(name).Open());
        var prefix = xml.Contains("<x:c ", StringComparison.Ordinal) ? "x:" : string.Empty;
        writer.Write(xml.Insert(content, $"<{prefix}f>{formulaXml}</{prefix}f>"));
    }

    private static DataTable CreateDataTable()
    {
        var table = new DataTable();
        table.Columns.Add("Value", typeof(int));
        foreach (var value in new[] { 5, 6, 7 })
            table.Rows.Add(value);

        return table;
    }

    /// <summary>Calculates every formula that is left, also one that is up to date.</summary>
    private static void Recalculate(XLWorkbook wb)
    {
        foreach (var cell in wb.Worksheets.SelectMany(sheet => sheet.CellsUsed()).Where(cell => cell.HasFormula).ToList())
            cell.InvalidateFormula();

        wb.RecalculateAllFormulas();
    }

    private static XLWorkbook SaveAndLoad(XLWorkbook wb)
    {
        var stream = new MemoryStream();
        wb.SaveAs(stream);
        stream.Position = 0;
        return new XLWorkbook(stream);
    }
}
