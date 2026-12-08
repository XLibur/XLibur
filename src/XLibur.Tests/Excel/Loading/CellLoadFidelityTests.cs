using System;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using XLibur.Excel;
using XLibur.Excel.IO;
using XLibur.Tests.Utils;

namespace XLibur.Tests.Excel.Loading;

public class CellLoadFidelityTests
{
    [Test]
    public async Task A_plain_inline_string_keeps_its_phonetic_guide()
    {
        using var source = WithCellA1("<x:c r=\"A1\" t=\"inlineStr\"><x:is><x:t>漢字</x:t>" +
            "<x:rPh sb=\"0\" eb=\"2\"><x:t>かんじ</x:t></x:rPh><x:phoneticPr fontId=\"0\"/></x:is></x:c>");

        using var wb = new XLWorkbook(source);
        var ws = wb.Worksheet("Sheet1");
        var a1 = ws.Cell("A1");

        await Assert.That(a1.GetText()).IsEqualTo("漢字");
        await Assert.That(a1.GetRichText().HasPhonetics).IsTrue();
        await Assert.That(a1.GetRichText().Phonetics.Single().Text).IsEqualTo("かんじ");
        await Assert.That(a1.GetRichText().Count).IsEqualTo(0);
        await Assert.That(ws.Cell("B1").GetDouble()).IsEqualTo(2);
    }

    [Test]
    [Arguments(" &#9;", " \t")]
    [Arguments("   ", "   ")]
    [Arguments("&#10;", "\n")]
    public async Task A_formula_whitespace_only_cached_text_loads_as_saved(string saved, string expected)
    {
        using var source = WithCellA1($"<x:c r=\"A1\" t=\"str\"><x:f>\" \"&amp;CHAR(9)</x:f><x:v>{saved}</x:v></x:c>");

        using var wb = new XLWorkbook(source);
        var a1 = wb.Worksheet("Sheet1").Cell("A1");

        await Assert.That(a1.CachedValue.GetText()).IsEqualTo(expected);
    }

    [Test]
    public async Task A_formula_whitespace_only_cached_text_survives_a_save_and_reload()
    {
        using var saved = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("Sheet1");
            ws.Cell("A1").FormulaA1 = "\" \"&CHAR(9)";
            wb.RecalculateAllFormulas();
            wb.SaveAs(saved);
        }

        using var loaded = new XLWorkbook(saved);

        await Assert.That(loaded.Worksheet("Sheet1").Cell("A1").CachedValue.GetText()).IsEqualTo(" \t");
    }

    [Test]
    public async Task An_element_inside_a_cell_value_fails_the_load_naming_the_cell()
    {
        using var source = WithCellA1("<x:c r=\"A1\" t=\"str\"><x:v>aaa<x:q/>bbb</x:v></x:c>");

        using var wb = new XLWorkbook(source);

        await Assert.That(() => wb.Worksheet("Sheet1")).Throws<PartStructureException>().WithMessageContaining("A1");
    }

    [Test]
    [Arguments("2024-01-31T00:00:00", 2024, 1, 31, 0, 0, 0)]
    [Arguments("2024-01-31T13:45:10", 2024, 1, 31, 13, 45, 10)]
    [Arguments("2024-01-31T13:45:10.250", 2024, 1, 31, 13, 45, 10)]
    [Arguments("2024-01-31T13:45", 2024, 1, 31, 13, 45, 0)]
    [Arguments("2024-01-31", 2024, 1, 31, 0, 0, 0)]
    public async Task A_date_cell_with_an_iso_8601_value_loads_as_that_date(string iso, int year, int month,
        int day, int hour, int minute, int second)
    {
        using var source = WithCellA1($"<x:c r=\"A1\" t=\"d\"><x:v>{iso}</x:v></x:c>");

        using var wb = new XLWorkbook(source);
        var value = wb.Worksheet("Sheet1").Cell("A1").GetDateTime();

        await Assert.That(new DateTime(value.Year, value.Month, value.Day, value.Hour, value.Minute, value.Second))
            .IsEqualTo(new DateTime(year, month, day, hour, minute, second));
    }

    [Test]
    public async Task A_date_cell_with_text_that_is_not_a_date_fails_the_load_naming_the_cell()
    {
        using var source = WithCellA1("<x:c r=\"A1\" t=\"d\"><x:v>not a date</x:v></x:c>");

        using var wb = new XLWorkbook(source);

        await Assert.That(() => wb.Worksheet("Sheet1")).Throws<PartStructureException>().WithMessageContaining("A1");
    }

    [Test]
    [Arguments("<x:is><x:r><x:rPr><x:b/></x:rPr></x:r></x:is>")]
    [Arguments("<x:is><x:r><x:r><x:t>b</x:t></x:r></x:r></x:is>")]
    [Arguments("<x:is><x:t>a</x:t><x:rPh sb=\"0\" eb=\"1\"/></x:is>")]
    [Arguments("<x:is><x:t>a</x:t><x:rPh eb=\"1\"><x:t>p</x:t></x:rPh></x:is>")]
    [Arguments("<x:is><x:t>a</x:t><x:rPh sb=\"0\" eb=\"5\"><x:t>p</x:t></x:rPh></x:is>")]
    [Arguments("<x:is><x:t>abc</x:t><x:rPh sb=\"0\" eb=\"2\"><x:t>p</x:t></x:rPh>" +
               "<x:rPh sb=\"1\" eb=\"3\"><x:t>q</x:t></x:rPh></x:is>")]
    public async Task A_malformed_inline_string_fails_the_load_naming_the_cell(string inlineString)
    {
        using var source = WithCellA1($"<x:c r=\"A1\" t=\"inlineStr\">{inlineString}</x:c>");

        using var wb = new XLWorkbook(source);

        await Assert.That(() => wb.Worksheet("Sheet1")).Throws<PartStructureException>().WithMessageContaining("A1");
    }

    [Test]
    [Arguments("<x:is q:a=\"1\" xmlns:q=\"urn:q\"><x:r><x:t>a</x:t></x:r></x:is>", "a")]
    [Arguments("<x:is><x:t q:a=\"1\" xmlns:q=\"urn:q\">a<x:b/></x:t></x:is>", "a")]
    [Arguments("<x:is><x:r q:a=\"1\" xmlns:q=\"urn:q\"><x:t>a</x:t></x:r></x:is>", "a")]
    public async Task An_inline_string_with_a_namespace_declared_after_its_use_loads(string inlineString,
        string expected)
    {
        using var source = WithCellA1($"<x:c r=\"A1\" t=\"inlineStr\">{inlineString}</x:c>");

        using var wb = new XLWorkbook(source);

        await Assert.That(wb.Worksheet("Sheet1").Cell("A1").GetText()).IsEqualTo(expected);
    }

    [Test]
    [Arguments("<x:si><x:r><x:r><x:t>b</x:t></x:r></x:r></x:si>")]
    [Arguments("<x:si><x:r><x:rPr><x:b/></x:rPr></x:r></x:si>")]
    public async Task A_shared_string_with_a_run_without_text_fails_the_load_naming_the_cell(string item)
    {
        using var source = WithCellA1("<x:c r=\"A1\" t=\"inlineStr\"><x:is><x:t>a</x:t></x:is></x:c>");
        source.RewritePart("xl/sharedStrings.xml", xml => Regex.Replace(xml, "<x:si>.*?</x:si>", _ => item));

        using var wb = new XLWorkbook(source);

        await Assert.That(() => wb.Worksheet("Sheet1")).Throws<PartStructureException>().WithMessageContaining("C1");
    }

    [Test]
    [Arguments("a\rb")]
    [Arguments("a\r\nb")]
    [Arguments("a\nb")]
    [Arguments("\r")]
    public async Task Plain_text_with_line_breaks_survives_a_save_and_reload(string text)
    {
        using var saved = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            wb.AddWorksheet("Sheet1").Cell("A1").Value = text;
            wb.SaveAs(saved);
        }

        using var loaded = new XLWorkbook(saved);

        await Assert.That(Visible(loaded.Worksheet("Sheet1").Cell("A1").GetText())).IsEqualTo(Visible(text));
    }

    [Test]
    [Arguments("a\rb")]
    [Arguments("a\r\nb")]
    [Arguments("a\nb")]
    [Arguments("_x0041_\U0001F600")]
    public async Task Rich_text_runs_survive_a_save_and_reload(string text)
    {
        using var saved = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var richText = wb.AddWorksheet("Sheet1").Cell("A1").GetRichText();
            richText.AddText(text);
            richText.AddText("bold").SetBold();
            wb.SaveAs(saved);
        }

        using var loaded = new XLWorkbook(saved);
        var runs = loaded.Worksheet("Sheet1").Cell("A1").GetRichText().Select(r => Visible(r.Text)).ToArray();

        await Assert.That(runs).IsEquivalentTo(new[] { Visible(text), "bold" });
    }

    private static MemoryStream WithCellA1(string cellA1)
    {
        var package = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("Sheet1");
            ws.Cell("A1").Value = 1;
            ws.Cell("B1").Value = 2;
            ws.Cell("C1").Value = "shared";
            wb.SaveAs(package);
        }

        return package.RewriteSheet1(xml => Regex.Replace(xml, "<x:c r=\"A1\"[^>]*>.*?</x:c>", _ => cellA1));
    }

    private static string Visible(string s) => s.Replace("\r", "\\r").Replace("\n", "\\n");
}
