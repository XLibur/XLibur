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
    [Arguments("<x:is><x:t>漢字</x:t><x:rPh sb=\"0\" eb=\"2\"><x:t>かんじ</x:t></x:rPh><x:phoneticPr fontId=\"0\"/></x:is>",
        "漢字", "かんじ")]
    [Arguments("<x:is><x:t>a<x:b/></x:t><x:rPh sb=\"0\" eb=\"1\"><x:t>p</x:t></x:rPh></x:is>", "a", "p")]
    public async Task A_plain_inline_string_keeps_its_phonetic_guide(string inlineString, string text,
        string phonetic)
    {
        using var source = WithCellA1($"<x:c r=\"A1\" t=\"inlineStr\">{inlineString}</x:c>");

        using var wb = new XLWorkbook(source);
        var ws = wb.Worksheet("Sheet1");
        var a1 = ws.Cell("A1");

        await Assert.That(a1.GetText()).IsEqualTo(text);
        await Assert.That(a1.GetRichText().HasPhonetics).IsTrue();
        await Assert.That(a1.GetRichText().Phonetics.Single().Text).IsEqualTo(phonetic);
        await Assert.That(ws.Cell("B1").GetDouble()).IsEqualTo(2);
    }

    [Test]
    public async Task A_plain_inline_string_loads_its_phonetic_guide_as_a_shared_string_does()
    {
        const string guide = "<x:rPh sb=\"0\" eb=\"2\"><x:t>かんじ</x:t></x:rPh><x:phoneticPr fontId=\"0\"/>";
        using var source = WithCellA1($"<x:c r=\"A1\" t=\"inlineStr\"><x:is><x:t>漢字</x:t>{guide}</x:is></x:c>");
        source.RewritePart("xl/sharedStrings.xml",
            xml => xml.Replace("<x:t>shared</x:t>", $"<x:t>漢字</x:t>{guide}", StringComparison.Ordinal));

        using var wb = new XLWorkbook(source);
        var ws = wb.Worksheet("Sheet1");

        await Assert.That(ws.Cell("A1").HasRichText).IsEqualTo(ws.Cell("C1").HasRichText);
        await Assert.That(ws.Cell("A1").GetRichText().Phonetics.Single().Text)
            .IsEqualTo(ws.Cell("C1").GetRichText().Phonetics.Single().Text);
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

        await Assert.That(() => wb.Worksheet("Sheet1").Cell("A1").Value).Throws<PartStructureException>().WithMessageContaining("A1");
    }

    [Test]
    [Arguments("2024-01-31T00:00:00", 2024, 1, 31, 0, 0, 0)]
    [Arguments("2024-01-31T13:45:10", 2024, 1, 31, 13, 45, 10)]
    [Arguments("2024-01-31T13:45:10.250", 2024, 1, 31, 13, 45, 10)]
    [Arguments("2024-01-31T13:45:10Z", 2024, 1, 31, 13, 45, 10)]
    [Arguments("2024-01-31T13:45", 2024, 1, 31, 13, 45, 0)]
    [Arguments("2024-01-31", 2024, 1, 31, 0, 0, 0)]
    [Arguments("2026-11-06T12:00:00.000Z", 2026, 11, 6, 12, 0, 0)]
    [Arguments("2026-11-06T12:00:00.123456Z", 2026, 11, 6, 12, 0, 0)]
    [Arguments("2026-11-06T12:00:00.123456789", 2026, 11, 6, 12, 0, 0)]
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
    [Arguments("12:00:00", 0.5)]
    [Arguments("12:00", 0.5)]
    [Arguments("08:30", 8.5 / 24)]
    [Arguments("18:00:00.5", (18 * 3600 + 0.5) / 86400)]
    [Arguments("00:00", 0.0)]
    public async Task A_date_cell_with_a_time_alone_loads_as_that_serial_like_excel(string time, double serial)
    {
        using var source = WithCellA1($"<x:c r=\"A1\" t=\"d\"><x:v>{time}</x:v></x:c>");

        using var wb = new XLWorkbook(source);
        var value = wb.Worksheet("Sheet1").Cell("A1").Value;

        await Assert.That(value.Type).IsEqualTo(XLDataType.DateTime);
        await Assert.That(value.GetUnifiedNumber()).IsEqualTo(serial).Within(1e-9);
    }

    [Test]
    public async Task A_date_cell_with_a_fraction_past_seven_digits_loads_to_the_millisecond()
    {
        using var source = WithCellA1("<x:c r=\"A1\" t=\"d\"><x:v>2026-11-06T12:00:00.123456789</x:v></x:c>");

        using var wb = new XLWorkbook(source);
        var value = wb.Worksheet("Sheet1").Cell("A1").GetDateTime();

        await Assert.That(value.AddTicks(-(value.Ticks % TimeSpan.TicksPerMillisecond)))
            .IsEqualTo(new DateTime(2026, 11, 6, 12, 0, 0, 123, DateTimeKind.Unspecified));
    }

    [Test]
    [Arguments("24:00")]
    [Arguments("12:60")]
    [Arguments("12:00Z")]
    [Arguments("not a date")]
    [Arguments("2024-01-31T13:45:10+02:00")]
    [Arguments("0050-01-31")]
    public async Task A_date_cell_with_a_value_that_is_not_a_date_fails_the_load_naming_the_cell(string value)
    {
        using var source = WithCellA1($"<x:c r=\"A1\" t=\"d\"><x:v>{value}</x:v></x:c>");

        using var wb = new XLWorkbook(source);

        await Assert.That(() => wb.Worksheet("Sheet1").Cell("A1").Value).Throws<PartStructureException>().WithMessageContaining("A1");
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

        await Assert.That(() => wb.Worksheet("Sheet1").Cell("A1").Value).Throws<PartStructureException>().WithMessageContaining("A1");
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

        await Assert.That(() => wb.Worksheet("Sheet1").Cell("A1").Value).Throws<PartStructureException>().WithMessageContaining("C1");
    }

    [Test]
    [Arguments("a\rb", "a\nb")]
    [Arguments("a\r\nb", "a\nb")]
    [Arguments("a\nb", "a\nb")]
    [Arguments("\r", "\n")]
    public async Task Each_line_break_of_plain_text_loads_back_as_a_line_feed(string text, string expected)
    {
        using var saved = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            wb.AddWorksheet("Sheet1").Cell("A1").Value = text;
            wb.SaveAs(saved);
        }

        using var loaded = new XLWorkbook(saved);

        await Assert.That(Visible(loaded.Worksheet("Sheet1").Cell("A1").GetText())).IsEqualTo(Visible(expected));
    }

    [Test]
    [Arguments("a\rb", "a\nb")]
    [Arguments("a\r\nb", "a\nb")]
    [Arguments("a\nb", "a\nb")]
    [Arguments("_x0041_\U0001F600", "_x0041_\U0001F600")]
    public async Task A_rich_text_run_loads_back_as_plain_text_does(string text, string expected)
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

        await Assert.That(runs).IsEquivalentTo(new[] { Visible(expected), "bold" });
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
