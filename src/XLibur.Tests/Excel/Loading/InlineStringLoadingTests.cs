using System;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using XLibur.Excel;
using XLibur.Excel.IO;
using XLibur.Tests.Utils;

namespace XLibur.Tests.Excel.Loading;

public class InlineStringLoadingTests
{
    private const string MainNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    private const int NestingLimit = 64;

    [Test]
    [Arguments("<x:is><x:t>plain</x:t></x:is>", "plain")]
    [Arguments("<x:is><x:t xml:space=\"preserve\">  both ends  </x:t></x:is>", "  both ends  ")]
    [Arguments("<x:is><x:t xml:space=\"preserve\">   </x:t></x:is>", "   ")]
    [Arguments("<x:is><x:t>   </x:t></x:is>", "")]
    [Arguments("<x:is/>", "")]
    [Arguments("<x:is></x:is>", "")]
    [Arguments("<x:is><x:t/></x:is>", "")]
    [Arguments("<x:is>\r\n  <x:t>indented</x:t>\r\n</x:is>", "indented")]
    [Arguments("<x:is><!-- a comment --><x:t>after a comment</x:t></x:is>", "after a comment")]
    [Arguments("<x:is><x:t>a &amp; b &lt;c&gt; &#x41;</x:t></x:is>", "a & b <c> A")]
    [Arguments("<x:is><x:t><![CDATA[<cdata>]]></x:t></x:is>", "<cdata>")]
    [Arguments("<x:is><x:t>a<![CDATA[b]]>c</x:t></x:is>", "a")]
    [Arguments("<x:is><x:t>a<x:b/>c</x:t></x:is>", "a")]
    [Arguments("<x:is><x:t>a<x:r><x:t>z</x:t></x:r>c</x:t></x:is>", "a")]
    [Arguments("<x:is><x:t>a<q:b xmlns:q=\"urn:q\">in</q:b>c</x:t></x:is>", "a")]
    [Arguments("<x:is><x:t><x:b/></x:t></x:is>", "")]
    [Arguments("<x:is><x:t><x:b/>c</x:t></x:is>", "c")]
    [Arguments("<x:is><x:t><!--c--><x:b/>c</x:t></x:is>", "c")]
    [Arguments("<x:is><x:t>  <x:b/>c</x:t></x:is>", "c")]
    [Arguments("<x:is><x:t><x:r><x:rPr><x:b/></x:rPr><x:t>z<x:i/></x:t></x:r>after</x:t></x:is>", "after")]
    [Arguments("<x:is><x:t>_x00<!--c-->41_</x:t></x:is>", "A")]
    [Arguments("<x:is><x:t>_x00<!--c-->41_<x:b/></x:t></x:is>", "A")]
    [Arguments("<x:is><x:t xml:space=\"preserve\">  <x:b/>c</x:t></x:is>", "  ")]
    [Arguments("<x:is><x:t xml:space=\"preserve\"><x:b/>  </x:t></x:is>", "  ")]
    [Arguments("<x:is><x:t>a&#13;b<x:b/></x:t></x:is>", "a\nb")]
    [Arguments("<x:is><x:t><x:b/>a&#13;b</x:t></x:is>", "a\nb")]
    [Arguments("<x:is><x:t xmlns:q=\"urn:q\"><q:b/>c</x:t></x:is>", "c")]
    [Arguments("<x:is><x:t>a<x:b/></x:t><x:rPh sb=\"0\" eb=\"1\"><x:t>p</x:t></x:rPh></x:is>", "a")]
    [Arguments("<is xmlns=\"" + MainNamespace + "\"><t><b/>c</t></is>", "c")]
    [Arguments("<is xmlns=\"" + MainNamespace + "\"><t xmlns=\"" + MainNamespace + "\"><b/>c</t></is>", "c")]
    [Arguments("<x:is xml:space=\"preserve\"><x:t><x:b/>  </x:t></x:is>", "  ")]
    [Arguments("<y:is xmlns:y=\"" + MainNamespace + "\"><y:t><y:b/>c</y:t></y:is>", "c")]
    [Arguments("<x:is><x:t>a_x000D_b_x0041_</x:t></x:is>", "a\rbA")]
    [Arguments("<is xmlns=\"" + MainNamespace + "\"><t>default namespace</t></is>", "default namespace")]
    [Arguments("<y:is xmlns:y=\"" + MainNamespace + "\"><y:t>other prefix</y:t></y:is>", "other prefix")]
    [Arguments("<x:is><x:t>漢字</x:t><x:rPh sb=\"0\" eb=\"2\"><x:t>かんじ</x:t></x:rPh><x:phoneticPr fontId=\"0\"/></x:is>", "漢字")]
    [Arguments("<x:is><x:t>text</x:t><x:phoneticPr fontId=\"0\"/></x:is>", "text")]
    public async Task An_inline_string_loads_its_text(string inlineString, string expected)
    {
        using var source = WithCellA1($"<x:c r=\"A1\" t=\"inlineStr\">{inlineString}</x:c>");

        using var wb = new XLWorkbook(source);
        var ws = wb.Worksheet("Sheet1");

        await Assert.That(ws.Cell("A1").DataType).IsEqualTo(XLDataType.Text);
        await Assert.That(Visible(ws.Cell("A1").GetText())).IsEqualTo(Visible(expected));
        await Assert.That(ws.Cell("A1").HasRichText).IsFalse();
        await Assert.That(ws.Cell("B1").GetDouble()).IsEqualTo(2);
    }

    [Test]
    public async Task An_element_inside_the_last_inline_string_of_a_row_does_not_stop_the_rows_after_it()
    {
        var package = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("Sheet1");
            ws.Cell("A1").Value = 1;
            ws.Cell("B1").Value = 2;
            ws.Cell("A2").Value = 3;
            wb.SaveAs(package);
        }

        using var source = package.RewriteSheet1(xml => Regex.Replace(xml, "<x:c r=\"(A1|B1)\"[^>]*>.*?</x:c>",
            m => m.Groups[1].Value == "A1"
                ? "<x:c r=\"A1\" t=\"inlineStr\"><x:is><x:t>ok</x:t></x:is></x:c>"
                : "<x:c r=\"B1\" t=\"inlineStr\"><x:is><x:t>a<x:b/>c</x:t></x:is></x:c>"));

        using var loaded = new XLWorkbook(source);
        var sheet = loaded.Worksheet("Sheet1");

        await Assert.That(sheet.Cell("A1").GetText()).IsEqualTo("ok");
        await Assert.That(sheet.Cell("B1").GetText()).IsEqualTo("a");
        await Assert.That(sheet.Cell("A2").GetDouble()).IsEqualTo(3);
    }

    [Test]
    public async Task A_text_of_many_cdata_sections_loads_its_first_section()
    {
        var sections = string.Concat(Enumerable.Range(0, 10_000)
            .Select(i => $"<![CDATA[{i:D5}{new string('x', 95)}]]>"));
        using var source = WithCellA1($"<x:c r=\"A1\" t=\"inlineStr\"><x:is><x:t>{sections}</x:t></x:is></x:c>");

        using var wb = new XLWorkbook(source);
        var ws = wb.Worksheet("Sheet1");

        await Assert.That(ws.Cell("A1").GetText()).IsEqualTo("00000" + new string('x', 95));
        await Assert.That(ws.Cell("B1").GetDouble()).IsEqualTo(2);
    }

    [Test]
    public async Task A_carriage_return_written_as_a_character_reference_loads_as_in_a_shared_string()
    {
        const string text = "a&#13;&#10;b&#13;c";
        using var source = WithCellA1($"<x:c r=\"A1\" t=\"inlineStr\"><x:is><x:t>{text}</x:t></x:is></x:c>");
        source.RewritePart("xl/sharedStrings.xml", xml => xml.Replace("<x:t>shared</x:t>", $"<x:t>{text}</x:t>",
            StringComparison.Ordinal));

        using var wb = new XLWorkbook(source);
        var ws = wb.Worksheet("Sheet1");

        await Assert.That(Visible(ws.Cell("C1").GetText())).IsEqualTo(Visible("a\r\nb\rc"));
        await Assert.That(Visible(ws.Cell("A1").GetText())).IsEqualTo(Visible(ws.Cell("C1").GetText()));
    }

    [Test]
    public async Task An_inline_string_of_runs_loads_as_rich_text()
    {
        using var source = WithCellA1("<x:c r=\"A1\" t=\"inlineStr\"><x:is>" +
            "<x:r><x:t xml:space=\"preserve\">plain_x0041_ </x:t></x:r>" +
            "<x:r><x:rPr><x:b/></x:rPr><x:t>bold</x:t></x:r></x:is></x:c>");

        using var wb = new XLWorkbook(source);
        var a1 = wb.Worksheet("Sheet1").Cell("A1");

        await Assert.That(a1.GetText()).IsEqualTo("plainA bold");
        await Assert.That(a1.HasRichText).IsTrue();
        await Assert.That(a1.GetRichText().Select(r => $"{r.Text}{(r.Bold ? "/b" : "")}").ToArray())
            .IsEquivalentTo(new[] { "plainA ", "bold/b" });
        await Assert.That(wb.Worksheet("Sheet1").Cell("B1").GetDouble()).IsEqualTo(2);
    }

    [Test]
    public async Task An_inline_string_of_runs_keeps_its_phonetic_guide()
    {
        using var source = WithCellA1("<x:c r=\"A1\" t=\"inlineStr\"><x:is>" +
            "<x:r><x:t>漢</x:t></x:r><x:r><x:rPr><x:b/></x:rPr><x:t>字</x:t></x:r>" +
            "<x:rPh sb=\"0\" eb=\"2\"><x:t>かんじ</x:t></x:rPh><x:phoneticPr fontId=\"0\"/></x:is></x:c>");

        using var wb = new XLWorkbook(source);
        var a1 = wb.Worksheet("Sheet1").Cell("A1");

        await Assert.That(a1.GetText()).IsEqualTo("漢字");
        await Assert.That(a1.GetRichText().HasPhonetics).IsTrue();
        await Assert.That(a1.GetRichText().Phonetics.Single().Text).IsEqualTo("かんじ");
    }

    [Test]
    public async Task An_inline_string_in_a_formula_cell_loads_as_its_cached_value()
    {
        using var source = WithCellA1("<x:c r=\"A1\" t=\"inlineStr\"><x:f>\"in\"&amp;\"line\"</x:f>" +
            "<x:is><x:t>inline</x:t></x:is></x:c>");

        using var wb = new XLWorkbook(source);
        var a1 = wb.Worksheet("Sheet1").Cell("A1");

        await Assert.That(a1.FormulaA1).IsEqualTo("\"in\"&\"line\"");
        await Assert.That(a1.CachedValue.GetText()).IsEqualTo("inline");
        await Assert.That(wb.Worksheet("Sheet1").Cell("B1").GetDouble()).IsEqualTo(2);
    }

    [Test]
    public async Task An_inline_string_in_a_strict_workbook_loads_its_text()
    {
        using var source = new MemoryStream();
        using (var fixture = TestHelper.GetStreamFromResource(
                   TestHelper.GetResourcePath(@"TryToLoad\LO\xlsx\universal-content-strict.xlsx")))
            fixture.CopyTo(source);

        source.RewriteSheet1(xml => xml.Replace("<c r=\"C4\">",
            "<c r=\"A4\" t=\"inlineStr\"><is><t>strict plain</t></is></c>" +
            "<c r=\"B4\" t=\"inlineStr\"><is><r><t>strict </t></r><r><rPr><b/></rPr><t>rich</t></r></is></c>" +
            "<c r=\"C4\">", StringComparison.Ordinal));

        using var wb = new XLWorkbook(source);
        var ws = wb.Worksheet(1);

        await Assert.That(ws.Cell("A4").GetText()).IsEqualTo("strict plain");
        await Assert.That(ws.Cell("B4").GetText()).IsEqualTo("strict rich");
        await Assert.That(ws.Cell("B4").GetRichText().Last().Bold).IsTrue();
        await Assert.That(ws.Cell("C4").FormulaA1).IsEqualTo("C1+C2");
    }

    [Test]
    public async Task An_inline_string_with_markup_in_its_text_in_a_strict_workbook_loads_its_text()
    {
        using var source = new MemoryStream();
        using (var fixture = TestHelper.GetStreamFromResource(
                   TestHelper.GetResourcePath(@"TryToLoad\LO\xlsx\universal-content-strict.xlsx")))
            fixture.CopyTo(source);

        source.RewriteSheet1(xml => xml.Replace("<c r=\"C4\">",
            "<c r=\"A4\" t=\"inlineStr\"><is><t>strict<b/>after</t></is></c>" +
            "<c r=\"B4\" t=\"inlineStr\"><is><t><b/>after</t></is></c>" +
            "<c r=\"C4\">", StringComparison.Ordinal));

        using var wb = new XLWorkbook(source);
        var ws = wb.Worksheet(1);

        await Assert.That(ws.Cell("A4").GetText()).IsEqualTo("strict");
        await Assert.That(ws.Cell("B4").GetText()).IsEqualTo("after");
        await Assert.That(ws.Cell("C4").FormulaA1).IsEqualTo("C1+C2");
    }

    [Test]
    public async Task An_inline_string_nested_as_deep_as_the_limit_loads_its_text()
    {
        using var source = WithCellA1(NestedInlineString(NestingLimit));

        using var wb = new XLWorkbook(source);

        await Assert.That(wb.Worksheet("Sheet1").Cell("A1").GetText()).IsEqualTo("a");
    }

    [Test]
    public async Task An_inline_string_nested_one_level_past_the_limit_fails_the_load()
    {
        using var source = WithCellA1(NestedInlineString(NestingLimit + 1));

        using var wb = new XLWorkbook(source);

        await Assert.That(() => wb.Worksheet("Sheet1")).Throws<PartStructureException>().WithMessageContaining("A1");
    }

    [Test]
    public async Task An_inline_string_nested_thousands_deep_fails_the_load_instead_of_overflowing_the_stack()
    {
        using var source = WithCellA1(NestedInlineString(100_000));

        using var wb = new XLWorkbook(source);

        await Assert.That(() => wb.Worksheet("Sheet1")).Throws<PartStructureException>().WithMessageContaining("A1");
    }

    [Test]
    public async Task A_plain_inline_string_costs_little_to_load()
    {
        using var small = PlainInlineStrings(cells: 1_000);
        using var large = PlainInlineStrings(cells: 3_000);

        var perCell = (LoadAllocation(large) - LoadAllocation(small)) / 2_000;

        await Assert.That(perCell).IsLessThan(1_000);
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

    /// <summary>
    /// A cell whose inline string has an element <paramref name="depth"/> levels below
    /// <c>&lt;is&gt;</c>: the <c>&lt;t&gt;</c>, then one <c>&lt;b&gt;</c> inside another.
    /// </summary>
    private static string NestedInlineString(int depth)
    {
        var levels = depth - 1;
        return "<x:c r=\"A1\" t=\"inlineStr\"><x:is><x:t>a" + string.Concat(Enumerable.Repeat("<x:b>", levels)) +
               string.Concat(Enumerable.Repeat("</x:b>", levels)) + "</x:t></x:is></x:c>";
    }

    private static MemoryStream PlainInlineStrings(int cells)
    {
        var package = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("Sheet1");
            for (var row = 1; row <= cells; row++)
                ws.Cell(row, 1).Value = row;

            wb.SaveAs(package);
        }

        return package.RewriteSheet1(xml => Regex.Replace(xml, "<x:c r=\"A(\\d+)\"[^>]*>.*?</x:c>",
            m => $"<x:c r=\"A{m.Groups[1].Value}\" t=\"inlineStr\"><x:is><x:t>Item {m.Groups[1].Value}</x:t></x:is></x:c>"));
    }

    private static long LoadAllocation(MemoryStream package)
    {
        LoadAndRead(package);

        GC.Collect();
        GC.WaitForPendingFinalizers();
        GC.Collect();

        var before = GC.GetAllocatedBytesForCurrentThread();
        LoadAndRead(package);
        return GC.GetAllocatedBytesForCurrentThread() - before;
    }

    private static string Visible(string s) => s.Replace("\r", "\\r").Replace("\n", "\\n");

    private static void LoadAndRead(MemoryStream package)
    {
        package.Position = 0;
        using var wb = new XLWorkbook(package);
        if (wb.Worksheet(1).Cell("A1").GetText() != "Item 1")
            throw new InvalidOperationException("The sheet's cells were not read.");
    }
}
