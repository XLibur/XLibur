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
    [Arguments("<is><t>plain</t></is>", "plain")]
    [Arguments("<is><t xml:space=\"preserve\">  both ends  </t></is>", "  both ends  ")]
    [Arguments("<is><t xml:space=\"preserve\">   </t></is>", "   ")]
    [Arguments("<is><t>   </t></is>", "")]
    [Arguments("<is/>", "")]
    [Arguments("<is></is>", "")]
    [Arguments("<is><t/></is>", "")]
    [Arguments("<is>\r\n  <t>indented</t>\r\n</is>", "indented")]
    [Arguments("<is><!-- a comment --><t>after a comment</t></is>", "after a comment")]
    [Arguments("<is><t>a &amp; b &lt;c&gt; &#x41;</t></is>", "a & b <c> A")]
    [Arguments("<is><t><![CDATA[<cdata>]]></t></is>", "<cdata>")]
    [Arguments("<is><t>a<![CDATA[b]]>c</t></is>", "a")]
    [Arguments("<is><t>a<b/>c</t></is>", "a")]
    [Arguments("<is><t>a<r><t>z</t></r>c</t></is>", "a")]
    [Arguments("<is><t>a<q:b xmlns:q=\"urn:q\">in</q:b>c</t></is>", "a")]
    [Arguments("<is><t><b/></t></is>", "")]
    [Arguments("<is><t><b/>c</t></is>", "c")]
    [Arguments("<is><t><!--c--><b/>c</t></is>", "c")]
    [Arguments("<is><t>  <b/>c</t></is>", "c")]
    [Arguments("<is><t><r><rPr><b/></rPr><t>z<i/></t></r>after</t></is>", "after")]
    [Arguments("<is><t>_x00<!--c-->41_</t></is>", "A")]
    [Arguments("<is><t>_x00<!--c-->41_<b/></t></is>", "A")]
    [Arguments("<is><t xml:space=\"preserve\">  <b/>c</t></is>", "  ")]
    [Arguments("<is><t xml:space=\"preserve\"><b/>  </t></is>", "  ")]
    [Arguments("<is><t>a&#13;b<b/></t></is>", "a\nb")]
    [Arguments("<is><t><b/>a&#13;b</t></is>", "a\nb")]
    [Arguments("<is><t xmlns:q=\"urn:q\"><q:b/>c</t></is>", "c")]
    [Arguments("<is xmlns=\"" + MainNamespace + "\"><t><b/>c</t></is>", "c")]
    [Arguments("<is xmlns=\"" + MainNamespace + "\"><t xmlns=\"" + MainNamespace + "\"><b/>c</t></is>", "c")]
    [Arguments("<is xml:space=\"preserve\"><t><b/>  </t></is>", "  ")]
    [Arguments("<y:is xmlns:y=\"" + MainNamespace + "\"><y:t><y:b/>c</y:t></y:is>", "c")]
    [Arguments("<is><t>a_x000D_b_x0041_</t></is>", "a\rbA")]
    [Arguments("<is xmlns=\"" + MainNamespace + "\"><t>default namespace</t></is>", "default namespace")]
    [Arguments("<y:is xmlns:y=\"" + MainNamespace + "\"><y:t>other prefix</y:t></y:is>", "other prefix")]
    [Arguments("<is><t>text</t><phoneticPr fontId=\"0\"/></is>", "text")]
    public async Task An_inline_string_loads_its_text(string inlineString, string expected)
    {
        using var source = WithCellA1($"<c r=\"A1\" t=\"inlineStr\">{inlineString}</c>");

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

        using var source = package.RewriteSheet1(xml => Regex.Replace(xml, "<c r=\"(A1|B1)\"[^>]*>.*?</c>",
            m => m.Groups[1].Value == "A1"
                ? "<c r=\"A1\" t=\"inlineStr\"><is><t>ok</t></is></c>"
                : "<c r=\"B1\" t=\"inlineStr\"><is><t>a<b/>c</t></is></c>"));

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
        using var source = WithCellA1($"<c r=\"A1\" t=\"inlineStr\"><is><t>{sections}</t></is></c>");

        using var wb = new XLWorkbook(source);
        var ws = wb.Worksheet("Sheet1");

        await Assert.That(ws.Cell("A1").GetText()).IsEqualTo("00000" + new string('x', 95));
        await Assert.That(ws.Cell("B1").GetDouble()).IsEqualTo(2);
    }

    [Test]
    public async Task A_carriage_return_written_as_a_character_reference_loads_as_in_a_shared_string()
    {
        const string text = "a&#13;&#10;b&#13;c";
        using var source = WithCellA1($"<c r=\"A1\" t=\"inlineStr\"><is><t>{text}</t></is></c>");
        source.RewritePart("xl/sharedStrings.xml", xml => xml.Replace("<t>shared</t>", $"<t>{text}</t>",
            StringComparison.Ordinal));

        using var wb = new XLWorkbook(source);
        var ws = wb.Worksheet("Sheet1");

        await Assert.That(Visible(ws.Cell("C1").GetText())).IsEqualTo(Visible("a\r\nb\rc"));
        await Assert.That(Visible(ws.Cell("A1").GetText())).IsEqualTo(Visible(ws.Cell("C1").GetText()));
    }

    [Test]
    public async Task An_inline_string_of_runs_loads_as_rich_text()
    {
        using var source = WithCellA1("<c r=\"A1\" t=\"inlineStr\"><is>" +
            "<r><t xml:space=\"preserve\">plain_x0041_ </t></r>" +
            "<r><rPr><b/></rPr><t>bold</t></r></is></c>");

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
        using var source = WithCellA1("<c r=\"A1\" t=\"inlineStr\"><is>" +
            "<r><t>漢</t></r><r><rPr><b/></rPr><t>字</t></r>" +
            "<rPh sb=\"0\" eb=\"2\"><t>かんじ</t></rPh><phoneticPr fontId=\"0\"/></is></c>");

        using var wb = new XLWorkbook(source);
        var a1 = wb.Worksheet("Sheet1").Cell("A1");

        await Assert.That(a1.GetText()).IsEqualTo("漢字");
        await Assert.That(a1.GetRichText().HasPhonetics).IsTrue();
        await Assert.That(a1.GetRichText().Phonetics.Single().Text).IsEqualTo("かんじ");
    }

    [Test]
    public async Task An_inline_string_in_a_formula_cell_loads_as_its_cached_value()
    {
        using var source = WithCellA1("<c r=\"A1\" t=\"inlineStr\"><f>\"in\"&amp;\"line\"</f>" +
            "<is><t>inline</t></is></c>");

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

        return package.RewriteSheet1(xml => Regex.Replace(xml, "<c r=\"A1\"[^>]*>.*?</c>", _ => cellA1));
    }

    /// <summary>
    /// A cell whose inline string has an element <paramref name="depth"/> levels below
    /// <c>&lt;is&gt;</c>: the <c>&lt;t&gt;</c>, then one <c>&lt;b&gt;</c> inside another.
    /// </summary>
    private static string NestedInlineString(int depth)
    {
        var levels = depth - 1;
        return "<c r=\"A1\" t=\"inlineStr\"><is><t>a" + string.Concat(Enumerable.Repeat("<b>", levels)) +
               string.Concat(Enumerable.Repeat("</b>", levels)) + "</t></is></c>";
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

        return package.RewriteSheet1(xml => Regex.Replace(xml, "<c r=\"A(\\d+)\"[^>]*>.*?</c>",
            m => $"<c r=\"A{m.Groups[1].Value}\" t=\"inlineStr\"><is><t>Item {m.Groups[1].Value}</t></is></c>"));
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
