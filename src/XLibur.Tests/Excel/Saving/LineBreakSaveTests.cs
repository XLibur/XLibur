using System;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Xml.Linq;
using XLibur.Excel;
using XLibur.Excel.IO.Packaging;
using XLibur.Tests.Utils;

namespace XLibur.Tests.Excel.Saving;

/// <summary>
/// A line break saves to the same bytes on every OS (#1156). These tests check the bytes a save
/// writes, so a writer that follows <see cref="Environment.NewLine"/> fails them on Linux and macOS.
/// </summary>
public class LineBreakSaveTests
{
    private const string Text = "a\nb\rc\r\nd";

    private static readonly Regex LoneLineFeed = new("(?<!\r)\n");

    [Test]
    [Arguments("xl/sharedStrings.xml")]
    [Arguments("xl/comments1.xml")]
    [Arguments("xl/threadedComments/threadedComment.xml")]
    [Arguments("docProps/app.xml")]
    [Arguments("docProps/custom.xml")]
    public async Task Each_line_break_in_part_text_saves_as_crlf(string part)
    {
        using var saved = SaveWithLineBreaksEverywhere();
        var name = saved.PartNames().Single(n => n.Equals(part, StringComparison.OrdinalIgnoreCase));

        var xml = saved.ReadPart(name);

        await Assert.That(xml).Contains("a\r\nb\r\nc\r\nd");
        await Assert.That(LoneLineFeed.IsMatch(xml)).IsFalse();
    }

    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task Each_line_break_in_the_core_properties_saves_as_crlf(bool editCell)
    {
        using var source = SaveWithLineBreaksEverywhere();
        using var loaded = new XLWorkbook(source);
        loaded.Properties.Comments = "again\n" + Text;
        if (editCell)
            loaded.Worksheet("S").Cell("B1").Value = 1;

        foreach (var saved in new[] { source, Save(loaded) })
        {
            var xml = saved.ReadPartUnder("package/services/metadata/core-properties/");

            await Assert.That(xml).Contains("<dc:title>a\r\nb\r\nc\r\nd</dc:title>");
            await Assert.That(LoneLineFeed.IsMatch(xml)).IsFalse();
        }
    }

    [Test]
    [Arguments("x\ny", "x\r\ny")]
    [Arguments("\nx\n", "\r\nx\r\n")]
    [Arguments("x\r\ny", "x\r\ny")]
    [Arguments("x\ry", "x\ry")]
    [Arguments("xy", "xy")]
    public async Task Each_lone_line_feed_of_the_core_properties_is_made_crlf(string written, string expected)
    {
        using var part = new MemoryStream();
        part.Write(System.Text.Encoding.UTF8.GetBytes(written));

        CorePropertiesLineBreaks.WriteAsCrlf(part);

        await Assert.That(System.Text.Encoding.UTF8.GetString(part.ToArray())).IsEqualTo(expected);
    }

    [Test]
    public async Task Each_line_break_in_text_loads_back_as_a_line_feed()
    {
        using var saved = SaveWithLineBreaksEverywhere();

        using var loaded = new XLWorkbook(saved);
        var ws = loaded.Worksheet("S");

        await Assert.That(ws.Cell("A1").GetText()).IsEqualTo("a\nb\nc\nd");
        await Assert.That(loaded.CustomProperty("p").GetValue<string>()).IsEqualTo("a\nb\nc\nd");
        await Assert.That(loaded.Properties.Company).IsEqualTo("a\nb\nc\nd");
        await Assert.That(loaded.Properties.Title).IsEqualTo("a\nb\nc\nd");
    }

    [Test]
    [Arguments("h\nb", "h_x000a_b")]
    [Arguments("h\rb", "h_x000a_b")]
    [Arguments("h\r\nb", "h_x000a_b")]
    [Arguments("h_x000a_b", "h_x005f_x000a_b")]
    public async Task A_line_break_in_a_table_column_name_saves_as_excel_writes_it(string header, string saved)
    {
        using var package = SaveTable(header);

        var column = XDocument.Parse(package.ReadPart("xl/tables/table1.xml")).Descendants()
            .First(e => e.Name.LocalName == "tableColumn");

        await Assert.That(column.Attribute("name")!.Value).IsEqualTo(saved);
    }

    [Test]
    [Arguments("h\nb", "h\nb")]
    [Arguments("h\r\nb", "h\nb")]
    [Arguments("h_x000a_b", "h_x000a_b")]
    public async Task A_table_column_name_with_a_line_break_loads_to_match_its_header_cell(string header,
        string loaded)
    {
        using var package = SaveTable(header);

        using var wb = new XLWorkbook(package);
        var table = wb.Worksheet("S").Table("Tbl");

        await Assert.That(table.Fields.First().Name).IsEqualTo(loaded);
        await Assert.That(table.Field(loaded).TotalsRowFunction).IsEqualTo(XLTotalsRowFunction.Sum);
    }

    [Test]
    [Arguments("a\nb")]
    [Arguments("a\rb")]
    [Arguments("a\r\nb")]
    public async Task Text_with_any_line_break_wraps(string text)
    {
        using var wb = new XLWorkbook();
        var cell = wb.AddWorksheet("S").Cell("A1");

        cell.Value = text;

        await Assert.That(cell.Style.Alignment.WrapText).IsTrue();
    }

    private static MemoryStream SaveWithLineBreaksEverywhere()
    {
        var saved = new MemoryStream();
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("S");
        ws.Cell("A1").Value = Text;
        ws.Cell("A2").CreateComment().AddText(Text);
        ws.Cell("A3").CreateThreadedComment(wb.Persons.Add("P"), Text);
        wb.CustomProperties.Add("p", Text);
        wb.Properties.Company = Text;
        wb.Properties.Title = Text;
        wb.SaveAs(saved);
        return saved;
    }

    private static MemoryStream Save(XLWorkbook wb)
    {
        var saved = new MemoryStream();
        wb.SaveAs(saved);
        return saved;
    }

    private static MemoryStream SaveTable(string header)
    {
        var saved = new MemoryStream();
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("S");
        ws.Cell("A1").Value = header;
        ws.Cell("A2").Value = 1;
        var table = ws.Range("A1:A2").CreateTable("Tbl");
        table.ShowTotalsRow = true;
        table.Field(0).TotalsRowFunction = XLTotalsRowFunction.Sum;
        wb.SaveAs(saved);
        return saved;
    }
}
