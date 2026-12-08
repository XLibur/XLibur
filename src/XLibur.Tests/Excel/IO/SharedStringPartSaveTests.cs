using System;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Xml.Linq;
using XLibur.Excel;
using XLibur.Excel.IO;
using XLibur.Tests.Utils;

namespace XLibur.Tests.Excel.IO;

public class SharedStringPartSaveTests
{
    private static readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    private static readonly string Emoji = char.ConvertFromUtf32(0x1F600);

    private static readonly string[] PlainTexts =
    [
        "plain",
        "a & b < c > d",
        "\"quoted\" and 'single'",
        "tab\there",
        "  padded  ",
        " lead",
        "trail ",
        "line1\nline2",
        "a\u0001b",
        "_x0041_",
        "pre_x000D_post",
        "smile " + Emoji + " end",
        "\u00FC\u00E9\u4E2D\u6587",
        new string('&', 32_767),
    ];

    [Test]
    public async Task Plain_texts_round_trip()
    {
        using var saved = Save(ws =>
        {
            for (var i = 0; i < PlainTexts.Length; i++)
                ws.Cell(i + 1, 1).Value = PlainTexts[i];
        });

        using var loaded = new XLWorkbook(saved);
        var ws = loaded.Worksheet(1);
        for (var i = 0; i < PlainTexts.Length; i++)
            await Assert.That(ws.Cell(i + 1, 1).GetText()).IsEqualTo(PlainTexts[i]);
    }

    [Test]
    public async Task Rich_text_and_phonetics_survive_between_plain_texts()
    {
        using var saved = Save(ws =>
        {
            ws.Cell("A1").Value = "before";
            var rich = ws.Cell("A2").GetRichText();
            rich.AddText("bold & ").SetBold();
            rich.AddText("italic").SetItalic();
            var phonetic = ws.Cell("A3").GetRichText();
            phonetic.AddText("kanji");
            phonetic.Phonetics.Add("kana", 0, 5);
            ws.Cell("A4").Value = "after";
        });

        using var loaded = new XLWorkbook(saved);
        var ws = loaded.Worksheet(1);
        await Assert.That(ws.Cell("A1").GetText()).IsEqualTo("before");
        await Assert.That(ws.Cell("A4").GetText()).IsEqualTo("after");

        var runs = ws.Cell("A2").GetRichText().ToList();
        await Assert.That(runs.Select(r => r.Text)).IsEquivalentTo(["bold & ", "italic"]);
        await Assert.That(runs[0].Bold).IsTrue();
        await Assert.That(runs[1].Italic).IsTrue();

        var phonetics = ws.Cell("A3").GetRichText().Phonetics.Single();
        await Assert.That(ws.Cell("A3").GetText()).IsEqualTo("kanji");
        await Assert.That(phonetics.Text).IsEqualTo("kana");
        await Assert.That(phonetics.Start).IsEqualTo(0);
        await Assert.That(phonetics.End).IsEqualTo(5);
    }

    [Test]
    public async Task The_part_is_well_formed_with_one_item_per_distinct_text()
    {
        var count = 4 * Utf8SheetDataWriter.BufferSize / "<x:si><x:t>Item 0</x:t></x:si>".Length;
        using var saved = Save(ws =>
        {
            for (var i = 0; i < count; i++)
                ws.Cell(i + 1, 1).Value = i % 7 == 0 ? $"tab\t{i} & <{i}>" : $"Item {i}";

            ws.Cell(1, 2).Value = "Item 1";
            ws.Cell(2, 2).GetRichText().AddText("rich").SetBold();
        });

        var sst = XDocument.Parse(saved.ReadPart("xl/sharedStrings.xml")).Root!;
        await Assert.That(sst.Name).IsEqualTo(Main + "sst");
        await Assert.That(sst.Elements().All(e => e.Name == Main + "si")).IsTrue();
        await Assert.That(sst.Elements().Count()).IsEqualTo(count + 1);
    }

    [Test]
    public async Task Line_breaks_are_written_as_crlf_on_every_os()
    {
        using var saved = Save(ws =>
        {
            ws.Cell("A1").Value = "lf\nend";
            ws.Cell("A2").Value = "cr\rend";
            ws.Cell("A3").Value = "crlf\r\nend";
        });

        var sst = saved.ReadPart("xl/sharedStrings.xml");
        await Assert.That(sst).Contains("lf\r\nend");
        await Assert.That(sst).Contains("cr\r\nend");
        await Assert.That(sst).Contains("crlf\r\nend");
    }

    [Test]
    public async Task A_workbook_without_text_saves_and_loads()
    {
        using var saved = Save(ws => ws.Cell("A1").Value = 1);

        if (saved.TryReadPart("xl/sharedStrings.xml", out var xml))
            await Assert.That(XDocument.Parse(xml).Root!.Elements().Count()).IsEqualTo(0);

        using var loaded = new XLWorkbook(saved);
        await Assert.That(loaded.Worksheet(1).Cell("A1").GetDouble()).IsEqualTo(1);
    }

    private static MemoryStream Save(Action<IXLWorksheet> fill)
    {
        using var wb = new XLWorkbook();
        fill(wb.AddWorksheet("S"));
        var ms = new MemoryStream();
        wb.SaveAs(ms);
        ms.Position = 0;
        return ms;
    }
}
