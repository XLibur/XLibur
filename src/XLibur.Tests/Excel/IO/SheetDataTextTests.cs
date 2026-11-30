using System;
using System.IO;
using System.Threading.Tasks;
using XLibur.Excel;
using XLibur.Excel.IO;
using XLibur.Excel.Streaming;

namespace XLibur.Tests.Excel.IO;

public class SheetDataTextTests
{
    private static readonly string LongAscii = new string('a', 30_000) + "&<>" + new string('z', 1_000);

    private static readonly string LongerThanTheBuffer = new string((char)0xE9, 100) + char.ConvertFromUtf32(0x1F600)
        + new string((char)0x4E2D, Utf8SheetDataWriter.BufferSize / 3 + 100);

    private static string[] FormulaTexts =>
    [
        "a&b<c>d\"e'f",
        "]]>",
        "&amp; &lt; literally",
        "<x:c r=\"A1\">",
        "tab\tinside",
        "\ttab first",
        "emoji \U0001F600 pair",
        string.Concat((char)0xE9, (char)0x4E2D, " ", (char)0x85, " ", (char)0x2028, " ", (char)0x7F),
        " padded ",
    ];

    private static string[] Texts => [.. FormulaTexts, LongAscii, LongerThanTheBuffer];

    [Test]
    [MatrixDataSource]
    public async Task DomValueTextRoundTrips([Matrix(true, false)] bool shareString)
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("S");
            for (var i = 0; i < Texts.Length; i++)
            {
                var cell = ws.Cell(i + 1, 1);
                cell.Value = Texts[i];
                cell.ShareString = shareString;
            }

            wb.SaveAs(ms);
        }

        ms.Position = 0;
        using var loaded = new XLWorkbook(ms);
        var sheet = loaded.Worksheet("S");
        for (var i = 0; i < Texts.Length; i++)
            await Assert.That(sheet.Cell(i + 1, 1).GetString()).IsEqualTo(Texts[i]);
    }

    [Test]
    public async Task DomFormulaTextAndCachedTextRoundTrip()
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("S");
            for (var i = 0; i < FormulaTexts.Length; i++)
                ws.Cell(i + 1, 1).FormulaA1 = Quoted(FormulaTexts[i]);

            wb.SaveAs(ms, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        }

        ms.Position = 0;
        using var loaded = new XLWorkbook(ms);
        var sheet = loaded.Worksheet("S");
        for (var i = 0; i < FormulaTexts.Length; i++)
        {
            var cell = sheet.Cell(i + 1, 1);
            await Assert.That(cell.FormulaA1).IsEqualTo(Quoted(FormulaTexts[i]));
            await Assert.That(cell.CachedValue.GetText()).IsEqualTo(FormulaTexts[i]);
        }
    }

    [Test]
    [MatrixDataSource]
    public async Task StreamingTextFormulaAndCachedTextRoundTrip(
        [Matrix(XLStreamingStringStorage.SharedStrings, XLStreamingStringStorage.Inline)]
        XLStreamingStringStorage storage)
    {
        using var ms = new MemoryStream();
        using (var wb = XLStreamingWorkbook.Create(ms, new XLStreamingOptions { StringStorage = storage }))
        {
            var ws = wb.AddWorksheet("S");
            foreach (var text in Texts)
            {
                using var row = ws.AddRow();
                row.Cell(text);
            }

            foreach (var text in FormulaTexts)
            {
                using var row = ws.AddRow();
                row.Formula(Quoted(text), text);
            }

            wb.Finish();
        }

        ms.Position = 0;
        using var loaded = new XLWorkbook(ms);
        var sheet = loaded.Worksheet("S");
        for (var i = 0; i < Texts.Length; i++)
            await Assert.That(sheet.Cell(i + 1, 1).GetString()).IsEqualTo(Texts[i]);

        for (var i = 0; i < FormulaTexts.Length; i++)
        {
            var cell = sheet.Cell(Texts.Length + i + 1, 1);
            await Assert.That(cell.FormulaA1).IsEqualTo(Quoted(FormulaTexts[i]));
            await Assert.That(cell.CachedValue.GetText()).IsEqualTo(FormulaTexts[i]);
        }
    }

    [Test]
    [Arguments("\"a\u0001b\"")]
    [Arguments("\"a\ud800b\"")]
    public async Task AFormulaWithACharacterXmlCannotHoldFailsTheSave(string formula)
    {
        using var wb = new XLWorkbook();
        wb.AddWorksheet("S").Cell("A1").FormulaA1 = formula;

        await Assert.That(() => wb.SaveAs(new MemoryStream())).Throws<ArgumentException>();
    }

    [Test]
    public async Task ASheetLargerThanTheBufferRoundTrips()
    {
        const int rows = 20_000;
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("S");
            for (var r = 1; r <= rows; r++)
            {
                ws.Cell(r, 1).Value = "row " + r;
                ws.Cell(r, 2).Value = r * 1.25;
                ws.Cell(r, 3).FormulaA1 = $"B{r}*2";
            }

            wb.SaveAs(ms, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        }

        ms.Position = 0;
        using var loaded = new XLWorkbook(ms);
        var sheet = loaded.Worksheet("S");
        await Assert.That(sheet.LastRowUsed()!.RowNumber()).IsEqualTo(rows);
        await Assert.That(sheet.Cell(rows, 1).GetString()).IsEqualTo("row " + rows);
        await Assert.That(sheet.Cell(rows, 2).GetDouble()).IsEqualTo(rows * 1.25);
        await Assert.That(sheet.Cell(rows, 3).CachedValue.GetNumber()).IsEqualTo(rows * 2.5);
    }

    private static string Quoted(string text) => "\"" + text.Replace("\"", "\"\"") + "\"";
}
