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
    public async Task AFormulaWithACharacterXmlCannotHoldLoadsBack(string formula)
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            wb.AddWorksheet("S").Cell("A1").FormulaA1 = formula;
            wb.SaveAs(ms);
        }

        ms.Position = 0;
        using var loaded = new XLWorkbook(ms);
        await Assert.That(loaded.Worksheet("S").Cell("A1").FormulaA1).IsEqualTo(formula);
    }

    [Test]
    public async Task AStreamingSheetCannotFinishAfterAWriteFailedPartway()
    {
        using var ms = new FullDiskStream();
        var wb = XLStreamingWorkbook.Create(ms);
        var ws = wb.AddWorksheet("S");
        ws.AddRow().Cell(1);
        ms.IsFull = true;

        // The rows are compressed on another thread, which reports the failure to a later write.
        await Assert.That(() =>
        {
            for (var i = 0; i < 100_000; i++)
                ws.AddRow().Formula($"\"{Guid.NewGuid()}\"");
        }).Throws<IOException>();
        await Assert.That(() => ws.AddRow().Cell(2)).Throws<InvalidOperationException>();
        await Assert.That(wb.Finish).Throws<InvalidOperationException>();
        await Assert.That(wb.Dispose).Throws<IOException>();
    }

    private sealed class FullDiskStream : MemoryStream
    {
        internal volatile bool IsFull;

        public override void Write(byte[] buffer, int offset, int count)
        {
            ThrowIfFull();
            base.Write(buffer, offset, count);
        }

        public override void Write(ReadOnlySpan<byte> buffer)
        {
            ThrowIfFull();
            base.Write(buffer);
        }

        private void ThrowIfFull()
        {
            if (IsFull)
                throw new IOException("The disk is full.");
        }
    }

    [Test]
    public async Task AStreamingWriteRejectedBeforeItStartsLeavesTheSheetUsable()
    {
        using var ms = new MemoryStream();
        using (var wb = XLStreamingWorkbook.Create(ms))
        {
            var ws = wb.AddWorksheet("S");
            var row = ws.AddRow();
            var rejected = false;
            try
            {
                row.Formula(" ");
            }
            catch (ArgumentException)
            {
                rejected = true;
            }

            row.Cell(1);
            ws.AddRow().Cell(2);
            await Assert.That(rejected).IsTrue();
            wb.Finish();
        }

        ms.Position = 0;
        using var loaded = new XLWorkbook(ms);
        await Assert.That(loaded.Worksheet("S").Cell("A2").GetDouble()).IsEqualTo(2);
    }

    [Test]
    [MatrixDataSource]
    public async Task InlineTextKeepsItsEdgeWhitespace([Matrix(true, false)] bool streaming)
    {
        string[] texts = ["   ", " lead", "trail ", "\t", " \n "];
        using var ms = new MemoryStream();
        if (streaming)
        {
            using var wb = XLStreamingWorkbook.Create(ms,
                new XLStreamingOptions { StringStorage = XLStreamingStringStorage.Inline });
            var ws = wb.AddWorksheet("S");
            foreach (var text in texts)
                ws.AddRow().Cell(text);

            wb.Finish();
        }
        else
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet("S");
            for (var i = 0; i < texts.Length; i++)
            {
                ws.Cell(i + 1, 1).Value = texts[i];
                ws.Cell(i + 1, 1).ShareString = false;
            }

            wb.SaveAs(ms);
        }

        ms.Position = 0;
        using var loaded = new XLWorkbook(ms);
        var sheet = loaded.Worksheet("S");
        for (var i = 0; i < texts.Length; i++)
            await Assert.That(sheet.Cell(i + 1, 1).GetString()).IsEqualTo(texts[i]);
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
