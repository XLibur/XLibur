using System;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using XLibur.Excel;
using XLibur.Excel.Streaming;

namespace XLibur.Tests.Excel.Streaming;

/// <summary>
/// A <see cref="MemoryStream"/> gets the whole workbook at once, and has to end up with the bytes that
/// any other seekable stream gets, but for the times in the zip entries.
/// </summary>
public class StreamingMemoryStreamOutputTests
{
    /// <summary>Not a plain <see cref="MemoryStream"/>, so the workbook writes to it directly.</summary>
    private sealed class DirectStream : MemoryStream;

    private static readonly byte[] Prefix = [1, 2, 3, 4, 5];

    private static void Write(Stream output, int rows)
    {
        using var workbook = XLStreamingWorkbook.Create(output);
        var sheet = workbook.AddWorksheet("Data");
        var random = new Random(1);
        for (var row = 0; row < rows; row++)
            sheet.AppendRow($"text {random.Next()}", random.NextDouble(), row % 2 == 0);

        workbook.Finish();
    }

    private static async Task AssertSameWorkbook(MemoryStream actual, MemoryStream expected)
    {
        await Assert.That(actual.Length).IsEqualTo(expected.Length);
        await Assert.That(actual.Position).IsEqualTo(expected.Position);

        using var actualZip = new System.IO.Compression.ZipArchive(actual, System.IO.Compression.ZipArchiveMode.Read, true);
        using var expectedZip = new System.IO.Compression.ZipArchive(expected, System.IO.Compression.ZipArchiveMode.Read, true);
        await Assert.That(actualZip.Entries.Select(e => (e.FullName, e.Crc32, e.CompressedLength))
            .SequenceEqual(expectedZip.Entries.Select(e => (e.FullName, e.Crc32, e.CompressedLength)))).IsTrue();

        foreach (var entry in expectedZip.Entries)
            await Assert.That(Content(actualZip.GetEntry(entry.FullName)!).SequenceEqual(Content(entry))).IsTrue();
    }

    private static byte[] Content(System.IO.Compression.ZipArchiveEntry entry)
    {
        using var part = entry.Open();
        using var content = new MemoryStream();
        part.CopyTo(content);
        return content.ToArray();
    }

    [Test]
    [Arguments(1)]
    [Arguments(20_000)]
    public async Task A_memory_stream_gets_what_a_direct_stream_gets(int rows)
    {
        using var expected = new DirectStream();
        Write(expected, rows);
        using var actual = new MemoryStream();
        Write(actual, rows);

        await AssertSameWorkbook(actual, expected);
    }

    [Test]
    public async Task What_the_stream_holds_before_the_workbook_is_kept()
    {
        using var expected = new DirectStream();
        expected.Write(Prefix);
        Write(expected, 100);
        using var actual = new MemoryStream();
        actual.Write(Prefix);
        Write(actual, 100);

        await Assert.That(actual.ToArray().Take(Prefix.Length).SequenceEqual(Prefix)).IsTrue();
        await AssertSameWorkbook(actual, expected);
    }

    [Test]
    public async Task A_fixed_buffer_that_is_large_enough_takes_the_workbook()
    {
        var buffer = new byte[100_000];
        using var output = new MemoryStream(buffer);
        Write(output, 10);

        using var loaded = new XLWorkbook(new MemoryStream(buffer, 0, (int)output.Position));
        await Assert.That(loaded.Worksheet("Data").LastRowUsed()!.RowNumber()).IsEqualTo(10);
    }

    [Test]
    public async Task A_fixed_buffer_that_is_too_small_is_refused()
    {
        using var output = new MemoryStream(new byte[100]);
        using var workbook = XLStreamingWorkbook.Create(output);
        workbook.AddWorksheet("Data").AppendRow("text");

        await Assert.That(workbook.Finish).Throws<NotSupportedException>();
    }

    [Test]
    public async Task The_workbook_can_be_read_once_it_is_finished()
    {
        using var output = new MemoryStream();
        using var workbook = XLStreamingWorkbook.Create(output);
        workbook.AddWorksheet("Data").AppendRow("text");
        workbook.Finish();

        using var loaded = new XLWorkbook(new MemoryStream(output.ToArray()));
        await Assert.That(loaded.Worksheet("Data").Cell("A1").GetString()).IsEqualTo("text");
    }

    [Test]
    public async Task A_closed_stream_is_refused_as_not_writable()
    {
        var output = new MemoryStream();
        await output.DisposeAsync();

        await Assert.That(() => XLStreamingWorkbook.Create(output)).Throws<ArgumentException>();
    }

    [Test]
    public async Task Texts_keep_their_first_use_order_past_every_growth_of_the_table()
    {
        const int distinct = 5_000;
        using var output = new MemoryStream();
        using (var workbook = XLStreamingWorkbook.Create(output))
        {
            var sheet = workbook.AddWorksheet("Data");
            for (var row = 0; row < distinct; row++)
                sheet.AppendRow($"text {row}", $"text {row / 2}");

            workbook.Finish();
        }

        using var loaded = new XLWorkbook(output);
        var ws = loaded.Worksheet("Data");
        for (var row = 0; row < distinct; row++)
        {
            await Assert.That(ws.Cell(row + 1, 1).GetString()).IsEqualTo($"text {row}");
            await Assert.That(ws.Cell(row + 1, 2).GetString()).IsEqualTo($"text {row / 2}");
        }

        using var zip = new System.IO.Compression.ZipArchive(output, System.IO.Compression.ZipArchiveMode.Read, true);
        using var part = new StreamReader(zip.GetEntry("xl/sharedStrings.xml")!.Open());
        await Assert.That(await part.ReadToEndAsync()).Contains($"count=\"{2 * distinct}\" uniqueCount=\"{distinct}\"");
    }

    /// <summary>A stream that grew as it was written to would have doubled past the length.</summary>
    [Test]
    public async Task A_memory_stream_grows_once_to_the_length_of_the_workbook()
    {
        using var output = new MemoryStream();
        Write(output, 20_000);

        await Assert.That(output.Capacity).IsEqualTo((int)output.Length);
    }
}
