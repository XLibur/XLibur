using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.IO.Packaging;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using XLibur.Excel;
using XLibur.Excel.IO.Packaging;
using XLibur.Tests.Utils;
using SaveOptions = XLibur.Excel.SaveOptions;

namespace XLibur.Tests.Excel.Saving;

/// <summary>
/// The package a save of a new workbook writes is compressed in blocks on several threads. What
/// comes out is an ordinary zip package: other readers read it, and it is no larger than a package
/// compressed on one thread, but for the fraction a block boundary costs.
/// </summary>
public class NewWorkbookPackageTests
{
    private const string Sheet1 = "xl/worksheets/sheet1.xml";

    private const int LargeRowCount = 30_000;

    private static readonly CompressionLevel[] Levels =
    [
        CompressionLevel.NoCompression,
        CompressionLevel.Fastest,
        CompressionLevel.Optimal,
        CompressionLevel.SmallestSize
    ];

    [Test]
    public async Task A_sheet_of_several_blocks_is_read_back_by_XLibur_the_SDK_and_ZipArchive()
    {
        foreach (var level in Levels)
        {
            var saved = SaveLarge(new SaveOptions { CompressionLevel = level, ValidatePackage = true });

            using (var zip = new ZipArchive(new MemoryStream(saved), ZipArchiveMode.Read))
            {
                var sheet = zip.GetEntry(Sheet1)!;
                await Assert.That(sheet.Length).IsGreaterThan(3L * PartContent.BlockSize).Because("the sheet spans blocks");

                foreach (var entry in zip.Entries)
                {
                    var content = ReadAll(entry);
                    await Assert.That(content.LongLength).IsEqualTo(entry.Length).Because($"{entry.FullName} at {level}");
                    await Assert.That(entry.Crc32).IsEqualTo(ZlibCrc32(content)).Because($"{entry.FullName} at {level}");
                }
            }

            using (var document = SpreadsheetDocument.Open(new MemoryStream(saved), false))
            {
                var sheetPart = document.WorkbookPart!.WorksheetParts.First();
                var rows = 0;
                using (var reader = OpenXmlReader.Create(sheetPart))
                {
                    while (reader.Read())
                    {
                        if (reader.ElementType == typeof(Row) && reader.IsStartElement)
                            rows++;
                    }
                }

                await Assert.That(rows).IsEqualTo(LargeRowCount).Because($"rows the SDK reads at {level}");
            }

            using var wb = new XLWorkbook(new MemoryStream(saved));
            var ws = wb.Worksheet("Data");
            await Assert.That(ws.LastRowUsed()!.RowNumber()).IsEqualTo(LargeRowCount);
            foreach (var row in new[] { 1, 2, 9_999, 17_001, LargeRowCount })
            {
                await Assert.That(ws.Cell(row, 1).GetString()).IsEqualTo(TextOf(row)).Because($"A{row} at {level}");
                await Assert.That(ws.Cell(row, 2).GetDouble()).IsEqualTo(row * 1.25).Because($"B{row} at {level}");
            }

            await Assert.That(wb.Worksheet("Small").Cell("A1").GetString()).IsEqualTo("Small");
        }
    }

    [Test]
    public async Task A_part_within_one_block_is_as_small_as_one_deflate_stream_makes_it()
    {
        foreach (var level in Levels)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet("Data");
            for (var row = 1; row <= 1_000; row++)
            {
                for (var column = 1; column <= 8; column++)
                    ws.Cell(row, column).Value = row * 8 + column;
            }

            using var output = new MemoryStream();
            wb.SaveAs(output, new SaveOptions { CompressionLevel = level });

            using var zip = new ZipArchive(new MemoryStream(output.ToArray()), ZipArchiveMode.Read);
            foreach (var name in new[] { Sheet1, "xl/styles.xml", "xl/workbook.xml", "[Content_Types].xml" })
            {
                var entry = zip.GetEntry(name)!;
                var expected = level == CompressionLevel.NoCompression
                    ? entry.Length
                    : Deflate(ReadAll(entry), level).Length;

                await Assert.That(entry.CompressedLength).IsEqualTo(expected).Because($"{name} at {level}");
            }
        }
    }

    [Test]
    public async Task A_sheet_of_several_blocks_is_within_half_a_percent_of_one_deflate_stream()
    {
        var saved = SaveLarge(new SaveOptions { CompressionLevel = CompressionLevel.Optimal });

        using var zip = new ZipArchive(new MemoryStream(saved), ZipArchiveMode.Read);
        var sheet = zip.GetEntry(Sheet1)!;
        var oneStream = Deflate(ReadAll(sheet), CompressionLevel.Optimal).Length;

        await Assert.That(sheet.CompressedLength).IsLessThanOrEqualTo(oneStream + oneStream / 200);
    }

    [Test]
    public async Task Saves_on_many_threads_at_once_each_write_their_own_workbook()
    {
        const int saves = 24;
        var packages = new byte[saves][];
        var failures = new List<Exception>();
        var threads = Enumerable.Range(0, saves).Select(index => new Thread(() =>
        {
            try
            {
                using var wb = new XLWorkbook();
                var ws = wb.AddWorksheet("Data");
                for (var row = 1; row <= 12_000; row++)
                {
                    ws.Cell(row, 1).Value = $"Save {index} row {row} {TextOf(row)}";
                    ws.Cell(row, 2).Value = index * 100_000 + row;
                }

                using var output = new MemoryStream();
                wb.SaveAs(output);
                packages[index] = output.ToArray();
            }
            catch (Exception failure)
            {
                lock (failures)
                    failures.Add(failure);
            }
        })).ToList();

        threads.ForEach(thread => thread.Start());
        threads.ForEach(thread => thread.Join());

        await Assert.That(failures).IsEmpty();
        for (var index = 0; index < saves; index++)
        {
            using var wb = new XLWorkbook(new MemoryStream(packages[index]));
            var ws = wb.Worksheet("Data");
            await Assert.That(ws.LastRowUsed()!.RowNumber()).IsEqualTo(12_000);
            foreach (var row in new[] { 1, 6_000, 12_000 })
            {
                await Assert.That(ws.Cell(row, 1).GetString()).IsEqualTo($"Save {index} row {row} {TextOf(row)}");
                await Assert.That(ws.Cell(row, 2).GetDouble()).IsEqualTo(index * 100_000 + row);
            }
        }
    }

    [Test]
    public async Task A_save_finishes_when_the_thread_pool_has_no_thread_to_spare()
    {
        ThreadPool.GetMinThreads(out var minWorkers, out _);
        ThreadPool.GetMaxThreads(out var maxWorkers, out var maxCompletionPorts);
        var limit = Math.Max(minWorkers, Environment.ProcessorCount);

        using var release = new ManualResetEventSlim();
        var blocked = 0;
        byte[]? saved = null;
        bool poolIsFull;
        bool finished;
        try
        {
            ThreadPool.SetMaxThreads(limit, maxCompletionPorts);
            for (var index = 0; index < limit; index++)
            {
                ThreadPool.UnsafeQueueUserWorkItem(_ =>
                {
                    Interlocked.Increment(ref blocked);
                    release.Wait();
                }, null);
            }

            // This test may hold one pool thread itself.
            poolIsFull = SpinWait.SpinUntil(() => Volatile.Read(ref blocked) >= limit - 1, TimeSpan.FromSeconds(30));

            var save = new Thread(() => saved = SaveLarge(new SaveOptions()));
            save.Start();
            finished = save.Join(TimeSpan.FromSeconds(120));
        }
        finally
        {
            release.Set();
            ThreadPool.SetMaxThreads(maxWorkers, maxCompletionPorts);
        }

        await Assert.That(poolIsFull).IsTrue();
        await Assert.That(finished).IsTrue();

        using var wb = new XLWorkbook(new MemoryStream(saved!));
        await Assert.That(wb.Worksheet("Data").Cell(LargeRowCount, 1).GetString()).IsEqualTo(TextOf(LargeRowCount));
    }

    [Test]
    public async Task A_save_into_a_stream_that_holds_more_replaces_all_of_it()
    {
        using var wb = new XLWorkbook();
        wb.AddWorksheet("Sheet1").Cell("A1").Value = "kept";

        using var first = new MemoryStream();
        wb.SaveAs(first);

        using var wb2 = new XLWorkbook();
        wb2.AddWorksheet("Sheet1").Cell("A1").Value = "kept";
        using var reused = new MemoryStream();
        reused.Write(new byte[first.Length * 3]);
        wb2.SaveAs(reused);

        await Assert.That(reused.Length).IsEqualTo(first.Length);
        using var read = new XLWorkbook(new MemoryStream(reused.ToArray()));
        await Assert.That(read.Worksheet(1).Cell("A1").GetString()).IsEqualTo("kept");
    }

    [Test]
    public async Task A_save_into_a_new_memory_stream_allocates_its_buffer_once()
    {
        using var warmUp = new MemoryStream();
        using (var wb = WorkbookOfTexts())
            wb.SaveAs(warmUp);

        using var presized = new MemoryStream(checked((int)warmUp.Length * 2));
        using var growing = new MemoryStream();
        using var first = WorkbookOfTexts();
        using var second = WorkbookOfTexts();

        var intoPresized = AllocatedBy(() => first.SaveAs(presized));
        var intoGrowing = AllocatedBy(() => second.SaveAs(growing));

        await Assert.That(growing.Length).IsEqualTo(warmUp.Length);
        await Assert.That(intoGrowing - intoPresized).IsLessThanOrEqualTo(growing.Length * 3 / 2);
    }

    [Test]
    public async Task A_save_into_a_fixed_buffer_the_archive_just_fits_is_read_back()
    {
        using var first = new MemoryStream();
        using (var wb = WorkbookOfTexts())
            wb.SaveAs(first);

        var buffer = new byte[first.Length];
        using (var wb = WorkbookOfTexts())
        using (var exact = new MemoryStream(buffer))
            wb.SaveAs(exact);

        using var read = new XLWorkbook(new MemoryStream(buffer));
        await Assert.That(read.Worksheet("Data").Cell(TextRowCount, 1).GetString()).IsEqualTo(TextOf(TextRowCount));
    }

    private const int TextRowCount = 20_000;

    private static XLWorkbook WorkbookOfTexts()
    {
        var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Data");
        for (var row = 1; row <= TextRowCount; row++)
            ws.Cell(row, 1).Value = TextOf(row);

        return wb;
    }

    private static long AllocatedBy(Action action)
    {
        var before = GC.GetAllocatedBytesForCurrentThread();
        action();
        return GC.GetAllocatedBytesForCurrentThread() - before;
    }

    [Test]
    public async Task A_new_file_is_read_back()
    {
        using var file = new TemporaryFile();
        File.Delete(file.Path);
        using (var wb = new XLWorkbook())
        {
            wb.AddWorksheet("Sheet1").Cell("B2").Value = 42;
            wb.SaveAs(file.Path);
        }

        using var read = new XLWorkbook(file.Path);
        await Assert.That(read.Worksheet(1).Cell("B2").GetDouble()).IsEqualTo(42);
    }

    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task Parts_of_every_shape_are_read_back_by_ZipArchive_and_System_IO_Packaging(bool zip64)
    {
        var block = PartContent.BlockSize;
        var expected = new Dictionary<string, byte[]>
        {
            ["/parts/empty.bin"] = [],
            ["/parts/one-byte.bin"] = CompressibleBytes(1, seed: 1),
            ["/parts/under-a-block.bin"] = CompressibleBytes(block - 1, seed: 2),
            ["/parts/one-block.bin"] = CompressibleBytes(block, seed: 3),
            ["/parts/over-a-block.bin"] = CompressibleBytes(block + 1, seed: 4),
            ["/parts/three-blocks.bin"] = CompressibleBytes(3 * block, seed: 5),
            ["/parts/written-over.bin"] = CompressibleBytes(2 * block + 4_000, seed: 6),
            ["/parts/created-twice.bin"] = CompressibleBytes(900, seed: 7),
            ["/parts/stored.bin"] = CompressibleBytes(block + 77, seed: 8)
        };

        using var output = new MemoryStream();
        var package = new XLNewZipPackage(output, CompressionLevel.Optimal, forceZip64: zip64);
        foreach (var (name, content) in expected)
        {
            var option = name.Contains("stored") ? CompressionOption.NotCompressed : CompressionOption.Normal;
            var part = package.CreatePart(new Uri(name, UriKind.Relative), "application/octet-stream", option);

            if (name.Contains("written-over"))
            {
                using var stream = part.GetStream(FileMode.Create, FileAccess.ReadWrite);
                stream.Write(CompressibleBytes(content.Length, seed: 99));
                stream.Position = 10;
                stream.Write(content.AsSpan(10, block + 500));
                stream.Position = 0;
                stream.Write(content.AsSpan(0, 10));
                stream.Position = block + 510;
                stream.Write(content.AsSpan(block + 510));
            }
            else if (name.Contains("created-twice"))
            {
                using (var stream = part.GetStream(FileMode.Create, FileAccess.Write))
                    stream.Write(CompressibleBytes(2 * block + 5, seed: 98));

                using (var stream = part.GetStream(FileMode.Create, FileAccess.Write))
                    stream.Write(content);
            }
            else
            {
                using var stream = part.GetStream(FileMode.Create, FileAccess.Write);
                foreach (var chunk in content.Chunk(6_000))
                {
                    stream.Write(chunk);
                    stream.Flush();
                }
            }
        }

        var deleted = new Uri("/parts/deleted.bin", UriKind.Relative);
        using (var stream = package.CreatePart(deleted, "application/octet-stream").GetStream())
            stream.Write(CompressibleBytes(block + 9, seed: 97));

        package.DeletePart(deleted);
        package.CreateRelationship(new Uri("/parts/one-block.bin", UriKind.Relative), TargetMode.Internal, "urn:test");
        package.Close();

        var saved = output.ToArray();
        using (var zip = new ZipArchive(new MemoryStream(saved), ZipArchiveMode.Read))
        {
            await Assert.That(zip.GetEntry("parts/deleted.bin")).IsNull();
            foreach (var (name, content) in expected)
            {
                var entry = zip.GetEntry(name[1..])!;
                await Assert.That(ReadAll(entry).AsSpan().SequenceEqual(content)).IsTrue().Because(name);
                await Assert.That(entry.Crc32).IsEqualTo(ZlibCrc32(content)).Because(name);
            }

            var stored = zip.GetEntry("parts/stored.bin")!;
            await Assert.That(stored.CompressedLength).IsEqualTo(stored.Length);
        }

        using var reopened = Package.Open(new MemoryStream(saved), FileMode.Open, FileAccess.Read);
        await Assert.That(reopened.GetRelationships().Single().RelationshipType).IsEqualTo("urn:test");
        foreach (var (name, content) in expected)
        {
            var part = reopened.GetPart(new Uri(name, UriKind.Relative));
            await Assert.That(part.ContentType).IsEqualTo("application/octet-stream");
            using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
            using var copy = new MemoryStream();
            stream.CopyTo(copy);
            await Assert.That(copy.ToArray().AsSpan().SequenceEqual(content)).IsTrue().Because(name);
        }
    }

    private static byte[] SaveLarge(SaveOptions options)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Data");
        for (var row = 1; row <= LargeRowCount; row++)
        {
            ws.Cell(row, 1).Value = TextOf(row);
            ws.Cell(row, 2).Value = row * 1.25;
            ws.Cell(row, 3).Value = new DateTime(2020, 1, 1).AddDays(row % 2_000);
            ws.Cell(row, 4).Value = row % 7 == 0;
        }

        wb.AddWorksheet("Small").Cell("A1").Value = "Small";

        using var output = new MemoryStream();
        wb.SaveAs(output, options);
        return output.ToArray();
    }

    private static string TextOf(int row) => $"Item {row} - {row * 7919 % 10_007:D5}";

    private static byte[] CompressibleBytes(int length, int seed)
    {
        var random = new Random(seed);
        var bytes = new byte[length];
        for (var index = 0; index < length; index++)
            bytes[index] = (byte)('a' + random.Next(0, 6) * (index % 3 + 1));

        return bytes;
    }

    private static byte[] ReadAll(ZipArchiveEntry entry)
    {
        using var content = new MemoryStream();
        using (var stream = entry.Open())
            stream.CopyTo(content);

        return content.ToArray();
    }

    private static byte[] Deflate(byte[] content, CompressionLevel level)
    {
        using var deflated = new MemoryStream();
        using (var deflate = new DeflateStream(deflated, level, leaveOpen: true))
            deflate.Write(content);

        return deflated.ToArray();
    }

    /// <summary>The CRC-32 zlib computes: the one a gzip stream ends with.</summary>
    private static uint ZlibCrc32(byte[] content)
    {
        if (content.Length == 0)
            return 0;

        using var gzip = new MemoryStream();
        using (var stream = new GZipStream(gzip, CompressionLevel.Fastest, leaveOpen: true))
            stream.Write(content);

        return BinaryPrimitives.ReadUInt32LittleEndian(gzip.GetBuffer().AsSpan((int)gzip.Length - 8));
    }
}
