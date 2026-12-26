using System;
using System.IO;
using System.IO.Compression;
using System.IO.Packaging;
using System.Linq;
using System.Threading.Tasks;
using XLibur.Excel;
using XLibur.Excel.IO.Packaging;

namespace XLibur.Tests.Excel.IO;

public class XLZipPackageTests
{
    private const string Styles = "xl/styles.xml";

    [Test]
    public async Task A_part_only_read_is_stored_at_the_level_when_the_package_closes()
    {
        var source = NewPackage();
        var (content, isCompressed) = ReadEntry(source, Styles);
        await Assert.That(isCompressed).IsTrue();

        using var stream = new MemoryStream();
        stream.Write(source);
        var package = new XLZipPackage(stream, CompressionLevel.NoCompression);
        var part = package.GetPart(new Uri("/" + Styles, UriKind.Relative));
        using (var read = part.GetStream(FileMode.Open, FileAccess.Read))
        using (var copy = new MemoryStream())
        {
            read.CopyTo(copy);
            await Assert.That(copy.ToArray()).IsEquivalentTo(content);
        }

        package.Close();

        var (savedContent, savedIsCompressed) = ReadEntry(stream.ToArray(), Styles);
        await Assert.That(savedIsCompressed).IsFalse();
        await Assert.That(savedContent).IsEquivalentTo(content);
    }

    [Test]
    [Arguments(CompressionLevel.Optimal)]
    [Arguments(CompressionLevel.NoCompression)]
    public async Task Parts_written_created_and_deleted_leave_the_other_entries_as_they_were(CompressionLevel level)
    {
        var time = new DateTimeOffset(new DateTime(2001, 2, 3, 4, 5, 6, DateTimeKind.Local));
        using var stream = new MemoryStream();
        stream.Write(NewPackage());
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true))
        {
            zip.Comment = "kept";
            foreach (var entry in zip.Entries)
                entry.LastWriteTime = time;
        }

        var before = Entries(stream.ToArray());
        var large = new byte[3 * 1024 * 1024 + 123];
        new Random(1).NextBytes(large.AsSpan(0, 2 * 1024 * 1024));

        var package = new XLZipPackage(stream, level);
        var option = XLZipPackage.ToCompressionOption(level);
        var written = package.GetPart(new Uri("/" + Styles, UriKind.Relative));
        using (var write = written.GetStream(FileMode.Create, FileAccess.Write))
            write.Write(large);

        var created = package.CreatePart(new Uri("/xl/created.bin", UriKind.Relative), "application/x-test", option);
        using (var write = created.GetStream(FileMode.Create, FileAccess.Write))
            write.Write([1, 2, 3]);

        var deleted = new Uri("/xl/deleted.bin", UriKind.Relative);
        using (var write = package.CreatePart(deleted, "application/x-test", option).GetStream(FileMode.Create, FileAccess.Write))
            write.Write(large);

        package.DeletePart(deleted);
        package.DeletePart(new Uri("/xl/theme/theme1.xml", UriKind.Relative));
        package.Close();

        var saved = stream.ToArray();
        var after = Entries(saved);
        await Assert.That(after.Keys.Order()).IsEquivalentTo(
            before.Keys.Except(["xl/theme/theme1.xml"]).Append("xl/created.bin").Order());

        // The package relationships are read when the package closes, and the content types changed.
        foreach (var name in before.Keys.Intersect(after.Keys).Except([Styles, "[Content_Types].xml", "_rels/.rels"]))
            await Assert.That(after[name]).IsEqualTo(before[name]).Because(name);

        await Assert.That(after[Styles].Time).IsEqualTo(time.DateTime);
        await Assert.That(ReadEntry(saved, Styles).Content.AsSpan().SequenceEqual(large)).IsTrue();
        await Assert.That(ReadEntry(saved, Styles).IsCompressed).IsEqualTo(level != CompressionLevel.NoCompression);
        await Assert.That(ReadEntry(saved, "xl/created.bin").Content).IsEquivalentTo(new byte[] { 1, 2, 3 });

        using var reopened = new ZipArchive(new MemoryStream(saved), ZipArchiveMode.Read);
        await Assert.That(reopened.Comment).IsEqualTo("kept");
        using var opc = Package.Open(new MemoryStream(saved), FileMode.Open, FileAccess.Read);
        await Assert.That(opc.PartExists(new Uri("/xl/created.bin", UriKind.Relative))).IsTrue();
    }

    [Test]
    public async Task A_part_whose_data_is_corrupt_leaves_the_stream_as_it_was_when_the_save_lets_go()
    {
        var source = NewPackage();
        using (var zip = new ZipArchive(new MemoryStream(source), ZipArchiveMode.Read))
        {
            // 0xFF starts a deflate block of the reserved type.
            var length = (int)zip.GetEntry(Styles)!.CompressedLength;
            var name = System.Text.Encoding.ASCII.GetBytes(Styles);
            source.AsSpan(source.AsSpan().IndexOf(name) + name.Length, length).Fill(0xFF);
        }

        using var stream = new MemoryStream();
        stream.Write(source);
        var package = new XLZipPackage(stream, CompressionLevel.Optimal);
        var part = package.GetPart(new Uri("/" + Styles, UriKind.Relative));

        await Assert.That(() => part.GetStream(FileMode.Open, FileAccess.ReadWrite)).Throws<InvalidDataException>();
        package.Discard();

        await Assert.That(stream.ToArray().AsSpan().SequenceEqual(source)).IsTrue();
    }

    /// <summary>
    /// The archive has bytes between its directory and its end record, which .NET 10 drops with the
    /// end record when it closes an archive it did not change.
    /// </summary>
    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task A_package_that_loses_no_entry_keeps_the_ones_it_has(bool createPart)
    {
        using var stream = new MemoryStream();
        stream.Write(NewPackage());
        CreateBinaryPart(new XLZipPackage(stream, CompressionLevel.Optimal), "/xl/first.bin");
        var end = stream.ToArray()[^22..];
        stream.Position = stream.Length - 22;
        stream.Write(new byte[50]);
        stream.Write(end);
        var before = Entries(stream.ToArray());

        var package = new XLZipPackage(stream, CompressionLevel.Optimal, keepPartsOnlyRead: true);
        if (createPart)
            CreateBinaryPart(package, "/xl/second.bin");
        else
            package.Close();

        var after = Entries(stream.ToArray());
        await Assert.That(after.Count).IsEqualTo(before.Count + (createPart ? 1 : 0));
        foreach (var (name, entry) in before)
            await Assert.That(after[name]).IsEqualTo(entry).Because(name);

        static void CreateBinaryPart(XLZipPackage package, string name)
        {
            using (var write = package.CreatePart(new Uri(name, UriKind.Relative), "application/x-test", CompressionOption.Normal)
                       .GetStream(FileMode.Create, FileAccess.Write))
                write.Write([1, 2, 3]);

            package.Close();
        }
    }

    /// <summary>Each form of end record an archive can have, and one with data after its directory.</summary>
    [Test]
    [Arguments(3, false, false)]
    [Arguments(3, true, false)]
    [Arguments(3, false, true)]
    [Arguments(0, false, false)]
    [Arguments(ushort.MaxValue + 2, false, false)]
    public async Task Entries_are_appended_after_the_ones_the_archive_has(int count, bool zip64, bool gap)
    {
        using var stream = new MemoryStream();
        var first = new ZipEntryWriter(stream, zip64);
        for (var i = 0; i < count; i++)
            WriteEntry(first, $"old{i}");

        first.Finish();
        if (gap)
        {
            var end = stream.ToArray()[^22..];
            stream.Position = stream.Length - 22;
            stream.Write(new byte[50]);
            stream.Write(end);
        }

        var second = ZipEntryWriter.AppendTo(stream);
        WriteEntry(second, "new");
        second.Finish();
        stream.SetLength(stream.Position);

        using var zip = new ZipArchive(stream, ZipArchiveMode.Read);
        await Assert.That(zip.Entries.Count).IsEqualTo(count + 1);
        foreach (var entry in zip.Entries.Take(3).Append(zip.Entries[^1]))
        {
            using var reader = new StreamReader(entry.Open());
            await Assert.That(await reader.ReadToEndAsync()).IsEqualTo(entry.FullName);
        }

        static void WriteEntry(ZipEntryWriter zip, string name)
        {
            var data = System.Text.Encoding.ASCII.GetBytes(name);
            zip.BeginEntry(name, deflated: false, System.IO.Hashing.Crc32.HashToUInt32(data), data.Length, data.Length);
            zip.Write(data);
        }
    }

    /// <summary>The save used to hold each part it wrote in one growing buffer.</summary>
    [Test]
    public async Task A_save_of_a_loaded_workbook_allocates_less_than_the_sheet_it_writes()
    {
        using var source = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var sheet = (XLWorksheet)wb.AddWorksheet("Data");
            for (var row = 1; row <= 40_000; row++)
            {
                for (var column = 1; column <= 5; column++)
                    sheet.SetCellValue(row, column, row * column + 0.5);
            }

            wb.SaveAs(source);
        }

        SaveAfterEdit();
        var (allocated, sheetLength) = SaveAfterEdit();
        await Assert.That(allocated).IsLessThan(sheetLength);

        (long Allocated, long SheetLength) SaveAfterEdit()
        {
            using var wb = new XLWorkbook(source);
            wb.Worksheet("Data").Cell("A1").Value = 1;
            using var output = new MemoryStream((int)source.Length * 2);
            var before = GC.GetAllocatedBytesForCurrentThread();
            wb.SaveAs(output);
            var allocated = GC.GetAllocatedBytesForCurrentThread() - before;
            using var zip = new ZipArchive(output, ZipArchiveMode.Read);
            return (allocated, zip.GetEntry("xl/worksheets/sheet1.xml")!.Length);
        }
    }

    private static System.Collections.Generic.Dictionary<string, (uint Crc, long Length, long CompressedLength, DateTime Time)>
        Entries(byte[] package)
    {
        using var zip = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read);
        return zip.Entries.ToDictionary(entry => entry.FullName,
            entry => (entry.Crc32, entry.Length, entry.CompressedLength, entry.LastWriteTime.DateTime));
    }

    private static byte[] NewPackage()
    {
        using var wb = new XLWorkbook();
        wb.AddWorksheet("Sheet1").Cell("A1").Value = 1;
        using var output = new MemoryStream();
        wb.SaveAs(output);
        return output.ToArray();
    }

    private static (byte[] Content, bool IsCompressed) ReadEntry(byte[] package, string name)
    {
        using var zip = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read);
        var entry = zip.GetEntry(name)!;
        using var content = new MemoryStream();
        using (var stream = entry.Open())
            stream.CopyTo(content);

        return (content.ToArray(), entry.CompressedLength < entry.Length);
    }
}
