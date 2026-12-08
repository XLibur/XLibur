using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using XLibur.Excel;
using XLibur.Excel.IO;
using XLibur.Excel.IO.Encryption;
using XLibur.Tests.Utils;

namespace XLibur.Tests.Excel.Loading;

/// <summary>
/// A package whose entries hold more than <see cref="LoadOptions.MaxUncompressedSize"/> bytes once
/// inflated is refused before anything inflates them (#1111).
/// </summary>
public class InflationLimitLoadingTests
{
    private const string Password = "secret";

    private const string LargestEntry = "xl/sharedStrings.xml";

    public enum OpenPath
    {
        Deferred,
        Eager,
        File,
        ForwardOnly,

        /// <summary>A relationship target that is no URI, which sends the open through the SDK's own copy of the package.</summary>
        MalformedUri,
        Encrypted,
    }

    public static IEnumerable<OpenPath> OpenPaths() => Enum.GetValues<OpenPath>();

    [Test]
    [MethodDataSource(nameof(OpenPaths))]
    public async Task A_package_over_the_limit_is_refused_by_the_constructor(OpenPath path)
    {
        var package = Package(path);
        var limit = UncompressedSize(package) - 1;
        using var file = new TemporaryFile();

        var open = () => Open(package, path, limit, file.Path);

        await Assert.That(open).Throws<PartStructureException>()
            .WithMessageContaining("MaxUncompressedSize").And.WithMessageContaining($"'{LargestEntry}'");
    }

    [Test]
    [MethodDataSource(nameof(OpenPaths))]
    public async Task A_package_at_the_limit_opens(OpenPath path)
    {
        var package = Package(path);
        using var file = new TemporaryFile();

        using var wb = Open(package, path, UncompressedSize(package), file.Path);

        await Assert.That(wb.Worksheet(1).Cell("A1").GetText()).IsEqualTo("text");
    }

    [Test]
    public async Task A_package_that_declares_more_than_the_default_is_refused_as_a_template()
    {
        var package = DeclaringEntry(Package(OpenPath.File), "customXml/item9.xml", LoadOptions.DefaultMaxUncompressedSize);
        using var file = new TemporaryFile();
        File.WriteAllBytes(file.Path, package);

        await Assert.That(() => XLWorkbook.OpenFromTemplate(file.Path)).Throws<PartStructureException>()
            .WithMessageContaining("'customXml/item9.xml'");
    }

    [Test]
    public async Task A_package_that_declares_more_than_the_default_is_refused_by_default()
    {
        var package = DeclaringEntry(Package(OpenPath.File), "customXml/item9.xml", LoadOptions.DefaultMaxUncompressedSize);

        await Assert.That(() => new XLWorkbook(new MemoryStream(package))).Throws<PartStructureException>()
            .WithMessageContaining("'customXml/item9.xml'");
    }

    /// <summary>
    /// The limit trusts the sizes the archive declares, because the zip reader inflates no entry
    /// past its declared size. Should a runtime stop doing that, this fails.
    /// </summary>
    [Test]
    public async Task The_zip_reader_inflates_no_entry_past_its_declared_size()
    {
        var stream = new MemoryStream();
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true))
        {
            using var entry = archive.CreateEntry("big.xml", CompressionLevel.Optimal).Open();
            entry.Write(new byte[1 << 20]);
        }

        var bytes = stream.ToArray();
        var name = Encoding.UTF8.GetBytes("big.xml");
        Patch(bytes, 0x04034b50, nameLengthAt: 26, nameAt: 30, sizeAt: 22, name, 1000);
        Patch(bytes, 0x02014b50, nameLengthAt: 28, nameAt: 46, sizeAt: 24, name, 1000);

        using var read = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        using var inflated = read.GetEntry("big.xml")!.Open();
        var total = 0L;
        var buffer = new byte[64 * 1024];
        int count;
        while ((count = inflated.Read(buffer)) > 0)
            total += count;

        await Assert.That(total).IsEqualTo(1000);
    }

    [Test]
    [Arguments(0L)]
    [Arguments(-1L)]
    public async Task The_limit_must_be_positive(long limit)
    {
        await Assert.That(() => new LoadOptions { MaxUncompressedSize = limit }).Throws<ArgumentOutOfRangeException>();
    }

    private static byte[] Package(OpenPath path)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = "text";
        ws.Cell("A2").Value = new string('x', 10_000);
        if (path == OpenPath.MalformedUri)
            ws.Cell("B1").SetHyperlink(new XLHyperlink(new Uri("http://example.com/")));

        using var stream = new MemoryStream();
        wb.SaveAs(stream);
        if (path == OpenPath.MalformedUri)
            WithMalformedUri(stream);

        return stream.ToArray();
    }

    private static void WithMalformedUri(MemoryStream package)
    {
        using var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true);
        var entry = archive.GetEntry("xl/worksheets/_rels/sheet1.xml.rels")!;
        string xml;
        using (var reader = new StreamReader(entry.Open()))
            xml = reader.ReadToEnd();

        using var content = entry.Open();
        content.SetLength(0);
        using var writer = new StreamWriter(content, new UTF8Encoding(false));
        writer.Write(xml.Replace("http://example.com/", "http://[bad", StringComparison.Ordinal));
    }

    private static long UncompressedSize(byte[] package)
    {
        using var archive = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read);
        return archive.Entries.Sum(e => e.Length);
    }

    private static XLWorkbook Open(byte[] package, OpenPath path, long limit, string file)
    {
        var options = new LoadOptions { MaxUncompressedSize = limit };
        switch (path)
        {
            case OpenPath.Deferred:
            case OpenPath.MalformedUri:
                return new XLWorkbook(new MemoryStream(package), options);
            case OpenPath.Eager:
                options.EagerLoad = true;
                return new XLWorkbook(new MemoryStream(package), options);
            case OpenPath.File:
                File.WriteAllBytes(file, package);
                return new XLWorkbook(file, options);
            case OpenPath.ForwardOnly:
                return new XLWorkbook(new ForwardOnlyStream(package), options);
            case OpenPath.Encrypted:
                var encrypted = new MemoryStream();
                WorkbookEncryption.Encrypt(encrypted, package, Password);
                encrypted.Position = 0;
                options.Password = Password;
                return new XLWorkbook(encrypted, options);
            default:
                throw new ArgumentOutOfRangeException(nameof(path));
        }
    }

    /// <summary>
    /// Adds an entry of a few bytes whose headers declare <paramref name="declaredSize"/> + 1 bytes,
    /// as a small archive that inflates past the limit does.
    /// </summary>
    private static byte[] DeclaringEntry(byte[] package, string name, long declaredSize)
    {
        var stream = new MemoryStream();
        stream.Write(package);
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true))
        {
            using var entry = archive.CreateEntry(name).Open();
            entry.Write("<a/>"u8);
        }

        var bytes = stream.ToArray();
        var nameBytes = Encoding.UTF8.GetBytes(name);
        var size = checked((uint)(declaredSize + 1));
        Patch(bytes, 0x04034b50, nameLengthAt: 26, nameAt: 30, sizeAt: 22, nameBytes, size);
        Patch(bytes, 0x02014b50, nameLengthAt: 28, nameAt: 46, sizeAt: 24, nameBytes, size);
        return bytes;
    }

    private static void Patch(byte[] bytes, uint signature, int nameLengthAt, int nameAt, int sizeAt, byte[] name, uint size)
    {
        for (var i = 0; i + nameAt + name.Length <= bytes.Length; i++)
        {
            if (BinaryPrimitives.ReadUInt32LittleEndian(bytes.AsSpan(i)) != signature
                || BinaryPrimitives.ReadUInt16LittleEndian(bytes.AsSpan(i + nameLengthAt)) != name.Length
                || !bytes.AsSpan(i + nameAt, name.Length).SequenceEqual(name))
            {
                continue;
            }

            BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(i + sizeAt), size);
            return;
        }

        throw new InvalidOperationException($"No header for '{Encoding.UTF8.GetString(name)}'.");
    }

    private sealed class ForwardOnlyStream(byte[] content) : Stream
    {
        private readonly MemoryStream _content = new(content, writable: false);

        public override bool CanRead => true;

        public override bool CanSeek => false;

        public override bool CanWrite => false;

        public override long Length => throw new NotSupportedException();

        public override long Position
        {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }

        public override int Read(byte[] buffer, int offset, int count) => _content.Read(buffer, offset, count);

        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();

        public override void SetLength(long value) => throw new NotSupportedException();

        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

        public override void Flush()
        {
        }
    }
}
