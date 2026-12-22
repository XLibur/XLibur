using System;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using XLibur.Excel.IO;
using XLibur.Excel.Streaming;

namespace XLibur.Tests.Excel.Streaming;

public class StreamingReadConcurrencyTests
{
    private const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string RelationshipPrefix = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";

    [Test]
    public async Task Read_ahead_passes_every_byte_on_in_order_one_inner_read_at_a_time()
    {
        var expected = new byte[ReadAheadStream.ChunkLength * 20 + 123];
        new Random(7).NextBytes(expected);
        var inner = new RecordingStream(expected);

        var actual = new MemoryStream();
        using (var stream = new ReadAheadStream(inner))
        {
            var buffer = new byte[150_001];
            var size = 1;
            int read;
            while ((read = stream.Read(buffer, 0, size)) > 0)
            {
                actual.Write(buffer, 0, read);
                size = size * 7 % buffer.Length + 1;
            }
        }

        await Assert.That(actual.ToArray().AsSpan().SequenceEqual(expected)).IsTrue();
        await Assert.That(inner.MostConcurrentReads).IsEqualTo(1);
        await Assert.That(inner.Disposed).IsTrue();
    }

    [Test]
    public async Task A_failed_inner_read_reaches_the_reader_after_the_bytes_before_it_as_the_same_exception()
    {
        var data = new byte[ReadAheadStream.ChunkLength * 3 + 500];
        new Random(3).NextBytes(data);
        var failure = new InvalidDataException("The deflate data is corrupt.");
        var inner = new RecordingStream(data) { Failure = failure };

        using var stream = new ReadAheadStream(inner);
        var actual = new MemoryStream();
        var buffer = new byte[10_000];
        Exception? thrown = null;
        try
        {
            int read;
            while ((read = stream.Read(buffer, 0, buffer.Length)) > 0)
                actual.Write(buffer, 0, read);
        }
        catch (Exception e)
        {
            thrown = e;
        }

        await Assert.That(actual.ToArray().AsSpan().SequenceEqual(data)).IsTrue();
        await Assert.That(thrown).IsSameReferenceAs(failure);
    }

    [Test]
    public async Task Dispose_waits_for_an_inner_read_in_progress_before_disposing_the_inner_stream()
    {
        var inner = new RecordingStream(new byte[ReadAheadStream.ChunkLength * 50]) { ReadDelay = TimeSpan.FromMilliseconds(50) };

        var stream = new ReadAheadStream(inner);
        var started = inner.ReadStarted.Wait(TimeSpan.FromSeconds(10));
        stream.Dispose();

        await Assert.That(started).IsTrue();
        await Assert.That(inner.Disposed).IsTrue();
        await Assert.That(inner.DisposedDuringRead).IsFalse();
        await Assert.That(() => stream.Read(new byte[1], 0, 1)).Throws<ObjectDisposedException>();
    }

    [Test]
    public async Task Views_of_one_source_read_on_two_threads_each_read_their_own_position()
    {
        var data = new byte[1 << 20];
        new Random(13).NextBytes(data);
        var source = new SharedReadSource(new MemoryStream(data));

        bool ReadsMatch(int seed)
        {
            using var view = source.OpenView();
            var random = new Random(seed);
            var buffer = new byte[4096];
            for (var i = 0; i < 20_000; i++)
            {
                view.Position = random.Next(data.Length - buffer.Length);
                var expected = data.AsSpan((int)view.Position, buffer.Length);
                view.ReadExactly(buffer);
                if (!expected.SequenceEqual(buffer))
                    return false;
            }

            return true;
        }

        var results = await Task.WhenAll(Task.Run(() => ReadsMatch(1)), Task.Run(() => ReadsMatch(2)));

        await Assert.That(results).IsEquivalentTo(new[] { true, true });
    }

    [Test]
    public async Task A_view_of_a_closed_source_does_not_read_it()
    {
        var source = new SharedReadSource(new MemoryStream(new byte[100]));
        using var view = source.OpenView();

        source.Close();

        await Assert.That(() => view.ReadByte()).Throws<ObjectDisposedException>();
    }

    [Test]
    public async Task Only_a_part_of_at_least_the_minimum_length_is_read_ahead()
    {
        var small = Package(SheetXml(10, sharedStringCells: false), sharedStrings: null);
        var large = Package(SheetXml(RowsOverReadAheadMinimum, sharedStringCells: false), sharedStrings: null);

        await Assert.That(OpensReadAhead(small)).IsFalse();
        await Assert.That(OpensReadAhead(large)).IsTrue();
    }

    [Test]
    public async Task A_large_sheet_read_ahead_while_its_shared_strings_are_read_reads_every_row()
    {
        var strings = new string[SharedStringCount];
        var random = new Random(5);
        for (var i = 0; i < strings.Length; i++)
            strings[i] = $"s{i}-{random.NextInt64():x16}{random.NextInt64():x16}";

        var package = Package(SheetXml(RowsOverReadAheadMinimum, sharedStringCells: true), SharedStringsXml(strings));

        using var reader = XLStreamingReader.Open(new MemoryStream(package));
        using var sheet = reader.OpenWorksheet(1);
        var rows = 0;
        var mismatch = (string?)null;
        while (sheet.ReadRow())
        {
            rows++;
            var expected = $"{rows}|{strings[rows % SharedStringCount]}|r{rows}";
            var actual = $"{sheet.GetValue(1)}|{sheet.GetValue(2)}|{sheet.GetValue(3)}";
            if (mismatch is null && actual != expected)
                mismatch = $"row {rows}: {actual}, expected {expected}";
        }

        await Assert.That(mismatch).IsNull();
        await Assert.That(rows).IsEqualTo(RowsOverReadAheadMinimum);
    }

    private const int RowsOverReadAheadMinimum = 20_000;

    private const int SharedStringCount = 20_000;

    private static bool OpensReadAhead(byte[] package)
    {
        using var index = ZipPackageIndex.Open(new MemoryStream(package), ownsInput: true, password: null, long.MaxValue);
        if (!index.TryOpenReadAheadScanner("xl/worksheets/sheet1.xml", out var part))
            throw new InvalidOperationException("The sheet part is missing.");

        using (part)
            return part.Stream is ReadAheadStream;
    }

    private static string SheetXml(int rows, bool sharedStringCells)
    {
        var xml = new StringBuilder($"""<worksheet xmlns="{Main}"><sheetData>""");
        for (var r = 1; r <= rows; r++)
        {
            xml.Append($"""<row r="{r}"><c r="A{r}"><v>{r}</v></c>""");
            xml.Append(sharedStringCells
                ? $"""<c r="B{r}" t="s"><v>{r % SharedStringCount}</v></c>"""
                : $"""<c r="B{r}"><v>{r}</v></c>""");
            xml.Append($"""<c r="C{r}" t="inlineStr"><is><t>r{r}</t></is></c></row>""");
        }

        return xml.Append("</sheetData></worksheet>").ToString();
    }

    private static string SharedStringsXml(string[] strings)
    {
        var xml = new StringBuilder($"""<sst xmlns="{Main}">""");
        foreach (var text in strings)
            xml.Append($"<si><t>{text}</t></si>");

        return xml.Append("</sst>").ToString();
    }

    private static byte[] Package(string sheet, string? sharedStrings)
    {
        var relationships = $"""<Relationship Id="rId1" Type="{RelationshipPrefix}worksheet" Target="worksheets/sheet1.xml"/>""";
        if (sharedStrings is not null)
            relationships += $"""<Relationship Id="rIdS" Type="{RelationshipPrefix}sharedStrings" Target="sharedStrings.xml"/>""";

        var output = new MemoryStream();
        using (var zip = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true))
        {
            Add(zip, "[Content_Types].xml",
                """<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>""");
            Add(zip, "_rels/.rels",
                $"""<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RelationshipPrefix}officeDocument" Target="xl/workbook.xml"/></Relationships>""");
            Add(zip, "xl/workbook.xml",
                $"""<workbook xmlns="{Main}" xmlns:r="{RelationshipPrefix.TrimEnd('/')}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>""");
            Add(zip, "xl/_rels/workbook.xml.rels",
                $"""<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{relationships}</Relationships>""");
            Add(zip, "xl/worksheets/sheet1.xml", sheet);
            if (sharedStrings is not null)
                Add(zip, "xl/sharedStrings.xml", sharedStrings);
        }

        return output.ToArray();
    }

    private static void Add(ZipArchive zip, string name, string content)
    {
        using var writer = new StreamWriter(zip.CreateEntry(name).Open(), new UTF8Encoding(false));
        writer.Write(content);
    }

    private sealed class RecordingStream(byte[] data) : Stream
    {
        private readonly Random _sizes = new(11);

        private int _position;

        private int _concurrentReads;

        private volatile bool _reading;

        internal Exception? Failure { get; init; }

        internal TimeSpan ReadDelay { get; init; }

        internal ManualResetEventSlim ReadStarted { get; } = new();

        internal int MostConcurrentReads { get; private set; }

        internal bool Disposed { get; private set; }

        internal bool DisposedDuringRead { get; private set; }

        public override bool CanRead => true;

        public override bool CanSeek => false;

        public override bool CanWrite => false;

        public override long Length => throw new NotSupportedException();

        public override long Position
        {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }

        public override int Read(byte[] buffer, int offset, int count)
        {
            var concurrent = Interlocked.Increment(ref _concurrentReads);
            _reading = true;
            try
            {
                MostConcurrentReads = Math.Max(MostConcurrentReads, concurrent);
                ReadStarted.Set();
                if (ReadDelay > TimeSpan.Zero)
                    Thread.Sleep(ReadDelay);

                if (_position == data.Length && Failure is not null)
                    throw Failure;

                var length = Math.Min(Math.Min(count, _sizes.Next(1, 20_000)), data.Length - _position);
                data.AsSpan(_position, length).CopyTo(buffer.AsSpan(offset));
                _position += length;
                return length;
            }
            finally
            {
                _reading = false;
                Interlocked.Decrement(ref _concurrentReads);
            }
        }

        protected override void Dispose(bool disposing)
        {
            DisposedDuringRead |= _reading;
            Disposed = true;
            base.Dispose(disposing);
        }

        public override void Flush()
        {
        }

        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();

        public override void SetLength(long value) => throw new NotSupportedException();

        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}
