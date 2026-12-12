using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using XLibur.Excel.IO;
using XLibur.Excel.IO.Packaging;

namespace XLibur.Tests.Excel.Loading;

public class DepthScannerTests
{
    private const int Limit = PartDepthGuard.MaxDepth;

    private const string Opens = "<a><a><a b='/>'><a>";

    private const string Closes = "</a></a><a/>/></a>";

    private const string Utf8Declaration = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>";

    private static readonly Dictionary<string, (byte[] Part, bool? Refused)> Parts = new()
    {
        ["nested to the limit"] = (Utf8(Nest(Limit)), false),
        ["nested one level past the limit"] = (Utf8(Nest(Limit + 1)), true),
        ["nested one level past the limit and never closed"] = (Utf8(Repeat("<a>", Limit + 1)), true),
        ["an empty element one level past the limit"] = (Utf8(Nest(Limit, "<b/>")), true),
        ["many empty elements at the limit"] = (Utf8(Nest(Limit - 1, Repeat("<b/><b c=\"d\" />", 300))), false),
        ["many elements opened and closed at the limit"] = (Utf8(Nest(Limit - 1, Repeat("<b>text</b>", 300))), false),
        ["nested to the limit many times over"] = (Utf8(Nest(1, Repeat(Nest(Limit - 1), 5))), false),

        ["start tags in a comment"] = (Utf8(Nest(Limit, $"<!--{Opens}-->")), false),
        ["start tags in a CDATA section"] = (Utf8(Nest(Limit, $"<![CDATA[{Opens}]]>")), false),
        ["start tags in a processing instruction"] = (Utf8(Nest(Limit, $"<?p {Opens}?>")), false),
        ["end tags in a comment"] = (Utf8(Nest(Limit, $"<!--{Closes}--><b/>")), true),
        ["end tags in a CDATA section"] = (Utf8(Nest(Limit, $"<![CDATA[{Closes}]]><b/>")), true),
        ["end tags in a processing instruction"] = (Utf8(Nest(Limit, $"<?p {Closes}?><b/>")), true),
        ["markup that almost ends before start tags"] = (Utf8(Nest(Limit, AlmostEnded)), false),
        ["markup that almost ends before an element"] = (Utf8(Nest(Limit, AlmostEnded + "<b/>")), true),
        ["empty markup before an element"] = (Utf8(Nest(Limit, "<!----><![CDATA[]]><?p?><b/>")), true),

        ["tag ends in attribute values"] =
            (Utf8(Repeat("<a b=\"/>\" c='/>' d=\"'/>\" e='\"/>' f=\">\">", Limit + 1) + Repeat("</a>", Limit + 1)), true),
        ["tag ends in attribute values at the limit"] =
            (Utf8(Repeat("<a b=\"/>\" c='/>' d=\"'/>\" e='\"/>' f=\">\">", Limit) + Repeat("</a>", Limit)), false),
        ["an empty element after a quoted value"] = (Utf8(Nest(Limit - 1, Repeat("<b c='d'/>", 300))), false),

        ["a document type declaration before a deep body"] = (Utf8("<!DOCTYPE a>" + Nest(Limit + 72)), false),
        ["no XML"] = (Utf8("The quick brown fox " + Repeat("< > ", 300)), false),
        ["bytes of no text"] = (Enumerable.Repeat((byte)0xFF, 1000).ToArray(), false),
        ["nothing"] = ([], false),

        ["UTF-8 with a declaration"] = (Utf8(Utf8Declaration + Nest(Limit + 1)), true),
        ["UTF-8 with a declaration, at the limit"] = (Utf8(Utf8Declaration + Nest(Limit)), false),
        ["UTF-8 with a byte order mark"] = (Encoded(new UTF8Encoding(true), Utf8Declaration + Nest(Limit + 1)), true),
        ["UTF-8 declared in lower case and single quotes"] =
            (Utf8("<?xml version='1.0' encoding='utf-8'?>" + Nest(Limit + 1)), true),
        ["a declaration without an encoding"] = (Utf8("<?xml version=\"1.0\"?>" + Nest(Limit + 1)), true),
        ["US-ASCII declared"] = (Utf8("<?xml version=\"1.0\" encoding=\"US-ASCII\"?>" + Nest(Limit + 1)), true),
        ["a stylesheet instruction first"] = (Utf8("<?xml-stylesheet href=\"a.xsl\"?>" + Nest(Limit + 1)), true),

        ["ISO-8859-1 declared"] =
            (Encoding.Latin1.GetBytes("<?xml version=\"1.0\" encoding=\"ISO-8859-1\"?>" + Nest(Limit + 1, "é")), true),
        ["ISO-8859-1 declared after a UTF-8 byte order mark"] =
            (Encoded(new UTF8Encoding(true), "<?xml version=\"1.0\" encoding=\"ISO-8859-1\"?>" + Nest(Limit + 1)), true),

        // .NET has windows-1252 only once the process registers the code pages. Until then the
        // reader stops at the declaration, as the reader of the SDK does.
        ["windows-1252 declared"] =
            (Utf8("<?xml version=\"1.0\" encoding=\"windows-1252\"?>" + Nest(Limit + 1)), null),
        ["UTF-16"] = (Encoded(Encoding.Unicode, Nest(Limit + 1)), true),
        ["UTF-16 at the limit"] = (Encoded(Encoding.Unicode, Nest(Limit)), false),
        ["UTF-16 declared"] =
            (Encoded(Encoding.Unicode, "<?xml version=\"1.0\" encoding=\"utf-16\"?>" + Nest(Limit + 1)), true),
        ["UTF-16, big endian"] = (Encoded(Encoding.BigEndianUnicode, Nest(Limit + 1)), true),
        ["UTF-16 without a byte order mark"] = (Encoded(new UnicodeEncoding(false, false), Nest(Limit + 1)), true),
        ["UTF-32"] = (Encoded(Encoding.UTF32, Nest(Limit + 1)), true),

        // U+613C and U+613E are the bytes of "<a" and ">a" in UTF-16.
        ["UTF-16 text whose bytes spell start tags"] =
            (Encoded(Encoding.Unicode, Nest(Limit, Repeat("愼愾", 300))), false),
    };

    private static string AlmostEnded =>
        $"<!-->{Opens}--><!--->{Opens}-->" +
        $"<![CDATA[]>{Opens}]]]><![CDATA[>]] >{Opens}]]>" +
        $"<?p >{Opens}??>";

    public static IEnumerable<(string Part, int BytesPerRead)> PartsInEveryDelivery() =>
        from part in Parts.Keys
        from bytesPerRead in new[] { int.MaxValue, 7, 1 }
        select (part, bytesPerRead);

    [Test]
    [MethodDataSource(nameof(PartsInEveryDelivery))]
    public async Task The_check_refuses_the_parts_a_reader_refuses(string part, int bytesPerRead)
    {
        var (bytes, refused) = Parts[part];

        var byReader = Refuses(PartDepthGuard.CheckWithReader, bytes, bytesPerRead);

        await Assert.That(byReader).IsEqualTo(refused ?? byReader);
        await Assert.That(Refuses(PartDepthGuard.Check, bytes, bytesPerRead)).IsEqualTo(byReader);
    }

    [Test]
    [Arguments("<b/></a>", true)]
    [Arguments("</a><b/><b/>", false)]
    public async Task Markup_split_between_two_buffers_is_counted_whole(string end, bool refused)
    {
        const string start = "<r><!--";
        var levels = "-->" + Repeat("<a>", Limit - 2);
        var split = $"<a b=\"/>\" c='>'><!--{Closes}--><![CDATA[{Closes}]]><?p {Closes}?>{end}";

        for (var inFirstBuffer = 0; inFirstBuffer <= split.Length; inFirstBuffer++)
        {
            var padding = DepthScanner.BufferSize - inFirstBuffer - start.Length - levels.Length;
            var part = Utf8(start + new string('x', padding) + levels + split);

            await Assert.That(Refuses(PartDepthGuard.CheckWithReader, part)).IsEqualTo(refused);
            await Assert.That(Refuses(PartDepthGuard.Check, part)).IsEqualTo(refused);
        }
    }

    [Test]
    public async Task A_part_that_nests_too_deep_after_an_error_is_refused()
    {
        var part = Utf8("<r></x>" + Nest(Limit + 1));

        await Assert.That(Refuses(PartDepthGuard.CheckWithReader, part)).IsFalse();
        await Assert.That(Refuses(PartDepthGuard.Check, part)).IsTrue();
    }

    [Test]
    public async Task The_check_of_a_UTF8_part_allocates_under_a_kilobyte()
    {
        const int checks = 100;
        var bytes = Utf8(Utf8Declaration + Nest(8, Repeat("<x:xf numFmtId=\"0\" fontId=\"0\"><!-- c --></x:xf>", 40)));
        var part = new MemoryStream(bytes);
        for (var i = 0; i < 5; i++)
            Check(part);

        GC.Collect();
        GC.WaitForPendingFinalizers();
        GC.Collect();

        var before = GC.GetAllocatedBytesForCurrentThread();
        for (var i = 0; i < checks; i++)
            Check(part);
        var perCheck = (GC.GetAllocatedBytesForCurrentThread() - before) / checks;

        await Assert.That(bytes.Length).IsBetween(1800, 2200);
        await Assert.That(perCheck).IsLessThan(1024);

        static void Check(MemoryStream part)
        {
            part.Position = 0;
            PartDepthGuard.Check(part, "/xl/styles.xml");
        }
    }

    private static bool Refuses(Action<Stream, string> check, byte[] part, int bytesPerRead = int.MaxValue)
    {
        try
        {
            check(new ShortReads(part, bytesPerRead), "/part.xml");
            return false;
        }
        catch (PartStructureException)
        {
            return true;
        }
    }

    private static string Nest(int levels, string inside = "") =>
        Repeat("<a>", levels) + inside + Repeat("</a>", levels);

    private static string Repeat(string text, int times) => string.Concat(Enumerable.Repeat(text, times));

    private static byte[] Utf8(string xml) => new UTF8Encoding(false).GetBytes(xml);

    private static byte[] Encoded(Encoding encoding, string xml) => [.. encoding.GetPreamble(), .. encoding.GetBytes(xml)];

    private sealed class ShortReads(byte[] bytes, int bytesPerRead) : MemoryStream(bytes, writable: false)
    {
        public override int Read(byte[] buffer, int offset, int count) =>
            base.Read(buffer, offset, Math.Min(count, bytesPerRead));

        public override int Read(Span<byte> buffer) => base.Read(buffer[..Math.Min(buffer.Length, bytesPerRead)]);
    }
}
