using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Xml;
using XLibur.Excel;
using XLibur.Excel.IO;

namespace XLibur.Tests.Excel.IO;

public class Utf8XmlScannerTests
{
    private const string Main = OpenXmlConst.Main2006SsNs;
    private const string Strict = OpenXmlConst.StrictMainSsNs;
    private const string Rel = OpenXmlConst.RelationshipsNs;
    private const string StrictRel = "http://purl.oclc.org/ooxml/officeDocument/relationships";
    private const string Failed = "<failed>";
    private const string HasChild = "<child>";

    private static readonly (int Window, bool Trickle)[] Variants =
    [
        (1, false), (1, true), (7, false), (7, true),
        (Utf8XmlScanner.DefaultWindow, false), (Utf8XmlScanner.DefaultWindow, true),
    ];

    public static IEnumerable<string> TagDocuments() =>
    [
        "<a/>",
        "<a></a>",
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n"
        + $"<worksheet xmlns=\"{Main}\" xmlns:r=\"{Rel}\"><sheetData><row r=\"1\" spans=\"1:2\">"
        + "<c r=\"A1\" s=\"1\" t=\"s\"><v>0</v></c><c r=\"B1\"><f>A1&amp;\"x\"</f><v>1</v></c></row></sheetData>"
        + "<drawing r:id=\"rId1\"/></worksheet>",
        $"<x:worksheet xmlns:x=\"{Main}\"><x:sheetData><x:row x:r=\"1\" r=\"2\"/></x:sheetData></x:worksheet>",
        $"<worksheet xmlns=\"{Strict}\" xmlns:r=\"{StrictRel}\"><sheet r:id=\"a\"/></worksheet>",
        $"<a xmlns=\"{Main}\" xmlns:p=\"urn:one\"><p:b xmlns:p=\"{Main}\" p:k=\"1\"><p:c/><d xmlns=\"\"><e/></d></p:b>"
        + "<p:f p:k=\"2\"/><g xmlns=\"urn:other\"><h/></g><i/></a>",
        $"<a><b xmlns=\"{Main}\" xmlns:q=\"{Rel}\" q:z=\"1\"/><c/><q:d xmlns:q=\"urn:q\"/></a>",
        "<a xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/&#109;ain\"><b/></a>",
        "<a b=\"&lt;&gt;&amp;&quot;&apos;&#65;&#x1F600;&#13;&#10;&#9;&#x10FFFF;&#xFFFD;&#0000065;\" c='x\"y' d=\"x'y\""
        + " e=\"1>2\" f=' a\tb\nc\r\nd\re ' g=\"\u00E9\u20AC\U0001F600\" h=''/>",
        "<a b=\"x>y\" c='>\"'><d e='\"' f=\"'>'\"/></a>",
        "<a  b = \"1\"\n\tc\r\n=\r\n'2' ><b /><c\n/></a >",
        "<!--c--><?pi x?><a><!-- <b> --><?pi <c> ?><![CDATA[<d>]]><e/><!----><![CDATA[]]]]></a><!--t-->\n",
        "\uFEFF<?xml version=\"1.0\"?><a><b/></a>",
        "<a xml:space=\"preserve\"><b xml:space=\"default\"/> </a>",
        "<donn\u00E9es xmlns=\"urn:x\"><\u00E9l\u00E9ment attr=\"v\"/></donn\u00E9es>",
        "<a>x > y \"z' <b/> 'q\" &amp; ]]</a>",
        string.Concat(Enumerable.Repeat("<n a=\"1\">", 200)) + string.Concat(Enumerable.Repeat("</n>", 200)),
        "<a>" + string.Concat(Enumerable.Range(0, 3000).Select(i => $"<c r=\"A{i}\" t=\"s\"><v>{i}</v></c>\r\n")) + "</a>",
    ];

    public static IEnumerable<string> TextContents() =>
    [
        "",
        "plain",
        " ",
        " \t\r\n ",
        "  padded  ",
        "&lt;&gt;&amp;&quot;&apos;",
        "&#65;&#x42;&#x1F600;&#13;&#10;&#9;&#32;&#x10FFFF;&#xFFFD;&#00000000067;",
        "a\r\nb\rc\nd\r",
        "\r",
        "\r\r\n\n\r",
        "a&#13;\nb",
        "<![CDATA[]]>",
        "<![CDATA[<x> & &amp; ]] ] ]>> ]]]]>",
        "a<![CDATA[b\r\nc\rd]]>e<![CDATA[f]]>",
        "a<!--c-->b<?pi d?>c<!-- < > & -->",
        "<!--only-->",
        "\u00E9\u20AC\U0001F600 \u4E2D\u6587",
        "x ] ]] > ]> \"q' y",
        "1.5E-3",
        string.Concat(Enumerable.Repeat("0123456789", 30)),
    ];

    public static IEnumerable<string> InlineContents() =>
    [
        "<t/>",
        "<t></t>",
        "<t> </t>",
        "<t>\r\n\t </t>",
        "<t xml:space=\"preserve\"> </t>",
        "<t xml:space='default'> </t>",
        "<t xml:space=\" preserve \"> </t>",
        "<t xml:space=\"&#112;reserve\"> </t>",
        "<t xml:space=\"bogus\"> </t>",
        "<t> a </t>",
        "<t> <!--c--> a</t>",
        "<t>a<!--c--> </t>",
        "<t>a<!--c-->b<?pi x?> <!--d-->c</t>",
        "<t>&#32;</t>",
        "<t>&#32;&#9;&#10;&#13;</t>",
        "<t>&#32;a</t>",
        "<t>a\r\nb</t>",
        "<t xml:space=\"preserve\"> <!--c--> </t>",
    ];

    public static IEnumerable<string> MalformedDocuments() =>
    [
        "",
        "   ",
        "<!--only a comment-->",
        "<a>",
        "<a><b></a></b>",
        "</a>",
        "<a/></a>",
        "<a/><b/>",
        "<a></a",
        "<a b=\"1></a>",
        "<a b='1></a>",
        "<>",
        "< a/>",
        "<:a/>",
        "<a:/>",
        "<p:a/>",
        "<a xmlns:p=\"\"/>",
        "<a><!-- unterminated </a>",
        "<a><![CDATA[ unterminated </a>",
        "<a><?pi unterminated </a>",
        "<a><!ELEMENT b></a>",
        "<!DOCTYPE a><a/>",
        "<!DOCTYPE a [<!ENTITY x \"y\">]><a>&x;</a>",
        "<a><!DOCTYPE b></a>",
    ];

    public static IEnumerable<string> MalformedTexts() =>
    [
        "&x;", "&bogus;", "&lt", "&", "& ", "&;", "&#;", "&#x;", "&#12a;", "&#xg;", "&#X41;",
        "&#0;", "&#1;", "&#8;", "&#xB;", "&#x1F;", "&#xD800;", "&#xDFFF;", "&#xFFFE;", "&#xFFFF;", "&#x110000;",
        "&#99999999999999999999;", "&#xFFFFFFFFFFFFFFFFFFFF;", "a\u0001b", "a\u0000b", "a\u001Fb",
    ];

    [Test]
    [MethodDataSource(nameof(TagDocuments))]
    public async Task Tags_and_attributes_match_XmlReader(string xml)
    {
        var bytes = Encoding.UTF8.GetBytes(xml);
        var expected = ReaderTags(bytes);

        foreach (var (window, trickle) in Variants)
            await Assert.That(ScannerTags(bytes, window, trickle)).IsEqualTo(expected);
    }

    [Test]
    [MethodDataSource(nameof(TextContents))]
    public async Task Element_text_matches_XmlReader_in_the_modes_that_keep_everything(string content)
    {
        var bytes = Encoding.UTF8.GetBytes($"<r xmlns=\"{Main}\"><t>{content}</t><after/></r>");
        var expected = ReaderText(bytes);

        foreach (var mode in new[] { TextMode.CellValue, TextMode.SharedText, TextMode.FormulaText })
        {
            foreach (var (window, trickle) in Variants)
                await Assert.That(ScannerText(bytes, mode, window, trickle)).IsEqualTo(expected);
        }
    }

    [Test]
    [MethodDataSource(nameof(InlineContents))]
    public async Task Inline_text_matches_the_text_the_model_reads_from_XmlReader(string t)
    {
        var bytes = Encoding.UTF8.GetBytes($"<is xmlns=\"{Main}\">{t}<after/></is>");
        var expected = ModelInlineText(bytes);

        foreach (var (window, trickle) in Variants)
            await Assert.That(ScannerText(bytes, TextMode.InlineText, window, trickle)).IsEqualTo(expected);
    }

    [Test]
    public async Task Inline_text_keeps_whitespace_under_an_inherited_xml_space()
    {
        var bytes = Encoding.UTF8.GetBytes(
            $"<is xmlns=\"{Main}\" xml:space=\"preserve\"><r xml:space=\"default\"><t> </t></r><t> </t><after/></is>");

        foreach (var (window, trickle) in Variants)
        {
            using var scanner = Open(bytes, window, trickle);
            char[] scratch = [];
            MoveToStart(scanner, "t");
            await Assert.That(scanner.ReadElementText(ref scratch, TextMode.InlineText)).IsEqualTo(0);
            MoveToStart(scanner, "t");
            await Assert.That(scanner.ReadElementText(ref scratch, TextMode.InlineText)).IsEqualTo(1);
        }
    }

    [Test]
    [Arguments("is", "<t> </t>")]
    [Arguments("is", "<t xml:space=\"preserve\"> </t>")]
    [Arguments("is", "<t> a </t>")]
    [Arguments("is", "<t>a<![CDATA[b]]>c</t>")]
    [Arguments("is", "<t><![CDATA[ ]]></t>")]
    [Arguments("is", "<t><![CDATA[]]>b</t>")]
    [Arguments("is", "<t> <![CDATA[b]]> </t>")]
    [Arguments("is", "<t><![CDATA[]]><![CDATA[b]]>c</t>")]
    [Arguments("is", "<t><![CDATA[]]><x/> <![CDATA[]]>c<![CDATA[d]]></t>")]
    [Arguments("is", "<t>a<x/>c</t>")]
    [Arguments("is", "<t>a<x>q</x>c</t>")]
    [Arguments("is", "<t>a<x xmlns=\"urn:o\">q</x>c</t>")]
    [Arguments("is", "<t><x/>c</t>")]
    [Arguments("is", "<t><x>q<y/></x>c<!--k-->d<x/>e</t>")]
    [Arguments("is", "<t><x/> <!--k-->d</t>")]
    [Arguments("is", "<t><x>q</x></t>")]
    [Arguments("is", "<t> <x/> c</t>")]
    [Arguments("is", "<t><![CDATA[a]]>b</t>")]
    [Arguments("is", "<t><![CDATA[a]]><![CDATA[b]]></t>")]
    [Arguments("is", "<t>a<!--c--><![CDATA[b]]></t>")]
    [Arguments("is", "<t><!--c--><![CDATA[b]]>c</t>")]
    [Arguments("is", "<t><![CDATA[a]]><x/>b</t>")]
    [Arguments("is", "<t><![CDATA[a]]><!--c-->b</t>")]
    [Arguments("is", "<t xml:space=\"preserve\"> <![CDATA[a]]> </t>")]
    [Arguments("is", "<t xml:space=\"preserve\"> <x/> </t>")]
    [Arguments("is", "<t>a<?pi x?>b<![CDATA[c]]></t>")]
    [Arguments("is", "<t> <!--c--> a</t>")]
    [Arguments("is", "<t>a<!--c--> </t>")]
    [Arguments("is", "<t>&#32;</t>")]
    [Arguments("is", "<t>a\r\nb&#13;</t>")]
    [Arguments("is", "<r><t> </t></r><r><t>b</t></r>")]
    [Arguments("is", "<r><t>a<![CDATA[ ]]></t></r><r><t>b</t></r>")]
    [Arguments("is", "<r><t>a<x/>z</t></r><r><t>b</t></r>")]
    [Arguments("is", "<r><t> <![CDATA[a]]>b</t></r><r><t>c</t></r>")]
    [Arguments("is", "<r><t> </t></r><r><t xml:space=\"preserve\"> </t></r><r><t>c</t></r>")]
    [Arguments("v", "<v> </v>")]
    [Arguments("v", "<v/>")]
    [Arguments("v", "<v>a<!--x-->b</v>")]
    [Arguments("v", "<v> <![CDATA[x]]> </v>")]
    [Arguments("v", "<v>a\r\nb&#13;&amp;</v>")]
    [Arguments("v", "<v>a<x/></v>")]
    [Arguments("v", "<v><x>q</x>a</v>")]
    [Arguments("f", "<f> A1 </f>")]
    [Arguments("f", "<f>A1<!--x-->+1</f>")]
    [Arguments("f", "<f>A1<![CDATA[+2]]></f>")]
    [Arguments("f", "<f>A1<x/></f>")]
    [Arguments("si", "<t> </t>")]
    [Arguments("si", "<t>a<![CDATA[ b]]><!--q--> </t>")]
    [Arguments("si", "<t>a<x/>b</t>")]
    [Arguments("si", "<r><t> </t></r><r><t>b</t></r>")]
    [Arguments("si", "<r><t><![CDATA[a]]>b<!--c-->d</t></r><r><t>c</t></r>")]
    [Arguments("si", "<r><t>a<x/>z</t></r><r><t>b</t></r>")]
    public async Task Each_text_mode_reads_what_the_model_load_reads(string kind, string content)
    {
        var (sheet, strings, element, mode) = kind switch
        {
            "is" => ($"<c r=\"A1\" t=\"inlineStr\"><is>{content}</is></c>", null, "t", TextMode.InlineText),
            "v" => ($"<c r=\"A1\" t=\"str\">{content}</c>", null, "v", TextMode.CellValue),
            "f" => ($"<c r=\"A1\">{content}</c>", null, "f", TextMode.FormulaText),
            _ => ("<c r=\"A1\" t=\"s\"><v>0</v></c>", $"<si>{content}</si>", "t", TextMode.SharedText),
        };
        var sheetXml = $"<worksheet xmlns=\"{Main}\"><sheetData><row r=\"1\">{sheet}</row></sheetData></worksheet>";
        var stringsXml = strings is null ? null : $"<sst xmlns=\"{Main}\">{strings}</sst>";
        var expected = ModelLoad(sheetXml, stringsXml);
        var scanned = Encoding.UTF8.GetBytes(stringsXml ?? sheetXml);

        foreach (var (window, trickle) in Variants)
            await Assert.That(ScannerTextOfEvery(scanned, element, mode, window, trickle)).IsEqualTo(expected);
    }

    [Test]
    public async Task A_child_element_in_a_cell_value_stops_the_read_before_the_element()
    {
        var bytes = Encoding.UTF8.GetBytes($"<c xmlns=\"{Main}\"><v>a<x/>b</v></c>");

        foreach (var (window, trickle) in Variants)
        {
            using var scanner = Open(bytes, window, trickle);
            char[] scratch = [];
            MoveToStart(scanner, "v");
            await Assert.That(scanner.ReadElementText(ref scratch, TextMode.CellValue)).IsEqualTo(Utf8XmlScanner.ChildElement);
            await Assert.That(scanner.Read()).IsEqualTo(XmlToken.StartTag);
            await Assert.That(Encoding.UTF8.GetString(scanner.LocalName)).IsEqualTo("x");
        }
    }

    /// <summary>
    /// A plain inline text read steps back in front of a CDATA section it meets. The copy of the string
    /// must stay whole wherever the section's opening lies against the scanner's window.
    /// </summary>
    [Test]
    [Arguments("<t>aaaaaaa<![CDATA[b<c]]>d</t>")]
    [Arguments("<t><![CDATA[b]]></t><t>e</t>")]
    [Arguments("<t>a\u00E9<!--c--> <![CDATA[]]><?pi?><![CDATA[b]]></t>")]
    public async Task A_captured_inline_string_is_whole_wherever_its_CDATA_lies_in_the_window(string content)
    {
        var element = $"<is xmlns=\"{Main}\">{content}</is>";
        var bytes = Encoding.UTF8.GetBytes($"<c>{new string(' ', 5)}{element}<after/></c>");

        foreach (var trickle in new[] { false, true })
        {
            for (var window = 1; window <= bytes.Length + 1; window++)
            {
                using var scanner = Open(bytes, window, trickle);
                var captured = new System.Buffers.ArrayBufferWriter<byte>();
                char[] scratch = [];
                MoveToStart(scanner, "is");
                var depth = scanner.Depth;
                scanner.BeginCapture(captured);

                await Assert.That(scanner.Read()).IsEqualTo(XmlToken.StartTag);
                await Assert.That(scanner.ReadElementText(ref scratch, TextMode.PlainInlineText))
                    .IsEqualTo(Utf8XmlScanner.ChildElement);
                while (scanner.Read() != XmlToken.EndTag || scanner.Depth != depth)
                {
                }

                scanner.EndCapture();
                await Assert.That(Encoding.UTF8.GetString(captured.WrittenSpan)).IsEqualTo(element);
            }
        }
    }

    [Test]
    public async Task Long_text_is_read_across_refills()
    {
        var content = string.Concat(Enumerable.Range(0, 12000).Select(i =>
            $"row {i} \u00E9\u20AC\U0001F600 &amp; &#x1F600;\r\n<![CDATA[<{i}>]]]]><!--{i}-->\r"));
        var bytes = Encoding.UTF8.GetBytes($"<r xmlns=\"{Main}\"><t>{content}</t><after/></r>");
        var expected = ReaderText(bytes);

        await Assert.That(expected.Length).IsGreaterThan(300_000);
        foreach (var (window, trickle) in Variants)
            await Assert.That(ScannerText(bytes, TextMode.SharedText, window, trickle) == expected).IsTrue();
    }

    [Test]
    public async Task A_tag_larger_than_the_window_grows_the_window()
    {
        var value = string.Concat(Enumerable.Repeat("0123456789 &amp; > ' ", 10000));
        var bytes = Encoding.UTF8.GetBytes($"<a><b long=\"{value}\" after=\"1\"/><c/></a>");
        var expected = ReaderTags(bytes);

        foreach (var (window, trickle) in Variants)
            await Assert.That(ScannerTags(bytes, window, trickle) == expected).IsTrue();
    }

    [Test]
    public async Task A_tag_larger_than_the_most_a_tag_may_hold_is_refused()
    {
        var bytes = Encoding.UTF8.GetBytes($"<a><b long=\"{new string('x', 5000)}\"/></a>");

        foreach (var (window, trickle) in Variants.Where(v => v.Window < 4096))
        {
            await Assert.That(() => ScannerWalk(bytes, window, trickle, rethrow: true, maxTagBytes: 4096))
                .Throws<PartStructureException>().WithMessageContaining("longer than 4096 bytes");
        }

        await Assert.That(ScannerTags(bytes, 1, true, maxTagBytes: 8192)).IsEqualTo(ReaderTags(bytes));
    }

    [Test]
    [MethodDataSource(nameof(MalformedDocuments))]
    public async Task Malformed_markup_is_refused_as_XmlReader_refuses_it(string xml)
    {
        var bytes = Encoding.UTF8.GetBytes(xml);

        await Assert.That(ReaderTags(bytes)).IsEqualTo(Failed);
        foreach (var (window, trickle) in Variants)
            await Assert.That(ScannerTags(bytes, window, trickle)).IsEqualTo(Failed);
    }

    [Test]
    [MethodDataSource(nameof(MalformedTexts))]
    public async Task A_malformed_reference_or_character_is_refused_as_XmlReader_refuses_it(string content)
    {
        var text = Encoding.UTF8.GetBytes($"<r xmlns=\"{Main}\"><t>{content}</t></r>");
        var attribute = Encoding.UTF8.GetBytes($"<r xmlns=\"{Main}\" a=\"{content}\"/>");

        await Assert.That(ReaderText(text)).IsEqualTo(Failed);
        foreach (var (window, trickle) in Variants)
            await Assert.That(ScannerText(text, TextMode.CellValue, window, trickle)).IsEqualTo(Failed);

        await Assert.That(ReaderTags(attribute)).IsEqualTo(Failed);
        foreach (var (window, trickle) in Variants)
            await Assert.That(ScannerTags(attribute, window, trickle)).IsEqualTo(Failed);
    }

    [Test]
    [Arguments(new byte[] { (byte)'x', 0xFF, (byte)'y' })]
    [Arguments(new byte[] { (byte)'x', 0xC3 })]
    [Arguments(new byte[] { 0xC0, 0x80 })]
    [Arguments(new byte[] { 0xED, 0xA0, 0x80 })]
    [Arguments(new byte[] { 0xF4, 0x90, 0x80, 0x80 })]
    [Arguments(new byte[] { 0xE2, 0x82, (byte)'z' })]
    public async Task Invalid_UTF8_is_refused_as_XmlReader_refuses_it(byte[] invalid)
    {
        byte[] text = [.. Encoding.UTF8.GetBytes($"<r xmlns=\"{Main}\"><t>"), .. invalid, .. "</t></r>"u8];
        byte[] attribute = [.. "<r a=\""u8, .. invalid, .. "\"/>"u8];

        await Assert.That(ReaderText(text)).IsEqualTo(Failed);
        await Assert.That(ReaderTags(attribute)).IsEqualTo(Failed);
        foreach (var (window, trickle) in Variants)
        {
            await Assert.That(ScannerText(text, TextMode.CellValue, window, trickle)).IsEqualTo(Failed);
            await Assert.That(ScannerTags(attribute, window, trickle)).IsEqualTo(Failed);
        }
    }

    [Test]
    public async Task Every_truncation_of_a_part_is_refused()
    {
        var bytes = Encoding.UTF8.GetBytes(
            "\uFEFF<?xml version=\"1.0\" encoding=\"UTF-8\"?>\r\n"
            + $"<w xmlns=\"{Main}\" xmlns:r=\"{Rel}\"><!--c--><a b=\"1>2\" r:id='x'><t>\u00E9&amp;&#x1F600;\r\n"
            + "<![CDATA[]]]]><?pi?></t><t/></a></w>");
        var failures = new List<string>();

        foreach (var (window, trickle) in Variants)
        {
            for (var length = 0; length < bytes.Length; length++)
            {
                if (ScannerWalk(bytes[..length], window, trickle) != Failed)
                    failures.Add($"{length} bytes, window {window}, trickle {trickle}");
            }

            await Assert.That(ScannerWalk(bytes, window, trickle)).IsNotEqualTo(Failed);
        }

        await Assert.That(failures).IsEmpty();
    }

    [Test]
    [Arguments("utf-16", true, false)]
    [Arguments("utf-16", true, true)]
    [Arguments("utf-16", false, false)]
    [Arguments("utf-16", false, true)]
    public async Task UTF16_is_read_as_XmlReader_reads_it(string name, bool byteOrderMark, bool bigEndian)
    {
        var encoding = new UnicodeEncoding(bigEndian, byteOrderMark);
        var xml = $"<?xml version=\"1.0\" encoding=\"{name}\"?><r xmlns=\"{Main}\" a=\"\u00E9\U0001F600\">"
                  + "<t>\u00E9\u20AC\U0001F600 &amp; \r\n\u4E2D</t><after/></r>";
        byte[] bytes = [.. encoding.GetPreamble(), .. encoding.GetBytes(xml)];
        var tags = ReaderTags(bytes);
        var text = ReaderText(bytes);

        await Assert.That(tags).IsNotEqualTo(Failed);
        foreach (var (window, trickle) in Variants)
        {
            await Assert.That(ScannerTags(bytes, window, trickle)).IsEqualTo(tags);
            await Assert.That(ScannerText(bytes, TextMode.SharedText, window, trickle)).IsEqualTo(text);
        }
    }

    /// <summary>Not read as U+FFFD, which a transcoder with the default fallback would make of it.</summary>
    [Test]
    [Arguments(new byte[] { 0x00, 0xD8 }, "b</t></r>")]
    [Arguments(new byte[] { 0x00, 0xDC }, "b</t></r>")]
    [Arguments(new byte[] { 0x00, 0xD8 }, "")]
    public async Task Invalid_UTF16_is_refused(byte[] invalid, string after)
    {
        var encoding = new UnicodeEncoding(bigEndian: false, byteOrderMark: true);
        byte[] bytes = [.. encoding.GetPreamble(), .. encoding.GetBytes("<r><t>a"), .. invalid, .. encoding.GetBytes(after)];

        await Assert.That(ReaderText(bytes)).IsEqualTo(Failed);
        foreach (var (window, trickle) in Variants)
            await Assert.That(ScannerText(bytes, TextMode.SharedText, window, trickle)).IsEqualTo(Failed);
    }

    [Test]
    [Arguments("iso-8859-1")]
    [Arguments("us-ascii")]
    [Arguments("UTF-8")]
    [Arguments("utf-16")]
    [Arguments("utf-32")]
    [Arguments("no-such-encoding")]
    public async Task A_declared_encoding_is_read_or_refused_as_XmlReader_does(string name)
    {
        byte[] bytes =
        [
            .. Encoding.ASCII.GetBytes($"<?xml version='1.0' encoding='{name}'?><r xmlns=\"{Main}\"><t>caf"),
            .. name == "iso-8859-1" ? new byte[] { 0xE9 } : "e"u8.ToArray(),
            .. "</t></r>"u8,
        ];
        var expected = ReaderText(bytes);

        foreach (var (window, trickle) in Variants)
            await Assert.That(ScannerText(bytes, TextMode.SharedText, window, trickle)).IsEqualTo(expected);
    }

    [Test]
    public async Task A_skipped_element_is_passed_over_as_XmlReader_skips_it()
    {
        var bytes = Encoding.UTF8.GetBytes(
            $"<a xmlns=\"{Main}\"><skip/><b/><skip x=\"1>2\"><skip><![CDATA[</skip>]]><!--</skip>--><c d='/skip>'/>"
            + "<?pi </skip>?>text &amp; </skip><e xmlns=\"urn:inner\"/></skip><f><skip>\r\n</skip></f><g/></a>");
        var expected = ReaderTags(bytes, skip: "skip");

        foreach (var (window, trickle) in Variants)
            await Assert.That(ScannerTags(bytes, window, trickle, skip: "skip")).IsEqualTo(expected);
    }

    [Test]
    public async Task The_byte_offset_is_that_of_the_current_tag()
    {
        var bytes = Encoding.UTF8.GetBytes("\uFEFF<a>\u00E9\n  <b c=\"1\"/></a>");

        foreach (var (window, trickle) in Variants)
        {
            using var scanner = Open(bytes, window, trickle);
            scanner.Read();
            await Assert.That(scanner.ByteOffset).IsEqualTo(3);
            scanner.Read();
            await Assert.That(scanner.ByteOffset).IsEqualTo(11);
            scanner.Read();
            await Assert.That(scanner.ByteOffset).IsEqualTo(21);
        }
    }

    [Test]
    public async Task An_error_names_the_part_and_the_byte()
    {
        var bytes = Encoding.UTF8.GetBytes("<a><b></a>");

        foreach (var (window, trickle) in Variants)
        {
            await Assert.That(() => ScannerWalk(bytes, window, trickle, rethrow: true))
                .Throws<PartStructureException>()
                .WithMessageContaining("The part '/part.xml' is not well-formed XML at byte 6. An end tag does not match");
        }
    }

    [Test]
    public async Task A_read_fault_of_the_stream_is_a_part_structure_error()
    {
        var bytes = Encoding.UTF8.GetBytes("<a>" + new string('x', 5000) + "</a>");
        using var scanner = Utf8XmlScanner.Create(new FaultingStream(bytes, failAt: 3000), "/part.xml");

        await Assert.That(() =>
            {
                while (scanner.Read() != XmlToken.End)
                {
                }
            })
            .Throws<PartStructureException>().WithMessageContaining("cannot be read");
    }

    [Test]
    public async Task Elements_nest_to_the_depth_limit_and_no_deeper()
    {
        static byte[] Nested(int depth) => Encoding.UTF8.GetBytes(
            string.Concat(Enumerable.Repeat("<n>", depth)) + string.Concat(Enumerable.Repeat("</n>", depth)));

        await Assert.That(ScannerWalk(Nested(Utf8XmlScanner.MaxDepth), 7, false)).IsNotEqualTo(Failed);
        await Assert.That(() => ScannerWalk(Nested(Utf8XmlScanner.MaxDepth + 1), 7, false, rethrow: true))
            .Throws<PartStructureException>().WithMessageContaining("levels deep");
    }

    [Test]
    public async Task Text_is_read_only_from_a_start_tag_and_the_end_is_final()
    {
        using var scanner = Open("<a/>"u8.ToArray(), Utf8XmlScanner.DefaultWindow, false);
        char[] scratch = [];

        await Assert.That(() => scanner.ReadElementText(ref scratch, TextMode.CellValue)).Throws<InvalidOperationException>();
        await Assert.That(() => scanner.SkipElement()).Throws<InvalidOperationException>();
        await Assert.That(scanner.Read()).IsEqualTo(XmlToken.StartTag);
        await Assert.That(scanner.ReadElementText(ref scratch, TextMode.CellValue)).IsEqualTo(0);
        await Assert.That(() => scanner.ReadElementText(ref scratch, TextMode.CellValue)).Throws<InvalidOperationException>();
        await Assert.That(scanner.Read()).IsEqualTo(XmlToken.End);
        await Assert.That(scanner.Read()).IsEqualTo(XmlToken.End);
        scanner.Dispose();
        scanner.Dispose();
    }

    private static Utf8XmlScanner Open(byte[] xml, int window, bool trickle, int maxTagBytes = Utf8XmlScanner.DefaultMaxTagBytes) =>
        Utf8XmlScanner.Create(trickle ? new TrickleStream(xml) : new MemoryStream(xml), "/part.xml", window, maxTagBytes);

    private static void MoveToStart(Utf8XmlScanner scanner, string localName)
    {
        XmlToken token;
        while ((token = scanner.Read()) != XmlToken.End)
        {
            if (token == XmlToken.StartTag && scanner.LocalName.SequenceEqual(Encoding.UTF8.GetBytes(localName)))
                return;
        }

        throw new InvalidOperationException($"No <{localName}>.");
    }

    private static string ScannerTags(byte[] xml, int window, bool trickle,
        int maxTagBytes = Utf8XmlScanner.DefaultMaxTagBytes, string? skip = null)
    {
        try
        {
            using var scanner = Open(xml, window, trickle, maxTagBytes);
            var tags = new StringBuilder();
            char[] scratch = [];
            XmlToken token;
            while ((token = scanner.Read()) != XmlToken.End)
            {
                var name = Encoding.UTF8.GetString(scanner.LocalName);
                tags.Append(token == XmlToken.StartTag ? 'S' : 'E').Append(scanner.Depth)
                    .Append(' ').Append(scanner.Namespace).Append(' ').Append(name);
                if (token == XmlToken.StartTag)
                {
                    var attributes = scanner.Attributes;
                    while (attributes.MoveNext())
                    {
                        var length = scanner.DecodeAttribute(attributes.RawValue, ref scratch);
                        tags.Append(" [").Append(attributes.Namespace).Append(' ')
                            .Append(Encoding.UTF8.GetString(attributes.LocalName)).Append('=')
                            .Append(scratch, 0, length).Append(']');
                    }

                    if (scanner.IsEmptyElement)
                        tags.Append(" /");

                    if (name == skip)
                    {
                        scanner.SkipElement();
                        tags.Append(" skipped");
                    }
                }

                tags.Append('\n');
            }

            return tags.ToString();
        }
        catch (PartStructureException)
        {
            return Failed;
        }
    }

    private static string ReaderTags(byte[] xml, string? skip = null)
    {
        try
        {
            using var reader = PartXmlReader.Create(new MemoryStream(xml), ignoreWhitespace: false);
            var tags = new StringBuilder();
            var more = reader.Read();
            while (more)
            {
                if (reader.NodeType is not (XmlNodeType.Element or XmlNodeType.EndElement))
                {
                    more = reader.Read();
                    continue;
                }

                var isStart = reader.NodeType == XmlNodeType.Element;
                tags.Append(isStart ? 'S' : 'E').Append(reader.Depth)
                    .Append(' ').Append(NsOf(reader.NamespaceURI)).Append(' ').Append(reader.LocalName);
                if (isStart)
                {
                    var isEmpty = reader.IsEmptyElement;
                    while (reader.MoveToNextAttribute())
                        tags.Append(" [").Append(NsOf(reader.NamespaceURI)).Append(' ').Append(reader.LocalName).Append('=').Append(reader.Value).Append(']');

                    reader.MoveToElement();
                    if (isEmpty)
                        tags.Append(" /");

                    if (reader.LocalName == skip)
                    {
                        tags.Append(" skipped\n");
                        reader.Skip();
                        more = !reader.EOF;
                        continue;
                    }
                }

                tags.Append('\n');
                more = reader.Read();
            }

            return tags.ToString();
        }
        catch (XmlException)
        {
            return Failed;
        }
    }

    private static XmlNs NsOf(string uri) => uri switch
    {
        "" => XmlNs.None,
        Main or Strict => XmlNs.Main,
        Rel or StrictRel => XmlNs.Relationships,
        _ => XmlNs.Other,
    };

    private static string ScannerText(byte[] xml, TextMode mode, int window, bool trickle)
    {
        try
        {
            using var scanner = Open(xml, window, trickle);
            char[] scratch = [];
            MoveToStart(scanner, "t");
            var depth = scanner.Depth;
            var length = scanner.ReadElementText(ref scratch, mode);
            if (length == Utf8XmlScanner.ChildElement)
                return HasChild;

            var text = new string(scratch, 0, length);
            if (scanner.Depth != depth || !scanner.LocalName.SequenceEqual("t"u8))
                throw new InvalidOperationException("The scanner is not on the end tag of the element it read.");

            while (scanner.Read() != XmlToken.End)
            {
            }

            return text;
        }
        catch (PartStructureException)
        {
            return Failed;
        }
    }

    private static string ScannerTextOfEvery(byte[] xml, string element, TextMode mode, int window, bool trickle)
    {
        try
        {
            using var scanner = Open(xml, window, trickle);
            char[] scratch = [];
            var text = new StringBuilder();
            XmlToken token;
            while ((token = scanner.Read()) != XmlToken.End)
            {
                if (token != XmlToken.StartTag || scanner.Namespace != XmlNs.Main
                    || !scanner.LocalName.SequenceEqual(Encoding.UTF8.GetBytes(element)))
                {
                    continue;
                }

                var length = scanner.ReadElementText(ref scratch, mode);
                if (length == Utf8XmlScanner.ChildElement)
                    return Failed;

                text.Append(scratch, 0, length);
            }

            return text.ToString();
        }
        catch (PartStructureException)
        {
            return Failed;
        }
    }

    private static string ReaderText(byte[] xml)
    {
        try
        {
            using var reader = PartXmlReader.Create(new MemoryStream(xml), ignoreWhitespace: false);
            reader.ReadToFollowing("t");
            var text = reader.ReadElementContentAsString();
            while (reader.Read())
            {
            }

            return text;
        }
        catch (XmlException)
        {
            return Failed;
        }
    }

    private static string ModelInlineText(byte[] xml)
    {
        try
        {
            using var reader = PartXmlReader.Create(new MemoryStream(xml), ignoreWhitespace: false);
            reader.ReadToFollowing("t");
            var text = new StringBuilder();
            if (!reader.IsEmptyElement)
            {
                reader.Read();
                while (reader.NodeType is XmlNodeType.Text or XmlNodeType.Whitespace or XmlNodeType.SignificantWhitespace)
                {
                    if (reader.NodeType != XmlNodeType.Whitespace)
                        text.Append(reader.Value);
                    reader.Read();
                }
            }

            while (reader.Read())
            {
            }

            return text.ToString();
        }
        catch (XmlException)
        {
            return Failed;
        }
    }

    private static string ModelLoad(string sheetXml, string? sharedStringsXml)
    {
        using var package = new MemoryStream();
        using (var workbook = new XLWorkbook())
        {
            workbook.AddWorksheet("S").Cell(1, 1).Value = "shared";
            workbook.SaveAs(package);
        }

        using (var zip = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true))
        {
            Replace(zip, "xl/worksheets/sheet1.xml", sheetXml);
            if (sharedStringsXml is not null)
                Replace(zip, "xl/sharedStrings.xml", sharedStringsXml);
        }

        package.Position = 0;
        try
        {
            using var loaded = new XLWorkbook(package);
            var cell = loaded.Worksheet(1).Cell(1, 1);
            return cell.HasFormula ? cell.FormulaA1 : cell.CachedValue.ToString();
        }
        catch (Exception e) when (e is PartStructureException or XmlException)
        {
            return Failed;
        }
    }

    private static void Replace(ZipArchive zip, string name, string xml)
    {
        zip.GetEntry(name)!.Delete();
        using var entry = zip.CreateEntry(name).Open();
        entry.Write(Encoding.UTF8.GetBytes(xml));
    }

    private static string ScannerWalk(byte[] xml, int window, bool trickle, bool rethrow = false,
        int maxTagBytes = Utf8XmlScanner.DefaultMaxTagBytes)
    {
        try
        {
            using var scanner = Open(xml, window, trickle, maxTagBytes);
            char[] scratch = [];
            var count = 0;
            XmlToken token;
            while ((token = scanner.Read()) != XmlToken.End)
            {
                count++;
                if (token != XmlToken.StartTag)
                    continue;

                var attributes = scanner.Attributes;
                while (attributes.MoveNext())
                    scanner.DecodeAttribute(attributes.RawValue, ref scratch);

                if (scanner.LocalName.SequenceEqual("t"u8))
                    scanner.ReadElementText(ref scratch, TextMode.SharedText);
            }

            return count.ToString();
        }
        catch (PartStructureException) when (!rethrow)
        {
            return Failed;
        }
    }

    private sealed class FaultingStream(byte[] bytes, int failAt) : MemoryStream(bytes)
    {
        public override int Read(byte[] buffer, int offset, int count)
        {
            if (Position >= failAt)
                throw new InvalidDataException("The archive entry is damaged.");

            return base.Read(buffer, offset, (int)Math.Min(count, failAt - Position));
        }
    }

    private sealed class TrickleStream(byte[] bytes) : MemoryStream(bytes)
    {
        public override int Read(byte[] buffer, int offset, int count) => base.Read(buffer, offset, Math.Min(count, 1));
    }
}
