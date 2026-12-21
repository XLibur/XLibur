using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Security.Cryptography;
using System.Text;
using System.Threading.Tasks;
using XLibur.Excel;
using XLibur.Excel.Cells;
using XLibur.Excel.IO;
using XLibur.Excel.IO.Packaging;
using XLibur.Excel.RichText;
using XLibur.Excel.Rows;
using XLibur.Tests.Utils;

namespace XLibur.Tests.Excel.IO;

/// <summary>
/// What a load reads from the cells of a sheet: values, formulas, styles, inline strings, rows,
/// encodings, and the exception a part is refused with.
/// <para>
/// The expectations in <c>Resource/Other/SheetDataLoadExpectations.txt</c> were recorded from the
/// <see cref="System.Xml.XmlReader"/> cell reader before #1494 deleted it, so they hold
/// <see cref="Utf8XmlScanner"/> to what that reader gave. After a deliberate change, run
/// <see cref="Record_the_expectations"/> and review the diff of the file.
/// </para>
/// </summary>
public class SheetDataLoadTests
{
    private const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string X14Ac = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac";
    private const string Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    private const string Preserve = " xml:space=\"preserve\"";
    private const string ExpectationsResource = "Other.SheetDataLoadExpectations.txt";

    /// <summary>A dump longer than this is recorded as a digest.</summary>
    private const int MaxRecordedLines = 60;

    private const int MaxRecordedLineLength = 1000;

    private const string RichInline =
        "<is><r><rPr><b/><sz val=\"14\"/><color rgb=\"FFFF0000\"/><rFont val=\"Arial\"/></rPr><t>bold</t></r>"
        + "<r><t xml:space=\"preserve\"> plain</t></r></is>";

    private static readonly Lazy<Dictionary<string, string>> Recorded = new(ReadExpectations);

    public sealed record SheetCase(string Name, Func<byte[]> Package, bool DefersCells = false)
    {
        public override string ToString() => Name;
    }

    public static IEnumerable<Func<SheetCase>> Cases() => AllCases().Select(c => (Func<SheetCase>)(() => c));

    public static IEnumerable<string> Workbooks() =>
        TestHelper.ListResourceFiles(name =>
            name.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase)
            || name.EndsWith(".xlsm", StringComparison.OrdinalIgnoreCase));

    [Test]
    [MethodDataSource(nameof(Cases))]
    public async Task Sheet_data_loads_as_recorded(SheetCase sheetCase)
    {
        var expected = Recorded.Value.GetValueOrDefault(sheetCase.Name);

        var actual = Outcome(sheetCase.Package(), sheetCase.DefersCells, digest: false);

        await Assert.That(expected).IsNotNull();
        await Assert.That(actual).IsEqualTo(expected);
    }

    /// <summary>Deferred, a plain sheet is read when its cells are asked for and every other sheet at load.</summary>
    [Test]
    public async Task Every_workbook_loads_as_recorded()
    {
        var differences = new List<string>();
        var files = Workbooks().ToList();
        foreach (var file in files)
        {
            var expected = Recorded.Value.GetValueOrDefault(CorpusName(file)) ?? "nothing";
            var actual = Outcome(ResourceBytes(file), defersCells: true, digest: true);
            if (actual != expected)
                differences.Add($"{file}: recorded {expected}, loaded {actual}");
        }

        var corpusNames = files.Select(CorpusName).ToHashSet(StringComparer.Ordinal);
        differences.AddRange(Recorded.Value.Keys
            .Where(name => name.StartsWith("corpus/", StringComparison.Ordinal) && !corpusNames.Contains(name))
            .Select(name => $"{name}: recorded, but no such workbook"));
        if (differences.Count > 0)
            differences.Insert(0, "A new or changed workbook: run Record_the_expectations and review the diff of the file.");

        await Assert.That(files.Count).IsGreaterThan(300);
        await Assert.That(differences).IsEmpty();
    }

    /// <summary>The cases that exercise the scanner's window and the 16 MB limit are as large as they need to be.</summary>
    [Test]
    public async Task The_large_cases_are_large_enough()
    {
        await Assert.That(SheetXmlLength(RichInlineAcrossWindows())).IsGreaterThan(4 * Utf8XmlScanner.DefaultWindow);
        await Assert.That(SheetXmlLength(LongText())).IsGreaterThan(2 * Utf8XmlScanner.DefaultWindow);
        await Assert.That(SheetXmlLength(TooLargeToBuffer(""))).IsGreaterThan(WorksheetPartBuffer.MaxBufferedLength);
    }

    /// <summary>
    /// An element inside an <c>&lt;f&gt;</c> is well-formed XML that the format does not allow, and the
    /// scanner reports it as it reports one inside a <c>&lt;v&gt;</c>. So it does in a part too large to
    /// buffer, which shows the scanner read its cells.
    /// </summary>
    [Test]
    [Arguments(0)]
    [Arguments(WorksheetPartBuffer.MaxBufferedLength)]
    public async Task An_element_inside_a_formula_is_refused_as_a_malformed_part(int padding)
    {
        var package = Package("<row r=\"1\"><c r=\"A1\"><f>A2<x/></f><v>1</v></c></row>" + new string(' ', padding));

        await Assert.That(Outcome(package, defersCells: false, digest: false))
            .StartsWith($"! {typeof(PartStructureException).FullName}: ");
    }

    /// <summary>
    /// A prefix that one cell's inline string declares is not declared in the next cell's. The position in
    /// the message is not asserted: the scanner reads a rich inline string from a copy of it.
    /// </summary>
    [Test]
    [Arguments("<c r=\"A1\" t=\"inlineStr\" xmlns:q=\"urn:q\"><is>")]
    [Arguments("<c r=\"A1\" t=\"inlineStr\"><is xmlns:q=\"urn:q\">")]
    [Arguments("<c r=\"A1\" t=\"inlineStr\"><is><r xmlns:q=\"urn:q\"><rPr><b q:x=\"1\"/></rPr><t>a</t></r>")]
    public async Task A_prefix_declared_for_one_inline_string_is_undeclared_in_the_next(string start)
    {
        const string usesQ = "<r><rPr><b q:x=\"1\"/></rPr><t>b</t></r>";
        var package = Package($"<row r=\"1\">{start}{usesQ}</is></c><c r=\"B1\" t=\"inlineStr\"><is>{usesQ}</is></c></row>");

        await Assert.That(Outcome(package, defersCells: false, digest: false))
            .StartsWith("! System.Xml.XmlException: 'q' is an undeclared prefix.");
    }

    /// <summary>The same in a part the locator cannot place shows the scanner read the cells of that part.</summary>
    [Test]
    [Arguments("utf-8", "<!--c--><sheetData>{0}</sheetData>")]
    [Arguments("utf-8", "<sheetData>{0}<!--c--></sheetData>")]
    [Arguments("utf-8", "<sheetData><row r=\"9\"><c r=\"A9\"><v><![CDATA[1]]></v></c></row>{0}</sheetData>")]
    [Arguments("utf-16", "<sheetData>{0}</sheetData>")]
    [Arguments("iso-8859-1", "<sheetData>{0}</sheetData>")]
    public async Task The_scanner_reads_the_cells_of_a_part_the_locator_cannot_place(string encodingName, string content)
    {
        Encoding encoding = encodingName switch
        {
            "utf-16" => new UnicodeEncoding(bigEndian: false, byteOrderMark: true),
            "iso-8859-1" => Encoding.Latin1,
            _ => new UTF8Encoding(encoderShouldEmitUTF8Identifier: false),
        };
        var sheet = $"<?xml version=\"1.0\" encoding=\"{encodingName}\"?><worksheet xmlns=\"{Main}\">"
                    + string.Format(CultureInfo.InvariantCulture, content, "<row r=\"1\"><c r=\"A1\"><f>A2<x/></f><v>1</v></c></row>")
                    + "</worksheet>";
        var package = PackageOfSheet([.. encoding.GetPreamble(), .. encoding.GetBytes(sheet)]);

        await Assert.That(Outcome(package, defersCells: false, digest: false))
            .StartsWith($"! {typeof(PartStructureException).FullName}: ");
    }

    /// <summary>
    /// Writes the expectations file from what the load gives now. The file is the only check on what the
    /// scanner reads, so review its diff line by line before committing it: a re-record that only turns
    /// the tests green also records the regression.
    /// </summary>
    [Test]
    [Explicit]
    public void Record_the_expectations()
    {
        var text = new StringBuilder()
            .Append("# What a load reads from the cells of each case in SheetDataLoadTests, and of each test workbook.\r\n")
            .Append("# Recorded by SheetDataLoadTests.Record_the_expectations. A cell is its reference, type and value,\r\n")
            .Append("# then what it has beyond a value. '!' is the exception a load refuses the part with, and '=' a digest\r\n")
            .Append("# of a dump too long to keep here.\r\n");
        foreach (var sheetCase in AllCases())
            AppendSection(text, sheetCase.Name, Outcome(sheetCase.Package(), sheetCase.DefersCells, digest: false));

        foreach (var file in Workbooks())
            AppendSection(text, CorpusName(file), Outcome(ResourceBytes(file), defersCells: true, digest: true));

        File.WriteAllText(Path.Combine(ProjectDirectory(), "Resource", "Other", "SheetDataLoadExpectations.txt"), text.ToString());
    }

    private static IEnumerable<SheetCase> AllCases()
    {
        foreach (var (name, sheetData) in PlainSheetData())
        {
            yield return new SheetCase(name, () => Package(sheetData));
            yield return new SheetCase(name + " preserve", () => Package(sheetData, Preserve));
        }

        foreach (var (name, sheetData) in RefusedSheetData())
            yield return new SheetCase("refused/" + name, () => Package(sheetData));

        yield return new SheetCase("prefixed sheet", PrefixedSheet);
        yield return new SheetCase("rich inline across windows", RichInlineAcrossWindows);
        yield return new SheetCase("rich inline namespaces", RichInlineNamespaces);

        yield return new SheetCase("long text", LongText);

        foreach (var depth in new[] { WorksheetSheetDataReader.MaxInlineStringDepth + 1, Utf8XmlScanner.MaxDepth + 10 })
        {
            var nested = string.Concat(Enumerable.Repeat("<r>", depth)) + string.Concat(Enumerable.Repeat("</r>", depth));
            yield return new SheetCase($"inline string nested {depth} deep",
                () => Package($"<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is>{nested}</is></c></row>"));
        }

        foreach (var (name, sheetData) in LaterSheetData())
        {
            yield return new SheetCase("later/" + name, () => PlainPackage(sheetData), DefersCells: true);
            yield return new SheetCase("later/" + name + " at load", () => PlainPackage(sheetData));
        }

        foreach (var (name, sheetData) in LaterSheetData())
            yield return new SheetCase("too large to buffer/" + name, () => TooLargeToBuffer(sheetData));

        yield return new SheetCase("too large to buffer/everything", () => TooLargeToBuffer(
            "<row r=\"1\" ht=\"30\" customHeight=\"1\"><c r=\"A1\" t=\"s\"><v>0</v></c><c r=\"B1\" t=\"s\" s=\"1\"><v>1</v></c>"
            + "<c r=\"C1\" s=\"2\"><v>45000.5</v></c><c r=\"D1\"><f>A3+1</f><v>2</v></c>"
            + "<c r=\"E1\"><f t=\"shared\" ref=\"E1:E2\" si=\"0\">D1*2</f><v>4</v></c>"
            + "<c r=\"F1\" t=\"inlineStr\"><is><t>plain</t></is></c><c r=\"G1\" t=\"inlineStr\">" + RichInline + "</c></row>"
            + "<row r=\"2\"><c r=\"E2\"><f t=\"shared\" si=\"0\"/><v>0</v></c><c r=\"F2\" t=\"str\"><v>a &amp; b</v></c></row>"));

        yield return new SheetCase("encoding/utf-16le", () => EncodedSheet("utf-16", new UnicodeEncoding(false, true), "caf\u00E9 \u20AC \u4E2D \U0001F600"));
        yield return new SheetCase("encoding/utf-16be", () => EncodedSheet("utf-16", new UnicodeEncoding(true, true), "caf\u00E9 \u20AC \u4E2D \U0001F600"));
        yield return new SheetCase("encoding/iso-8859-1", () => EncodedSheet("iso-8859-1", Encoding.Latin1, "caf\u00E9 \u00F1 \u00FC"));

        // .NET reads Windows-1252 only when the application registers the code pages provider, which
        // these tests do not. The structural pass refuses the part before the cells are read.
        yield return new SheetCase("encoding/windows-1252", () => PackageOfSheet(Encoding.Latin1.GetBytes(
            $"<?xml version=\"1.0\" encoding=\"windows-1252\"?><worksheet xmlns=\"{Main}\"><sheetData>"
            + "<row r=\"1\"><c r=\"A1\" t=\"str\"><v>caf\u00E9</v></c></row></sheetData></worksheet>")));

        // A lone surrogate the scanner must not read as U+FFFD; the structural pass refuses it first.
        yield return new SheetCase("encoding/utf-16 lone surrogate in a value",
            () => Utf16Sheet("<c r=\"A1\" t=\"str\"><v>a\uE000b</v></c>", 0));
        yield return new SheetCase("encoding/utf-16 lone surrogate in an inline string",
            () => Utf16Sheet("<c r=\"A1\" t=\"inlineStr\"><is><t>a\uE000b</t></is></c>", 0));
        yield return new SheetCase("encoding/utf-16 odd byte after the root",
            () => Utf16Sheet("<c r=\"A1\" t=\"str\"><v>ab</v></c>", 1));

        foreach (var (name, sheetData) in CutSheetData())
        {
            yield return new SheetCase("cut/" + name, () => Package(sheetData));
            yield return new SheetCase("cut/" + name + " preserve", () => Package(sheetData, Preserve));
        }

        foreach (var (name, sheetFormat) in UnplacedSheets())
            yield return new SheetCase("unplaced/" + name, () => UnplacedSheet(sheetFormat));

        foreach (var (name, sheetData) in UnplacedRefusedSheetData())
            yield return new SheetCase("unplaced refused/" + name, () => Package(sheetData));

        // A part the locator cannot place is checked whole for depth before its structure is read.
        const int levels = PartDepthGuard.MaxDepth;
        var deep = string.Concat(Enumerable.Repeat("<deep>", levels)) + string.Concat(Enumerable.Repeat("</deep>", levels));
        yield return new SheetCase("unplaced refused/nested too deep in a cell",
            () => Package($"<!--c--><row r=\"1\"><c r=\"A1\"><v>1</v>{deep}</c></row>"));
    }

    private static (string, string)[] PlainSheetData() =>
    [
        ("numbers and styles", "<row r=\"1\"><c r=\"A1\"><v>1.5</v></c><c r=\"B1\" s=\"1\"><v>2</v></c><c r=\"C1\" s=\"2\"><v>45000.5</v></c></row>"),
        ("no references", "<row><c><v>1</v></c><c><v>2</v></c></row><row><c r=\"C5\"><v>3</v></c><c><v>4</v></c></row><row r=\"9\"/><row><c><v>5</v></c></row>"),
        ("types", "<row r=\"1\"><c r=\"A1\" t=\"b\"><v>1</v></c><c r=\"B1\" t=\"e\"><v>#DIV/0!</v></c><c r=\"C1\" t=\"str\"><v>text</v></c>"
                  + "<c r=\"D1\" t=\"d\"><v>2024-01-02T03:04:05</v></c><c r=\"E1\" t=\"s\"><v>0</v></c><c r=\"F1\" t=\"s\"><v>1</v></c>"
                  + "<c r=\"G1\" t=\"s\"><v>99</v></c><c r=\"H1\" t=\"n\"><v>-1E-3</v></c><c r=\"I1\" t=\"s\" s=\"1\"><v>1</v></c></row>"),
        ("empty cells", "<row r=\"1\"><c r=\"A1\"/><c r=\"B1\" s=\"1\"/><c r=\"C1\" t=\"s\"/><c r=\"D1\" t=\"str\"></c><c r=\"E1\" t=\"s\"><v/></c>"
                        + "<c r=\"F1\"><v></v></c><c r=\"G1\" t=\"b\"><v/></c></row>"),
        ("row attributes", "<row r=\"2\" ht=\"30\" customHeight=\"1\" hidden=\"1\" outlineLevel=\"2\" collapsed=\"1\" ph=\"1\" s=\"1\" customFormat=\"1\" "
                           + "x14ac:dyDescent=\"0.25\" spans=\"1:3\"><c r=\"A2\"><v>1</v></c><c r=\"B2\" s=\"2\"><v>2</v></c></row>"
                           + "<row r=\"3\" ht=\"20\"/><row r=\"4\" s=\"2\" customFormat=\"true\"><c r=\"A4\"/></row><row r=\"5\" customFormat=\"1\"/>"
                           + "<row r=\"6\" hidden=\"0\" s=\"1\"><c r=\"A6\" s=\"1\"><v>3</v></c></row>"),
        ("dyDescent namespaces", "<row r=\"1\" q:dyDescent=\"0.5\" xmlns:q=\"urn:other\"><c r=\"A1\"><v>1</v></c></row>"
                                 + "<row r=\"2\" z:dyDescent=\"0.75\" xmlns:z=\"" + X14Ac + "\"><c r=\"A2\"><v>1</v></c></row>"
                                 + "<row r=\"3\" dyDescent=\"0.9\"><c r=\"A3\"><v>1</v></c></row>"),
        ("phonetic and metadata", "<row r=\"1\"><c r=\"A1\" ph=\"1\" cm=\"1\" vm=\"2\"><v>1</v></c><c r=\"B1\" ph=\"0\"><v>2</v></c><c r=\"C1\" vm=\"7\" t=\"e\"><v>#VALUE!</v></c></row>"),
        ("attribute syntax", "<row r = '2' ht='12.5'><c r = 'B2' s='1'  t = \"n\" foo=\"bar\"><v>7</v></c><c r=\"&#67;2\" s=\"&#49;\"><v>8</v></c>"
                             + "<c\tr=\"D2\"\r\n t=\"s&#116;r\"><v>9</v></c><c r=\"F2\" s=\"x\"><v>11</v></c></row>"),
        ("formulas", "<row r=\"1\"><c r=\"A1\"><v>1</v></c><c r=\"B1\"><f>A1+1</f><v>2</v></c><c r=\"C1\"><f>A1</f></c>"
                     + "<c r=\"D1\" t=\"str\"><f>IF(A1&lt;2,\"a&amp;b\",\"\")</f><v>a&amp;b</v></c><c r=\"E1\"><f> A1 </f><v>1</v></c>"
                     + "<c r=\"F1\" t=\"str\"><f>\"x\"</f><v></v></c><c r=\"G1\" t=\"e\"><f>1/0</f><v>#DIV/0!</v></c><c r=\"H1\"><f/><v>3</v></c></row>"),
        ("shared formulas", "<row r=\"1\"><c r=\"A1\"><v>1</v></c><c r=\"B1\"><f t=\"shared\" ref=\"B1:B3\" si=\"0\">A1*10</f><v>10</v></c></row>"
                            + "<row r=\"2\"><c r=\"A2\"><v>2</v></c><c r=\"B2\"><f t=\"shared\" si=\"0\"/><v>20</v></c></row>"
                            + "<row r=\"3\"><c r=\"A3\"><v>3</v></c><c r=\"B3\"><f si=\"0\" t=\"shared\"></f></c><c r=\"C3\"><f t=\"shared\"/><v>1</v></c></row>"),
        ("array and data table formulas", "<row r=\"5\"><c r=\"A5\"><f t=\"array\" ref=\"A5:B5\">A1:B1*2</f><v>2</v></c><c r=\"B5\"><v>4</v></c>"
                                          + "<c r=\"C5\" cm=\"1\"><f t=\"array\" aca=\"1\" ref=\"C5\">SUM(A1:B1)</f><v>3</v></c><c r=\"D5\"><f t=\"array\">A1</f><v>1</v></c></row>"
                                          + "<row r=\"7\"><c r=\"B7\"><f t=\"dataTable\" ref=\"B7:B9\" dt2D=\"0\" dtr=\"0\" r1=\"A1\"/><v>1</v></c>"
                                          + "<c r=\"D7\"><f t=\"dataTable\" ref=\"D7:E8\" dt2D=\"1\" dtr=\"1\" r1=\"A1\" r2=\"A2\" del1=\"1\" del2=\"true\"/><v>1</v></c></row>"),
        ("plain inline strings", "<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>abc</t></is></c><c r=\"B1\" t=\"inlineStr\"><is/></c>"
                                 + "<c r=\"C1\" t=\"inlineStr\"><is></is></c><c r=\"D1\" t=\"inlineStr\"><is><t/></is></c>"
                                 + "<c r=\"E1\" t=\"inlineStr\"><is><t>   </t></is></c><c r=\"F1\" t=\"inlineStr\"><is><t xml:space=\"preserve\">   </t></is></c>"
                                 + "<c r=\"G1\" t=\"inlineStr\"><is><t>a &amp; b &#x41; _x000D_ \U0001F600</t></is></c><c r=\"H1\" t=\"inlineStr\"/>"
                                 + "<c r=\"I1\" t=\"inlineStr\"><is> <t> padded </t> </is></c><c r=\"J1\" t=\"inlineStr\"><is><t>&#32;&#9;</t></is></c></row>"),
        ("rich inline strings", "<row r=\"1\"><c r=\"A1\" t=\"inlineStr\" s=\"1\">" + RichInline + "</c>"
                                + "<c r=\"B1\" t=\"inlineStr\"><is><t>課きく</t><rPh sb=\"0\" eb=\"1\"><t>カ</t></rPh><phoneticPr fontId=\"1\" type=\"noConversion\"/></is></c>"
                                + "<c r=\"C1\" t=\"inlineStr\"><is><t>a<b/>c</t></is></c><c r=\"D1\" t=\"inlineStr\"><is><t>a</t><t>b</t></is></c>"
                                + "<c r=\"E1\" t=\"inlineStr\"><is><foo/><t>x</t></is></c><c r=\"F1\" t=\"inlineStr\"><is><q:t xmlns:q=\"urn:q\">x</q:t></is></c>"
                                + "<c r=\"G1\" t=\"inlineStr\"><is><r><t>only</t></r></is></c><c r=\"H1\" t=\"inlineStr\"><is><r><rPr><i/></rPr><t/></r></is></c></row>"),
        ("values with inline strings", "<row r=\"1\"><c r=\"A1\"><v>1</v><is><t>x</t></is></c><c r=\"B1\" t=\"inlineStr\"><v>5</v><is><t>x</t></is></c>"
                                       + "<c r=\"C1\" t=\"inlineStr\"><f>A1</f><is><t>y</t></is></c><c r=\"D1\" t=\"inlineStr\"><is><t>z</t></is><v>6</v></c>"
                                       + "<c r=\"E1\"><v>1</v><f>A1</f></c><c r=\"F1\" t=\"inlineStr\"><v>5</v>" + RichInline + "</c></row>"),
        ("foreign elements", "<row r=\"1\"><extLst><ext uri=\"x\"><c r=\"Z1\"><v>0</v></c></ext></extLst><c r=\"A1\"><extLst/><v>1</v><foo><v>9</v></foo></c>"
                             + "<q:c xmlns:q=\"urn:q\" r=\"B1\"><v>5</v></q:c><c r=\"C1\"><v>2</v></c></row>"
                             + "<foo><row r=\"9\"><c r=\"A9\"><v>9</v></c></row></foo><q:row xmlns:q=\"urn:q\" r=\"3\"/><row r=\"4\"><c r=\"A4\"><v>4</v></c></row>"),
        ("whitespace", "\r\n  <row r=\"1\">\r\n    <c r=\"A1\">\r\n      <v> 1 </v>\r\n    </c>\r\n    <c r=\"B1\" t=\"str\">\r\n      <v>\r\n</v>\r\n    </c>\r\n"
                       + "    <c r=\"C1\" t=\"str\"><v>a\r\nb\rc\nd</v></c> stray <c r=\"D1\" t=\"inlineStr\">\r\n <is>\r\n <t>x\r\ny</t>\r\n </is>\r\n </c>\r\n  </row>\r\n"),
        ("prefixed main namespace", "<row r=\"1\" xmlns:m=\"" + Main + "\"><m:c r=\"A1\"><m:v>1</m:v></m:c><m:c r=\"B1\" t=\"inlineStr\"><m:is><m:r><m:rPr><m:b/></m:rPr>"
                                    + "<m:t>bold</m:t></m:r></m:is></m:c><c xmlns=\"" + Main + "\" r=\"C1\" t=\"inlineStr\"><is><r><t>r</t></r></is></c>"
                                    + "<c r=\"D1\" t=\"inlineStr\" xmlns:e=\"urn:e\"><is><r><rPr><b e:x=\"1\"/></rPr><t>e</t></r><e:y/></is></c></row>"),
    ];

    private static (string, string)[] RefusedSheetData() =>
    [
        ("mismatched end tag", "<row r=\"1\"><c r=\"A1\"><v>1</c></row>"),
        ("unclosed row", "<row r=\"1\"><c r=\"A1\"><v>1</v></c>"),
        ("undefined entity", "<row r=\"1\"><c r=\"A1\" t=\"str\"><v>a &bogus; b</v></c></row>"),
        ("control character", "<row r=\"1\"><c r=\"A1\" t=\"str\"><v>a \u0001 b</v></c></row>"),
        ("undeclared prefix", "<row r=\"1\"><c r=\"A1\"><q:v>1</q:v></c></row>"),
        ("bad xml:space", "<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t xml:space=\"keep\">x</t></is></c></row>"),
        ("crossed tags", "<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><r><t>x</r></t></is></c></row>"),
        ("element in a value", "<row r=\"1\"><c r=\"A1\"><v>1<x/></v></c></row>"),
        ("column out of range", "<row r=\"1\"><c r=\"ZZZZ1\"><v>1</v></c></row>"),
        ("lower case reference", "<row r=\"1\"><c r=\"e2\"><v>1</v></c></row>"),
        ("absolute reference", "<row r=\"1\"><c r=\"$F$2\"><v>1</v></c></row>"),
        ("row out of range", "<row r=\"1048577\"><c><v>1</v></c></row>"),
        ("column past XFD", "<row r=\"1\"><c r=\"XFD1\"><v>1</v></c><c><v>2</v></c></row>"),
        ("unknown type", "<row r=\"1\"><c r=\"A1\" t=\"zz\"><v>1</v></c></row>"),
        ("bad date", "<row r=\"1\"><c r=\"A1\" t=\"d\"><v>not a date</v></c></row>"),
        ("bad cm", "<row r=\"1\"><c r=\"A1\" cm=\"x\"><v>1</v></c></row>"),
        ("bad height", "<row r=\"1\" ht=\"tall\"><c r=\"A1\"><v>1</v></c></row>"),
        ("bad outline level", "<row r=\"1\" outlineLevel=\"1.5\"><c r=\"A1\"><v>1</v></c></row>"),
        ("bad formula type", "<row r=\"1\"><c r=\"A1\"><f t=\"bogus\">A2</f></c></row>"),
        ("shared index too large", "<row r=\"1\"><c r=\"A1\"><f t=\"shared\" si=\"4294967296\">A2</f></c></row>"),
        ("data table without r1", "<row r=\"1\"><c r=\"A1\"><f t=\"dataTable\" ref=\"A1:A2\"/></c></row>"),
        ("phonetic run out of range", "<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><r><t>a</t></r><rPh sb=\"5\" eb=\"9\"><t>x</t></rPh></is></c></row>"),
    ];

    private static (string, string)[] LaterSheetData() =>
    [
        ("cells", "<row r=\"1\"><c r=\"A1\"><v>1</v></c><c r=\"B1\" t=\"s\"><v>0</v></c></row><row r=\"2\" ht=\"30\" customHeight=\"1\"><c r=\"A2\" s=\"1\"><v>2</v></c></row>"),
        ("mismatched end tag", "<row r=\"1\"><c r=\"A1\"><v>1</c></row>"),
        ("undefined entity", "<row r=\"1\"><c r=\"A1\" t=\"str\"><v>a &bogus; b</v></c></row>"),
        ("unknown type", "<row r=\"1\"><c r=\"A1\" t=\"zz\"><v>1</v></c></row>"),
    ];

    /// <summary>
    /// A comment, a processing instruction or a CDATA section among the cells keeps the locator from
    /// placing <c>&lt;sheetData&gt;</c>. The text they cut inside a <c>&lt;v&gt;</c>, an <c>&lt;f&gt;</c>
    /// or a <c>&lt;t&gt;</c> is joined.
    /// </summary>
    private static (string, string)[] CutSheetData() =>
    [
        ("between rows and cells", "<!--c--><row r=\"1\"><?pi x?><c r=\"A1\"><!--c--><v>1</v><?pi?></c><!-- <c r=\"Z1\"/> --><c r=\"B1\"><v>2</v></c><?pi y?></row>"
                                   + "<?pi <row/> ?><row r=\"2\"><c r=\"A2\"><f>A1</f><!--c--><v>3</v></c></row><!--end-->"),
        ("inside values and formulas", "<row r=\"1\"><c r=\"A1\"><v>1<!--c-->2</v></c><c r=\"B1\" t=\"str\"><f>A1<!--c-->+<?pi x?>1</f><v>a<?pi?>b <!--c--> c</v></c>"
                                       + "<c r=\"C1\"><v><!--c-->7</v></c><c r=\"D1\"><f><?pi?></f><v>8<?pi?></v></c><c r=\"E1\" t=\"str\"><v><!--only--></v></c></row>"),
        ("inside inline strings", "<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>a<!--c-->b</t></is></c><c r=\"B1\" t=\"inlineStr\"><is><t> <!--c--> x <?pi?> </t></is></c>"
                                  + "<c r=\"C1\" t=\"inlineStr\"><is><!--c--><t>x</t><?pi?></is></c><c r=\"D1\" t=\"inlineStr\"><is><t xml:space=\"preserve\"> <!--c--> </t></is></c>"
                                  + "<c r=\"E1\" t=\"inlineStr\"><is><r><!--c--><t>a<!--c-->b</t></r><r><t>c<?pi?></t></r></is></c>"
                                  + "<c r=\"F1\" t=\"inlineStr\"><is><t><!--c--></t></is></c></row>"),
        ("CDATA values and formulas", "<row r=\"1\"><c r=\"A1\" t=\"str\"><f><![CDATA[IF(A2<3,\"a&b\",\"\")]]></f><v><![CDATA[a&b]]></v></c>"
                                      + "<c r=\"B1\"><f>A2<![CDATA[+1]]>+2</f><v><![CDATA[1]]>2</v></c><c r=\"C1\" t=\"str\"><v>a<![CDATA[<b>]]>c<![CDATA[]]></v></c>"
                                      + "<c r=\"D1\" t=\"str\"><v><![CDATA[ ]]></v></c><c r=\"E1\" t=\"s\"><v><![CDATA[1]]></v></c></row>"),
        ("CDATA inline strings", "<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t><![CDATA[x<y]]></t></is></c><c r=\"B1\" t=\"inlineStr\"><is><t>a<![CDATA[b]]>c</t></is></c>"
                                 + "<c r=\"C1\" t=\"inlineStr\"><is><t><![CDATA[]]></t></is></c><c r=\"D1\" t=\"inlineStr\"><is><r><t><![CDATA[r]]></t></r></is></c>"
                                 + "<c r=\"E1\" t=\"inlineStr\"><is><t> <![CDATA[ ]]> </t></is></c></row>"),
        ("stray CDATA", "<![CDATA[stray]]><row r=\"1\"><![CDATA[<c r=\"Z1\"/>]]><c r=\"A1\"><![CDATA[x]]><v>1</v></c></row>"),
    ];

    /// <summary>
    /// What stands ahead of <c>&lt;sheetData&gt;</c> can keep the locator from placing it, or have it place an
    /// element that is not the sheet's. The cells are those of the first <c>&lt;sheetData&gt;</c> in the main
    /// namespace, at any depth.
    /// </summary>
    private static (string, string)[] UnplacedSheets() =>
    [
        ("comment before", "<worksheet xmlns=\"" + Main + "\"><!--c--><sheetData>{0}</sheetData></worksheet>"),
        ("comment and instruction before the root", "<!--c--><?pi x?><worksheet xmlns=\"" + Main + "\"><dimension ref=\"A1:C2\"/><?pi y?><sheetData>{0}</sheetData></worksheet>"),
        ("sheetData in a comment", "<worksheet xmlns=\"" + Main + "\"><!-- <sheetData> --><sheetData>{0}</sheetData></worksheet>"),
        ("prefixed", "<x:worksheet xmlns:x=\"" + Main + "\"><!--c--><x:sheetData>{1}</x:sheetData></x:worksheet>"),
        ("prefixed with a comment inside", "<x:worksheet xmlns:x=\"" + Main + "\"><x:sheetData><!--c-->{1}</x:sheetData><x:pageMargins left=\"1\" right=\"1\" top=\"1\" bottom=\"1\" header=\"1\" footer=\"1\"/></x:worksheet>"),
        ("foreign sheetData first", "<worksheet xmlns=\"" + Main + "\"><q:sheetData xmlns:q=\"urn:q\"><row r=\"9\"><c r=\"A9\"><v>9</v></c></row></q:sheetData>"
                                    + "<sheetData>{0}</sheetData></worksheet>"),
        ("in AlternateContent", "<worksheet xmlns=\"" + Main + "\" xmlns:mc=\"" + Mc + "\" xmlns:x14ac=\"" + X14Ac + "\"><mc:AlternateContent>"
                                + "<mc:Choice Requires=\"x14ac\"><sheetData>{0}</sheetData></mc:Choice></mc:AlternateContent></worksheet>"),
        ("in a foreign element", "<worksheet xmlns=\"" + Main + "\"><q:wrap xmlns:q=\"urn:q\"><sheetData>{0}</sheetData></q:wrap></worksheet>"),
        ("in a main element", "<worksheet xmlns=\"" + Main + "\"><sheetPr><sheetData>{0}</sheetData></sheetPr></worksheet>"),
    ];

    private static (string, string)[] UnplacedRefusedSheetData() =>
    [
        ("mismatched end tag", "<!--c--><row r=\"1\"><c r=\"A1\"><v>1</c></row>"),
        ("undefined entity", "<!--c--><row r=\"1\"><c r=\"A1\" t=\"str\"><v>a &bogus; b</v></c></row>"),
        ("element in a value", "<!--c--><row r=\"1\"><c r=\"A1\"><v>1<x/></v></c></row>"),
        ("unknown type", "<!--c--><row r=\"1\"><c r=\"A1\" t=\"zz\"><v>1</v></c></row>"),
        ("unclosed CDATA", "<row r=\"1\"><c r=\"A1\"><v><![CDATA[1]]</v></c></row>"),
        ("double hyphen in a comment", "<row r=\"1\"><c r=\"A1\"><v>1<!-- -- --></v></c></row>"),
    ];

    /// <summary>The elements of the sheet written with a prefix, as the Open XML SDK writes them.</summary>
    private static byte[] PrefixedSheet()
    {
        var sheet = "<?xml version=\"1.0\" encoding=\"UTF-8\"?><x:worksheet xmlns:x=\"" + Main + "\" xmlns:x14ac=\"" + X14Ac + "\">"
                    + "<x:sheetData><x:row r=\"1\" x14ac:dyDescent=\"0.25\"><x:c r=\"A1\" t=\"s\"><x:v>0</x:v></x:c>"
                    + "<x:c r=\"B1\"><x:f>A1&amp;\"\"</x:f><x:v>1</x:v></x:c><x:c r=\"C1\" t=\"inlineStr\"><x:is><x:t>plain</x:t></x:is></x:c>"
                    + "<x:c r=\"D1\" t=\"inlineStr\"><x:is><x:r><x:rPr><x:b/></x:rPr><x:t>bold</x:t></x:r></x:is></x:c>"
                    + "<c r=\"E1\"><v>5</v></c></x:row></x:sheetData></x:worksheet>";
        return BasePackage().RewriteSheet1(_ => sheet).ToArray();
    }

    /// <summary>
    /// A rich inline string is copied out of the part as the scanner passes it. The copy has to be whole
    /// wherever the string lies against the scanner's window, which the part crosses many times here.
    /// </summary>
    private static byte[] RichInlineAcrossWindows()
    {
        var rows = new StringBuilder();
        for (var row = 1; row <= 4000; row++)
        {
            var text = new string((char)('a' + row % 26), row % 97);
            rows.Append(CultureInfo.InvariantCulture, $"<row r=\"{row}\"><c r=\"A{row}\" t=\"inlineStr\"><is><r><rPr><b/></rPr><t>{text}é</t></r>")
                .Append(CultureInfo.InvariantCulture, $"<r><t xml:space=\"preserve\"> {row}</t></r></is></c><c r=\"B{row}\"><v>{row}</v></c></row>");
        }

        return Package(rows.ToString());
    }

    /// <summary>
    /// A rich inline string is read in the namespaces in scope where it lies. Here those change from cell to
    /// cell: a cell, a row or the string itself declares a prefix that the cells around it do not have.
    /// </summary>
    private static byte[] RichInlineNamespaces()
    {
        const string plainRich = "<is><r><rPr><b x14ac:x=\"1\"/></rPr><t>x</t></r><r><t>y</t></r></is>";
        const string usesE = "<r><rPr><b e:x=\"1\"/></rPr><t>e</t></r><r><t>f</t></r>";
        return Package(
            $"<row r=\"1\"><c r=\"A1\" t=\"inlineStr\">{plainRich}</c><c r=\"B1\" t=\"inlineStr\" xmlns:e=\"urn:e\"><is>{usesE}</is></c>"
            + $"<c r=\"C1\" t=\"inlineStr\">{plainRich}</c><c r=\"D1\" t=\"inlineStr\"><is xmlns:e=\"urn:e\">{usesE}</is></c>"
            + $"<c r=\"E1\" t=\"inlineStr\">{plainRich}</c></row>"
            + $"<row r=\"2\" xmlns:e=\"urn:f\"><c r=\"A2\" t=\"inlineStr\"><is>{usesE}</is></c><c r=\"B2\" t=\"inlineStr\">{plainRich}</c></row>"
            + $"<row r=\"3\"><c r=\"A3\" t=\"inlineStr\">{plainRich}</c></row>");
    }

    /// <summary>Text longer than the buffers the scanner starts with, as a value, a formula and an inline string.</summary>
    private static byte[] LongText()
    {
        var text = string.Concat(Enumerable.Range(0, 6_000).Select(i => i % 7 == 0 ? "&amp;é" : "abc "));
        var cells = $"<c t=\"str\"><v>{text}</v></c><c t=\"inlineStr\"><is><t>{text}</t></is></c>"
                    + $"<c t=\"str\"><f>\"{text[..8000]}\"</f><v>x</v></c><c s=\"{new string(' ', 300)}1\"><v>1</v></c>";
        return Package($"<row r=\"1\">{cells}{cells}{cells}</row>");
    }

    /// <summary>A part too large to buffer is read as it streams past (#723). Spaces after the rows make it that large.</summary>
    private static byte[] TooLargeToBuffer(string sheetData) =>
        Package(sheetData + new string(' ', WorksheetPartBuffer.MaxBufferedLength));

    /// <summary>A part that is not UTF-8 has no <c>&lt;sheetData&gt;</c> the locator can place.</summary>
    private static byte[] EncodedSheet(string encodingName, Encoding encoding, string text)
    {
        var sheet = $"<?xml version=\"1.0\" encoding=\"{encodingName}\"?><worksheet xmlns=\"{Main}\"><sheetData>"
                    + $"<row r=\"1\"><c r=\"A1\" t=\"str\"><v>{text} &amp; more</v></c><c r=\"B1\" t=\"s\"><v>0</v></c>"
                    + $"<c r=\"C1\" t=\"str\"><f>\"{text}\"&amp;A1</f><v>{text}</v></c><c r=\"D1\" s=\"1\"><v>1.5</v></c>"
                    + $"<c r=\"E1\" t=\"inlineStr\"><is><t>{text}</t></is></c>"
                    + $"<c r=\"F1\" t=\"inlineStr\"><is><r><rPr><b/></rPr><t>{text}</t></r><r><t>!</t></r></is></c></row>"
                    + "</sheetData></worksheet>";
        return PackageOfSheet([.. encoding.GetPreamble(), .. encoding.GetBytes(sheet)]);
    }

    private static byte[] Utf16Sheet(string cell, int trailingBytes)
    {
        var encoding = new UnicodeEncoding(bigEndian: false, byteOrderMark: true);
        var sheet = $"<?xml version=\"1.0\" encoding=\"utf-16\"?><worksheet xmlns=\"{Main}\"><sheetData>"
                    + $"<row r=\"1\">{cell}</row></sheetData></worksheet>";
        byte[] bytes = [.. encoding.GetPreamble(), .. encoding.GetBytes(sheet), .. new byte[trailingBytes]];
        var marker = bytes.AsSpan().IndexOf(encoding.GetBytes("\uE000"));
        if (marker >= 0)
            bytes[marker + 1] = 0xD8;

        return PackageOfSheet(bytes);
    }

    private static byte[] UnplacedSheet(string sheetFormat)
    {
        const string cells = "<{0}row r=\"1\"><{0}c r=\"A1\" t=\"s\"><{0}v>0</{0}v></{0}c><{0}c r=\"B1\"><{0}f>A2+1</{0}f><{0}v>2</{0}v></{0}c>"
                             + "<{0}c r=\"C1\" t=\"inlineStr\"><{0}is><{0}t>plain</{0}t></{0}is></{0}c></{0}row>"
                             + "<{0}row r=\"2\" ht=\"30\" customHeight=\"1\"><{0}c r=\"A2\" s=\"1\"><{0}v>1.5</{0}v></{0}c>"
                             + "<{0}c r=\"B2\" t=\"inlineStr\"><{0}is><{0}r><{0}rPr><{0}b/></{0}rPr><{0}t>bold</{0}t></{0}r></{0}is></{0}c></{0}row>";
        var sheet = string.Format(CultureInfo.InvariantCulture, sheetFormat, string.Format(CultureInfo.InvariantCulture, cells, ""),
            string.Format(CultureInfo.InvariantCulture, cells, "x:"));
        return PackageOfSheet(Encoding.UTF8.GetBytes(sheet));
    }

    /// <summary>
    /// What a load of <paramref name="package"/> reads from its cells, with every sheet's cells read: a
    /// dump of the cells and rows, a digest of it, or the exception the load threw.
    /// </summary>
    private static string Outcome(byte[] package, bool defersCells, bool digest)
    {
        LoadBehaviour.DefersCells = defersCells;
        XLWorkbook wb;
        try
        {
            wb = new XLWorkbook(new MemoryStream(package, writable: false));
            try
            {
                foreach (var ws in wb.Worksheets.Cast<XLWorksheet>())
                    ws.Internals.CellsCollection.EnsureCells();
            }
            catch
            {
                wb.Dispose();
                throw;
            }
        }
        catch (Exception e)
        {
            return $"! {e.GetType().FullName}: {Escape(e.Message)}";
        }

        using (wb)
        {
            var lines = Describe(wb);
            var dump = string.Join("\n", lines);
            return digest || lines.Count > MaxRecordedLines || lines.Any(line => line.Length > MaxRecordedLineLength)
                ? Digest(dump)
                : dump;
        }
    }

    private static string Digest(string dump)
    {
        var cells = dump.Split('\n').Count(line => !line.StartsWith("sheet ", StringComparison.Ordinal)
                                                   && !line.StartsWith("row ", StringComparison.Ordinal));
        var hash = Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(dump)))[..16].ToLowerInvariant();
        return $"= {cells} cells, sha256 {hash}";
    }

    private static List<string> Describe(XLWorkbook wb)
    {
        var lines = new List<string>();
        foreach (var ws in wb.Worksheets.Cast<XLWorksheet>())
        {
            lines.Add("sheet " + Escape(ws.Name));
            foreach (var (number, row) in ws.Internals.RawRows.Select(pair => pair).OrderBy(pair => pair.Key))
                lines.Add(DescribeRow(number, row));

            foreach (var cell in ws.Internals.CellsCollection.GetCells())
                lines.Add(DescribeCell(ws, cell));
        }

        return lines;
    }

    private static string DescribeRow(int number, XLRow row)
    {
        var text = new StringBuilder().Append(CultureInfo.InvariantCulture, $"row {number} ht={Number(row.Height)}");
        if (row.HeightChanged)
            text.Append(" custom");
        if (row.IsHidden)
            text.Append(" hidden");
        if (row.OutlineLevel != 0)
            text.Append(CultureInfo.InvariantCulture, $" outline={row.OutlineLevel}");
        if (row.Collapsed)
            text.Append(" collapsed");
        if (row.DyDescent is { } dyDescent)
            text.Append(" dy=").Append(Number(dyDescent));
        if (row.ShowPhonetic)
            text.Append(" ph");
        if (row.IsFormatted)
            text.Append(" formatted");
        if (!row.StyleValue.Equals(XLStyleValue.Default))
            text.Append(" style=").Append(Style(row.StyleValue));
        return text.ToString();
    }

    private static string DescribeCell(XLWorksheet ws, XLCell cell)
    {
        var value = cell.CachedValue;
        var text = new StringBuilder().Append(CultureInfo.InvariantCulture, $"{cell.SheetPoint} {value.Type} ")
            .Append(value.IsUnifiedNumber
                ? Number(value.GetUnifiedNumber())
                : "\"" + Escape(value.ToString(CultureInfo.InvariantCulture)) + "\"");
        if (cell.Formula is { } formula)
        {
            text.Append(CultureInfo.InvariantCulture, $" f={formula.Type}:\"{Escape(formula.A1)}\" ref={formula.Range}");
            if (formula.IsDynamicArray)
                text.Append(" dynamic");
            if (formula.IsDirty())
                text.Append(" dirty");
        }

        if (!cell.ShareString)
            text.Append(" unshared");
        if (!cell.StyleValue.Equals(XLStyleValue.Default))
            text.Append(" style=").Append(Style(cell.StyleValue));
        if (cell.SliceRichText is { } richText)
            text.Append(" rich=").Append(RichText(richText));

        var misc = ws.Internals.CellsCollection.MiscSlice[cell.SheetPoint];
        if (misc.HasPhonetic)
            text.Append(" ph");
        if (misc.CellMetaIndex is { } cm)
            text.Append(CultureInfo.InvariantCulture, $" cm={cm}");
        if (misc.ValueMetaIndex is { } vm)
            text.Append(CultureInfo.InvariantCulture, $" vm={vm}");
        return text.ToString();
    }

    private static string Style(XLStyleValue style)
    {
        var text = new StringBuilder("[").Append(Escape(style.Key.ToString()));
        if (style.CellStyleName is { } name)
            text.Append(" cellStyle=").Append(Escape(name));
        if (style.FontElements != XLFontElements.None)
            text.Append(" fontElements=").Append(style.FontElements);
        return text.Append(']').ToString();
    }

    private static string RichText(XLImmutableRichText richText)
    {
        var text = new StringBuilder("\"").Append(Escape(richText.Text)).Append('"');
        foreach (var run in richText.Runs)
        {
            text.Append(CultureInfo.InvariantCulture, $" [{run.StartIndex}+{run.Length} {Escape(run.Font.Key.ToString())}")
                .Append(run.InheritsCellFont ? " inherits" : "")
                .Append(CultureInfo.InvariantCulture, $" stated={run.StatedProperties}]");
        }

        foreach (var phonetic in richText.PhoneticRuns)
            text.Append(CultureInfo.InvariantCulture, $" ph[\"{Escape(phonetic.Text)}\" {phonetic.StartIndex}-{phonetic.EndIndex}]");

        if (richText.PhoneticsProperties is { } properties)
            text.Append(CultureInfo.InvariantCulture, $" phPr[{Escape(properties.Font.Key.ToString())} {properties.Type} {properties.Alignment}]");

        return text.ToString();
    }

    private static string Number(double number) => number.ToString("R", CultureInfo.InvariantCulture);

    /// <summary>Keeps a recorded line on one line, and its non-text characters visible.</summary>
    private static string Escape(string text)
    {
        var escaped = new StringBuilder(text.Length);
        foreach (var c in text)
        {
            if (c == '\\')
                escaped.Append(@"\\");
            else if (c < ' ' || c == '\u007F' || char.IsSurrogate(c) || c == '\uFFFD')
                escaped.Append(CultureInfo.InvariantCulture, $"\\u{(int)c:X4}");
            else
                escaped.Append(c);
        }

        return escaped.ToString();
    }

    private static string CorpusName(string file) => "corpus/" + file;

    private static void AppendSection(StringBuilder text, string name, string outcome) =>
        text.Append("\r\n== ").Append(name).Append("\r\n").Append(outcome.Replace("\n", "\r\n", StringComparison.Ordinal)).Append("\r\n");

    private static Dictionary<string, string> ReadExpectations()
    {
        var expectations = new Dictionary<string, string>(StringComparer.Ordinal);
        using var reader = new StreamReader(TestHelper.GetStreamFromResource(ExpectationsResource));
        string? name = null;
        var body = new List<string>();
        while (reader.ReadLine() is { } line)
        {
            if (line.StartsWith("== ", StringComparison.Ordinal))
            {
                Add();
                name = line[3..];
            }
            else if (name is not null && line.Length > 0)
            {
                body.Add(line);
            }
        }

        Add();
        return expectations;

        void Add()
        {
            if (name is not null)
                expectations.Add(name, string.Join("\n", body));
            body.Clear();
        }
    }

    private static byte[] ResourceBytes(string file)
    {
        using var stream = TestHelper.GetStreamFromResource(file);
        using var copy = new MemoryStream();
        stream.CopyTo(copy);
        return copy.ToArray();
    }

    private static string ProjectDirectory([CallerFilePath] string path = "") =>
        Path.GetFullPath(Path.Combine(Path.GetDirectoryName(path)!, "..", ".."));

    /// <summary>
    /// A package with one sheet, whose part is replaced by one with <paramref name="sheetData"/> as the
    /// content of its <c>&lt;sheetData&gt;</c>. Shared string 0 is plain and 1 is rich; styles 1 and 2 exist.
    /// </summary>
    private static byte[] Package(string sheetData, string rootAttributes = "")
    {
        var sheet = "<?xml version=\"1.0\" encoding=\"UTF-8\"?><worksheet xmlns=\"" + Main + "\" xmlns:x14ac=\"" + X14Ac + "\""
                    + rootAttributes + "><sheetData>" + sheetData + "</sheetData></worksheet>";
        return BasePackage().RewriteSheet1(_ => sheet).ToArray();
    }

    /// <summary>The same package with <paramref name="sheet"/> as the bytes of the sheet's part, in any encoding.</summary>
    private static byte[] PackageOfSheet(byte[] sheet)
    {
        var package = BasePackage();
        using (var zip = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true))
        {
            const string name = "xl/worksheets/sheet1.xml";
            zip.GetEntry(name)!.Delete();
            using var entry = zip.CreateEntry(name).Open();
            entry.Write(sheet);
        }

        return package.ToArray();
    }

    private static MemoryStream BasePackage()
    {
        var package = new MemoryStream();
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        ws.Cell("A1").Value = "shared";
        var rich = ws.Cell("A2").CreateRichText();
        rich.AddText("rich").SetBold();
        rich.AddText(" text");
        ws.Cell("A3").Value = 1;
        ws.Cell("A3").Style.Font.Bold = true;
        ws.Cell("A4").Value = new DateTime(2024, 1, 2);
        wb.SaveAs(package);
        return package;
    }

    /// <summary>The same for a workbook with nothing that makes a load read the sheet's cells at once.</summary>
    private static byte[] PlainPackage(string sheetData)
    {
        var package = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("Sheet1");
            ws.Cell("A1").Value = "shared";
            ws.Cell("A3").Value = 1;
            ws.Cell("A3").Style.Font.Bold = true;
            wb.SaveAs(package);
        }

        var sheet = "<?xml version=\"1.0\" encoding=\"UTF-8\"?><worksheet xmlns=\"" + Main + "\"><sheetData>" + sheetData
                    + "</sheetData></worksheet>";
        return package.RewriteSheet1(_ => sheet).ToArray();
    }

    private static long SheetXmlLength(byte[] package)
    {
        using var zip = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read);
        return zip.GetEntry("xl/worksheets/sheet1.xml")!.Length;
    }
}
