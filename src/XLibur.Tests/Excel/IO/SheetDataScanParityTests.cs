using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using XLibur.Excel;
using XLibur.Excel.Coordinates;
using XLibur.Excel.IO;
using XLibur.Excel.IO.Packaging;
using XLibur.Excel.RichText;
using XLibur.Tests.Utils;

namespace XLibur.Tests.Excel.IO;

/// <summary>
/// A load reads the cells of most sheets with <see cref="Utf8XmlScanner"/> (#1486). With
/// <see cref="LoadBehaviour.ScansCells"/> off it reads them with <see cref="System.Xml.XmlReader"/>, as it did
/// before. Both must give the same workbook, or refuse the file with the same exception.
/// </summary>
public class SheetDataScanParityTests
{
    private const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string X14Ac = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac";
    private const string Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";

    private const string RichInline =
        "<is><r><rPr><b/><sz val=\"14\"/><color rgb=\"FFFF0000\"/><rFont val=\"Arial\"/></rPr><t>bold</t></r>"
        + "<r><t xml:space=\"preserve\"> plain</t></r></is>";

    public static IEnumerable<string> Workbooks() =>
        TestHelper.ListResourceFiles(name =>
            name.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase)
            || name.EndsWith(".xlsm", StringComparison.OrdinalIgnoreCase));

    [Test]
    public async Task Every_workbook_loads_the_same_through_the_scanner_and_through_XmlReader()
    {
        int files = 0, refused = 0, cells = 0;
        var differences = new List<string>();
        foreach (var file in Workbooks())
        {
            byte[] bytes;
            using (var stream = TestHelper.GetStreamFromResource(file))
            using (var copy = new MemoryStream())
            {
                stream.CopyTo(copy);
                bytes = copy.ToArray();
            }

            // Deferred, a plain sheet is read when its cells are asked for and every other sheet at load.
            var loads = Compare(bytes, defersCells: true, saves: false);
            if (loads.Difference is not null)
                differences.Add($"{file}: {loads.Difference}");

            if (loads.Failure is null)
            {
                files++;
                cells += loads.Cells;
            }
            else
            {
                refused++;
            }
        }

        Console.WriteLine($"Compared {files} workbooks and {cells} cells; both loads refused {refused} more.");
        await Assert.That(files).IsGreaterThan(300);
        await Assert.That(cells).IsGreaterThan(100_000);
        await Assert.That(differences).IsEmpty();
    }

    [Test]
    [Arguments("<row r=\"1\"><c r=\"A1\"><v>1.5</v></c><c r=\"B1\" s=\"1\"><v>2</v></c><c r=\"C1\" s=\"2\"><v>45000.5</v></c></row>")]
    [Arguments("<row><c><v>1</v></c><c><v>2</v></c></row><row><c r=\"C5\"><v>3</v></c><c><v>4</v></c></row><row r=\"9\"/><row><c><v>5</v></c></row>")]
    [Arguments("<row r=\"1\"><c r=\"A1\" t=\"b\"><v>1</v></c><c r=\"B1\" t=\"e\"><v>#DIV/0!</v></c><c r=\"C1\" t=\"str\"><v>text</v></c>"
               + "<c r=\"D1\" t=\"d\"><v>2024-01-02T03:04:05</v></c><c r=\"E1\" t=\"s\"><v>0</v></c><c r=\"F1\" t=\"s\"><v>1</v></c>"
               + "<c r=\"G1\" t=\"s\"><v>99</v></c><c r=\"H1\" t=\"n\"><v>-1E-3</v></c><c r=\"I1\" t=\"s\" s=\"1\"><v>1</v></c></row>")]
    [Arguments("<row r=\"1\"><c r=\"A1\"/><c r=\"B1\" s=\"1\"/><c r=\"C1\" t=\"s\"/><c r=\"D1\" t=\"str\"></c><c r=\"E1\" t=\"s\"><v/></c>"
               + "<c r=\"F1\"><v></v></c><c r=\"G1\" t=\"b\"><v/></c></row>")]
    [Arguments("<row r=\"2\" ht=\"30\" customHeight=\"1\" hidden=\"1\" outlineLevel=\"2\" collapsed=\"1\" ph=\"1\" s=\"1\" customFormat=\"1\" "
               + "x14ac:dyDescent=\"0.25\" spans=\"1:3\"><c r=\"A2\"><v>1</v></c><c r=\"B2\" s=\"2\"><v>2</v></c></row>"
               + "<row r=\"3\" ht=\"20\"/><row r=\"4\" s=\"2\" customFormat=\"true\"><c r=\"A4\"/></row><row r=\"5\" customFormat=\"1\"/>"
               + "<row r=\"6\" hidden=\"0\" s=\"1\"><c r=\"A6\" s=\"1\"><v>3</v></c></row>")]
    [Arguments("<row r=\"1\" q:dyDescent=\"0.5\" xmlns:q=\"urn:other\"><c r=\"A1\"><v>1</v></c></row>"
               + "<row r=\"2\" z:dyDescent=\"0.75\" xmlns:z=\"" + X14Ac + "\"><c r=\"A2\"><v>1</v></c></row>"
               + "<row r=\"3\" dyDescent=\"0.9\"><c r=\"A3\"><v>1</v></c></row>")]
    [Arguments("<row r=\"1\"><c r=\"A1\" ph=\"1\" cm=\"1\" vm=\"2\"><v>1</v></c><c r=\"B1\" ph=\"0\"><v>2</v></c><c r=\"C1\" vm=\"7\" t=\"e\"><v>#VALUE!</v></c></row>")]
    [Arguments("<row r = '2' ht='12.5'><c r = 'B2' s='1'  t = \"n\" foo=\"bar\"><v>7</v></c><c r=\"&#67;2\" s=\"&#49;\"><v>8</v></c>"
               + "<c\tr=\"D2\"\r\n t=\"s&#116;r\"><v>9</v></c><c r=\"F2\" s=\"x\"><v>11</v></c></row>")]
    [Arguments("<row r=\"1\"><c r=\"A1\"><v>1</v></c><c r=\"B1\"><f>A1+1</f><v>2</v></c><c r=\"C1\"><f>A1</f></c>"
               + "<c r=\"D1\" t=\"str\"><f>IF(A1&lt;2,\"a&amp;b\",\"\")</f><v>a&amp;b</v></c><c r=\"E1\"><f> A1 </f><v>1</v></c>"
               + "<c r=\"F1\" t=\"str\"><f>\"x\"</f><v></v></c><c r=\"G1\" t=\"e\"><f>1/0</f><v>#DIV/0!</v></c><c r=\"H1\"><f/><v>3</v></c></row>")]
    [Arguments("<row r=\"1\"><c r=\"A1\"><v>1</v></c><c r=\"B1\"><f t=\"shared\" ref=\"B1:B3\" si=\"0\">A1*10</f><v>10</v></c></row>"
               + "<row r=\"2\"><c r=\"A2\"><v>2</v></c><c r=\"B2\"><f t=\"shared\" si=\"0\"/><v>20</v></c></row>"
               + "<row r=\"3\"><c r=\"A3\"><v>3</v></c><c r=\"B3\"><f si=\"0\" t=\"shared\"></f></c><c r=\"C3\"><f t=\"shared\"/><v>1</v></c></row>")]
    [Arguments("<row r=\"5\"><c r=\"A5\"><f t=\"array\" ref=\"A5:B5\">A1:B1*2</f><v>2</v></c><c r=\"B5\"><v>4</v></c>"
               + "<c r=\"C5\" cm=\"1\"><f t=\"array\" aca=\"1\" ref=\"C5\">SUM(A1:B1)</f><v>3</v></c><c r=\"D5\"><f t=\"array\">A1</f><v>1</v></c></row>"
               + "<row r=\"7\"><c r=\"B7\"><f t=\"dataTable\" ref=\"B7:B9\" dt2D=\"0\" dtr=\"0\" r1=\"A1\"/><v>1</v></c>"
               + "<c r=\"D7\"><f t=\"dataTable\" ref=\"D7:E8\" dt2D=\"1\" dtr=\"1\" r1=\"A1\" r2=\"A2\" del1=\"1\" del2=\"true\"/><v>1</v></c></row>")]
    [Arguments("<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>abc</t></is></c><c r=\"B1\" t=\"inlineStr\"><is/></c>"
               + "<c r=\"C1\" t=\"inlineStr\"><is></is></c><c r=\"D1\" t=\"inlineStr\"><is><t/></is></c>"
               + "<c r=\"E1\" t=\"inlineStr\"><is><t>   </t></is></c><c r=\"F1\" t=\"inlineStr\"><is><t xml:space=\"preserve\">   </t></is></c>"
               + "<c r=\"G1\" t=\"inlineStr\"><is><t>a &amp; b &#x41; _x000D_ \U0001F600</t></is></c><c r=\"H1\" t=\"inlineStr\"/>"
               + "<c r=\"I1\" t=\"inlineStr\"><is> <t> padded </t> </is></c><c r=\"J1\" t=\"inlineStr\"><is><t>&#32;&#9;</t></is></c></row>")]
    [Arguments("<row r=\"1\"><c r=\"A1\" t=\"inlineStr\" s=\"1\">" + RichInline + "</c>"
               + "<c r=\"B1\" t=\"inlineStr\"><is><t>課きく</t><rPh sb=\"0\" eb=\"1\"><t>カ</t></rPh><phoneticPr fontId=\"1\" type=\"noConversion\"/></is></c>"
               + "<c r=\"C1\" t=\"inlineStr\"><is><t>a<b/>c</t></is></c><c r=\"D1\" t=\"inlineStr\"><is><t>a</t><t>b</t></is></c>"
               + "<c r=\"E1\" t=\"inlineStr\"><is><foo/><t>x</t></is></c><c r=\"F1\" t=\"inlineStr\"><is><q:t xmlns:q=\"urn:q\">x</q:t></is></c>"
               + "<c r=\"G1\" t=\"inlineStr\"><is><r><t>only</t></r></is></c><c r=\"H1\" t=\"inlineStr\"><is><r><rPr><i/></rPr><t/></r></is></c></row>")]
    [Arguments("<row r=\"1\"><c r=\"A1\"><v>1</v><is><t>x</t></is></c><c r=\"B1\" t=\"inlineStr\"><v>5</v><is><t>x</t></is></c>"
               + "<c r=\"C1\" t=\"inlineStr\"><f>A1</f><is><t>y</t></is></c><c r=\"D1\" t=\"inlineStr\"><is><t>z</t></is><v>6</v></c>"
               + "<c r=\"E1\"><v>1</v><f>A1</f></c><c r=\"F1\" t=\"inlineStr\"><v>5</v>" + RichInline + "</c></row>")]
    [Arguments("<row r=\"1\"><extLst><ext uri=\"x\"><c r=\"Z1\"><v>0</v></c></ext></extLst><c r=\"A1\"><extLst/><v>1</v><foo><v>9</v></foo></c>"
               + "<q:c xmlns:q=\"urn:q\" r=\"B1\"><v>5</v></q:c><c r=\"C1\"><v>2</v></c></row>"
               + "<foo><row r=\"9\"><c r=\"A9\"><v>9</v></c></row></foo><q:row xmlns:q=\"urn:q\" r=\"3\"/><row r=\"4\"><c r=\"A4\"><v>4</v></c></row>")]
    [Arguments("\r\n  <row r=\"1\">\r\n    <c r=\"A1\">\r\n      <v> 1 </v>\r\n    </c>\r\n    <c r=\"B1\" t=\"str\">\r\n      <v>\r\n</v>\r\n    </c>\r\n"
               + "    <c r=\"C1\" t=\"str\"><v>a\r\nb\rc\nd</v></c> stray <c r=\"D1\" t=\"inlineStr\">\r\n <is>\r\n <t>x\r\ny</t>\r\n </is>\r\n </c>\r\n  </row>\r\n")]
    [Arguments("<row r=\"1\" xmlns:m=\"" + Main + "\"><m:c r=\"A1\"><m:v>1</m:v></m:c><m:c r=\"B1\" t=\"inlineStr\"><m:is><m:r><m:rPr><m:b/></m:rPr>"
               + "<m:t>bold</m:t></m:r></m:is></m:c><c xmlns=\"" + Main + "\" r=\"C1\" t=\"inlineStr\"><is><r><t>r</t></r></is></c>"
               + "<c r=\"D1\" t=\"inlineStr\" xmlns:e=\"urn:e\"><is><r><rPr><b e:x=\"1\"/></rPr><t>e</t></r><e:y/></is></c></row>")]
    public async Task Sheet_data_loads_the_same_through_the_scanner_and_through_XmlReader(string sheetData)
    {
        foreach (var rootAttributes in new[] { "", " xml:space=\"preserve\"" })
        {
            var loads = Compare(Package(sheetData, rootAttributes));

            await Assert.That(loads.Failure).IsNull();
            await Assert.That(loads.Difference).IsNull();
        }
    }

    /// <summary>The same with the elements of the sheet written with a prefix, as the Open XML SDK writes them.</summary>
    [Test]
    public async Task Prefixed_sheet_data_loads_the_same_through_the_scanner_and_through_XmlReader()
    {
        var sheet = "<?xml version=\"1.0\" encoding=\"UTF-8\"?><x:worksheet xmlns:x=\"" + Main + "\" xmlns:x14ac=\"" + X14Ac + "\">"
                    + "<x:sheetData><x:row r=\"1\" x14ac:dyDescent=\"0.25\"><x:c r=\"A1\" t=\"s\"><x:v>0</x:v></x:c>"
                    + "<x:c r=\"B1\"><x:f>A1&amp;\"\"</x:f><x:v>1</x:v></x:c><x:c r=\"C1\" t=\"inlineStr\"><x:is><x:t>plain</x:t></x:is></x:c>"
                    + "<x:c r=\"D1\" t=\"inlineStr\"><x:is><x:r><x:rPr><x:b/></x:rPr><x:t>bold</x:t></x:r></x:is></x:c>"
                    + "<c r=\"E1\"><v>5</v></c></x:row></x:sheetData></x:worksheet>";
        var package = BasePackage().RewriteSheet1(_ => sheet).ToArray();

        var loads = Compare(package);

        // The last cell is in no namespace, and is not a cell of the sheet.
        await Assert.That(loads.Failure).IsNull();
        await Assert.That(loads.Cells).IsEqualTo(4);
        await Assert.That(loads.Difference).IsNull();
    }

    /// <summary>
    /// A rich inline string is copied out of the part as the scanner passes it. The copy has to be whole
    /// wherever the string lies against the scanner's window, which the part crosses many times here.
    /// </summary>
    [Test]
    public async Task Rich_inline_strings_load_the_same_wherever_they_lie_in_the_scanner_window()
    {
        var rows = new StringBuilder();
        for (var row = 1; row <= 4000; row++)
        {
            var text = new string((char)('a' + row % 26), row % 97);
            rows.Append(CultureInfo.InvariantCulture, $"<row r=\"{row}\"><c r=\"A{row}\" t=\"inlineStr\"><is><r><rPr><b/></rPr><t>{text}é</t></r>")
                .Append(CultureInfo.InvariantCulture, $"<r><t xml:space=\"preserve\"> {row}</t></r></is></c><c r=\"B{row}\"><v>{row}</v></c></row>");
        }

        var package = Package(rows.ToString());
        await Assert.That(SheetXmlLength(package)).IsGreaterThan(4 * Utf8XmlScanner.DefaultWindow);

        var loads = Compare(package);

        await Assert.That(loads.Failure).IsNull();
        await Assert.That(loads.Cells).IsEqualTo(8000);
        await Assert.That(loads.Difference).IsNull();

        LoadBehaviour.ScansCells = true;
        using var wb = new XLWorkbook(new MemoryStream(package));
        var cell = wb.Worksheet(1).Cell(2000, 1);
        await Assert.That(cell.GetText()).IsEqualTo(new string((char)('a' + 2000 % 26), 2000 % 97) + "é 2000");
        await Assert.That(cell.GetRichText().First().Bold).IsTrue();
        await Assert.That(cell.GetRichText().Last().Bold).IsFalse();
    }

    /// <summary>
    /// A rich inline string is read in the namespaces in scope where it lies. Here those change from cell to
    /// cell: a cell, a row or the string itself declares a prefix that the cells around it do not have.
    /// </summary>
    [Test]
    public async Task Rich_inline_strings_load_the_same_in_the_namespaces_of_their_own_cell()
    {
        const string plainRich = "<is><r><rPr><b x14ac:x=\"1\"/></rPr><t>x</t></r><r><t>y</t></r></is>";
        const string usesE = "<r><rPr><b e:x=\"1\"/></rPr><t>e</t></r><r><t>f</t></r>";
        var package = Package(
            $"<row r=\"1\"><c r=\"A1\" t=\"inlineStr\">{plainRich}</c><c r=\"B1\" t=\"inlineStr\" xmlns:e=\"urn:e\"><is>{usesE}</is></c>"
            + $"<c r=\"C1\" t=\"inlineStr\">{plainRich}</c><c r=\"D1\" t=\"inlineStr\"><is xmlns:e=\"urn:e\">{usesE}</is></c>"
            + $"<c r=\"E1\" t=\"inlineStr\">{plainRich}</c></row>"
            + $"<row r=\"2\" xmlns:e=\"urn:f\"><c r=\"A2\" t=\"inlineStr\"><is>{usesE}</is></c><c r=\"B2\" t=\"inlineStr\">{plainRich}</c></row>"
            + $"<row r=\"3\"><c r=\"A3\" t=\"inlineStr\">{plainRich}</c></row>");

        var loads = Compare(package);

        await Assert.That(loads.Failure).IsNull();
        await Assert.That(loads.Cells).IsEqualTo(8);
        await Assert.That(loads.Difference).IsNull();
    }

    /// <summary>A prefix that one cell's inline string declares is not declared in the next cell's.</summary>
    [Test]
    [Arguments("<c r=\"A1\" t=\"inlineStr\" xmlns:q=\"urn:q\"><is>", "</is></c>")]
    [Arguments("<c r=\"A1\" t=\"inlineStr\"><is xmlns:q=\"urn:q\">", "</is></c>")]
    [Arguments("<c r=\"A1\" t=\"inlineStr\"><is><r xmlns:q=\"urn:q\"><rPr><b q:x=\"1\"/></rPr><t>a</t></r>", "</is></c>")]
    public async Task A_prefix_declared_for_one_inline_string_is_undeclared_in_the_next(string start, string end)
    {
        const string usesQ = "<r><rPr><b q:x=\"1\"/></rPr><t>b</t></r>";
        var package = Package($"<row r=\"1\">{start}{usesQ}{end}<c r=\"B1\" t=\"inlineStr\"><is>{usesQ}</is></c></row>");

        using var scanned = Open(package, scansCells: true, defersCells: false);
        using var read = Open(package, scansCells: false, defersCells: false);

        await Assert.That(scanned.Failure).StartsWith("System.Xml.XmlException: 'q' is an undeclared prefix.");
        await Assert.That(read.Failure).StartsWith("System.Xml.XmlException: 'q' is an undeclared prefix.");
    }

    /// <summary>Text longer than the buffers the scanner starts with, as a value, a formula and an inline string.</summary>
    [Test]
    public async Task Long_text_loads_the_same_through_the_scanner_and_through_XmlReader()
    {
        var text = string.Concat(Enumerable.Range(0, 6_000).Select(i => i % 7 == 0 ? "&amp;é" : "abc "));
        var cells = $"<c t=\"str\"><v>{text}</v></c><c t=\"inlineStr\"><is><t>{text}</t></is></c>"
                    + $"<c t=\"str\"><f>\"{text[..8000]}\"</f><v>x</v></c><c s=\"{new string(' ', 300)}1\"><v>1</v></c>";
        var package = Package($"<row r=\"1\">{cells}{cells}{cells}</row>");
        await Assert.That(SheetXmlLength(package)).IsGreaterThan(2 * Utf8XmlScanner.DefaultWindow);

        var loads = Compare(package);

        await Assert.That(loads.Failure).IsNull();
        await Assert.That(loads.Cells).IsEqualTo(12);
        await Assert.That(loads.Difference).IsNull();
    }

    /// <summary>A file one load refuses, the other refuses with the same exception.</summary>
    [Test]
    [Arguments("<row r=\"1\"><c r=\"A1\"><v>1</c></row>")]
    [Arguments("<row r=\"1\"><c r=\"A1\"><v>1</v></c>")]
    [Arguments("<row r=\"1\"><c r=\"A1\" t=\"str\"><v>a &bogus; b</v></c></row>")]
    [Arguments("<row r=\"1\"><c r=\"A1\" t=\"str\"><v>a \u0001 b</v></c></row>")]
    [Arguments("<row r=\"1\"><c r=\"A1\"><q:v>1</q:v></c></row>")]
    [Arguments("<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t xml:space=\"keep\">x</t></is></c></row>")]
    [Arguments("<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><r><t>x</r></t></is></c></row>")]
    [Arguments("<row r=\"1\"><c r=\"A1\"><v>1<x/></v></c></row>")]
    [Arguments("<row r=\"1\"><c r=\"ZZZZ1\"><v>1</v></c></row>")]
    [Arguments("<row r=\"1\"><c r=\"e2\"><v>1</v></c></row>")]
    [Arguments("<row r=\"1\"><c r=\"$F$2\"><v>1</v></c></row>")]
    [Arguments("<row r=\"1048577\"><c><v>1</v></c></row>")]
    [Arguments("<row r=\"1\"><c r=\"XFD1\"><v>1</v></c><c><v>2</v></c></row>")]
    [Arguments("<row r=\"1\"><c r=\"A1\" t=\"zz\"><v>1</v></c></row>")]
    [Arguments("<row r=\"1\"><c r=\"A1\" t=\"d\"><v>not a date</v></c></row>")]
    [Arguments("<row r=\"1\"><c r=\"A1\" cm=\"x\"><v>1</v></c></row>")]
    [Arguments("<row r=\"1\" ht=\"tall\"><c r=\"A1\"><v>1</v></c></row>")]
    [Arguments("<row r=\"1\" outlineLevel=\"1.5\"><c r=\"A1\"><v>1</v></c></row>")]
    [Arguments("<row r=\"1\"><c r=\"A1\"><f t=\"bogus\">A2</f></c></row>")]
    [Arguments("<row r=\"1\"><c r=\"A1\"><f t=\"shared\" si=\"4294967296\">A2</f></c></row>")]
    [Arguments("<row r=\"1\"><c r=\"A1\"><f t=\"dataTable\" ref=\"A1:A2\"/></c></row>")]
    [Arguments("<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><r><t>a</t></r><rPh sb=\"5\" eb=\"9\"><t>x</t></rPh></is></c></row>")]
    public async Task Sheet_data_that_one_load_refuses_the_other_refuses_the_same_way(string sheetData)
    {
        var loads = Compare(Package(sheetData));

        await Assert.That(loads.Failure).IsNotNull();
        await Assert.That(loads.Difference).IsNull();
    }

    /// <summary>An inline string nested deeper than the load allows is refused as it was, whatever its depth.</summary>
    [Test]
    [Arguments(WorksheetSheetDataReader.MaxInlineStringDepth + 1)]
    [Arguments(Utf8XmlScanner.MaxDepth + 10)]
    public async Task An_inline_string_nested_too_deep_is_refused_the_same_way(int depth)
    {
        var nested = string.Concat(Enumerable.Repeat("<r>", depth)) + string.Concat(Enumerable.Repeat("</r>", depth));
        var package = Package($"<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is>{nested}</is></c></row>");

        var loads = Compare(package);

        await Assert.That(loads.Failure).StartsWith(typeof(PartStructureException).FullName!);
        await Assert.That(loads.Failure).Contains("nests elements more than");
        await Assert.That(loads.Difference).IsNull();
    }

    /// <summary>
    /// The one refusal that changed. An element inside an <c>&lt;f&gt;</c> is well-formed XML that the format
    /// does not allow, and the scanner reports it as it reports one inside a <c>&lt;v&gt;</c>. So it does in a
    /// part too large to buffer, which shows the scanner read its cells.
    /// </summary>
    [Test]
    [Arguments(0)]
    [Arguments(WorksheetPartBuffer.MaxBufferedLength)]
    public async Task An_element_inside_a_formula_is_refused_as_a_malformed_part(int padding)
    {
        var package = Package("<row r=\"1\"><c r=\"A1\"><f>A2<x/></f><v>1</v></c></row>" + new string(' ', padding));

        using var scanned = Open(package, scansCells: true, defersCells: false);
        using var read = Open(package, scansCells: false, defersCells: false);

        await Assert.That(scanned.Failure).StartsWith(typeof(PartStructureException).FullName!);
        await Assert.That(read.Failure).StartsWith(typeof(System.Xml.XmlException).FullName!);
    }

    /// <summary>
    /// A sheet whose cells wait to be read is read with the scanner too, from a copy of the part that ends
    /// with <c>&lt;/sheetData&gt;</c>. A part the scanner refuses there is refused as a load refuses it.
    /// </summary>
    [Test]
    [Arguments("<row r=\"1\"><c r=\"A1\"><v>1</v></c><c r=\"B1\" t=\"s\"><v>0</v></c></row><row r=\"2\" ht=\"30\" customHeight=\"1\"><c r=\"A2\" s=\"1\"><v>2</v></c></row>")]
    [Arguments("<row r=\"1\"><c r=\"A1\"><v>1</c></row>")]
    [Arguments("<row r=\"1\"><c r=\"A1\" t=\"str\"><v>a &bogus; b</v></c></row>")]
    [Arguments("<row r=\"1\"><c r=\"A1\" t=\"zz\"><v>1</v></c></row>")]
    public async Task Cells_read_later_load_the_same_through_the_scanner_and_through_XmlReader(string sheetData)
    {
        var package = PlainPackage(sheetData);
        var later = Compare(package, defersCells: true);
        var atLoad = Compare(package, defersCells: false);

        await Assert.That(later.Difference).IsNull();
        await Assert.That(atLoad.Difference).IsNull();
        await Assert.That(later.Failure).IsEqualTo(atLoad.Failure);
        await Assert.That(later.Cells).IsEqualTo(atLoad.Cells);
    }

    /// <summary>
    /// A part too large to buffer is read as it streams past (#723), with the scanner too (#1494). Spaces
    /// after the rows make it that large without adding cells.
    /// </summary>
    [Test]
    [Arguments("<row r=\"1\" ht=\"30\" customHeight=\"1\"><c r=\"A1\" t=\"s\"><v>0</v></c><c r=\"B1\" t=\"s\" s=\"1\"><v>1</v></c>"
               + "<c r=\"C1\" s=\"2\"><v>45000.5</v></c><c r=\"D1\"><f>A3+1</f><v>2</v></c>"
               + "<c r=\"E1\"><f t=\"shared\" ref=\"E1:E2\" si=\"0\">D1*2</f><v>4</v></c>"
               + "<c r=\"F1\" t=\"inlineStr\"><is><t>plain</t></is></c><c r=\"G1\" t=\"inlineStr\">" + RichInline + "</c></row>"
               + "<row r=\"2\"><c r=\"E2\"><f t=\"shared\" si=\"0\"/><v>0</v></c><c r=\"F2\" t=\"str\"><v>a &amp; b</v></c></row>", false)]
    [Arguments("<row r=\"1\"><c r=\"A1\"><v>1</c></row>", true)]
    [Arguments("<row r=\"1\"><c r=\"A1\" t=\"str\"><v>a &bogus; b</v></c></row>", true)]
    [Arguments("<row r=\"1\"><c r=\"A1\" t=\"zz\"><v>1</v></c></row>", true)]
    public async Task A_part_too_large_to_buffer_loads_the_same_through_the_scanner_and_through_XmlReader(
        string sheetData, bool refused)
    {
        var package = Package(sheetData + new string(' ', WorksheetPartBuffer.MaxBufferedLength));
        await Assert.That(SheetXmlLength(package)).IsGreaterThan(WorksheetPartBuffer.MaxBufferedLength);

        var loads = Compare(package);

        await Assert.That(loads.Failure is not null).IsEqualTo(refused);
        await Assert.That(loads.Difference).IsNull();
    }

    /// <summary>
    /// A part that is not UTF-8 has no <c>&lt;sheetData&gt;</c> the locator can place, and the scanner reads
    /// it transcoded (#1494).
    /// </summary>
    [Test]
    [Arguments("utf-16", false, "caf\u00E9 \u20AC \u4E2D \U0001F600")]
    [Arguments("utf-16", true, "caf\u00E9 \u20AC \u4E2D \U0001F600")]
    [Arguments("iso-8859-1", false, "caf\u00E9 \u00F1 \u00FC")]
    public async Task A_part_that_is_not_UTF8_loads_the_same_through_the_scanner_and_through_XmlReader(
        string encodingName, bool bigEndian, string text)
    {
        Encoding encoding = encodingName == "utf-16"
            ? new UnicodeEncoding(bigEndian, byteOrderMark: true)
            : Encoding.Latin1;
        var sheet = $"<?xml version=\"1.0\" encoding=\"{encodingName}\"?><worksheet xmlns=\"{Main}\"><sheetData>"
                    + $"<row r=\"1\"><c r=\"A1\" t=\"str\"><v>{text} &amp; more</v></c><c r=\"B1\" t=\"s\"><v>0</v></c>"
                    + $"<c r=\"C1\" t=\"str\"><f>\"{text}\"&amp;A1</f><v>{text}</v></c><c r=\"D1\" s=\"1\"><v>1.5</v></c>"
                    + $"<c r=\"E1\" t=\"inlineStr\"><is><t>{text}</t></is></c>"
                    + $"<c r=\"F1\" t=\"inlineStr\"><is><r><rPr><b/></rPr><t>{text}</t></r><r><t>!</t></r></is></c></row>"
                    + "</sheetData></worksheet>";
        var package = PackageOfSheet([.. encoding.GetPreamble(), .. encoding.GetBytes(sheet)]);

        var loads = Compare(package);

        await Assert.That(loads.Failure).IsNull();
        await Assert.That(loads.Cells).IsEqualTo(6);
        await Assert.That(loads.Difference).IsNull();

        LoadBehaviour.ScansCells = true;
        using var wb = new XLWorkbook(new MemoryStream(package));
        var ws = wb.Worksheet(1);
        await Assert.That(ws.Cell("A1").GetText()).IsEqualTo(text + " & more");
        await Assert.That(ws.Cell("C1").FormulaA1).IsEqualTo($"\"{text}\"&A1");
        await Assert.That(ws.Cell("E1").GetText()).IsEqualTo(text);
        await Assert.That(ws.Cell("F1").GetText()).IsEqualTo(text + "!");
    }

    /// <summary>
    /// .NET reads Windows-1252 only when the application registers the code pages provider, which these
    /// tests do not. Both loads then refuse the part the same way, and with the provider both read it. The
    /// scanner would refuse it with a <see cref="PartStructureException"/>, so an <see cref="System.Xml.XmlException"/>
    /// under the scanner is the structural pass's, which reads the part with the SDK's reader before the cells.
    /// </summary>
    [Test]
    public async Task A_Windows_1252_part_loads_or_is_refused_the_same_through_the_scanner_and_through_XmlReader()
    {
        var sheet = $"<?xml version=\"1.0\" encoding=\"windows-1252\"?><worksheet xmlns=\"{Main}\"><sheetData>"
                    + "<row r=\"1\"><c r=\"A1\" t=\"str\"><v>caf\u00E9</v></c></row></sheetData></worksheet>";

        var loads = Compare(PackageOfSheet(Encoding.Latin1.GetBytes(sheet)));

        await Assert.That(loads.Difference).IsNull();
        await Assert.That(loads.Failure)
            .IsEqualTo("System.Xml.XmlException: System does not support 'windows-1252' encoding. Line 1, position 31.");
    }

    /// <summary>
    /// A lone surrogate in the cells of a UTF-16 part, which the scanner must not read as U+FFFD. The structural
    /// pass refuses it first, as it refused it before. An odd byte after the root both loads pass over.
    /// </summary>
    [Test]
    [Arguments("<c r=\"A1\" t=\"str\"><v>a\uE000b</v></c>", 0, "System.Xml.XmlException: 'b', hexadecimal value 0x62, is an invalid character. Line 1, position 162.")]
    [Arguments("<c r=\"A1\" t=\"inlineStr\"><is><t>a\uE000b</t></is></c>", 0, "System.Xml.XmlException: 'b', hexadecimal value 0x62, is an invalid character. Line 1, position 172.")]
    [Arguments("<c r=\"A1\" t=\"str\"><v>ab</v></c>", 1, null)]
    public async Task UTF16_that_does_not_decode_loads_or_is_refused_the_same_way(string cell, int trailingBytes, string? failure)
    {
        var encoding = new UnicodeEncoding(bigEndian: false, byteOrderMark: true);
        var sheet = $"<?xml version=\"1.0\" encoding=\"utf-16\"?><worksheet xmlns=\"{Main}\"><sheetData>"
                    + $"<row r=\"1\">{cell}</row></sheetData></worksheet>";
        byte[] bytes = [.. encoding.GetPreamble(), .. encoding.GetBytes(sheet), .. new byte[trailingBytes]];
        var marker = bytes.AsSpan().IndexOf(encoding.GetBytes("\uE000"));
        if (marker >= 0)
            bytes[marker + 1] = 0xD8;

        var loads = Compare(PackageOfSheet(bytes));

        await Assert.That(loads.Failure).IsEqualTo(failure);
        await Assert.That(loads.Difference).IsNull();
    }

    /// <summary>
    /// A comment, a processing instruction or a CDATA section among the cells keeps the locator from
    /// placing <c>&lt;sheetData&gt;</c>. The scanner passes over those between elements, and joins the
    /// text they cut inside a <c>&lt;v&gt;</c>, an <c>&lt;f&gt;</c> or a <c>&lt;t&gt;</c> (#1494).
    /// </summary>
    [Test]
    [Arguments("<!--c--><row r=\"1\"><?pi x?><c r=\"A1\"><!--c--><v>1</v><?pi?></c><!-- <c r=\"Z1\"/> --><c r=\"B1\"><v>2</v></c><?pi y?></row>"
               + "<?pi <row/> ?><row r=\"2\"><c r=\"A2\"><f>A1</f><!--c--><v>3</v></c></row><!--end-->", 3)]
    [Arguments("<row r=\"1\"><c r=\"A1\"><v>1<!--c-->2</v></c><c r=\"B1\" t=\"str\"><f>A1<!--c-->+<?pi x?>1</f><v>a<?pi?>b <!--c--> c</v></c>"
               + "<c r=\"C1\"><v><!--c-->7</v></c><c r=\"D1\"><f><?pi?></f><v>8<?pi?></v></c><c r=\"E1\" t=\"str\"><v><!--only--></v></c></row>", 5)]
    [Arguments("<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>a<!--c-->b</t></is></c><c r=\"B1\" t=\"inlineStr\"><is><t> <!--c--> x <?pi?> </t></is></c>"
               + "<c r=\"C1\" t=\"inlineStr\"><is><!--c--><t>x</t><?pi?></is></c><c r=\"D1\" t=\"inlineStr\"><is><t xml:space=\"preserve\"> <!--c--> </t></is></c>"
               + "<c r=\"E1\" t=\"inlineStr\"><is><r><!--c--><t>a<!--c-->b</t></r><r><t>c<?pi?></t></r></is></c>"
               + "<c r=\"F1\" t=\"inlineStr\"><is><t><!--c--></t></is></c></row>", 6)]
    [Arguments("<row r=\"1\"><c r=\"A1\" t=\"str\"><f><![CDATA[IF(A2<3,\"a&b\",\"\")]]></f><v><![CDATA[a&b]]></v></c>"
               + "<c r=\"B1\"><f>A2<![CDATA[+1]]>+2</f><v><![CDATA[1]]>2</v></c><c r=\"C1\" t=\"str\"><v>a<![CDATA[<b>]]>c<![CDATA[]]></v></c>"
               + "<c r=\"D1\" t=\"str\"><v><![CDATA[ ]]></v></c><c r=\"E1\" t=\"s\"><v><![CDATA[1]]></v></c></row>", 5)]
    [Arguments("<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t><![CDATA[x<y]]></t></is></c><c r=\"B1\" t=\"inlineStr\"><is><t>a<![CDATA[b]]>c</t></is></c>"
               + "<c r=\"C1\" t=\"inlineStr\"><is><t><![CDATA[]]></t></is></c><c r=\"D1\" t=\"inlineStr\"><is><r><t><![CDATA[r]]></t></r></is></c>"
               + "<c r=\"E1\" t=\"inlineStr\"><is><t> <![CDATA[ ]]> </t></is></c></row>", 5)]
    [Arguments("<![CDATA[stray]]><row r=\"1\"><![CDATA[<c r=\"Z1\"/>]]><c r=\"A1\"><![CDATA[x]]><v>1</v></c></row>", 1)]
    public async Task Sheet_data_cut_by_comments_instructions_and_CDATA_loads_the_same(string sheetData, int cells)
    {
        foreach (var rootAttributes in new[] { "", " xml:space=\"preserve\"" })
        {
            var loads = Compare(Package(sheetData, rootAttributes));

            await Assert.That(loads.Failure).IsNull();
            await Assert.That(loads.Cells).IsEqualTo(cells);
            await Assert.That(loads.Difference).IsNull();
        }
    }

    /// <summary>
    /// What stands ahead of <c>&lt;sheetData&gt;</c> can keep the locator from placing it, or have it place an
    /// element that is not the sheet's. The cells are those of the first <c>&lt;sheetData&gt;</c> in the main
    /// namespace, at any depth (#1494).
    /// </summary>
    [Test]
    [Arguments("<worksheet xmlns=\"" + Main + "\"><!--c--><sheetData>{0}</sheetData></worksheet>")]
    [Arguments("<!--c--><?pi x?><worksheet xmlns=\"" + Main + "\"><dimension ref=\"A1:C2\"/><?pi y?><sheetData>{0}</sheetData></worksheet>")]
    [Arguments("<worksheet xmlns=\"" + Main + "\"><!-- <sheetData> --><sheetData>{0}</sheetData></worksheet>")]
    [Arguments("<x:worksheet xmlns:x=\"" + Main + "\"><!--c--><x:sheetData>{1}</x:sheetData></x:worksheet>")]
    [Arguments("<x:worksheet xmlns:x=\"" + Main + "\"><x:sheetData><!--c-->{1}</x:sheetData><x:pageMargins left=\"1\" right=\"1\" top=\"1\" bottom=\"1\" header=\"1\" footer=\"1\"/></x:worksheet>")]
    [Arguments("<worksheet xmlns=\"" + Main + "\"><q:sheetData xmlns:q=\"urn:q\"><row r=\"9\"><c r=\"A9\"><v>9</v></c></row></q:sheetData>"
               + "<sheetData>{0}</sheetData></worksheet>")]
    [Arguments("<worksheet xmlns=\"" + Main + "\" xmlns:mc=\"" + Mc + "\" xmlns:x14ac=\"" + X14Ac + "\"><mc:AlternateContent>"
               + "<mc:Choice Requires=\"x14ac\"><sheetData>{0}</sheetData></mc:Choice></mc:AlternateContent></worksheet>")]
    [Arguments("<worksheet xmlns=\"" + Main + "\"><q:wrap xmlns:q=\"urn:q\"><sheetData>{0}</sheetData></q:wrap></worksheet>")]
    [Arguments("<worksheet xmlns=\"" + Main + "\"><sheetPr><sheetData>{0}</sheetData></sheetPr></worksheet>")]
    public async Task A_part_whose_sheet_data_is_not_placed_loads_the_same(string sheetFormat)
    {
        const string cells = "<{0}row r=\"1\"><{0}c r=\"A1\" t=\"s\"><{0}v>0</{0}v></{0}c><{0}c r=\"B1\"><{0}f>A2+1</{0}f><{0}v>2</{0}v></{0}c>"
                             + "<{0}c r=\"C1\" t=\"inlineStr\"><{0}is><{0}t>plain</{0}t></{0}is></{0}c></{0}row>"
                             + "<{0}row r=\"2\" ht=\"30\" customHeight=\"1\"><{0}c r=\"A2\" s=\"1\"><{0}v>1.5</{0}v></{0}c>"
                             + "<{0}c r=\"B2\" t=\"inlineStr\"><{0}is><{0}r><{0}rPr><{0}b/></{0}rPr><{0}t>bold</{0}t></{0}r></{0}is></{0}c></{0}row>";
        var sheet = string.Format(CultureInfo.InvariantCulture, sheetFormat, string.Format(CultureInfo.InvariantCulture, cells, ""),
            string.Format(CultureInfo.InvariantCulture, cells, "x:"));
        var package = PackageOfSheet(Encoding.UTF8.GetBytes(sheet));

        var loads = Compare(package);

        await Assert.That(loads.Failure).IsNull();
        await Assert.That(loads.Cells).IsEqualTo(5);
        await Assert.That(loads.Difference).IsNull();
    }

    /// <summary>
    /// The scanner refuses an element inside an <c>&lt;f&gt;</c> where <see cref="System.Xml.XmlReader"/>
    /// reads past the formula and fails later. That it is refused so in a part the locator cannot place shows
    /// the scanner read the cells of that part (#1494).
    /// </summary>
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

        using var scanned = Open(package, scansCells: true, defersCells: false);
        using var read = Open(package, scansCells: false, defersCells: false);

        await Assert.That(scanned.Failure).StartsWith(typeof(PartStructureException).FullName!);
        await Assert.That(read.Failure).StartsWith(typeof(System.Xml.XmlException).FullName!);
    }

    /// <summary>A part the locator cannot place that one load refuses, the other refuses with the same exception.</summary>
    [Test]
    [Arguments("<!--c--><row r=\"1\"><c r=\"A1\"><v>1</c></row>")]
    [Arguments("<!--c--><row r=\"1\"><c r=\"A1\" t=\"str\"><v>a &bogus; b</v></c></row>")]
    [Arguments("<!--c--><row r=\"1\"><c r=\"A1\"><v>1<x/></v></c></row>")]
    [Arguments("<!--c--><row r=\"1\"><c r=\"A1\" t=\"zz\"><v>1</v></c></row>")]
    [Arguments("<row r=\"1\"><c r=\"A1\"><v><![CDATA[1]]</v></c></row>")]
    [Arguments("<row r=\"1\"><c r=\"A1\"><v>1<!-- -- --></v></c></row>")]
    public async Task An_unplaced_part_that_one_load_refuses_the_other_refuses_the_same_way(string sheetData)
    {
        var loads = Compare(Package(sheetData));

        await Assert.That(loads.Failure).IsNotNull();
        await Assert.That(loads.Difference).IsNull();
    }

    /// <summary>
    /// Neither reader of the cells counts depth past what it reads. A part the locator cannot place is checked
    /// whole before its structure is read, so elements nested too deep in a cell are refused by that check.
    /// </summary>
    [Test]
    public async Task An_unplaced_part_nested_too_deep_in_a_cell_is_refused_the_same_way()
    {
        const int levels = PartDepthGuard.MaxDepth;
        var deep = string.Concat(Enumerable.Repeat("<deep>", levels)) + string.Concat(Enumerable.Repeat("</deep>", levels));

        var loads = Compare(Package($"<!--c--><row r=\"1\"><c r=\"A1\"><v>1</v>{deep}</c></row>"));

        await Assert.That(loads.Failure)
            .IsEqualTo($"{typeof(PartStructureException).FullName}: The part '/xl/worksheets/sheet1.xml' nests elements more than {PartDepthGuard.MaxDepth} levels deep.");
        await Assert.That(loads.Difference).IsNull();
    }

    private sealed record CellState(Point Point, XLDataType Type, string Value, string? Formula, bool Dirty, bool Shared,
        XLStyleValue Style, XLImmutableRichText? RichText, bool Phonetic, uint? CellMeta, uint? ValueMeta);

    private sealed record RowState(int Row, double Height, bool HeightChanged, bool Hidden, int OutlineLevel, bool Collapsed,
        double? DyDescent, bool ShowPhonetic, bool Formatted, XLStyleValue Style);

    /// <summary>What the two loads of one file gave.</summary>
    /// <param name="Difference">The first difference between them, or null when there is none.</param>
    /// <param name="Failure">The exception the load through XmlReader refused the file with, or null.</param>
    /// <param name="Cells">The number of cells the load through XmlReader gave.</param>
    private sealed record Comparison(string? Difference, string? Failure, int Cells);

    /// <summary>A workbook with every cell read, or the exception that reading it threw.</summary>
    private sealed class Opened(XLWorkbook? workbook, string? failure) : IDisposable
    {
        internal XLWorkbook? Workbook { get; } = workbook;

        internal string? Failure { get; } = failure;

        public void Dispose() => Workbook?.Dispose();
    }

    private static Opened Open(byte[] package, bool scansCells, bool defersCells)
    {
        LoadBehaviour.ScansCells = scansCells;
        LoadBehaviour.DefersCells = defersCells;
        XLWorkbook? wb = null;
        try
        {
            wb = new XLWorkbook(new MemoryStream(package, writable: false));

            // A sheet whose cells waited is read here, under the switch it was opened with.
            foreach (var ws in wb.Worksheets.Cast<XLWorksheet>())
                ws.Internals.CellsCollection.EnsureCells();

            return new Opened(wb, null);
        }
        catch (Exception e)
        {
            wb?.Dispose();
            return new Opened(null, $"{e.GetType().FullName}: {e.Message}");
        }
    }

    private static Comparison Compare(byte[] package, bool defersCells = false, bool saves = true)
    {
        using var scanned = Open(package, scansCells: true, defersCells);
        using var read = Open(package, scansCells: false, defersCells);
        if (scanned.Failure != read.Failure)
        {
            return new Comparison(
                $"the scanner gives '{scanned.Failure ?? "a workbook"}', XmlReader '{read.Failure ?? "a workbook"}'",
                read.Failure, 0);
        }

        if (read.Workbook is null || scanned.Workbook is null)
            return new Comparison(null, read.Failure, 0);

        var cells = 0;
        var sheets = read.Workbook.Worksheets.Cast<XLWorksheet>().ToList();
        var scannedSheets = scanned.Workbook.Worksheets.Cast<XLWorksheet>().ToList();
        for (var i = 0; i < sheets.Count; i++)
        {
            if (FirstDifference(Cells(scannedSheets[i]), Cells(sheets[i]), out var count) is { } cell)
                return new Comparison($"'{sheets[i].Name}' cell {cell}", null, cells);

            cells += count;
            if (FirstDifference(Rows(scannedSheets[i]), Rows(sheets[i]), out _) is { } row)
                return new Comparison($"'{sheets[i].Name}' row {row}", null, cells);
        }

        if (!saves)
            return new Comparison(null, null, cells);

        var parts = SavedCellParts(read.Workbook);
        var scannedParts = SavedCellParts(scanned.Workbook);
        var changed = parts.Keys.Union(scannedParts.Keys)
            .FirstOrDefault(name => parts.GetValueOrDefault(name) != scannedParts.GetValueOrDefault(name));
        return new Comparison(changed is null ? null : $"the saved part {changed} differs", null, cells);
    }

    private static string? FirstDifference<T>(IEnumerable<T> scanned, IEnumerable<T> read, out int count)
        where T : class
    {
        count = 0;
        using var a = scanned.GetEnumerator();
        using var b = read.GetEnumerator();
        while (true)
        {
            var (hasA, hasB) = (a.MoveNext(), b.MoveNext());
            if (!hasA && !hasB)
                return null;

            if (!hasA || !hasB || !a.Current.Equals(b.Current))
                return $"{count}: the scanner gives {(hasA ? a.Current : "none")}, XmlReader {(hasB ? b.Current : "none")}";

            count++;
        }
    }

    private static IEnumerable<CellState> Cells(XLWorksheet ws)
    {
        // Every cell with a value, a formula, a style or anything else of its own.
        foreach (var cell in ws.Internals.CellsCollection.GetCells())
        {
            var formula = cell.Formula;
            var value = cell.CachedValue;
            var misc = ws.Internals.CellsCollection.MiscSlice[cell.SheetPoint];
            yield return new CellState(
                cell.SheetPoint,
                value.Type,
                value.IsUnifiedNumber
                    ? BitConverter.DoubleToInt64Bits(value.GetUnifiedNumber()).ToString(CultureInfo.InvariantCulture)
                    : value.ToString(CultureInfo.InvariantCulture),
                formula is null ? null : $"{formula.Type} {formula.A1} {formula.Range} dynamic={formula.IsDynamicArray}",
                formula?.IsDirty() ?? false,
                cell.ShareString,
                cell.StyleValue,
                cell.SliceRichText,
                misc.HasPhonetic,
                misc.CellMetaIndex,
                misc.ValueMetaIndex);
        }
    }

    private static IEnumerable<RowState> Rows(XLWorksheet ws)
    {
        foreach (var (number, row) in ws.Internals.RawRows.Select(pair => pair).OrderBy(pair => pair.Key))
        {
            yield return new RowState(number, row.Height, row.HeightChanged, row.IsHidden, row.OutlineLevel, row.Collapsed,
                row.DyDescent, row.ShowPhonetic, row.IsFormatted, row.StyleValue);
        }
    }

    /// <summary>The sheets and the shared strings of a save, which hold what the load read from the cells.</summary>
    private static Dictionary<string, string> SavedCellParts(XLWorkbook wb)
    {
        var parts = new Dictionary<string, string>();
        using var output = new MemoryStream();
        wb.SaveAs(output);
        using var zip = new ZipArchive(output, ZipArchiveMode.Read);
        foreach (var entry in zip.Entries.Where(e => e.FullName.StartsWith("xl/worksheets/", StringComparison.Ordinal)
                                                     || e.FullName == "xl/sharedStrings.xml"))
        {
            using var reader = new StreamReader(entry.Open());
            parts[entry.FullName] = reader.ReadToEnd();
        }

        return parts;
    }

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
