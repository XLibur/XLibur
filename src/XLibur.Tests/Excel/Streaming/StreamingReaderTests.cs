using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using XLibur.Excel;
using XLibur.Excel.IO;
using XLibur.Excel.Streaming;

namespace XLibur.Tests.Excel.Streaming;

public class StreamingReaderTests
{
    private const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string StrictMain = "http://purl.oclc.org/ooxml/spreadsheetml/main";
    private const string StrictRelationships = "http://purl.oclc.org/ooxml/officeDocument/relationships";

    [Test]
    public async Task A_prefixed_workbook_reads_like_an_unprefixed_one()
    {
        var package = Package(
            $"""<x:workbook xmlns:x="{Main}" xmlns:r="{Relationships}"><x:sheets><x:sheet name="Data" sheetId="1" r:id="rId1"/></x:sheets></x:workbook>""",
            [$"""<x:worksheet xmlns:x="{Main}"><x:sheetData><x:row r="1"><x:c r="A1"><x:v>1.5</x:v></x:c><x:c r="B1" t="inlineStr"><x:is><x:t>text</x:t></x:is></x:c></x:row></x:sheetData></x:worksheet>"""]);

        var rows = ReadAll(package);

        await Assert.That(rows).IsEquivalentTo(new[] { "1:A=Number:1.5|B=Text:text" });
    }

    [Test]
    public async Task A_strict_workbook_reads_like_a_transitional_one()
    {
        var package = Package(
            $"""<workbook xmlns="{StrictMain}" xmlns:r="{StrictRelationships}"><sheets><sheet name="Strict" sheetId="1" r:id="rId1"/></sheets></workbook>""",
            [$"""<worksheet xmlns="{StrictMain}"><sheetData><row r="2"><c r="C2"><v>7</v></c></row></sheetData></worksheet>"""],
            strict: true);

        using var reader = XLStreamingReader.Open(new MemoryStream(package));
        await Assert.That(reader.Worksheets[0].Name).IsEqualTo("Strict");
        await Assert.That(ReadAll(package)).IsEquivalentTo(new[] { "2:C=Number:7" });
    }

    [Test]
    public async Task Every_cell_type_reads_as_the_model_reads_it()
    {
        var package = Package(Workbook("Types"), [Sheet(
            """
            <row r="1">
              <c r="A1" t="b"><v>1</v></c>
              <c r="B1" t="b"><v>0</v></c>
              <c r="C1" t="e"><v>#DIV/0!</v></c>
              <c r="D1" t="e"><v>#N/A</v></c>
              <c r="E1" t="inlineStr"><is><r><t>rich </t></r><r><t>run</t></r></is></c>
              <c r="F1" t="str"><v>formula text</v></c>
              <c r="G1" t="d"><v>2024-02-29T12:00:00</v></c>
              <c r="H1" t="s"/>
              <c r="I1"/>
            </row>
            """)]);

        var rows = ReadAll(package);

        await Assert.That(rows).IsEquivalentTo(new[]
        {
            "1:A=Boolean:TRUE|B=Boolean:FALSE|C=Error:DivisionByZero|D=Error:NoValueAvailable|E=Text:rich run"
            + "|F=Text:formula text|G=DateTime:2024-02-29T12:00:00|H=Text:|I=Blank:",
        });
        await Assert.That(rows).IsEquivalentTo(ReadModel(package));
    }

    [Test]
    public async Task Shared_strings_are_read_only_when_a_cell_needs_one()
    {
        var withStrings = Package(Workbook("S"), [Sheet("""<row r="1"><c r="A1" t="s"><v>1</v></c></row>""")],
            sharedStrings: $"""<sst xmlns="{Main}"><si><t>zero</t></si><si><r><t>o</t></r><r><t>ne</t></r></si></sst>""");
        var brokenButUnused = Package(Workbook("S"), [Sheet("""<row r="1"><c r="A1"><v>3</v></c></row>""")],
            sharedStrings: "<sst");

        await Assert.That(ReadAll(withStrings)).IsEquivalentTo(new[] { "1:A=Text:one" });
        await Assert.That(ReadAll(brokenButUnused)).IsEquivalentTo(new[] { "1:A=Number:3" });
    }

    [Test]
    public async Task A_1904_workbook_shifts_its_dates_and_leaves_its_numbers()
    {
        var package = Package(
            $"""<workbook xmlns="{Main}" xmlns:r="{Relationships}"><workbookPr date1904="1"/><sheets><sheet name="D" sheetId="1" r:id="rId1"/></sheets></workbook>""",
            [Sheet("""<row r="1"><c r="A1" s="1"><v>0</v></c><c r="B1"><v>0</v></c></row>""")],
            styles: Styles("", """<xf numFmtId="14"/>"""));

        var rows = ReadAll(package);

        await Assert.That(rows).IsEquivalentTo(new[] { "1:A=DateTime:1904-01-01T00:00:00|B=Number:0" });
    }

    [Test]
    public async Task Date_and_elapsed_time_formats_give_dates_and_time_spans()
    {
        var package = Package(Workbook("F"), [Sheet(
                """<row r="1"><c r="A1" s="1"><v>45351.5</v></c><c r="B1" s="2"><v>1.25</v></c><c r="C1" s="3"><v>0.5</v></c><c r="D1" s="4"><v>2</v></c></row>""")],
            styles: Styles(
                """<numFmt numFmtId="164" formatCode="[h]:mm"/><numFmt numFmtId="165" formatCode="0.00"/>""",
                """<xf numFmtId="14"/><xf numFmtId="164"/><xf numFmtId="21"/><xf numFmtId="165"/>"""));

        var rows = ReadAll(package);

        await Assert.That(rows).IsEquivalentTo(new[]
        {
            "1:A=DateTime:2024-02-29T12:00:00|B=TimeSpan:30:00:00|C=TimeSpan:12:00:00|D=Number:2",
        });
        await Assert.That(rows).IsEquivalentTo(ReadModel(package));
        using var reader = XLStreamingReader.Open(new MemoryStream(package));
        await Assert.That(reader.GetNumberFormat(1)).IsEqualTo(new XLStreamingNumberFormat(14, ""));
        await Assert.That(reader.GetNumberFormat(2)).IsEqualTo(new XLStreamingNumberFormat(-1, "[h]:mm"));
        await Assert.That(reader.GetNumberFormat(99)).IsEqualTo(reader.GetNumberFormat(0));
    }

    [Test]
    public async Task Rows_and_cells_without_references_follow_the_one_before()
    {
        var package = Package(Workbook("R"), [Sheet(
            """<row><c><v>1</v></c><c><v>2</v></c></row><row r="5"><c r="C5"><v>3</v></c><c><v>4</v></c></row><row><c><v>5</v></c></row>""")]);

        var rows = ReadAll(package);

        await Assert.That(rows).IsEquivalentTo(new[] { "1:A=Number:1|B=Number:2", "5:C=Number:3|D=Number:4", "6:A=Number:5" });
    }

    [Test]
    public async Task Sparse_rows_skip_rows_without_cells_and_read_blank_between_cells()
    {
        var package = Package(Workbook("S"), [Sheet(
            """<row r="2"><c r="B2"><v>1</v></c><c r="F2"><v>2</v></c></row><row r="3" ht="30" customHeight="1"/><row r="9"><c r="A9"><v>3</v></c></row>""")]);

        using var reader = XLStreamingReader.Open(new MemoryStream(package));
        using var sheet = reader.OpenWorksheet(1);

        await Assert.That(sheet.ReadRow()).IsTrue();
        await Assert.That(sheet.RowNumber).IsEqualTo(2);
        await Assert.That(sheet.GetValue(2)).IsEqualTo((XLCellValue)1);
        await Assert.That(sheet.GetValue(4).IsBlank).IsTrue();
        await Assert.That(sheet.GetValue(6)).IsEqualTo((XLCellValue)2);
        await Assert.That(sheet.ReadRow()).IsTrue();
        await Assert.That(sheet.RowNumber).IsEqualTo(9);
        await Assert.That(sheet.ReadRow()).IsFalse();
    }

    [Test]
    public async Task A_sheet_with_an_external_relationship_is_skipped()
    {
        var package = Package(Workbook("Data", "Linked"), [Sheet("""<row r="1"><c r="A1"><v>1</v></c></row>""")],
            extraRelationships: $"""<Relationship Id="rId2" Type="{Relationships}/worksheet" Target="worksheets/sheet1.xml" TargetMode="External"/>""");

        using var reader = XLStreamingReader.Open(new MemoryStream(package));

        await Assert.That(reader.Worksheets.Select(w => w.Name)).IsEquivalentTo(new[] { "Data" });
    }

    [Test]
    public async Task An_empty_sheet_has_no_rows()
    {
        var package = Package(Workbook("Empty", "NoData"), [Sheet(""), $"""<worksheet xmlns="{Main}"/>"""]);

        using var reader = XLStreamingReader.Open(new MemoryStream(package));
        foreach (var info in reader.Worksheets)
        {
            using var sheet = reader.OpenWorksheet(info);
            await Assert.That(sheet.ReadRow()).IsFalse();
            await Assert.That(sheet.Cells.Length).IsEqualTo(0);
        }
    }

    [Test]
    public async Task Formulas_are_read_only_when_asked_for_and_shared_formulas_are_expanded()
    {
        var package = Package(Workbook("F"), [Sheet(
            """<row r="1"><c r="A1"><f t="shared" ref="A1:A2" si="0">B1*2</f><v>2</v></c></row><row r="2"><c r="A2"><f t="shared" si="0"/><v>4</v></c></row>""")]);

        using (var reader = XLStreamingReader.Open(new MemoryStream(package)))
        using (var sheet = reader.OpenWorksheet(1))
        {
            await Assert.That(sheet.ReadRow()).IsTrue();
            await Assert.That(sheet.Cells[0].HasFormula).IsTrue();
            await Assert.That(sheet.Cells[0].FormulaA1).IsNull();
        }

        using var withFormulas = XLStreamingReader.Open(new MemoryStream(package), new XLStreamingReaderOptions { ReadFormulas = true });
        using var formulas = withFormulas.OpenWorksheet(1);
        await Assert.That(formulas.ReadRow()).IsTrue();
        await Assert.That(formulas.Cells[0].FormulaA1).IsEqualTo("B1*2");
        await Assert.That(formulas.ReadRow()).IsTrue();
        await Assert.That(formulas.Cells[0].FormulaA1).IsEqualTo("B2*2");
        await Assert.That(formulas.Cells[0].Value).IsEqualTo((XLCellValue)4);
    }

    [Test]
    public async Task Only_a_formula_without_a_saved_result_is_uncalculated()
    {
        var package = Package(Workbook("F"), [Sheet(
            """<row r="1"><c r="A1"><f>B1*2</f></c><c r="B1" t="str"><f>TRIM(" ")</f><v></v></c><c r="C1"><f>1+1</f><v>2</v></c><c r="D1"><v>3</v></c><c r="E1"/><c r="F1"><f>A1*2</f><v></v></c><c r="G1"><f>""</f><v/></c><c r="H1" t="str"><f>A1&amp;"x"</f></c></row>""")]);

        using var reader = XLStreamingReader.Open(new MemoryStream(package));
        using var sheet = reader.OpenWorksheet(1);
        await Assert.That(sheet.ReadRow()).IsTrue();

        var cells = sheet.Cells.ToArray();
        await Assert.That(string.Concat(cells.Select(c => c.IsUncalculated ? "U" : "-"))).IsEqualTo("U----UUU");
        await Assert.That(cells[0].Value.IsBlank).IsTrue();
        await Assert.That(cells[1].Value).IsEqualTo((XLCellValue)string.Empty);
        await Assert.That(reader.RecalculationRequested).IsFalse();
    }

    [Test]
    [Arguments("""<calcPr calcId="191029" fullCalcOnLoad="1"/>""", true)]
    [Arguments("""<calcPr fullCalcOnLoad="true"/>""", true)]
    [Arguments("""<calcPr fullCalcOnLoad="0"/>""", false)]
    [Arguments("""<calcPr calcId="191029"/>""", false)]
    public async Task RecalculationRequested_reads_fullCalcOnLoad(string calculationProperties, bool expected)
    {
        var package = Package(
            $"""<workbook xmlns="{Main}" xmlns:r="{Relationships}"><sheets><sheet name="C" sheetId="1" r:id="rId1"/></sheets>{calculationProperties}</workbook>""",
            [Sheet("")]);

        using var reader = XLStreamingReader.Open(new MemoryStream(package));

        await Assert.That(reader.RecalculationRequested).IsEqualTo(expected);
        await Assert.That(reader.Worksheets[0].Name).IsEqualTo("C");
    }

    [Test]
    public async Task A_workbook_saved_with_an_uncalculated_formula_is_flagged_both_ways()
    {
        using var stream = new MemoryStream();
        using (var workbook = new XLWorkbook())
        {
            workbook.AddWorksheet("S").Cell("A1").FormulaA1 = "1+1";
            workbook.SaveAs(stream);
        }

        stream.Position = 0;
        using var reader = XLStreamingReader.Open(stream);
        using var sheet = reader.OpenWorksheet(1);
        await Assert.That(sheet.ReadRow()).IsTrue();

        await Assert.That(reader.RecalculationRequested).IsTrue();
        await Assert.That(sheet.Cells[0].IsUncalculated).IsTrue();
    }

    [Test]
    public async Task OpenWorksheet_finds_a_sheet_by_name_position_or_info_and_rejects_what_is_not_there()
    {
        var package = Package(Workbook("First", "Second"), [Sheet(""), Sheet("")]);
        using var reader = XLStreamingReader.Open(new MemoryStream(package));
        using var other = XLStreamingReader.Open(new MemoryStream(package));

        using (var sheet = reader.OpenWorksheet("'second'"))
            await Assert.That(sheet.Info.Position).IsEqualTo(2);

        await Assert.That(() => reader.OpenWorksheet("Third")).Throws<ArgumentException>();
        await Assert.That(() => reader.OpenWorksheet(0)).Throws<ArgumentOutOfRangeException>();
        await Assert.That(() => reader.OpenWorksheet(3)).Throws<ArgumentOutOfRangeException>();
        await Assert.That(() => reader.OpenWorksheet(other.Worksheets[0])).Throws<ArgumentException>();
        await Assert.That(reader.TryOpenWorksheet("Third", out var missing)).IsFalse();
        await Assert.That(missing).IsNull();
        await Assert.That(reader.TryOpenWorksheet("first", out var found)).IsTrue();
        found!.Dispose();
    }

    [Test]
    public async Task Only_one_worksheet_is_open_at_a_time()
    {
        var package = Package(Workbook("First", "Second"), [Sheet(""), Sheet("")]);
        using var reader = XLStreamingReader.Open(new MemoryStream(package));

        var first = reader.OpenWorksheet(1);
        await Assert.That(() => reader.OpenWorksheet(2)).Throws<InvalidOperationException>();
        first.Dispose();
        using var second = reader.OpenWorksheet(2);

        await Assert.That(second.Info.Name).IsEqualTo("Second");
    }

    [Test]
    public async Task Dispose_closes_the_sheet_and_the_reader()
    {
        var package = Package(Workbook("Data"), [Sheet("""<row r="1"><c r="A1"><v>1</v></c></row>""")]);
        var reader = XLStreamingReader.Open(new MemoryStream(package));
        var sheet = reader.OpenWorksheet(1);

        reader.Dispose();
        reader.Dispose();

        await Assert.That(() => sheet.ReadRow()).Throws<ObjectDisposedException>();
        await Assert.That(() => reader.OpenWorksheet(1)).Throws<ObjectDisposedException>();
        await Assert.That(() => reader.OpenWorksheet(99)).Throws<ObjectDisposedException>();
        await Assert.That(() => reader.OpenWorksheet("Missing")).Throws<ObjectDisposedException>();
        await Assert.That(() => reader.TryOpenWorksheet("Missing", out _)).Throws<ObjectDisposedException>();
        await Assert.That(() => reader.GetNumberFormat(0)).Throws<ObjectDisposedException>();
    }

    [Test]
    public async Task Cell_attributes_spelled_otherwise_than_Excel_writes_them_read_as_the_model_reads_them()
    {
        var package = Package(Workbook("A"), [Sheet(
                """
                <row r="1">
                  <c r="&#65;1" t="&#115;"><v>0</v></c>
                  <c r='B1' s='1'><v>2</v></c>
                  <c r="C1"	t = "b" ><v>1</v></c>
                  <c r="D1" s="01"><v>3</v></c>
                  <c xmlns:q="urn:q" q:r="Z9" r="E1" q:t="s"><v>4</v></c>
                </row>
                """)],
            sharedStrings: $"""<sst xmlns="{Main}"><si><t>zero</t></si></sst>""",
            styles: Styles("", """<xf numFmtId="14"/>"""));

        var rows = ReadAll(package);

        await Assert.That(rows).IsEquivalentTo(new[]
        {
            "1:A=Text:zero|B=DateTime:1900-01-02T00:00:00|C=Boolean:TRUE|D=DateTime:1900-01-03T00:00:00|E=Number:4",
        });
        await Assert.That(rows).IsEquivalentTo(ReadModel(package));
    }

    [Test]
    public async Task A_malformed_value_faults_the_cursor()
    {
        var package = Package(Workbook("Bad"), [Sheet("""<row r="1"><c r="A1"><v>1<b/></v></c></row><row r="2"><c r="A2"><v>2</v></c></row>""")]);
        using var reader = XLStreamingReader.Open(new MemoryStream(package));
        using var sheet = reader.OpenWorksheet(1);

        await Assert.That(() => sheet.ReadRow()).Throws<PartStructureException>();
        await Assert.That(() => sheet.ReadRow()).Throws<InvalidOperationException>();
    }

    [Test]
    [Arguments("""<row r="1"><c r="XFE1"><v>1</v></c></row>""")]
    [Arguments("""<row r="1"><c r="a1"><v>1</v></c></row>""")]
    [Arguments("""<row r="1"><c r="XFD1"><v>1</v></c><c><v>2</v></c></row>""")]
    [Arguments("""<row r="1048577"><c><v>1</v></c></row>""")]
    [Arguments("""<row r="1048576"/><row><c><v>2</v></c></row>""")]
    [Arguments("""<row r="-3"><c><v>1</v></c></row>""")]
    public async Task A_cell_outside_the_sheet_faults_the_cursor(string rows)
    {
        var package = Package(Workbook("Wide"), [Sheet(rows)]);
        using var reader = XLStreamingReader.Open(new MemoryStream(package));
        using var sheet = reader.OpenWorksheet(1);

        await Assert.That(() => sheet.ReadRow()).Throws<PartStructureException>();
        await Assert.That(() => new XLWorkbook(new MemoryStream(package), new LoadOptions { EagerLoad = true }))
            .Throws<PartStructureException>();
    }

    [Test]
    public async Task A_comment_in_cellXfs_does_not_shift_the_cell_formats()
    {
        var package = Package(Workbook("Dates"), [Sheet("""<row r="1"><c r="A1" s="1"><v>43832</v></c></row>""")],
            styles: $"""<styleSheet xmlns="{Main}"><cellXfs><!--c--><?pi?><xf numFmtId="0"/><xf numFmtId="14"/></cellXfs></styleSheet>""");

        var rows = ReadAll(package);

        await Assert.That(rows).IsEquivalentTo(new[] { "1:A=DateTime:2020-01-02T00:00:00" });
        await Assert.That(rows).IsEquivalentTo(ReadModel(package));
    }

    [Test]
    public async Task A_comment_in_bookViews_does_not_hide_the_first_view()
    {
        var package = Package(
            $"""<workbook xmlns="{Main}" xmlns:r="{Relationships}"><bookViews><!--c--><workbookView/></bookViews><sheets><sheet name="Hidden" sheetId="1" state="hidden" r:id="rId1"/><sheet name="Shown" sheetId="2" r:id="rId2"/></sheets></workbook>""",
            [Sheet(""), Sheet("")]);
        using var reader = XLStreamingReader.Open(new MemoryStream(package));
        using var wb = new XLWorkbook(new MemoryStream(package));

        await Assert.That(reader.Worksheets[0].Visibility).IsEqualTo(XLWorksheetVisibility.Visible);
        await Assert.That(wb.Worksheet(1).Visibility).IsEqualTo(XLWorksheetVisibility.Visible);
    }

    private static List<string> ReadAll(byte[] package) => Read(package, (_, _, value) => value);

    private static List<string> Read(byte[] package, Func<int, int, XLCellValue, XLCellValue> valueAt)
    {
        var rows = new List<string>();
        using var reader = XLStreamingReader.Open(new MemoryStream(package));
        using var sheet = reader.OpenWorksheet(1);
        while (sheet.ReadRow())
        {
            var cells = new List<string>();
            foreach (var cell in sheet.Cells)
            {
                var value = valueAt(sheet.RowNumber, cell.ColumnNumber, cell.Value);
                cells.Add($"{XLHelper.GetColumnLetterFromNumber(cell.ColumnNumber)}={value.Type}:{Show(value)}");
            }

            rows.Add($"{sheet.RowNumber}:{string.Join("|", cells)}");
        }

        return rows;
    }

    private static List<string> ReadModel(byte[] package)
    {
        using var wb = new XLWorkbook(new MemoryStream(package));
        var ws = wb.Worksheet(1);
        return Read(package, (row, column, _) => ws.Cell(row, column).CachedValue);
    }

    private static string Show(XLCellValue value) => value.Type switch
    {
        XLDataType.Blank => "",
        XLDataType.DateTime => value.GetDateTime().ToString("s"),
        XLDataType.Error => value.GetError().ToString(),
        _ => value.ToString(System.Globalization.CultureInfo.InvariantCulture),
    };

    private static string Workbook(params string[] names)
    {
        var sheets = new StringBuilder();
        for (var i = 0; i < names.Length; i++)
            sheets.Append($"""<sheet name="{names[i]}" sheetId="{i + 1}" r:id="rId{i + 1}"/>""");

        return $"""<workbook xmlns="{Main}" xmlns:r="{Relationships}"><sheets>{sheets}</sheets></workbook>""";
    }

    private static string Sheet(string rows) => $"""<worksheet xmlns="{Main}"><sheetData>{rows}</sheetData></worksheet>""";

    private static string Styles(string numberFormats, string cellFormats) =>
        $"""<styleSheet xmlns="{Main}"><numFmts>{numberFormats}</numFmts><cellXfs><xf numFmtId="0"/>{cellFormats}</cellXfs></styleSheet>""";

    private static byte[] Package(string workbook, string[] sheets, string? sharedStrings = null, string? styles = null,
        bool strict = false, string extraRelationships = "")
    {
        var typePrefix = strict
            ? "http://purl.oclc.org/ooxml/officeDocument/relationships/"
            : "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
        var relationships = new StringBuilder(extraRelationships);
        var types = new StringBuilder();
        for (var i = 0; i < sheets.Length; i++)
        {
            relationships.Append($"""<Relationship Id="rId{i + 1}" Type="{typePrefix}worksheet" Target="worksheets/sheet{i + 1}.xml"/>""");
            types.Append($"""<Override PartName="/xl/worksheets/sheet{i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>""");
        }

        if (sharedStrings is not null)
        {
            relationships.Append($"""<Relationship Id="rIdS" Type="{typePrefix}sharedStrings" Target="sharedStrings.xml"/>""");
            types.Append("""<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>""");
        }

        if (styles is not null)
        {
            relationships.Append($"""<Relationship Id="rIdT" Type="{typePrefix}styles" Target="styles.xml"/>""");
            types.Append("""<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>""");
        }

        var output = new MemoryStream();
        using (var zip = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true))
        {
            Add(zip, "[Content_Types].xml",
                $"""<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>{types}</Types>""");
            Add(zip, "_rels/.rels",
                $"""<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{typePrefix}officeDocument" Target="xl/workbook.xml"/></Relationships>""");
            Add(zip, "xl/workbook.xml", workbook);
            Add(zip, "xl/_rels/workbook.xml.rels",
                $"""<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{relationships}</Relationships>""");
            for (var i = 0; i < sheets.Length; i++)
                Add(zip, $"xl/worksheets/sheet{i + 1}.xml", sheets[i]);
            if (sharedStrings is not null)
                Add(zip, "xl/sharedStrings.xml", sharedStrings);
            if (styles is not null)
                Add(zip, "xl/styles.xml", styles);
        }

        return output.ToArray();
    }

    private static void Add(ZipArchive zip, string name, string content)
    {
        using var writer = new StreamWriter(zip.CreateEntry(name).Open(), new UTF8Encoding(false));
        writer.Write(content);
    }
}
