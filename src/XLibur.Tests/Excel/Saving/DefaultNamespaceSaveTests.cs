using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Xml;
using XLibur.Excel;

namespace XLibur.Tests.Excel.Saving;

/// <summary>
/// Excel writes a SpreadsheetML part with its own namespace as the default one, <c>&lt;worksheet xmlns="…"&gt;</c>,
/// and XLibur does the same (#429). A loaded part that spelled its root with <c>x:</c> keeps that spelling.
/// </summary>
public class DefaultNamespaceSaveTests
{
    private const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string Theme = "http://schemas.openxmlformats.org/drawingml/2006/main";

    private static readonly HashSet<string> DefaultNamespaces =
    [
        Main,
        "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main",
        "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main",
        "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties",
        "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties",
    ];

    [Test]
    public async Task Every_part_root_in_the_default_namespace_convention_is_written_unprefixed()
    {
        using var saved = SaveWorkbookWithManyParts();

        var roots = RootsOf(saved);
        await Assert.That(roots.Count).IsGreaterThan(10);

        var prefixed = roots
            .Where(r => DefaultNamespaces.Contains(r.Namespace) && r.Prefix.Length != 0)
            .Select(r => $"{r.Part} <{r.Prefix}:{r.Name}>")
            .ToList();
        await Assert.That(prefixed).IsEmpty();

        var seen = roots.Select(r => r.Name).ToHashSet();
        foreach (var expected in new[]
                 {
                     "worksheet", "workbook", "styleSheet", "sst", "calcChain", "comments", "table",
                     "pivotTableDefinition", "pivotCacheDefinition", "Properties",
                 })
        {
            await Assert.That(seen).Contains(expected);
        }
    }

    [Test]
    public async Task Every_main_element_of_a_main_root_part_is_unprefixed()
    {
        using var saved = SaveWorkbookWithManyParts();

        var offenders = new List<string>();
        using var zip = new ZipArchive(saved, ZipArchiveMode.Read, leaveOpen: true);
        foreach (var entry in zip.Entries.Where(IsXml))
        {
            using var reader = XmlReader.Create(entry.Open());
            reader.MoveToContent();
            if (reader.NamespaceURI != Main)
                continue;

            do
            {
                if (reader.NodeType == XmlNodeType.Element && reader.NamespaceURI == Main && reader.Prefix.Length != 0)
                    offenders.Add($"{entry.FullName} <{reader.Prefix}:{reader.LocalName}>");
            } while (reader.Read());
        }

        await Assert.That(offenders.Take(5).ToList()).IsEmpty();
    }

    [Test]
    public async Task Parts_Excel_writes_with_a_prefix_keep_it()
    {
        using var saved = SaveWorkbookWithManyParts();

        var theme = RootsOf(saved).Single(r => r.Namespace == Theme && r.Name == "theme");
        await Assert.That(theme.Prefix).IsEqualTo("a");
    }

    [Test]
    public async Task A_worksheet_Excel_wrote_stays_unprefixed_after_an_edit()
    {
        using var source = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(@"TryToLoad\Timelines_Missing_21232.xlsx"));
        using var wb = new XLWorkbook(source);
        var ws = wb.Worksheets.Last();
        var untouched = ws.CellsUsed().Where(c => c.Address.ToString() != "A1")
            .ToDictionary(c => c.Address.ToString(), c => c.Value.ToString());
        await Assert.That(untouched.Count).IsGreaterThan(0);
        ws.Cell("A1").Value = "edited";

        using var saved = new MemoryStream();
        wb.SaveAs(saved);

        var roots = RootsOf(saved).Where(r => r.Name == "worksheet").ToList();
        await Assert.That(roots.Count).IsEqualTo(2);
        await Assert.That(roots.Select(r => r.Prefix).Distinct().ToList()).IsEquivalentTo([string.Empty]);

        saved.Position = 0;
        using var reloaded = new XLWorkbook(saved);
        var reloadedSheet = reloaded.Worksheets.Last();
        await Assert.That(reloadedSheet.Cell("A1").Value.ToString()).IsEqualTo("edited");
        foreach (var (address, value) in untouched)
            await Assert.That(reloadedSheet.Cell(address).Value.ToString()).IsEqualTo(value);
    }

    [Test]
    public async Task A_file_written_with_x_prefixed_roots_keeps_them_through_an_edit()
    {
        var package = PackageWithPrefixedRoots();
        using var wb = new XLWorkbook(new MemoryStream(package));
        await Assert.That(wb.Worksheet("Sheet1").Cell("A1").Value.ToString()).IsEqualTo("kept");
        wb.Worksheet("Sheet1").Cell("B2").Value = "added";

        using var saved = new MemoryStream();
        wb.SaveAs(saved);

        var sheet = RootsOf(saved).Single(r => r.Name == "worksheet");
        await Assert.That(sheet.Prefix).IsEqualTo("x");

        saved.Position = 0;
        using var reloaded = new XLWorkbook(saved);
        await Assert.That(reloaded.Worksheet("Sheet1").Cell("A1").Value.ToString()).IsEqualTo("kept");
        await Assert.That(reloaded.Worksheet("Sheet1").Cell("B2").Value.ToString()).IsEqualTo("added");
        await Assert.That(reloaded.Worksheet("Sheet1").Cell("A2").Value.ToString()).IsEqualTo("2");
    }

    [Test]
    public async Task Saving_a_new_workbook_again_gives_the_same_worksheet_bytes()
    {
        using var first = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("Data");
            ws.Cell("A1").Value = "text";
            ws.Cell("A2").Value = 5;
            ws.Cell("A3").FormulaA1 = "A2*2";
            wb.SaveAs(first);
        }

        var bytes = new List<byte[]> { WorksheetBytes(first) };
        var current = first;
        for (var i = 0; i < 2; i++)
        {
            current.Position = 0;
            using var wb = new XLWorkbook(current);
            var next = new MemoryStream();
            wb.SaveAs(next);
            bytes.Add(WorksheetBytes(next));
            current = next;
        }

        await Assert.That(Encoding.UTF8.GetString(bytes[1])).IsEqualTo(Encoding.UTF8.GetString(bytes[0]));
        await Assert.That(Encoding.UTF8.GetString(bytes[2])).IsEqualTo(Encoding.UTF8.GetString(bytes[0]));
        await Assert.That(Encoding.UTF8.GetString(bytes[0])).Contains("<worksheet xmlns=\"" + Main + "\"");
    }

    private static byte[] WorksheetBytes(MemoryStream saved)
    {
        using var zip = new ZipArchive(saved, ZipArchiveMode.Read, leaveOpen: true);
        using var entry = zip.GetEntry("xl/worksheets/sheet1.xml")!.Open();
        using var copy = new MemoryStream();
        entry.CopyTo(copy);
        return copy.ToArray();
    }

    private static MemoryStream SaveWorkbookWithManyParts()
    {
        using var wb = new XLWorkbook();
        var data = wb.AddWorksheet("Data");
        data.Cell("A1").Value = "Date";
        data.Cell("B1").Value = "Region";
        data.Cell("C1").Value = "Amount";
        var start = new DateTime(2024, 1, 15);
        for (var i = 0; i < 12; i++)
        {
            data.Cell(i + 2, 1).Value = start.AddDays(i * 11);
            data.Cell(i + 2, 2).Value = i % 2 == 0 ? "North" : "South";
            data.Cell(i + 2, 3).Value = 100 + i * 7;
        }

        data.Column(1).Style.DateFormat.Format = "yyyy-mm-dd";
        data.Cell("A1").Style.Font.Bold = true;
        data.Cell("E1").FormulaA1 = "SUM(C2:C13)";
        data.Cell("E2").GetComment().AddText("a comment");
        data.Range("A1:C13").CreateTable("Sales");
        data.Cell("G1").GetRichText().AddText("rich ").SetBold().AddText("text");

        var pivotSheet = wb.AddWorksheet("Pivot");
        var pivot = pivotSheet.PivotTables.Add("SalesPivot", pivotSheet.Cell("A3"), data.Range("A1:C13"));
        pivot.RowLabels.Add("Region");
        pivot.Values.Add("Amount");
        pivotSheet.Timelines.Add(pivot, "Date").Position = pivotSheet.Cell("E3");
        pivotSheet.Slicers.Add(pivot, "Region").Position = pivotSheet.Cell("E20");

        var chart = data.Charts.Add(XLChartType.ColumnClustered);
        chart.Series.Add("Sales", "Data!$C$2:$C$13", "Data!$A$2:$A$13");

        wb.CustomProperties.Add("OrderId", "12345");

        var saved = new MemoryStream();
        wb.SaveAs(saved, new SaveOptions { GenerateCalculationChain = true });
        saved.Position = 0;
        return saved;
    }

    private static bool IsXml(ZipArchiveEntry entry) =>
        entry.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)
        && !entry.FullName.EndsWith("[Content_Types].xml", StringComparison.Ordinal);

    private sealed record Root(string Part, string Name, string Namespace, string Prefix);

    private static List<Root> RootsOf(MemoryStream saved)
    {
        saved.Position = 0;
        var roots = new List<Root>();
        using var zip = new ZipArchive(saved, ZipArchiveMode.Read, leaveOpen: true);
        foreach (var entry in zip.Entries.Where(IsXml))
        {
            using var reader = XmlReader.Create(entry.Open());
            if (reader.MoveToContent() == XmlNodeType.Element)
                roots.Add(new Root(entry.FullName, reader.LocalName, reader.NamespaceURI, reader.Prefix));
        }

        return roots;
    }

    private static byte[] PackageWithPrefixedRoots()
    {
        const string workbook =
            $"""<x:workbook xmlns:x="{Main}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><x:sheets><x:sheet name="Sheet1" sheetId="1" r:id="rId1" /></x:sheets></x:workbook>""";
        const string sheet =
            $"""<x:worksheet xmlns:x="{Main}"><x:sheetData><x:row r="1"><x:c r="A1" t="inlineStr"><x:is><x:t>kept</x:t></x:is></x:c></x:row><x:row r="2"><x:c r="A2"><x:v>2</x:v></x:c></x:row></x:sheetData></x:worksheet>""";

        var entries = new Dictionary<string, string>
        {
            ["[Content_Types].xml"] =
                """<?xml version="1.0" encoding="utf-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml" /><Default Extension="xml" ContentType="application/xml" /><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml" /><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml" /></Types>""",
            ["_rels/.rels"] =
                """<?xml version="1.0" encoding="utf-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml" /></Relationships>""",
            ["xl/_rels/workbook.xml.rels"] =
                """<?xml version="1.0" encoding="utf-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml" /></Relationships>""",
            ["xl/workbook.xml"] = "<?xml version=\"1.0\" encoding=\"utf-8\"?>" + workbook,
            ["xl/worksheets/sheet1.xml"] = "<?xml version=\"1.0\" encoding=\"utf-8\"?>" + sheet,
        };

        using var ms = new MemoryStream();
        using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var (name, content) in entries)
            {
                using var writer = new StreamWriter(zip.CreateEntry(name).Open(), new UTF8Encoding(false));
                writer.Write(content);
            }
        }

        return ms.ToArray();
    }
}
