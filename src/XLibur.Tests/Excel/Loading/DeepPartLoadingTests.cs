using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.ExceptionServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Xml;
using DocumentFormat.OpenXml.Packaging;
using XLibur.Excel;
using XLibur.Excel.IO;
using XLibur.Excel.IO.Encryption;
using XLibur.Excel.IO.Packaging;
using XLibur.Tests.Utils;

namespace XLibur.Tests.Excel.Loading;

/// <summary>
/// A part whose elements nest deeper than 128 levels is refused before a recursive reader sees
/// it. Such a reader overflows the stack on a part nested a few hundred levels deep, which ends
/// the process (#1080 to #1088, #1103).
/// </summary>
/// <remarks>
/// The depths here are near the limit, never thousands. A load that lost the check then fails
/// its test, where a part nested thousands deep would take the test run down with it.
/// </remarks>
public class DeepPartLoadingTests
{
    private const int Limit = 128;

    private const string Password = "secret";

    public enum OpenPath
    {
        /// <summary>From a stream, which leaves the workbook unread until something asks for it.</summary>
        Deferred,
        Eager,
        File,
        Template,

        /// <summary>A relationship target that is no URI, which sends the open through the SDK's own copy of the package.</summary>
        MalformedUri,
        Encrypted,
    }

    /// <param name="Entry">The start of the name of the part's zip entry.</param>
    /// <param name="Anchor">The end tag the nested elements go in front of, or null for the root's.</param>
    /// <param name="WrapOpen">Start tags to put the nested elements inside.</param>
    /// <param name="WrapClose">The end tags of <paramref name="WrapOpen"/>.</param>
    /// <param name="ReadAtOpen">Does every open read the part, before the workbook is asked for anything?</param>
    private sealed record Site(string Entry, string? Anchor = null, string WrapOpen = "", string WrapClose = "",
        bool ReadAtOpen = false);

    private const string Sheet1 = "xl/worksheets/sheet1.xml";

    private static readonly Dictionary<string, Site> Sites = new()
    {
        ["comments (#1080)"] = new("xl/comments", "</x:text>"),
        ["conditional format (#1081)"] = new(Sheet1, "</x:cfRule>"),
        ["data validation (#1082)"] = new(Sheet1, "</x:dataValidation>"),
        ["worksheet extLst (#1083)"] = new(Sheet1, WrapOpen: "<x:extLst><x:ext uri=\"{DEEP}\">",
            WrapClose: "</x:ext></x:extLst>"),
        ["unknown worksheet element (#1084)"] = new(Sheet1),
        ["drawing (#1085)"] = new("xl/drawings/drawing"),
        ["chart (#1086)"] = new("xl/drawings/charts/chart", "</c:chart>"),
        ["styles (#1087)"] = new("xl/styles.xml"),
        ["workbook (#1088)"] = new("xl/workbook.xml"),
        ["extended properties (#1103)"] = new("docProps/app.xml", ReadAtOpen: true),
        ["table"] = new("xl/tables/"),
        ["pivot table"] = new("xl/pivotTables/"),
        ["pivot cache definition"] = new("pivotCache/pivotCacheDefinition"),
        ["pivot cache records"] = new("pivotCache/pivotCacheRecords"),
        ["persons"] = new("xl/persons/"),
        ["threaded comments"] = new("xl/threadedComments/"),
        ["metadata"] = new("xl/metadata"),
        ["theme"] = new("xl/theme/"),
        ["VML drawing"] = new("xl/drawings/vmlDrawing"),
    };

    public static IEnumerable<string> SiteNames() => Sites.Keys;

    public static IEnumerable<(string Site, OpenPath Path)> SitesOnEveryOpenPath() =>
        from site in Sites.Keys
        from path in Enum.GetValues<OpenPath>()
        select (site, path);

    [Test]
    [MethodDataSource(nameof(SitesOnEveryOpenPath))]
    public async Task A_part_nested_past_the_limit_is_refused_by_name(string site, OpenPath path)
    {
        var package = DeepPackage(site, depth: 200, out var partName, malformedUri: path == OpenPath.MalformedUri);

        var (atOpen, atFirstUse) = OpenAndUse(package, path);

        var readAtOpen = Sites[site].ReadAtOpen || path is not (OpenPath.Deferred or OpenPath.File);
        var thrown = readAtOpen ? atOpen : atFirstUse;
        await Assert.That(atOpen is not null).IsEqualTo(readAtOpen);
        await Assert.That(thrown).IsTypeOf<PartStructureException>();
        await Assert.That(thrown!.Message).Contains($"'{partName}'");
    }

    [Test]
    public async Task The_refusal_names_the_part_and_the_limit()
    {
        var package = DeepPackage("styles (#1087)", depth: Limit + 1, out _);

        var (_, atFirstUse) = OpenAndUse(package, OpenPath.Deferred);

        await Assert.That(atFirstUse?.Message)
            .IsEqualTo("The part '/xl/styles.xml' nests elements more than 128 levels deep.");
    }

    [Test]
    [MethodDataSource(nameof(SiteNames))]
    public async Task A_part_nested_to_the_limit_loads_and_saves_on_a_small_stack(string site)
    {
        var package = DeepPackage(site, depth: Limit, out _);

        var sheets = OnSmallStack(() => LoadSaveAndReload(package));

        await Assert.That(sheets).IsEqualTo(2);
    }

    [Test]
    [MethodDataSource(nameof(SiteNames))]
    public async Task A_part_nested_one_level_past_the_limit_is_refused(string site)
    {
        var package = DeepPackage(site, depth: Limit + 1, out var partName);

        var (atOpen, atFirstUse) = OpenAndUse(package, OpenPath.Eager);

        await Assert.That(atFirstUse).IsNull();
        await Assert.That(atOpen).IsTypeOf<PartStructureException>();
        await Assert.That(atOpen!.Message).Contains($"'{partName}'");
    }

    [Test]
    public async Task A_part_nested_past_the_limit_is_refused_from_a_stream_that_cannot_seek()
    {
        var atLimit = DeepPackage("styles (#1087)", Limit, out _);
        var pastLimit = DeepPackage("styles (#1087)", Limit + 1, out _);

        using var loaded = new XLWorkbook(new ForwardOnlyStream(atLimit));

        await Assert.That(loaded.Worksheets.Count).IsEqualTo(2);
        await Assert.That(() => new XLWorkbook(new ForwardOnlyStream(pastLimit))).Throws<PartStructureException>();
    }

    /// <summary>
    /// The check does not read a part shorter than the shortest that can nest past the limit. That
    /// length is safe only while no shorter part does.
    /// </summary>
    [Test]
    public async Task No_part_nested_past_the_limit_is_shorter_than_the_check_takes_it_to_be()
    {
        var shortest = Encoding.UTF8.GetBytes(string.Concat(Enumerable.Repeat("<a>", Limit + 1)));

        await Assert.That(shortest.Length).IsEqualTo(PartDepthGuard.ShortestDeepPart);
        await Assert.That(() => PartDepthGuard.Check(new MemoryStream(shortest), "/part.xml"))
            .Throws<PartStructureException>();
    }

    /// <summary>
    /// A level that is never closed takes three bytes, not the seven of one with an end tag. A
    /// recursive reader goes down every level before it finds that the part ends early, so a part
    /// of a few hundred bytes takes it past the limit.
    /// </summary>
    [Test]
    [MethodDataSource(nameof(ShortSitesOnEveryOpenPath))]
    public async Task A_short_part_that_closes_no_element_is_refused_past_the_limit(string site, OpenPath path)
    {
        var package = OnPath(path, WithUnclosedLevels(Base.Value, Sites[site].Entry, Limit + 1, out var partName));

        var (atOpen, atFirstUse) = OpenAndUse(package, path);

        var thrown = atOpen ?? atFirstUse;
        await Assert.That(thrown).IsTypeOf<PartStructureException>();
        await Assert.That(thrown!.Message).Contains($"'{partName}'");
    }

    public static IEnumerable<(string Site, OpenPath Path)> ShortSitesOnEveryOpenPath() =>
        from site in new[] { "styles (#1087)", "comments (#1080)", "extended properties (#1103)" }
        from path in Enum.GetValues<OpenPath>()
        select (site, path);

    [Test]
    public async Task A_short_part_that_closes_no_element_is_refused_in_a_Strict_workbook()
    {
        using var fixture = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(StrictWorkbook));
        using var strict = new MemoryStream();
        fixture.CopyTo(strict);
        var package = WithUnclosedLevels(strict.ToArray(), "xl/styles.xml", Limit + 1, out _);

        var (atOpen, atFirstUse) = OpenAndUse(package, OpenPath.Deferred);

        await Assert.That(atOpen ?? atFirstUse).IsTypeOf<PartStructureException>();
        await Assert.That((atOpen ?? atFirstUse)!.Message).Contains("'/xl/styles.xml'");
    }

    private const string StrictWorkbook = @"TryToLoad\LO\xlsx\universal-content-strict.xlsx";

    [Test]
    public async Task A_short_part_that_closes_no_element_is_refused_by_the_save_that_first_reads_it()
    {
        var package = WithUnclosedLevels(Base.Value, CalculationChain.Entry, Limit + 1, out var partName);
        using var wb = new XLWorkbook(new MemoryStream(package));
        wb.Worksheet("Pivot").Delete();

        await Assert.That(() => wb.SaveAs(new MemoryStream()))
            .Throws<PartStructureException>().WithMessageContaining($"'{partName}'");
    }

    /// <summary>
    /// At the limit the part goes to its reader, which fails it for ending early. It gets there
    /// on a small stack.
    /// </summary>
    [Test]
    public async Task A_part_that_closes_no_element_at_the_limit_is_left_to_its_reader_on_a_small_stack()
    {
        var package = WithUnclosedLevels(Base.Value, "xl/styles.xml", Limit, out _);

        var (atOpen, atFirstUse) = OnSmallStack(() => OpenAndUse(package, OpenPath.Deferred));

        await Assert.That(atOpen).IsNull();
        await Assert.That(atFirstUse).IsNotNull();
        await Assert.That(atFirstUse).IsNotTypeOf<PartStructureException>();
    }

    /// <summary>
    /// The package with a part cut down to the start tag of its root and elements that open after
    /// it and never close, as many as put the innermost <paramref name="depth"/> levels down. The
    /// part is shorter than any that closes that many levels.
    /// </summary>
    private static byte[] WithUnclosedLevels(byte[] package, string entryPrefix, int depth, out string partName) =>
        Rewrite(package, entryPrefix, out partName, encoding: null, xml =>
        {
            var root = Regex.Match(xml, @"<\w[^>]*>").Value;
            var part = root + string.Concat(Enumerable.Repeat("<a>", depth - 1));
            if (part.Length >= (7 * Limit) + 4)
                throw new InvalidOperationException($"The part is {part.Length} bytes long, which is not short.");

            return part;
        });

    /// <summary>
    /// Markup that holds an end tag, or the close of an empty element, where a reader takes it for
    /// content: a check that counted tags as text would lose count here.
    /// </summary>
    [Test]
    [Arguments("comment")]
    [Arguments("cdata")]
    [Arguments("processing instruction")]
    [Arguments("attribute")]
    public async Task An_end_tag_inside_other_markup_does_not_end_an_element(string hiddenIn)
    {
        var atLimit = DeepPackage("styles (#1087)", Limit, out _, hiddenIn);
        var pastLimit = DeepPackage("styles (#1087)", Limit + 1, out _, hiddenIn);

        await Assert.That(LoadSaveAndReload(atLimit)).IsEqualTo(2);
        await Assert.That(OpenAndUse(pastLimit, OpenPath.Eager).AtOpen).IsTypeOf<PartStructureException>();
    }

    [Test]
    [Arguments("utf-8", false)]
    [Arguments("utf-8", true)]
    [Arguments("utf-16", true)]
    [Arguments("utf-16BE", true)]
    [Arguments("utf-32", true)]
    public async Task A_part_is_counted_in_the_encoding_it_is_written_in(string encodingName, bool byteOrderMark)
    {
        Encoding encoding = encodingName switch
        {
            "utf-8" => new UTF8Encoding(byteOrderMark),
            "utf-16" => new UnicodeEncoding(bigEndian: false, byteOrderMark),
            "utf-16BE" => new UnicodeEncoding(bigEndian: true, byteOrderMark),
            _ => new UTF32Encoding(bigEndian: false, byteOrderMark),
        };
        var atLimit = DeepPackage("styles (#1087)", Limit, out _, encoding: encoding);
        var pastLimit = DeepPackage("styles (#1087)", Limit + 1, out _, encoding: encoding);

        await Assert.That(LoadSaveAndReload(atLimit)).IsEqualTo(2);
        await Assert.That(OpenAndUse(pastLimit, OpenPath.Eager).AtOpen).IsTypeOf<PartStructureException>();
    }

    /// <summary>
    /// The cells are read by a reader that does not recurse, so the limit does not apply inside
    /// them, and the load does not pay to count them. An element nested deep inside a cell loaded
    /// before the limit, and still does, whichever way the package is opened.
    /// </summary>
    [Test]
    [MethodDataSource(nameof(OpenPaths))]
    public async Task An_element_nested_deep_inside_a_cell_still_loads(OpenPath path)
    {
        var package = OnPath(path, WithSheet1(Base.Value, DeepInsideACell));

        using var file = new TemporaryFile();
        using var wb = Open(package, path, file.Path);
        using var saved = new MemoryStream();
        wb.SaveAs(saved);
        using var reloaded = new XLWorkbook(saved);

        await Assert.That(wb.Worksheet("Sheet1").Cell("A100").GetDouble()).IsEqualTo(5);
        await Assert.That(reloaded.Worksheet("Sheet1").Cell("A100").GetDouble()).IsEqualTo(5);
    }

    /// <summary>
    /// A worksheet whose cells cannot be cut out of it, here for a comment ahead of them, is read
    /// whole by the SDK's reader. So it is checked whole, cells included, on every open path.
    /// </summary>
    [Test]
    [MethodDataSource(nameof(DeepPlacesOnEveryOpenPath))]
    public async Task A_worksheet_read_whole_is_checked_whole(bool insideACell, OpenPath path)
    {
        var unsplit = WithSheet1(Base.Value,
            xml => xml.Replace("<x:sheetData", "<!-- ahead of the cells --><x:sheetData", StringComparison.Ordinal));
        var package = OnPath(path, WithSheet1(unsplit, insideACell
            ? DeepInsideACell
            : xml => InsertNest(xml, xml.LastIndexOf("</", StringComparison.Ordinal), "x:deep", 200)));

        var (atOpen, atFirstUse) = OpenAndUse(package, path);

        var thrown = atOpen ?? atFirstUse;
        await Assert.That(thrown).IsTypeOf<PartStructureException>();
        await Assert.That(thrown!.Message).Contains($"'/{Sheet1}'");
    }

    /// <summary>
    /// No reader opens an entry that no part relates to, so the check does not either: it would
    /// inflate whatever the entry holds.
    /// </summary>
    [Test]
    [MethodDataSource(nameof(OpenPaths))]
    public async Task An_entry_no_part_relates_to_is_not_read(OpenPath path)
    {
        var stream = new MemoryStream();
        stream.Write(Base.Value);
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true))
        using (var writer = new StreamWriter(archive.CreateEntry("xl/unrelated.xml").Open()))
            writer.Write(Nest("deep", 200));

        var (atOpen, atFirstUse) = OpenAndUse(OnPath(path, stream.ToArray()), path);

        await Assert.That(atOpen).IsNull();
        await Assert.That(atFirstUse).IsNull();
    }

    /// <summary>
    /// An open the SDK owns checks every part it relates to, and the load never reads some of
    /// them. One of those that cannot be inflated does not fail the open: it did not before.
    /// </summary>
    [Test]
    public async Task A_part_that_is_never_read_and_cannot_be_inflated_does_not_fail_the_open()
    {
        const string entryName = "customXml/item1.xml";
        var stream = new MemoryStream();
        stream.Write(Base.Value);
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true))
        using (var entry = archive.CreateEntry(entryName, CompressionLevel.NoCompression).Open())
            entry.Write(Enumerable.Repeat((byte)0xFF, 2 * PartDepthGuard.ShortestDeepPart).ToArray());

        var package = WithMalformedUri(Rewrite(stream.ToArray(), "xl/_rels/workbook.xml.rels", out _, encoding: null,
            xml => xml.Replace("</Relationships>",
                "<Relationship Id=\"rIdCustom\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml\" " +
                "Target=\"../customXml/item1.xml\"/></Relationships>", StringComparison.Ordinal)));
        DeclareDeflated(package, entryName);

        var (atOpen, atFirstUse) = OpenAndUse(package, OpenPath.MalformedUri);

        await Assert.That(atOpen).IsNull();
        await Assert.That(atFirstUse).IsNull();
    }

    /// <summary>
    /// Marks an entry that is stored as it is as deflated, in its local header and in the central
    /// directory. Its bytes are then no deflate stream, and reading it fails.
    /// </summary>
    private static void DeclareDeflated(byte[] package, string entryName)
    {
        const int nameInLocalHeader = 30, methodInLocalHeader = 8;
        const int nameInCentralHeader = 46, methodInCentralHeader = 10;
        const byte deflate = 8;

        var name = Encoding.ASCII.GetBytes(entryName);
        var local = package.AsSpan().IndexOf(name) - nameInLocalHeader;
        var central = package.AsSpan().LastIndexOf(name) - nameInCentralHeader;
        package[local + methodInLocalHeader] = deflate;
        package[central + methodInCentralHeader] = deflate;
    }

    /// <summary>
    /// A reader takes a part without the check only when the check of a whole document leaves that
    /// part out too. One definition serves both, so a reader of another part cannot skip the check.
    /// </summary>
    [Test]
    public async Task Only_a_part_that_no_open_checks_is_opened_unchecked()
    {
        using var document = SpreadsheetDocument.Open(new MemoryStream(Base.Value), false);
        var workbookPart = document.WorkbookPart!;

        using (var sheet = PartDepthGuard.OpenUnchecked(workbookPart.WorksheetParts.First()))
            await Assert.That(sheet.CanRead).IsTrue();

        await Assert.That(() => PartDepthGuard.OpenUnchecked(workbookPart.WorkbookStylesPart!))
            .Throws<ArgumentException>();
    }

    /// <summary>
    /// The SDK turns a template file into a workbook by copying its workbook part, under a name of
    /// its own (<c>/xl/workbook2.xml</c>). The copy is checked like any other part.
    /// </summary>
    [Test]
    public async Task A_template_file_has_its_parts_checked()
    {
        var atLimit = AsTemplateFile(DeepPackage("workbook (#1088)", Limit, out _));
        var pastLimit = AsTemplateFile(DeepPackage("workbook (#1088)", Limit + 1, out _));
        using var file = new TemporaryFile(
            Path.ChangeExtension(Path.Combine(Path.GetTempPath(), Path.GetRandomFileName()), "xltx"));

        File.WriteAllBytes(file.Path, atLimit);
        using (var wb = XLWorkbook.OpenFromTemplate(file.Path))
            await Assert.That(wb.Worksheets.Count).IsEqualTo(2);

        File.WriteAllBytes(file.Path, pastLimit);
        await Assert.That(() => XLWorkbook.OpenFromTemplate(file.Path))
            .Throws<PartStructureException>().WithMessageContaining("'/xl/workbook");
    }

    /// <summary>
    /// A Strict template is converted to Transitional before it is cloned, which reads every part
    /// through the SDK, so its parts are checked first (#1117).
    /// </summary>
    [Test]
    public async Task A_strict_template_has_its_parts_checked()
    {
        using var strict = new MemoryStream();
        using (var resource = TestHelper.GetStreamFromResource(
                   TestHelper.GetResourcePath(@"TryToLoad\LO\xlsx\universal-content-strict.xlsx")))
            resource.CopyTo(strict);

        var deep = Rewrite(strict.ToArray(), "xl/styles.xml", out var partName, encoding: null,
            xml => InsertNest(xml, xml.LastIndexOf("</", StringComparison.Ordinal), "deep", Limit + 1));
        using var file = new TemporaryFile();
        File.WriteAllBytes(file.Path, deep);

        await Assert.That(() => XLWorkbook.OpenFromTemplate(file.Path))
            .Throws<PartStructureException>().WithMessageContaining(partName);
    }

    private static byte[] AsTemplateFile(byte[] package) =>
        Rewrite(package, "[Content_Types].xml", out _, encoding: null,
            xml => xml.Replace("spreadsheetml.sheet.main+xml", "spreadsheetml.template.main+xml", StringComparison.Ordinal));

    public static IEnumerable<OpenPath> OpenPaths() => Enum.GetValues<OpenPath>();

    public static IEnumerable<(bool InsideACell, OpenPath Path)> DeepPlacesOnEveryOpenPath() =>
        from insideACell in new[] { false, true }
        from path in Enum.GetValues<OpenPath>()
        select (insideACell, path);

    private static string DeepInsideACell(string sheet) => sheet.Replace("</x:sheetData>",
        $"<x:row r=\"100\"><x:c r=\"A100\"><x:v>5</x:v>{Nest("x:deep", 200)}</x:c></x:row></x:sheetData>",
        StringComparison.Ordinal);

    /// <summary>The package as <paramref name="path"/> needs it: with a target that is no URI, or as it is.</summary>
    private static byte[] OnPath(OpenPath path, byte[] package) =>
        path == OpenPath.MalformedUri ? WithMalformedUri(package) : package;

    [Test]
    public async Task An_inline_string_nested_past_the_limit_of_a_part_is_refused_by_the_name_of_its_cell()
    {
        var package = WithSheet1(Base.Value, xml => xml.Replace("</x:sheetData>",
            $"<x:row r=\"100\"><x:c r=\"A100\" t=\"inlineStr\"><x:is><x:t>a{Nest("x:b", 200)}</x:t></x:is></x:c></x:row></x:sheetData>",
            StringComparison.Ordinal));

        using var wb = new XLWorkbook(new MemoryStream(package));

        await Assert.That(() => wb.Worksheet("Sheet1").Cell("A100").Value)
            .Throws<PartStructureException>().WithMessageContaining("A100");
    }

    [Test]
    public async Task A_worksheet_too_large_to_buffer_is_refused_for_markup_nested_past_the_limit_after_its_cells()
    {
        var filler = new string('x', 1_000);
        var rows = new StringBuilder();
        for (var row = 100; rows.Length <= WorksheetPartBuffer.MaxBufferedLength; row++)
            rows.Append($"<x:row r=\"{row}\"><x:c r=\"A{row}\" t=\"str\"><x:v>{filler}</x:v></x:c></x:row>");

        var large = WithSheet1(Base.Value,
            xml => xml.Replace("</x:sheetData>", rows + "</x:sheetData>", StringComparison.Ordinal));
        var package = WithSheet1(large, xml => InsertNest(xml, xml.LastIndexOf("</", StringComparison.Ordinal),
            "x:deep", Limit + 1));

        var (atOpen, _) = OpenAndUse(package, OpenPath.Eager);

        await Assert.That(atOpen).IsTypeOf<PartStructureException>();
        await Assert.That(atOpen!.Message).Contains($"'/{Sheet1}'");
    }

    /// <summary>
    /// A load does not read the calculation chain. A save that removes a sheet's entries from it
    /// does, through the SDK.
    /// </summary>
    [Test]
    public async Task A_part_first_read_by_a_save_is_refused_by_the_save()
    {
        var package = DeepPackage("calculation chain", depth: 200, out var partName);
        using var wb = new XLWorkbook(new MemoryStream(package));
        wb.Worksheet("Pivot").Delete();

        await Assert.That(() => wb.SaveAs(new MemoryStream()))
            .Throws<PartStructureException>().WithMessageContaining($"'{partName}'");
    }

    private static readonly Site CalculationChain = new("xl/calcChain.xml");

    private static readonly Lazy<byte[]> Base = new(() =>
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        ws.Cell("A1").Value = "Key";
        ws.Cell("B1").Value = "Value";
        ws.Cell("A2").Value = "a";
        ws.Cell("B2").Value = 1;
        ws.Cell("A3").Value = "b";
        ws.Cell("B3").Value = 2;
        var table = ws.Range("A1:B3").CreateTable("Table1");
        ws.Cell("D1").CreateComment().AddText("Note");
        ws.Cell("D4").CreateThreadedComment(wb.Persons.Add("Reviewer"), "Thread");
        ws.Cell("F1").SetDynamicFormulaA1("SEQUENCE(2)");
        ws.Cell("G1").FormulaA1 = "B2+B3";
        ws.Range("B2:B3").AddConditionalFormat().WhenGreaterThan(0).Fill.SetBackgroundColor(XLColor.Red);
        ws.Range("B2:B3").CreateDataValidation().WholeNumber.Between(0, 10);
        ws.AddPicture(new MemoryStream(Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==")));
        ws.Shapes.AddTextBox("box", ws.Cell("E5"));
        ws.Charts.Add(XLChartType.ColumnClustered).Series.Add("s", "Sheet1!$B$2:$B$3");

        var pivot = wb.AddWorksheet("Pivot").PivotTables.Add("Pivot1", wb.Worksheet("Pivot").Cell("A1"), table);
        pivot.RowLabels.Add("Key");
        pivot.Values.Add("Value");

        using var saved = new MemoryStream();
        wb.SaveAs(saved);
        return saved.ToArray();
    });

    /// <summary>
    /// The base workbook, with elements nested in the part of <paramref name="siteName"/> so that
    /// the deepest sits <paramref name="depth"/> levels down, counting the root as 1.
    /// </summary>
    private static byte[] DeepPackage(string siteName, int depth, out string partName, string hiddenIn = "",
        Encoding? encoding = null, bool malformedUri = false)
    {
        var site = Sites.GetValueOrDefault(siteName) ?? CalculationChain;
        var package = Rewrite(Base.Value, site.Entry, out partName, encoding, xml =>
        {
            var rootEnd = xml.LastIndexOf("</", StringComparison.Ordinal);
            var at = site.Anchor is null ? rootEnd : xml.IndexOf(site.Anchor, StringComparison.Ordinal);
            if (at < 0)
                throw new InvalidOperationException($"The part of '{siteName}' has no {site.Anchor}.");

            // In the namespace of the root, under whatever prefix the part gives it.
            var prefix = Regex.Match(xml[rootEnd..], @"^</(\w+:)?").Groups[1].Value;
            xml = xml[..at] + site.WrapOpen + site.WrapClose + xml[at..];
            return InsertNest(xml, at + site.WrapOpen.Length, prefix + "deep", depth, hiddenIn);
        });

        return malformedUri ? WithMalformedUri(package) : package;
    }

    /// <summary>
    /// Puts elements, one inside the other, at <paramref name="at"/>, as many as put the innermost
    /// <paramref name="depth"/> levels down.
    /// </summary>
    private static string InsertNest(string xml, int at, string name, int depth, string hiddenIn = "")
    {
        var marked = xml[..at] + "<marker/>" + xml[at..];
        using var reader = XmlReader.Create(new StringReader(marked));
        while (reader.Read() && reader.LocalName != "marker")
        {
        }

        return xml[..at] + Nest(name, depth - reader.Depth, hiddenIn) + xml[at..];
    }

    private static string Nest(string name, int levels, string hiddenIn = "")
    {
        var open = hiddenIn switch
        {
            "" => $"<{name}>",
            "comment" => $"<{name}><!-- </{name}> -->",
            "cdata" => $"<{name}><![CDATA[</{name}>]]>",
            "processing instruction" => $"<{name}><?p </{name}> ?>",
            "attribute" => $"<{name} a=\"/>\" b='>'>",
            _ => throw new ArgumentOutOfRangeException(nameof(hiddenIn)),
        };

        return string.Concat(Enumerable.Repeat(open, levels)) + string.Concat(Enumerable.Repeat($"</{name}>", levels));
    }

    private static byte[] WithSheet1(byte[] package, Func<string, string> rewrite) =>
        Rewrite(package, Sheet1, out _, encoding: null, rewrite);

    private static byte[] WithMalformedUri(byte[] package) =>
        Rewrite(package, "xl/worksheets/_rels/sheet1.xml.rels", out _, encoding: null, xml => xml.Replace(
            "</Relationships>",
            "<Relationship Id=\"rIdBad\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink\" " +
            "Target=\"http://[bad\" TargetMode=\"External\"/></Relationships>", StringComparison.Ordinal));

    /// <summary>
    /// Rewrites the first part whose entry name starts with <paramref name="entryPrefix"/>, in
    /// <paramref name="encoding"/> when one is given, and says how the package names the part.
    /// </summary>
    private static byte[] Rewrite(byte[] package, string entryPrefix, out string partName, Encoding? encoding,
        Func<string, string> rewrite)
    {
        var stream = new MemoryStream();
        stream.Write(package);
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true))
        {
            var entry = archive.Entries.FirstOrDefault(e =>
                            e.FullName.StartsWith(entryPrefix, StringComparison.OrdinalIgnoreCase))
                        ?? throw new InvalidOperationException(
                            $"No part under '{entryPrefix}' among {string.Join(", ", archive.Entries.Select(e => e.FullName))}.");
            partName = "/" + entry.FullName;

            string xml;
            using (var reader = new StreamReader(entry.Open()))
                xml = reader.ReadToEnd();

            xml = rewrite(xml);
            if (encoding is not null)
                xml = Regex.Replace(xml, @"^<\?xml[^>]*\?>", $"<?xml version=\"1.0\" encoding=\"{encoding.WebName}\"?>");

            using var content = entry.Open();
            content.SetLength(0);
            using var writer = new StreamWriter(content, encoding ?? new UTF8Encoding(false));
            writer.Write(xml);
        }

        return stream.ToArray();
    }

    /// <summary>
    /// Opens the package and asks the workbook for its sheets. Returns the exception the open
    /// threw, or the one the first use threw.
    /// </summary>
    private static (Exception? AtOpen, Exception? AtFirstUse) OpenAndUse(byte[] package, OpenPath path)
    {
        using var file = new TemporaryFile();
        XLWorkbook wb;
        try
        {
            wb = Open(package, path, file.Path);
        }
        catch (Exception e)
        {
            return (e, null);
        }

        using (wb)
        {
            try
            {
                _ = wb.Worksheets.Count;
                return (null, null);
            }
            catch (Exception e)
            {
                return (null, e);
            }
        }
    }

    private static XLWorkbook Open(byte[] package, OpenPath path, string file)
    {
        switch (path)
        {
            case OpenPath.Deferred:
            case OpenPath.MalformedUri:
                return new XLWorkbook(new MemoryStream(package));
            case OpenPath.Eager:
                return new XLWorkbook(new MemoryStream(package), new LoadOptions { EagerLoad = true });
            case OpenPath.File:
                File.WriteAllBytes(file, package);
                return new XLWorkbook(file);
            case OpenPath.Template:
                File.WriteAllBytes(file, package);
                return XLWorkbook.OpenFromTemplate(file);
            case OpenPath.Encrypted:
                var encrypted = new MemoryStream();
                WorkbookEncryption.Encrypt(encrypted, package, Password);
                encrypted.Position = 0;
                return new XLWorkbook(encrypted, new LoadOptions { Password = Password });
            default:
                throw new ArgumentOutOfRangeException(nameof(path));
        }
    }

    /// <summary>The number of sheets a save of the loaded package holds.</summary>
    private static int LoadSaveAndReload(byte[] package)
    {
        using var wb = new XLWorkbook(new MemoryStream(package));
        _ = wb.Worksheets.Count;
        using var saved = new MemoryStream();
        wb.SaveAs(saved);
        using var reloaded = new XLWorkbook(saved, new LoadOptions { EagerLoad = true });
        return reloaded.Worksheets.Count;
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
            // Read-only: nothing to flush.
        }
    }

    /// <summary>
    /// Runs <paramref name="load"/> on a thread with a 256 KB stack, a quarter of the default and
    /// the size a host such as IIS gives its threads.
    /// </summary>
    private static T OnSmallStack<T>(Func<T> load)
    {
        T result = default!;
        ExceptionDispatchInfo? failure = null;
        var thread = new Thread(() =>
        {
            try
            {
                result = load();
            }
            catch (Exception e)
            {
                failure = ExceptionDispatchInfo.Capture(e);
            }
        }, maxStackSize: 256 * 1024);
        thread.Start();
        thread.Join();
        failure?.Throw();
        return result;
    }
}
