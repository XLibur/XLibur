using System;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using TUnit.Assertions.Enums;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using XLibur.Excel;
using XLibur.Tests.Utils;

namespace XLibur.Tests.Excel.Timelines;

/// <summary>
/// Creating timelines, editing loaded ones, and the parts neither operation may touch.
/// </summary>
/// <remarks>
/// A created timeline needs six things or Excel offers to repair the file: the timeline definition,
/// the worksheet's <c>extLst</c> reference to it, the cache part, the workbook's <c>extLst</c>
/// registration of that cache, a <c>#N/A</c> defined name, and a drawing anchor. All six are
/// asserted here.
/// </remarks>
public class TimelineWriteTests
{
    private const string Fixture = @"TryToLoad\Timelines_Missing_21232.xlsx";

    // ── Creating ────────────────────────────────────────────────────────

    [Test]
    public async Task A_created_timeline_writes_all_six_pieces()
    {
        using var saved = new MemoryStream();
        using (var wb = Load())
        {
            var pivotTable = wb.Worksheet("Pivot").PivotTables.Single();
            wb.Worksheet("Data").Timelines.Add(pivotTable, "Date");
            wb.SaveAs(saved);
        }

        var entries = saved.PartNames();

        // 1 and 2: the timeline definition and the cache part. The fixture already owns
        // timeline1/timelineCache1, so the created pair must be new parts rather than additions to
        // the existing ones.
        await Assert.That(entries.Count(n => n.StartsWith("xl/timelines/", StringComparison.Ordinal))).IsEqualTo(2);
        await Assert.That(entries.Count(n => n.StartsWith("xl/timelineCaches/", StringComparison.Ordinal))).IsEqualTo(2);

        // 3: the worksheet's extLst reference, on the sheet the timeline is drawn on.
        await Assert.That(saved.ReadPart("xl/worksheets/sheet2.xml")).Contains("timelineRef");

        var workbookXml = saved.ReadPart("xl/workbook.xml");

        // 4: the workbook registration, and 5: the #N/A defined name.
        await Assert.That(workbookXml).Contains("{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}");
        await Assert.That(workbookXml).Contains("NativeTimeline_Date");
        await Assert.That(workbookXml).Contains("#N/A");

        // 6: the drawing anchor.
        await Assert.That(saved.ReadPart("xl/drawings/drawing2.xml")).Contains("timeslicer");

        // The extras from Task 2's review: assertions confirming the created cache's <state> carries
        // all six pieces the created cache writes, not just the ones already checked above. The
        // created cache part's real name is found from the entry list rather than assumed.
        var createdCachePart = entries
            .Where(n => n.StartsWith("xl/timelineCaches/", StringComparison.Ordinal))
            .OrderBy(n => n, StringComparer.Ordinal)
            .Last();
        var cacheXml = saved.ReadPart(createdCachePart);

        await Assert.That(cacheXml).Contains("minimalRefreshVersion=\"6\"");
        await Assert.That(cacheXml).Contains("lastRefreshVersion=\"6\"");
        await Assert.That(cacheXml).Contains("filterType=\"unknown\"");
        await Assert.That(cacheXml).Contains("startDate=\"1998-01-01");
        await Assert.That(cacheXml).Contains("endDate=\"2005-01-01");
    }

    [Test]
    public async Task A_created_timeline_reloads_with_what_it_was_given()
    {
        using var saved = new MemoryStream();
        using (var wb = Load())
        {
            var pivotTable = wb.Worksheet("Pivot").PivotTables.Single();
            var timeline = wb.Worksheet("Data").Timelines.Add(pivotTable, "Date");
            timeline.Caption = "Pick a period";
            timeline.Style = "TimeSlicerStyleLight2";
            timeline.Level = XLTimelineLevel.Quarters;
            wb.SaveAs(saved);
        }

        saved.Position = 0;
        using var reloaded = new XLWorkbook(saved);
        var reloadedTimeline = reloaded.Worksheet("Data").Timelines.Single();

        await Assert.That(reloadedTimeline.Caption).IsEqualTo("Pick a period");
        await Assert.That(reloadedTimeline.Style).IsEqualTo("TimeSlicerStyleLight2");
        await Assert.That(reloadedTimeline.Level).IsEqualTo(XLTimelineLevel.Quarters);
        await Assert.That(reloadedTimeline.SourceFieldName).IsEqualTo("Date");
        await Assert.That(reloadedTimeline.PivotTables.Single().Name).IsEqualTo("СводнаяТаблица2");
    }

    [Test]
    public async Task A_created_timeline_takes_its_bounds_from_the_fields_dates()
    {
        using var wb = Load();

        var pivotTable = wb.Worksheet("Pivot").PivotTables.Single();
        var timeline = wb.Worksheet("Data").Timelines.Add(pivotTable, "Date");

        // The field's dates run 1998-05-19 to 2004-02-06; Excel rounds outward to whole years.
        await Assert.That(timeline.BoundsStart).IsEqualTo(new DateTime(1998, 1, 1));
        await Assert.That(timeline.BoundsEnd).IsEqualTo(new DateTime(2005, 1, 1));
        await Assert.That(timeline.HasSelection).IsFalse();
    }

    /// <summary>
    /// Excel 16 saved this fixture with a pivot table over 2023-01-05 06:00, 2023-06-01 and
    /// 2023-12-31, so the cache's <c>maxDate</c> is 2024-01-01. A timeline Excel added over it has
    /// bounds 2023-01-01 06:00 to 2025-01-01.
    /// </summary>
    [Test]
    public async Task A_created_timeline_over_a_loaded_cache_gets_the_bounds_Excel_writes()
    {
        using var wb = TestHelper.LoadWorkbook(@"Other\PivotTableReferenceFiles\DateCacheValues\latest-on-dec31.xlsx");
        var ws = wb.Worksheet("Data");

        var timeline = ws.Timelines.Add(ws.PivotTables.Single(), "Date");

        await Assert.That(timeline.BoundsStart).IsEqualTo(new DateTime(2023, 1, 1, 6, 0, 0));
        await Assert.That(timeline.BoundsEnd).IsEqualTo(new DateTime(2025, 1, 1));

        using var saved = new MemoryStream();
        wb.SaveAs(saved);
        await Assert.That(saved.ReadPart("xl/timelineCaches/timelineCache.xml"))
            .Contains("startDate=\"2023-01-01T06:00:00\" endDate=\"2025-01-01T00:00:00\"");
    }

    /// <summary>
    /// Each row is what Excel 16 wrote for a timeline it added over a pivot table of these dates.
    /// </summary>
    [Test]
    [Arguments("2023-01-05|2023-12-31", "2023-01-01T00:00", "2025-01-01T00:00")]
    [Arguments("2023-12-31", "2023-01-01T00:00", "2025-01-01T00:00")]
    [Arguments("2023-01-05|2023-12-31T12:00", "2023-01-01T00:00", "2024-01-01T12:00")]
    [Arguments("2023-01-05|2023-12-30", "2023-01-01T00:00", "2024-01-01T00:00")]
    [Arguments("2023-06-15", "2023-01-01T00:00", "2024-01-01T00:00")]
    [Arguments("2023-01-05T06:00|2023-06-15T08:00", "2023-01-01T06:00", "2024-01-01T08:00")]
    [Arguments("1998-05-19|2004-02-06", "1998-01-01T00:00", "2005-01-01T00:00")]
    [Arguments("2023-12-31|2023-12-31T12:00", "2023-01-01T00:00", "2025-01-01T00:00")]
    [Arguments("2023-12-31T12:00|2023-12-31", "2023-01-01T00:00", "2024-01-01T12:00")]
    public async Task A_created_timeline_over_a_new_pivot_gets_the_bounds_Excel_writes(
        string dates, string expectedStart, string expectedEnd)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Data");
        ws.Cell("A1").Value = "Date";
        ws.Cell("B1").Value = "Amount";
        var values = dates.Split('|');
        for (var i = 0; i < values.Length; i++)
        {
            ws.Cell(i + 2, 1).Value = DateTime.Parse(values[i], CultureInfo.InvariantCulture);
            ws.Cell(i + 2, 2).Value = i + 1;
        }

        var pivotTable = ws.PivotTables.Add("pt", ws.Cell("E2"), ws.Range(1, 1, values.Length + 1, 2));
        pivotTable.RowLabels.Add("Date");

        var timeline = ws.Timelines.Add(pivotTable, "Date");

        await Assert.That(timeline.BoundsStart).IsEqualTo(DateTime.Parse(expectedStart, CultureInfo.InvariantCulture));
        await Assert.That(timeline.BoundsEnd).IsEqualTo(DateTime.Parse(expectedEnd, CultureInfo.InvariantCulture));
    }

    /// <summary>
    /// Each row is what Excel 16 wrote for a timeline it added over a pivot table of date cells at
    /// these serials (#1205). Bounds are plain OLE Automation dates, like the cache, so Excel's
    /// 1900-01-01 (serial 1) is written 1899-12-31. Every serial below 61 is in Excel's year 1900.
    /// </summary>
    [Test]
    [Arguments("1", "1899-12-31T00:00", "1901-01-01T00:00")]
    [Arguments("59", "1899-12-31T00:00", "1901-01-01T00:00")]
    [Arguments("60", "1899-12-31T00:00", "1901-01-01T00:00")]
    [Arguments("61", "1899-12-31T00:00", "1901-01-01T00:00")]
    [Arguments("0.5", "1899-12-31T12:00", "1901-01-01T12:00")]
    [Arguments("1.25", "1899-12-31T06:00", "1901-01-01T06:00")]
    [Arguments("20.75", "1899-12-31T18:00", "1901-01-01T18:00")]
    [Arguments("2|3", "1899-12-31T00:00", "1901-01-01T00:00")]
    [Arguments("65|153", "1899-12-31T00:00", "1901-01-01T00:00")]
    [Arguments("1|59", "1899-12-31T00:00", "1901-01-01T00:00")]
    [Arguments("1|60", "1899-12-31T00:00", "1901-01-01T00:00")]
    [Arguments("1|60.5", "1899-12-31T00:00", "1901-01-01T12:00")]
    [Arguments("1|61", "1899-12-31T00:00", "1901-01-01T00:00")]
    [Arguments("1|365", "1899-12-31T00:00", "1901-01-01T00:00")]
    [Arguments("1|366.5", "1899-12-31T00:00", "1901-01-01T12:00")]
    [Arguments("1|366", "1899-12-31T00:00", "1902-01-01T00:00")]
    [Arguments("366", "1899-12-31T00:00", "1902-01-01T00:00")]
    [Arguments("365|367", "1899-12-31T00:00", "1902-01-01T00:00")]
    [Arguments("367", "1901-01-01T00:00", "1902-01-01T00:00")]
    [Arguments("1|1.5", "1899-12-31T00:00", "1901-01-01T00:00")]
    [Arguments("60.5|60", "1899-12-31T00:00", "1901-01-01T12:00")]
    public async Task A_created_timeline_over_dates_in_1900_gets_the_bounds_Excel_writes(
        string serials, string expectedStart, string expectedEnd)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Data");
        ws.Cell("A1").Value = "Date";
        var values = serials.Split('|');
        for (var i = 0; i < values.Length; i++)
            ws.Cell(i + 2, 1).Value = XLCellValue.FromSerialDateTime(double.Parse(values[i], CultureInfo.InvariantCulture));

        var pivotTable = ws.PivotTables.Add("pt", ws.Cell("C2"), ws.Range(1, 1, values.Length + 1, 1));
        pivotTable.RowLabels.Add("Date");

        var timeline = ws.Timelines.Add(pivotTable, "Date");

        await Assert.That(timeline.BoundsStart).IsEqualTo(DateTime.Parse(expectedStart, CultureInfo.InvariantCulture));
        await Assert.That(timeline.BoundsEnd).IsEqualTo(DateTime.Parse(expectedEnd, CultureInfo.InvariantCulture));
    }

    /// <summary>
    /// The latest date 9998-12-31 has maxDate 9999-01-01, and no year follows 9999. Excel 16 refuses
    /// a timeline over dates in 9998 or 9999 at all, so this pins only that XLibur does not throw.
    /// </summary>
    [Test]
    public async Task A_timeline_whose_maxDate_falls_in_year_9999_ends_at_the_last_representable_date()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Data");
        ws.Cell("A1").Value = "Date";
        ws.Cell("A2").Value = new DateTime(9998, 12, 31);
        var pivotTable = ws.PivotTables.Add("pt", ws.Cell("C2"), ws.Range("A1:A2"));
        pivotTable.RowLabels.Add("Date");

        var timeline = ws.Timelines.Add(pivotTable, "Date");

        await Assert.That(timeline.BoundsStart).IsEqualTo(new DateTime(9998, 1, 1));
        await Assert.That(timeline.BoundsEnd).IsEqualTo(DateTime.MaxValue);
    }

    [Test]
    public async Task A_timeline_over_a_field_that_holds_no_dates_is_refused()
    {
        using var wb = Load();

        var pivotTable = wb.Worksheet("Pivot").PivotTables.Single();
        var timelines = wb.Worksheet("Data").Timelines;

        // A timeline over a text field is a repair prompt, not a degraded timeline.
        await Assert.That(() => timelines.Add(pivotTable, "Name")).Throws<ArgumentException>();
        await Assert.That(() => timelines.Add(pivotTable, "NoSuchField")).Throws<ArgumentException>();
    }

    // ── The lesson from PRD 5 defect 4 ──────────────────────────────────

    [Test]
    public async Task Adding_a_timeline_beside_an_existing_one_leaves_that_ones_part_untouched()
    {
        // The guard PRD 5's slicer tests were missing. Three byte-equality assertions passed
        // throughout a feature that did not work, because each covered only a sheet where nothing
        // had been added. This adds a timeline to the sheet that already has one.
        using var original = Resource();
        var before = original.PartBytes("xl/timelines/timeline1.xml");

        using var saved = new MemoryStream();
        using (var wb = Load())
        {
            var pivotTable = wb.Worksheet("Pivot").PivotTables.Single();
            wb.Worksheet("Pivot").Timelines.Add(pivotTable, "Date");
            wb.SaveAs(saved);
        }

        await Assert.That(saved.PartBytes("xl/timelines/timeline1.xml")).IsEquivalentTo(before, CollectionOrdering.Matching);
    }

    [Test]
    public async Task A_created_timeline_gets_a_part_of_its_own()
    {
        // Every timelines part Excel writes holds exactly one x15:timeline. Appending into the
        // sheet's existing part instead is what broke slicers: it opens a part Excel authored and
        // hands the SDK the job of serialising it again.
        using var saved = new MemoryStream();
        using (var wb = Load())
        {
            var pivotTable = wb.Worksheet("Pivot").PivotTables.Single();
            wb.Worksheet("Pivot").Timelines.Add(pivotTable, "Date");
            wb.SaveAs(saved);
        }

        var parts = saved.PartNames()
            .Where(n => n.StartsWith("xl/timelines/", StringComparison.Ordinal))
            .ToList();

        await Assert.That(parts.Count).IsEqualTo(2);

        foreach (var part in parts)
        {
            var xml = saved.ReadPart(part);
            await Assert.That(CountOccurrences(xml, "<x15:timeline ") + CountOccurrences(xml, "<timeline "))
                .IsEqualTo(1)
                .Because($"{part} must hold exactly one timeline.");
        }
    }

    // ── Editing a loaded timeline ───────────────────────────────────────

    [Test]
    public async Task Editing_a_loaded_timeline_keeps_everything_else_in_its_part()
    {
        using var saved = new MemoryStream();
        using (var wb = Load())
        {
            var timeline = wb.Worksheet("Pivot").Timelines.Single();
            timeline.Caption = "Pick a period";
            timeline.Level = XLTimelineLevel.Quarters;
            wb.SaveAs(saved);
        }

        var xml = saved.ReadPart("xl/timelines/timeline1.xml");

        await Assert.That(xml).Contains("caption=\"Pick a period\"");
        await Assert.That(xml).Contains("level=\"1\"");

        // Everything XLibur does not model survived, which is the whole point of patching rather
        // than regenerating. selectionLevel and scrollPosition are attributes no XLibur API produces.
        await Assert.That(xml).Contains("selectionLevel=\"2\"");
        await Assert.That(xml).Contains("scrollPosition=\"2004-06-07T00:00:00\"");
        await Assert.That(xml).Contains("mc:Ignorable");
    }

    [Test]
    public async Task A_caption_only_edit_leaves_the_drawing_untouched()
    {
        // The symmetric pin to TimelinePositionTests' position-only assertion: PatchTimeline only
        // reaches worksheetPart.DrawingsPart when AssignedFormat.HasFlag(Position), so an edit that
        // assigns nothing but the caption must never call TimelineAnchorXml.Move.
        //
        // This compares against an *untouched resave* rather than the pristine original, not the
        // original. PictureWriter.RemoveEmptyDrawingPart (pre-existing, unrelated to timelines —
        // confirmed by reproducing it off a Data!Z99 edit that never touches the Pivot sheet) reads
        // DrawingsPart.WorksheetDrawing for every sheet whose drawing part holds no picture, chart
        // or legacy shape, which attaches the SDK's DOM and makes it reserialise the part — same
        // self-closing-tag/namespace-placement churn on *every* save, caption edit or not. A pristine
        // original comparison would fail even with PatchTimeline never touching the drawing at all,
        // so the untouched baseline is what isolates what this save path itself contributes.
        using var baseline = new MemoryStream();
        using (var wb = Load())
            wb.SaveAs(baseline);
        var drawingBaseline = baseline.PartBytes("xl/drawings/drawing1.xml");

        using var saved = new MemoryStream();
        using (var wb = Load())
        {
            var timeline = wb.Worksheet("Pivot").Timelines.Single();
            timeline.Caption = "Pick a period";
            wb.SaveAs(saved);
        }

        await Assert.That(saved.PartBytes("xl/drawings/drawing1.xml")).IsEquivalentTo(drawingBaseline, CollectionOrdering.Matching);
    }

    [Test]
    public async Task A_timeline_nobody_touched_is_not_written_to()
    {
        // Loading a workbook and saving it after an unrelated edit must not open the timeline part.
        using var original = Resource();
        var before = original.PartBytes("xl/timelines/timeline1.xml");

        using var saved = new MemoryStream();
        using (var wb = Load())
        {
            wb.Worksheet("Data").Cell("Z99").Value = "unrelated";
            wb.SaveAs(saved);
        }

        await Assert.That(saved.PartBytes("xl/timelines/timeline1.xml")).IsEquivalentTo(before, CollectionOrdering.Matching);
    }

    // ── Schema ──────────────────────────────────────────────────────────

    [Test]
    public async Task A_package_with_a_created_timeline_is_schema_valid()
    {
        using var saved = new MemoryStream();
        using (var wb = Load())
        {
            var pivotTable = wb.Worksheet("Pivot").PivotTables.Single();
            wb.Worksheet("Data").Timelines.Add(pivotTable, "Date");
            wb.SaveAs(saved);
        }

        saved.Position = 0;
        using var doc = SpreadsheetDocument.Open(saved, false);
        var errors = new OpenXmlValidator(FileFormatVersions.Office2013)
            .Validate(doc)
            .Select(error => $"{error.Path?.XPath}: {error.Description}")
            .ToList();

        await Assert.That(errors).IsEmpty();
    }

    #region Helpers

    private static XLWorkbook Load() => TestHelper.LoadWorkbook(Fixture);

    private static MemoryStream Resource() => TestHelper.OpenResource(Fixture);

    private static int CountOccurrences(string haystack, string needle)
    {
        var count = 0;
        var index = 0;
        while ((index = haystack.IndexOf(needle, index, StringComparison.Ordinal)) >= 0)
        {
            count++;
            index += needle.Length;
        }

        return count;
    }

    #endregion
}
