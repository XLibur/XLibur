using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using TUnit.Assertions.Enums;
using XLibur.Excel;

namespace XLibur.Tests.Excel.PivotTables;

/// <summary>
/// A pivot cache stores a date cell as a <c>d</c> item. Excel writes the serial as a plain OLE
/// Automation date, without the 1900 leap-year shift that cell dates use: serial 1 is
/// <c>1899-12-31</c>, serial 59 is <c>1900-02-27</c>, serial 60 (Excel's 1900-02-29) is
/// <c>1900-02-28</c> and serial 61 is <c>1900-03-01</c> (#1185). A time span uses the same rule,
/// see <see cref="XLPivotCacheTimeSpanTests"/>.
/// </summary>
public class XLPivotCacheDateTests
{
    private const string ExcelFixture = @"Other\PivotTableReferenceFiles\DateCacheValues\input.xlsx";

    [Test]
    public async Task Date_shared_items_and_records_are_written_as_Excel_writes_them()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Data");
        ws.Cell("A1").Value = "Date";
        ws.Cell("B1").Value = "Amount";
        double[] serials = [59, 60, 61, 60.5, 1, 45000];
        for (var i = 0; i < serials.Length; i++)
        {
            ws.Cell(i + 2, 1).Value = XLCellValue.FromSerialDateTime(serials[i]);
            ws.Cell(i + 2, 2).Value = (i + 1) * 10;
        }

        var pt = ws.PivotTables.Add("pt", ws.Cell("E2"), ws.Range("A1:B7"));
        pt.RowLabels.Add("Date");
        pt.Values.Add("Amount");

        using var ms = new MemoryStream();
        wb.SaveAs(ms);

        var saved = ReadCacheField(ms, "Date");
        DateTime[] expected =
        [
            new(1900, 2, 27, 0, 0, 0),
            new(1900, 2, 28, 0, 0, 0),
            new(1900, 3, 1, 0, 0, 0),
            new(1900, 2, 28, 12, 0, 0),
            new(1899, 12, 31, 0, 0, 0),
            new(2023, 3, 15, 0, 0, 0),
        ];

        await Assert.That(saved.SharedItems).IsEquivalentTo(expected, CollectionOrdering.Matching);
        await Assert.That(saved.Records).IsEquivalentTo(expected, CollectionOrdering.Matching);
        await Assert.That(saved.MinDate).IsEqualTo(new DateTime(1899, 12, 31, 0, 0, 0));
    }

    /// <summary>
    /// The fixture was saved by Excel from a pivot table over date cells at serials 59, 60, 61,
    /// 60.5, 1 and 45000. Refreshing the cache in XLibur rebuilds the field from the cells, and the
    /// items must match the ones Excel wrote.
    /// </summary>
    [Test]
    public async Task Refreshed_date_cache_field_matches_Excel()
    {
        using var fixture = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(ExcelFixture));
        var excel = ReadCacheField(fixture, "Date");

        fixture.Position = 0;
        using var wb = new XLWorkbook(fixture);
        await Assert.That(wb.Worksheet("Data").Cell("A3").Value.GetUnifiedNumber()).IsEqualTo(60);

        wb.PivotCaches.Single().Refresh();
        using var ms = new MemoryStream();
        wb.SaveAs(ms);
        var saved = ReadCacheField(ms, "Date");

        await Assert.That(saved.SharedItems).IsEquivalentTo(excel.SharedItems, CollectionOrdering.Matching);
        await Assert.That(saved.Records).IsEquivalentTo(excel.Records, CollectionOrdering.Matching);
        await Assert.That(saved.MinDate).IsEqualTo(excel.MinDate);
        await Assert.That(saved.MaxDate).IsEqualTo(excel.MaxDate);
    }

    /// <summary>
    /// Excel 16 writes <c>maxDate</c> as the day after the latest date when that date has no time
    /// of day, and as the latest value itself when it has one, but never past 9999-12-31.
    /// <c>minDate</c> is always the earliest value. The expected values were recorded from Excel
    /// over the same cells.
    /// </summary>
    [Test]
    [Arguments(new[] { 44931, 45005, 44960d }, "2023-01-05T00:00:00", "2023-03-21T00:00:00")]
    [Arguments(new[] { 44931.25, 45005.75, 44960.5 }, "2023-01-05T06:00:00", "2023-03-20T18:00:00")]
    [Arguments(new[] { 44931.25, 45005, 44960.75 }, "2023-01-05T06:00:00", "2023-03-21T00:00:00")]
    [Arguments(new[] { 44931, 44960, 45005.5 }, "2023-01-05T00:00:00", "2023-03-20T12:00:00")]
    [Arguments(new[] { 44931, 2958465, 44960d }, "2023-01-05T00:00:00", "9999-12-31T00:00:00")]
    [Arguments(new[] { 44931, 2958465.5, 44960d }, "2023-01-05T00:00:00", "9999-12-31T12:00:00")]
    public async Task Date_range_is_written_as_Excel_writes_it(double[] serials, string expectedMin, string expectedMax)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Data");
        ws.Cell("A1").Value = "Date";
        ws.Cell("B1").Value = "Amount";
        for (var i = 0; i < serials.Length; i++)
        {
            ws.Cell(i + 2, 1).Value = XLCellValue.FromSerialDateTime(serials[i]);
            ws.Cell(i + 2, 2).Value = i + 1;
        }

        var pt = ws.PivotTables.Add("pt", ws.Cell("E2"), ws.Range("A1:B4"));
        pt.RowLabels.Add("Date");
        pt.Values.Add("Amount");

        using var ms = new MemoryStream();
        wb.SaveAs(ms);
        var saved = ReadCacheField(ms, "Date");

        await Assert.That(saved.MinDate).IsEqualTo(DateTime.Parse(expectedMin, CultureInfo.InvariantCulture));
        await Assert.That(saved.MaxDate).IsEqualTo(DateTime.Parse(expectedMax, CultureInfo.InvariantCulture));
    }

    /// <summary>
    /// Loading a cache Excel wrote and saving it unchanged keeps the <c>maxDate</c> Excel wrote, both
    /// for a field with shared items and for one whose dates are only in the records.
    /// </summary>
    [Test]
    [Arguments("Date")]
    [Arguments("Modern")]
    public async Task Excel_max_date_survives_load_and_save(string fieldName)
    {
        using var fixture = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(ExcelFixture));
        var excel = ReadCacheField(fixture, fieldName);

        fixture.Position = 0;
        using var wb = new XLWorkbook(fixture);
        using var ms = new MemoryStream();
        wb.SaveAs(ms);
        var saved = ReadCacheField(ms, fieldName);

        await Assert.That(saved.MinDate).IsEqualTo(excel.MinDate);
        await Assert.That(saved.MaxDate).IsEqualTo(excel.MaxDate);
    }

    /// <summary>
    /// An older XLibur wrote the latest date itself as <c>maxDate</c>. The records still hold the
    /// latest date, so saving such a file writes the value Excel would. An out-of-range attribute
    /// must not stop the file from loading.
    /// </summary>
    [Test]
    [Arguments("2023-03-15T00:00:00")]
    [Arguments("0001-01-01T00:00:00")]
    public async Task Stale_max_date_is_corrected_from_the_records(string staleMaxDate)
    {
        using var fixture = new MemoryStream();
        using (var resource = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(ExcelFixture)))
            resource.CopyTo(fixture);

        using (var document = SpreadsheetDocument.Open(fixture, true))
        {
            var definition = document.WorkbookPart!.PivotTableCacheDefinitionParts.Single().PivotCacheDefinition!;
            var date = definition.CacheFields!.Elements<CacheField>().Single(f => f.Name == "Date");
            date.SharedItems!.MaxDate = DateTime.Parse(staleMaxDate, CultureInfo.InvariantCulture);
        }

        fixture.Position = 0;
        using var wb = new XLWorkbook(fixture);
        using var ms = new MemoryStream();
        wb.SaveAs(ms);
        var saved = ReadCacheField(ms, "Date");

        await Assert.That(saved.MaxDate).IsEqualTo(new DateTime(2023, 3, 16, 0, 0, 0));
    }

    [Test]
    public async Task Report_filter_selects_the_date_at_serial_60()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Data");
        ws.Cell("A1").Value = "Date";
        ws.Cell("B1").Value = "Amount";
        double[] serials = [59, 60, 61];
        for (var i = 0; i < serials.Length; i++)
        {
            ws.Cell(i + 2, 1).Value = XLCellValue.FromSerialDateTime(serials[i]);
            ws.Cell(i + 2, 2).Value = i + 1;
        }

        var pt = ws.PivotTables.Add("pt", ws.Cell("E3"), ws.Range("A1:B4"));
        pt.Values.Add("Amount");
        var filter = pt.ReportFilters.Add("Date");

        filter.AddSelectedValue(XLCellValue.FromSerialDateTime(60));

        var items = filter.SelectedValues.Select(v => v.GetUnifiedNumber()).ToList();
        await Assert.That(items).IsEquivalentTo([59.0, 60.0, 61.0], CollectionOrdering.Matching);

        using var ms = new MemoryStream();
        wb.SaveAs(ms);
        ms.Position = 0;
        using var document = SpreadsheetDocument.Open(ms, false);
        var pivotTablePart = document.WorkbookPart!.WorksheetParts.Single().PivotTableParts.Single();
        var pageField = pivotTablePart.PivotTableDefinition!.PageFields!.Elements<PageField>().Single();
        await Assert.That(pageField.Item?.Value).IsEqualTo(1u);
    }

    private static SavedCacheField ReadCacheField(Stream stream, string fieldName)
    {
        stream.Position = 0;
        using var document = SpreadsheetDocument.Open(stream, false);
        var definitionPart = document.WorkbookPart!.PivotTableCacheDefinitionParts.Single();
        var cacheFields = definitionPart.PivotCacheDefinition!.CacheFields!.Elements<CacheField>().ToList();
        var fieldIndex = cacheFields.FindIndex(f => f.Name == fieldName);
        var sharedItems = cacheFields[fieldIndex].SharedItems!;
        var sharedDates = sharedItems.Elements<DateTimeItem>().Select(d => d.Val!.Value).ToList();

        var records = new List<DateTime>();
        foreach (var record in definitionPart.PivotTableCacheRecordsPart!.PivotCacheRecords!.Elements<PivotCacheRecord>())
        {
            var item = record.ChildElements[fieldIndex];
            records.Add(item switch
            {
                DateTimeItem d => d.Val!.Value,
                FieldItem x => sharedDates[checked((int)x.Val!.Value)],
                _ => throw new InvalidOperationException($"Unexpected record item {item.LocalName}."),
            });
        }

        return new SavedCacheField(sharedDates, records, sharedItems.MinDate?.Value, sharedItems.MaxDate?.Value);
    }

    private sealed record SavedCacheField(List<DateTime> SharedItems, List<DateTime> Records, DateTime? MinDate, DateTime? MaxDate);
}
