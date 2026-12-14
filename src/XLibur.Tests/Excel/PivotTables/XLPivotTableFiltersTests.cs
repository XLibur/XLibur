using System;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using XLibur.Excel;
using CacheField = DocumentFormat.OpenXml.Spreadsheet.CacheField;
using Field = DocumentFormat.OpenXml.Spreadsheet.Field;
using Item = DocumentFormat.OpenXml.Spreadsheet.Item;
using PageField = DocumentFormat.OpenXml.Spreadsheet.PageField;
using PivotField = DocumentFormat.OpenXml.Spreadsheet.PivotField;

namespace XLibur.Tests.Excel.PivotTables;

public class XLPivotTableFiltersTests
{
    [Test]
    [Property("Description", "https://github.com/ClosedXML/ClosedXML/issues/2486")]
    public async Task AddSelectedValue_allows_value_not_present_in_data()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var data = ws.Cell("A1").InsertData(new object[]
        {
            ("Col1", "Col2"),
            ("A", false),
            ("B", false),
        });

        var pt = ws.PivotTables.Add("pt", ws.Cell("E1"), data!);
        pt.RowLabels.Add("Col1");
        var filter = pt.ReportFilters.Add("Col2");

        // true is not among the data values, but should still be allowed as a filter selection
        await Assert.That(() => filter.AddSelectedValue(true)).ThrowsNothing();
    }

    /// <summary>
    /// Saved by Excel. Each page field lists its items sorted, not in pivot cache order, and ends
    /// with a default item. The Name filter shows Pie, its third item (<c>pageField@item="2"</c>),
    /// which is the first shared item in the cache. The Date filter shows all.
    /// </summary>
    private const string PageFieldItemsFixture = @"Other\PivotTableReferenceFiles\PageFieldItems\input.xlsx";

    [Test]
    [Property("Description", "#1195: pageField@item is a position in the field's items, but XLibur wrote the shared item index, so Excel showed another value")]
    public async Task Selecting_a_cached_value_points_the_page_field_at_its_item()
    {
        using var saved = SaveFixtureAfter(pt => pt.ReportFilters.Get("Date").AddSelectedValue(new DateTime(2023, 3, 17)));

        await Assert.That(SavedPageField(saved, "Date"))
            .IsEqualTo("items=2023-03-15,2023-03-16,2023-03-17,default page=2023-03-17");
    }

    [Test]
    [Property("Description", "#1195: a value not in the cache was added after the default item, and the page field pointed at the default item, so Excel could not open the file")]
    public async Task Selecting_a_value_not_in_the_cache_adds_its_item_before_the_default_item()
    {
        using var saved = SaveFixtureAfter(pt => pt.ReportFilters.Get("Date").AddSelectedValue(new DateTime(2036, 11, 21)));

        await Assert.That(SavedPageField(saved, "Date"))
            .IsEqualTo("items=2023-03-15,2023-03-16,2023-03-17,2036-11-21,default page=2036-11-21");
    }

    [Test]
    [Property("Description", "#1195: switching a loaded single selection to several read pageField@item as a shared item index, so the wrong value stayed selected")]
    public async Task Adding_a_second_value_keeps_the_value_Excel_selected()
    {
        using var saved = SaveFixtureAfter(pt => pt.ReportFilters.Get("Name").AddSelectedValue("Zed"));

        await Assert.That(SavedPageField(saved, "Name"))
            .IsEqualTo("items=Bun(hidden),Cake(hidden),Pie,Zed,default page=");
    }

    [Test]
    [Property("Description", "#1206: SelectedValues ignored pageField@item, so Excel's single selection Pie read back as every item")]
    public async Task Selected_values_of_a_loaded_single_selection_is_the_item_it_points_at()
    {
        using var fixture = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(PageFieldItemsFixture));
        using var wb = new XLWorkbook(fixture);
        var name = wb.Worksheet("Data").PivotTables.Single().ReportFilters.Get("Name");

        await Assert.That(name.SelectedValues.Select(v => v.ToString())).IsEquivalentTo(["Pie"]);
    }

    [Test]
    [Property("Description", "#1206: pageField@item of another producer can point at an item without a value")]
    [Arguments(3u)]
    [Arguments(9u)]
    public async Task Selected_values_are_empty_when_the_single_selection_points_at_no_value(uint position)
    {
        using var fixture = new MemoryStream();
        using (var resource = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(PageFieldItemsFixture)))
            resource.CopyTo(fixture);

        using (var document = SpreadsheetDocument.Open(fixture, true))
        {
            // Position 3 is the default item, and position 9 is past the end of the items.
            var definition = document.WorkbookPart!.WorksheetParts.Single().PivotTableParts.Single().PivotTableDefinition!;
            definition.PageFields!.Elements<PageField>().Single(p => p.Field!.Value == 1).Item = position;
        }

        using var wb = new XLWorkbook(fixture);
        var name = wb.Worksheet("Data").PivotTables.Single().ReportFilters.Get("Name");

        await Assert.That(name.SelectedValues).IsEmpty();
    }

    [Test]
    [Property("Description", "#1206: a multi-select filter selects the items that are not hidden")]
    public async Task Selected_values_of_a_loaded_multi_select_are_the_items_not_hidden()
    {
        using var saved = SaveFixtureAfter(pt => pt.ReportFilters.Get("Name").AddSelectedValue("Cake"));
        using var wb = new XLWorkbook(saved);
        var name = wb.Worksheet("Data").PivotTables.Single().ReportFilters.Get("Name");

        await Assert.That(name.SelectedValues.Select(v => v.ToString())).IsEquivalentTo(["Cake", "Pie"]);
    }

    [Test]
    [Property("Description", "#1206: CopyTo took every visible item of a single selection, so the copy showed (All) instead of Pie")]
    public async Task Copy_of_a_pivot_table_keeps_the_single_selection_of_its_report_filter()
    {
        using var saved = SaveFixtureAfter(pt => pt.CopyTo(pt.Worksheet.Cell("A10")));

        await Assert.That(SavedPageField(saved, "Name", pivotTableName: "pt1"))
            .IsEqualTo("items=Pie,Cake,Bun,default page=Pie");
    }

    private static MemoryStream SaveFixtureAfter(Action<IXLPivotTable> change)
    {
        using var fixture = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(PageFieldItemsFixture));
        using var wb = new XLWorkbook(fixture);
        change(wb.Worksheet("Data").PivotTables.Single());
        var saved = new MemoryStream();
        wb.SaveAs(saved);
        saved.Position = 0;
        return saved;
    }

    /// <summary>
    /// The items of a page field as the saved file lists them, each by the value of its shared item,
    /// and the value the page field selects, as Excel resolves <c>pageField@item</c>: a position in
    /// the items.
    /// </summary>
    private static string SavedPageField(Stream package, string fieldName, string pivotTableName = "pt")
    {
        package.Position = 0;
        using var document = SpreadsheetDocument.Open(package, false);
        var cacheFields = document.WorkbookPart!.PivotTableCacheDefinitionParts.Single()
            .PivotCacheDefinition!.CacheFields!.Elements<CacheField>().ToList();
        var fieldIndex = cacheFields.FindIndex(f => f.Name == fieldName);
        var sharedItems = cacheFields[fieldIndex].SharedItems!.ChildElements
            .Select(e => e.GetAttribute("v", "").Value!)
            .Select(v => v.EndsWith("T00:00:00", StringComparison.Ordinal) ? v[..^9] : v)
            .ToList();

        var definition = document.WorkbookPart.WorksheetParts
            .SelectMany(part => part.PivotTableParts)
            .Select(part => part.PivotTableDefinition!)
            .Single(d => d.Name == pivotTableName);
        var items = definition.PivotFields!.Elements<PivotField>().ElementAt(fieldIndex).Items!.Elements<Item>()
            .Select(i => i.Index is { } x
                ? sharedItems[checked((int)x.Value)] + (i.Hidden?.Value == true ? "(hidden)" : "")
                : i.ItemType!.InnerText)
            .ToList();
        var pageField = definition.PageFields!.Elements<PageField>().Single(p => p.Field!.Value == fieldIndex);
        var page = pageField.Item is { } item ? items[checked((int)item.Value)] : "";
        return $"items={string.Join(",", items)} page={page}";
    }

    [Test]
    public async Task Adding_and_removing_filters_shifts_pivot_table_area()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var data = ws.Cell("A1").InsertData(new object[]
        {
            ("Name", "City", "Flavor", "Value"),
            ("Cake", "Tokyo", "Vanilla", 7),
        });

        var pt = ws.PivotTables.Add("pt", ws.Cell("E2"), data!);

        // No filter, the table is at the original cell
        await Assert.That(((XLPivotTable)pt).Area.ToString()).IsEqualTo("E2");

        pt.ReportFilters.Add("City");

        // First filter also adds divider row between filter and the table.
        await Assert.That(((XLPivotTable)pt).Area.ToString()).IsEqualTo("E4");

        pt.ReportFilters.Add("Flavor");

        // When second filter is added, there is no need to add second divider row.
        await Assert.That(((XLPivotTable)pt).Area.ToString()).IsEqualTo("E5");

        pt.ReportFilters.Remove("City");
        await Assert.That(((XLPivotTable)pt).Area.ToString()).IsEqualTo("E4");

        pt.ReportFilters.Remove("Flavor");
        await Assert.That(((XLPivotTable)pt).Area.ToString()).IsEqualTo("E2");
    }

    [Test]
    [Property("Description", "#551: Remove passed the filter's position in the report filters as a field index, so the field on the rows at that index lost its axis")]
    public async Task Removing_a_report_filter_takes_its_own_field_off_the_page_axis_not_a_field_on_the_rows()
    {
        using var saved = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var pt = CreatePivotTable(wb);
            pt.RowLabels.Add("Name");
            pt.ReportFilters.Add("Region");
            await Assert.That(Describe(pt)).IsEqualTo(new Layout(
                "axisRow:Name,-:-,axisPage:Region", Rows: "0", Columns: "", Pages: "2", "E3", RowPageCount: 1))
                .Because("the filter's position 0 must be a field on the rows, or this proves nothing");

            pt.ReportFilters.Remove("Region");

            await Assert.That(Describe(pt)).IsEqualTo(new Layout(
                "axisRow:Name,-:-,-:-", Rows: "0", Columns: "", Pages: "", "E1", RowPageCount: 0));
            wb.SaveAs(saved);
        }

        await Assert.That(SavedLayout(saved)).IsEqualTo(new Layout(
            "axisRow:Name,-:-,-:-", Rows: "0", Columns: "", Pages: "", "E1", RowPageCount: 0));
        await Assert.That(ReloadedLabels(saved)).IsEqualTo("rows=Name filters=");
    }

    [Test]
    [Property("Description", "#551: removing the second of two report filters took the first filter's field off the page axis and left its own")]
    public async Task Removing_the_second_of_two_report_filters_leaves_the_first_on_the_page_axis()
    {
        using var saved = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var pt = CreatePivotTable(wb);
            pt.RowLabels.Add("Name");
            pt.ReportFilters.Add("Month");
            pt.ReportFilters.Add("Region");
            await Assert.That(Describe(pt)).IsEqualTo(new Layout(
                "axisRow:Name,axisPage:Month,axisPage:Region", Rows: "0", Columns: "", Pages: "1,2", "E4", RowPageCount: 2))
                .Because("the second filter's position 1 must be the first filter's field, or this proves nothing");

            pt.ReportFilters.Remove("Region");

            await Assert.That(Describe(pt)).IsEqualTo(new Layout(
                "axisRow:Name,axisPage:Month,-:-", Rows: "0", Columns: "", Pages: "1", "E3", RowPageCount: 1));
            wb.SaveAs(saved);
        }

        await Assert.That(SavedLayout(saved)).IsEqualTo(new Layout(
            "axisRow:Name,axisPage:Month,-:-", Rows: "0", Columns: "", Pages: "1", "E3", RowPageCount: 1));
        await Assert.That(ReloadedLabels(saved)).IsEqualTo("rows=Name filters=Month");
    }

    [Test]
    [Property("Description", "#551: a report filter at a position equal to the index of a field on the columns took that field off the columns")]
    public async Task Removing_a_report_filter_leaves_the_field_on_the_columns_whose_index_is_the_filters_position()
    {
        using var saved = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var pt = CreatePivotTable(wb);
            pt.ColumnLabels.Add("Month");
            pt.ReportFilters.Add("Name");
            pt.ReportFilters.Add("Region");
            await Assert.That(Describe(pt)).IsEqualTo(new Layout(
                "axisPage:Name,axisCol:Month,axisPage:Region", Rows: "", Columns: "1", Pages: "0,2", "E4", RowPageCount: 2))
                .Because("the second filter's position 1 must be the field on the columns, or this proves nothing");

            pt.ReportFilters.Remove("Region");

            await Assert.That(Describe(pt)).IsEqualTo(new Layout(
                "axisPage:Name,axisCol:Month,-:-", Rows: "", Columns: "1", Pages: "0", "E3", RowPageCount: 1));

            pt.ReportFilters.Remove("Name");

            await Assert.That(Describe(pt)).IsEqualTo(new Layout(
                "-:-,axisCol:Month,-:-", Rows: "", Columns: "1", Pages: "", "E1", RowPageCount: 0))
                .Because("a filter whose position is its own field index is taken off, as before");
            wb.SaveAs(saved);
        }

        await Assert.That(SavedLayout(saved)).IsEqualTo(new Layout(
            "-:-,axisCol:Month,-:-", Rows: "", Columns: "1", Pages: "", "E1", RowPageCount: 0));
        await Assert.That(ReloadedLabels(saved)).IsEqualTo("rows= columns=Month filters=");
    }

    [Test]
    [Property("Description", "#556: GetSize used DivRem's quotient and remainder as the filter area's two dimensions, so any wrap other than 0 gave a size that was not the area")]
    // A wrap of 0 is no wrap: one column going down, or one row going across. Unchanged.
    [Arguments(XLFilterAreaOrder.DownThenOver, 0, 0, 0, 0)]
    [Arguments(XLFilterAreaOrder.DownThenOver, 1, 0, 1, 1)]
    [Arguments(XLFilterAreaOrder.DownThenOver, 3, 0, 1, 3)]
    [Arguments(XLFilterAreaOrder.OverThenDown, 0, 0, 0, 0)]
    [Arguments(XLFilterAreaOrder.OverThenDown, 1, 0, 1, 1)]
    [Arguments(XLFilterAreaOrder.OverThenDown, 3, 0, 3, 1)]
    // A wrap of 1 starts a new line for every filter.
    [Arguments(XLFilterAreaOrder.DownThenOver, 1, 1, 1, 1)]
    [Arguments(XLFilterAreaOrder.DownThenOver, 3, 1, 3, 1)]
    [Arguments(XLFilterAreaOrder.OverThenDown, 3, 1, 1, 3)]
    // A wrap the filters reach exactly, and a wrap they run past.
    [Arguments(XLFilterAreaOrder.DownThenOver, 2, 2, 1, 2)]
    [Arguments(XLFilterAreaOrder.DownThenOver, 3, 2, 2, 2)]
    [Arguments(XLFilterAreaOrder.DownThenOver, 5, 2, 3, 2)]
    [Arguments(XLFilterAreaOrder.OverThenDown, 2, 2, 2, 1)]
    [Arguments(XLFilterAreaOrder.OverThenDown, 3, 2, 2, 2)]
    [Arguments(XLFilterAreaOrder.OverThenDown, 5, 2, 2, 3)]
    // A wrap larger than the number of filters never wraps, so it matches a wrap of 0.
    [Arguments(XLFilterAreaOrder.DownThenOver, 2, 5, 1, 2)]
    [Arguments(XLFilterAreaOrder.OverThenDown, 2, 5, 2, 1)]
    // No filters take up no room, whatever the wrap.
    [Arguments(XLFilterAreaOrder.DownThenOver, 0, 2, 0, 0)]
    [Arguments(XLFilterAreaOrder.OverThenDown, 0, 2, 0, 0)]
    public async Task Filter_area_fills_each_line_up_to_the_page_wrap_then_starts_the_next(
        XLFilterAreaOrder order, int filterCount, int pageWrap, int expectedWidth, int expectedHeight)
    {
        using var wb = new XLWorkbook();
        var pt = CreateWithFilters(wb, order, pageWrap, filterCount);

        await Assert.That(Size(pt)).IsEqualTo($"{expectedWidth}x{expectedHeight}");
    }

    [Test]
    [Property("Description", "#556: two filters with a wrap of 2 sized the area 2 wide and 0 high, so the table never moved down and the file said the filter area had no rows")]
    public async Task Two_filters_with_a_page_wrap_of_two_stack_into_one_column_and_push_the_table_down()
    {
        using var saved = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var pt = CreateWithFilters(wb, XLFilterAreaOrder.DownThenOver, pageWrap: 2, filterCount: 2, rowLabel: "F5");

            await Assert.That(Size(pt)).IsEqualTo("1x2");

            // Two filter rows plus the divider row below them, so the table starts at row 4.
            await Assert.That(pt.Area.ToString()).IsEqualTo("H4");
            wb.SaveAs(saved);
        }

        await Assert.That(SavedFilterArea(saved))
            .IsEqualTo("ref=H4 rowPageCount=2 colPageCount=1 pageWrap=2");

        // rowPageCount and colPageCount are not read back, they are derived again from the
        // wrap, the order and the filter count, so a reload must reach the same size.
        await Assert.That(ReloadedFilterArea(saved)).IsEqualTo("ref=H4 size=1x2 pageWrap=2");
    }

    private static string Size(XLPivotTable pt)
    {
        var size = pt.Filters.GetSize();
        return $"{size.Width}x{size.Height}";
    }

    private static XLPivotTable CreateWithFilters(
        XLWorkbook wb, XLFilterAreaOrder order, int pageWrap, int filterCount, string? rowLabel = null)
    {
        var ws = wb.AddWorksheet("Data");
        var range = ws.Cell("A1").InsertData(new object[]
        {
            ("F1", "F2", "F3", "F4", "F5", "Value"),
            ("a", "b", "c", "d", "e", 1),
        });

        var pt = (XLPivotTable)ws.PivotTables.Add("pt", ws.Cell("H1"), range!);

        // Set before the filters are added, so that the layout is the one the wrap and the order
        // give on their own. Setting them afterwards reaches the same layout, by moving the area
        // (XLPivotTableFilterAreaTests).
        pt.FilterAreaOrder = order;
        pt.FilterFieldsPageWrap = pageWrap;

        if (rowLabel is not null)
            pt.RowLabels.Add(rowLabel);

        for (var i = 1; i <= filterCount; i++)
            pt.ReportFilters.Add($"F{i}");

        return pt;
    }

    private static string SavedFilterArea(Stream package)
    {
        package.Position = 0;
        using var document = SpreadsheetDocument.Open(package, false);
        var definition = document.WorkbookPart!.WorksheetParts
            .SelectMany(part => part.PivotTableParts)
            .Select(part => part.PivotTableDefinition!)
            .Single();
        var location = definition.Location!;
        return $"ref={location.Reference!.Value} " +
               $"rowPageCount={Attribute(location, "rowPageCount")} " +
               $"colPageCount={Attribute(location, "colPageCount")} " +
               $"pageWrap={Attribute(definition, "pageWrap")}";
    }

    /// <summary>
    /// The attribute as the file holds it, or the value Excel assumes when it is absent. Read by
    /// name so that the assertion is about the file, not about how the SDK names the attribute.
    /// </summary>
    private static string Attribute(OpenXmlElement element, string localName)
    {
        return element.GetAttributes().FirstOrDefault(a => a.LocalName == localName).Value ?? "0";
    }

    private static string ReloadedFilterArea(Stream package)
    {
        package.Position = 0;
        using var wb = new XLWorkbook(package);
        var pt = (XLPivotTable)wb.Worksheet("Data").PivotTables.Single();
        return $"ref={pt.Area} size={Size(pt)} pageWrap={pt.FilterFieldsPageWrap}";
    }

    private static XLPivotTable CreatePivotTable(XLWorkbook wb)
    {
        var ws = wb.AddWorksheet("Data");
        var range = ws.Cell("A1").InsertData(new object[]
        {
            ("Name", "Month", "Region"),
            ("Cake", "Jan", "North"),
            ("Pie", "Feb", "South"),
        });
        return (XLPivotTable)ws.PivotTables.Add("pt", ws.Cell("E1"), range!);
    }

    /// <summary>
    /// The layout of a pivot table. <paramref name="Fields"/> is the axis and the name of each pivot
    /// field, as the file writes them (<c>-</c> for none). The other lists are field indexes.
    /// </summary>
    private sealed record Layout(string Fields, string Rows, string Columns, string Pages, string Location, int RowPageCount);

    private static Layout Describe(XLPivotTable pt)
    {
        var fields = string.Join(",", pt.PivotFields.Select(f =>
        {
            var axis = f.Axis?.ToString() is { } a ? char.ToLowerInvariant(a[0]) + a[1..] : "-";
            return $"{axis}:{f.Name ?? "-"}";
        }));
        return new Layout(
            fields,
            string.Join(",", pt.RowAxis.Fields.Select(f => f.Value)),
            string.Join(",", pt.ColumnAxis.Fields.Select(f => f.Value)),
            string.Join(",", pt.Filters.Fields.Select(f => f.Field)),
            pt.Area.ToString(),
            pt.Filters.GetSize().Height);
    }

    private static Layout SavedLayout(Stream package)
    {
        package.Position = 0;
        using var document = SpreadsheetDocument.Open(package, false);
        var definition = document.WorkbookPart!.WorksheetParts
            .SelectMany(part => part.PivotTableParts)
            .Select(part => part.PivotTableDefinition!)
            .Single();
        var fields = string.Join(",", definition.PivotFields!.Elements<PivotField>()
            .Select(f => $"{f.Axis?.InnerText ?? "-"}:{f.Name?.Value ?? "-"}"));
        return new Layout(
            fields,
            string.Join(",", definition.RowFields?.Elements<Field>().Select(f => f.Index!.Value) ?? []),
            string.Join(",", definition.ColumnFields?.Elements<Field>().Select(f => f.Index!.Value) ?? []),
            string.Join(",", definition.PageFields?.Elements<PageField>().Select(f => f.Field!.Value) ?? []),
            definition.Location!.Reference!.Value!,
            (int)(definition.Location.RowPageCount?.Value ?? 0));
    }

    private static string ReloadedLabels(Stream package)
    {
        package.Position = 0;
        using var wb = new XLWorkbook(package);
        var pt = wb.Worksheet("Data").PivotTables.Single();
        var rows = $"rows={string.Join(",", pt.RowLabels.Select(f => f.SourceName))}";
        var columns = pt.ColumnLabels.Any() ? $" columns={string.Join(",", pt.ColumnLabels.Select(f => f.SourceName))}" : "";
        return $"{rows}{columns} filters={string.Join(",", pt.ReportFilters.Select(f => f.SourceName))}";
    }
}
