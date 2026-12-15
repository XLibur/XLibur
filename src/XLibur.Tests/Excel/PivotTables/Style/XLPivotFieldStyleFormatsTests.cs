using System;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using XLibur.Excel;

namespace XLibur.Tests.Excel.PivotTables.Style;

internal class XLPivotFieldStyleFormatsTests
{
    [Test]
    public async Task Modify_pivot_field_label_style()
    {
        await TestHelper.CreateAndCompare(wb =>
        {
            var dataSheet = wb.AddWorksheet();
            var dataRange = dataSheet.Cell("A1").InsertData(new object[]
            {
                ("Name", "Month", "Price"),
                ("Cake", "Jan", 9),
                ("Pie", "Jan", 7),
                ("Cake", "Feb", 3),
            });

            var ptSheet = wb.AddWorksheet().SetTabActive();
            ptSheet.Column("A").Width = 15;
            var pt = dataRange!.CreatePivotTable(ptSheet.Cell("A1"), "pivot table");
            pt.RowLabels.Add("Name");
            var monthField = pt.RowLabels.Add("Month");
            pt.Values.Add("Price");

            // Modify style in two steps to ensure second modification doesn't override the first one
            monthField.StyleFormats.Label.Style
                .Fill.SetBackgroundColor(XLColor.LightGray)
                .Font.SetStrikethrough();
            monthField.StyleFormats.Label.Style.Font.SetBold();
        }, @"Other\PivotTable\Style\Modify_pivot_field_label_style.xlsx");
    }

    [Test]
    [Arguments(XLPivotLayout.Compact, "Set_pivot_field_header_style-compact.xlsx")]
    [Arguments(XLPivotLayout.Tabular, "Set_pivot_field_header_style-tabular.xlsx")]
    public async Task Set_pivot_field_header_style(XLPivotLayout layout, string testFile)
    {
        // Header in compact is only one cell, whereas tabular has an individual header for each field on the
        //  axis. Tested axis contains two fields to check that even when there is only one header,
        // it is used for all fields (i.e., the single header cell is colored, not a cell next to it).
        await TestHelper.CreateAndCompare(wb =>
        {
            var dataSheet = wb.AddWorksheet();
            var dataRange = dataSheet.Cell("A1").InsertData(new object[]
            {
                ("Name", "Flavor", "Month", "Price"),
                ("Cake", "Vanilla", "Jan", 9),
                ("Pie", "Peach", "Jan", 7),
                ("Cake", "Lemon", "Feb", 3),
            });

            var ptSheet = wb.AddWorksheet().SetTabActive();
            var pt = dataRange!.CreatePivotTable(ptSheet.Cell("A1"), "pivot table");
            pt.Layout = layout;
            pt.Values.Add("Price");
            pt.RowLabels.Add("Month");
            pt.ColumnLabels.Add("Name");
            var styledHeaderField = pt.ColumnLabels.Add("Flavor");

            // Set two styles in two steps to check that second one doesn't overwrite first one.
            styledHeaderField.StyleFormats.Header.Style.Fill.SetBackgroundColor(XLColor.Green);
            styledHeaderField.StyleFormats.Header.Style.Font.SetFontColor(XLColor.Red);
        }, $@"Other\PivotTable\Style\{testFile}");
    }

    [Test]
    public async Task Set_pivot_field_subtotals_style()
    {
        // In the test we set two subtotals, one for name and the other for month. The month one
        // is there to check the subtotal of a last field on a multi-field axis is displayed
        // correctly (it needs Outline:0 attribute to be displayed correctly in Excel).
        await TestHelper.CreateAndCompare(wb =>
        {
            var dataSheet = wb.AddWorksheet();
            var dataRange = dataSheet.Cell("A1").InsertData(new object[]
            {
                ("Name", "Month", "Price"),
                ("Cake", "Jan", 9),
                ("Pie", "Jan", 7),
                ("Cake", "Feb", 3),
            });

            var ptSheet = wb.AddWorksheet().SetTabActive();
            var pt = dataRange!.CreatePivotTable(ptSheet.Cell("A1"), "pivot table");
            pt.Values.Add("Price");
            var nameField = pt.RowLabels.Add("Name")
                .AddSubtotal(XLSubtotalFunction.Sum)
                .SetSubtotalsAtTop(false);
            var monthField = pt.RowLabels.Add("Month")
                .AddSubtotal(XLSubtotalFunction.Maximum)
                .AddSubtotal(XLSubtotalFunction.Minimum)
                .SetSubtotalsAtTop(false);

            // Set two styles in two steps to check that second one doesn't overwrite first one
            // and also that second access modifies the same pivot area.
            nameField.StyleFormats.Subtotal.Style.Font.SetFontColor(XLColor.GoldenBrown);
            nameField.StyleFormats.Subtotal.Style.Fill.SetBackgroundColor(XLColor.Yellow);

            monthField.StyleFormats.Subtotal.Style.Font.SetFontColor(XLColor.Green).Font.SetBold();
            monthField.StyleFormats.Subtotal.Style.Fill.SetBackgroundColor(XLColor.Red);
        }, @"Other\PivotTable\Style\Set_pivot_field_subtotals_style.xlsx");
    }

    [Test]
    public async Task Style_values_at_intersection_of_row_and_column()
    {
        // Style cells that belong to a row/column that represent a specific field.
        // The question for data cell is this: does the row/column of the cell
        // intersect a label that belongs to a specified field?
        // Therefore, some cells are not styled because they don't satisfy the
        // condition: grand columns, labels, rows that lie on name field row, but
        // not month field row.
        // You can switch layout to Table, and the demo styles will be overlapped.
        await TestHelper.CreateAndCompare(wb =>
        {
            var dataSheet = wb.AddWorksheet();
            var dataRange = dataSheet.Cell("A1").InsertData(new object[]
            {
                ("Name", "Flavor", "Month", "Price"),
                ("Cake", "Vanilla", "Jan", 9),
                ("Pie", "Peach", "Jan", 7),
                ("Cake", "Lemon", "Feb", 3),
            });

            var ptSheet = wb.AddWorksheet().SetTabActive();
            var pt = dataRange!.CreatePivotTable(ptSheet.Cell("A1"), "pivot table");
            var nameRowField = pt.RowLabels.Add("Name");
            var monthRowField = pt.RowLabels.Add("Month");
            var flavorColumnField = pt.ColumnLabels.Add("Flavor");
            pt.Values.Add("Price");

            // To demonstrate styling of data values in a row,
            // also display subtotals for name field.
            nameRowField.AddSubtotal(XLSubtotalFunction.Sum);
            nameRowField.SubtotalsAtTop = true;

            nameRowField.StyleFormats.DataValuesFormat
                .Style.Font.SetFontColor(XLColor.Red);
            monthRowField.StyleFormats.DataValuesFormat
                .AndWith(flavorColumnField)
                .Style.Fill.BackgroundColor = XLColor.LightBlue;
        }, @"Other\PivotTable\Style\Style_values_at_intersection_of_row_and_column.xlsx");
    }

    [Test]
    public async Task Style_data_cells_at_intersection_of_values_field_and_row_or_column_field()
    {
        // Style all data cells that display 'Max Price' value (i.e. value cells and grand totals)
        // and lie on a row that represents the 'flavor' field. 'lie on' means it intersects a row
        // that contains a field label.
        await TestHelper.CreateAndCompare(wb =>
        {
            var dataSheet = wb.AddWorksheet();
            var dataRange = dataSheet.Cell("A1").InsertData(new object[]
            {
                ("Name", "Flavor", "Price"),
                ("Cake", "Vanilla", 9),
                ("Pie", "Peach", 7),
                ("Cake", "Lemon", 3),
            });

            var ptSheet = wb.AddWorksheet().SetTabActive();
            var pt = dataRange!.CreatePivotTable(ptSheet.Cell("A1"), "pivot table");

            pt.RowLabels.Add("Name");
            pt.RowLabels.Add(XLConstants.PivotTable.ValuesSentinalLabel);
            var flavorField = pt.ColumnLabels.Add("Flavor");
            pt.Values.Add("Price");
            var maxPrice = pt.Values.Add("Price", "Max Price").SetSummaryFormula(XLPivotSummary.Maximum);

            flavorField.StyleFormats.DataValuesFormat
                .ForValueField(maxPrice)
                .Style.Fill.BackgroundColor = XLColor.LightBlue;
        }, @"Other\PivotTable\Style\Style_data_cells_at_intersection_of_values_field_and_row_or_column_field.xlsx");
    }

    [Test]
    public async Task Style_data_cells_at_intersection_of_value_field_and_axis_field_with_specific_values()
    {
        await TestHelper.CreateAndCompare(wb =>
        {
            var dataSheet = wb.AddWorksheet();
            var dataRange = dataSheet.Cell("A1").InsertData(new object[]
            {
                ("Name", "Flavor", "Price"),
                ("Cake", "Vanilla", 9),
                ("Pie", "Peach", 7),
                ("Cake", "Lemon", 3),
                ("Waffle", "Peach", 5),
                ("Waffle", "Chocolate", 7),
            });

            var ptSheet = wb.AddWorksheet().SetTabActive();
            var pt = dataRange!.CreatePivotTable(ptSheet.Cell("A1"), "pivot table");

            var nameField = pt.RowLabels.Add("Name");
            var flavorField = pt.ColumnLabels.Add("Flavor");
            pt.Values.Add("Price");

            nameField.StyleFormats.DataValuesFormat
                .AndWith(nameField, x => x.IsText && x.GetText() == "Waffle")
                .AndWith(flavorField, x => x.IsText && x.GetText() == "Peach" || x.GetText() == "Chocolate")
                .Style.Fill.BackgroundColor = XLColor.LightBlue;
        }, @"Other\PivotTable\Style\Style_data_cells_at_intersection_of_value_field_and_axis_field_with_specific_values.xlsx");
    }

    /// <summary>
    /// Saved by Excel. The Name field lists its items sorted (Bun, Cake, Pie), not in pivot cache
    /// order (Pie, Cake, Bun), and ends with a default item.
    /// </summary>
    private const string PageFieldItemsFixture = @"Other\PivotTableReferenceFiles\PageFieldItems\input.xlsx";

    [Test]
    [Property("Description", "#1207: a style format named an item by its shared item index, but Excel reads a position in the field's items, so it styled Bun instead of Pie")]
    public async Task Style_format_names_an_item_by_its_position_in_the_field()
    {
        using var saved = SaveFixtureWithNameOnRows((_, name) =>
            name.StyleFormats.DataValuesFormat
                .AndWith(name, v => v.IsText && v.GetText() == "Pie")
                .Style.Fill.BackgroundColor = XLColor.Yellow);

        await Assert.That(SavedNameItemsAndStyledItems(saved))
            .IsEqualTo("items=Bun,Cake,Pie,default styled=Pie");
    }

    [Test]
    [Property("Description", "#1207: a style format on a value the field had no item for added the item after the default item, so Excel could not open the file")]
    public async Task Style_format_on_a_value_the_field_has_no_item_for_adds_it_before_the_default_item()
    {
        using var saved = SaveFixtureWithNameOnRows((pt, name) =>
        {
            // A second pivot table on the same cache adds Zed to the cache, but not to the Name
            // field of the first one.
            var other = pt.Worksheet.PivotTables.Add("other", pt.Worksheet.Cell("J4"), pt.PivotCache);
            other.Values.Add("Amount");
            other.ReportFilters.Add("Name").AddSelectedValue("Zed");

            name.StyleFormats.DataValuesFormat
                .AndWith(name, v => v.IsText && v.GetText() == "Zed")
                .Style.Fill.BackgroundColor = XLColor.Yellow;
        });

        await Assert.That(SavedNameItemsAndStyledItems(saved))
            .IsEqualTo("items=Bun,Cake,Pie,Zed,default styled=Zed");
    }

    [Test]
    [Property("Description", "#1239: a predicate that matched no item wrote a reference with no items, which Excel reads as every item of the field, so it styled every item")]
    public async Task Style_format_with_a_predicate_that_matches_no_item_is_rejected()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var range = ws.Cell("A1").InsertData(new object[]
        {
            ("Name", "Price"),
            ("Cake", 9),
            ("Pie", 7),
        });
        var pt = ws.PivotTables.Add("pt", ws.Cell("E1"), range!);
        var name = pt.RowLabels.Add("Name");
        pt.Values.Add("Price");
        var format = name.StyleFormats.DataValuesFormat;

        var ex = await Assert.That(() => format.AndWith(name, v => v.IsText && v.GetText() == "Waffle"))
            .Throws<ArgumentException>();
        await Assert.That(ex!.ParamName).IsEqualTo("predicate");
    }

    private static MemoryStream SaveFixtureWithNameOnRows(Action<IXLPivotTable, IXLPivotField> change)
    {
        using var fixture = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(PageFieldItemsFixture));
        using var wb = new XLWorkbook(fixture);
        var pt = wb.Worksheet("Data").PivotTables.Single();
        pt.ReportFilters.Remove("Name");
        change(pt, pt.RowLabels.Add("Name"));
        var saved = new MemoryStream();
        wb.SaveAs(saved);
        return saved;
    }

    /// <summary>
    /// The items of the Name field of the pivot table <c>pt</c>, each by the value of its shared
    /// item, and the items its style format names, as Excel resolves a <c>pivotArea</c> reference:
    /// a position in the field's items.
    /// </summary>
    private static string SavedNameItemsAndStyledItems(Stream package)
    {
        package.Position = 0;
        using var document = SpreadsheetDocument.Open(package, false);
        var cacheFields = document.WorkbookPart!.PivotTableCacheDefinitionParts.Single()
            .PivotCacheDefinition!.CacheFields!.Elements<CacheField>().ToList();
        var fieldIndex = cacheFields.FindIndex(f => f.Name == "Name");
        var sharedItems = cacheFields[fieldIndex].SharedItems!.Elements<StringItem>().Select(s => s.Val!.Value!).ToList();

        var definition = document.WorkbookPart.WorksheetParts
            .SelectMany(part => part.PivotTableParts)
            .Select(part => part.PivotTableDefinition!)
            .Single(d => d.Name == "pt");
        var items = definition.PivotFields!.Elements<PivotField>().ElementAt(fieldIndex).Items!.Elements<Item>()
            .Select(i => i.Index is { } x ? sharedItems[checked((int)x.Value)] : i.ItemType!.InnerText)
            .ToList();
        var styled = definition.Formats!.Elements<Format>().Single().PivotArea!.PivotAreaReferences!
            .Elements<PivotAreaReference>()
            .Where(r => r.Field?.Value == (uint)fieldIndex)
            .SelectMany(r => r.Elements<FieldItem>())
            .Select(x => items[checked((int)x.Val!.Value)]);
        return $"items={string.Join(",", items)} styled={string.Join(",", styled)}";
    }
}
