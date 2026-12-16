using System;
using System.IO;
using System.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using XLibur.Excel;
using XLibur.Excel.AutoFilters;
using System.Threading.Tasks;
using TUnit.Assertions.Enums;

namespace XLibur.Tests.Excel.AutoFilters;

public class RegularFilterTests
{
    [Test]
    public async Task DateTimeGrouping_and_regular_values_can_be_used_together()
    {
        // OpenXML SDK validator considers filter and dateTimeGroup filter elements together to
        // be an error, but it isn't (XSD allows and Excel reads). Therefore, disable
        // validation for the test.
        await TestHelper.CreateSaveLoadAssert(
            (_, ws) =>
            {
                var autoFilter = ws.Cell("A1").InsertData(new object[]
                {
                    "Data",
                    1, 2,
                    new DateTime(2015, 7, 25, 0, 0, 0, DateTimeKind.Unspecified),
                    new DateTime(2015, 8, 25, 0, 0, 0, DateTimeKind.Unspecified),
                })!.SetAutoFilter();
                autoFilter.Column(1)
                    .AddFilter(1)
                    .AddDateGroupFilter(new DateTime(2015, 8, 1, 0, 0, 0, DateTimeKind.Unspecified), XLDateTimeGrouping.Month);
            },
            async (_, ws) =>
            {
                ws.AutoFilter.Reapply();
                var dataVisibility = ws.Rows("2:5").Select(row => !row.IsHidden);
                await Assert.That(dataVisibility).IsEquivalentTo([true, false, false, true], CollectionOrdering.Matching);
            }, false);
    }

    /// <summary>
    /// Serial 60 is Excel's 1900-02-29, which <see cref="DateTime"/> cannot hold. Excel puts 60 and
    /// 60.5 in February and on the 29th, apart from 59 (the 28th) and 61 (1 March) (#1185).
    /// </summary>
    [Test]
    [Arguments(XLDateTimeGrouping.Month, 2, 1, new[] { true, true, true, false, false })]
    [Arguments(XLDateTimeGrouping.Month, 3, 1, new[] { false, false, false, true, true })]
    [Arguments(XLDateTimeGrouping.Day, 2, 28, new[] { true, false, false, false, false })]
    [Arguments(XLDateTimeGrouping.Day, 3, 1, new[] { false, false, false, true, false })]
    [Arguments(XLDateTimeGrouping.Year, 3, 1, new[] { true, true, true, true, true })]
    [Arguments(XLDateTimeGrouping.Hour, 3, 1, new[] { false, false, false, true, false })]
    [Arguments(XLDateTimeGrouping.Minute, 3, 1, new[] { false, false, false, true, false })]
    [Arguments(XLDateTimeGrouping.Second, 3, 1, new[] { false, false, false, true, false })]
    public async Task Date_group_filter_puts_serial_60_on_1900_02_29(XLDateTimeGrouping grouping, int month, int day, bool[] expectedVisible)
    {
        double[] serials = [59, 60, 60.5, 61, 62];
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = "Date";
        for (var i = 0; i < serials.Length; ++i)
            ws.Cell(i + 2, 1).Value = XLCellValue.FromSerialDateTime(serials[i]);

        ws.Range(1, 1, serials.Length + 1, 1).SetAutoFilter().Column(1)
            .AddDateGroupFilter(new DateTime(1900, month, day, 0, 0, 0, DateTimeKind.Unspecified), grouping);

        var visible = ws.Rows(2, serials.Length + 1).Select(row => !row.IsHidden);
        await Assert.That(visible).IsEquivalentTo(expectedVisible, CollectionOrdering.Matching);
    }

    /// <summary>
    /// Excel shows serial 0 as 1900-01-00 and counts serials below 1 in January 1900, on no day
    /// of it (#1237). Recorded with Excel 16.
    /// </summary>
    [Test]
    [Arguments(XLDateTimeGrouping.Year, 1, 1, new[] { true, true, true, true, true, true, true, false })]
    [Arguments(XLDateTimeGrouping.Month, 1, 1, new[] { true, true, true, true, false, false, false, false })]
    [Arguments(XLDateTimeGrouping.Month, 2, 1, new[] { false, false, false, false, true, true, false, false })]
    [Arguments(XLDateTimeGrouping.Day, 1, 1, new[] { false, false, true, false, false, false, false, false })]
    [Arguments(XLDateTimeGrouping.Day, 1, 31, new[] { false, false, false, true, false, false, false, false })]
    [Arguments(XLDateTimeGrouping.Hour, 1, 1, new[] { false, false, true, false, false, false, false, false })]
    public async Task Date_group_filter_puts_serials_below_1_in_January_1900(XLDateTimeGrouping grouping, int month, int day, bool[] expectedVisible)
    {
        double[] serials = [0, 0.5, 1, 31, 32, 59, 366, 367];
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = "Date";
        for (var i = 0; i < serials.Length; ++i)
            ws.Cell(i + 2, 1).Value = XLCellValue.FromSerialDateTime(serials[i]);

        ws.Range(1, 1, serials.Length + 1, 1).SetAutoFilter().Column(1)
            .AddDateGroupFilter(new DateTime(1900, month, day, 0, 0, 0, DateTimeKind.Unspecified), grouping);

        var visible = ws.Rows(2, serials.Length + 1).Select(row => !row.IsHidden);
        await Assert.That(visible).IsEquivalentTo(expectedVisible, CollectionOrdering.Matching);
    }

    /// <summary>
    /// Excel's "(Blanks)" keeps every cell whose shown text is empty or only spaces: a blank cell,
    /// formatted or not, an empty text, a <c>=""</c> result and a value hidden by its format
    /// (#1224). Recorded with Excel 16, which saves the item as <c>filters blank="1"</c>.
    /// </summary>
    [Test]
    public async Task Values_filter_keeping_blanks_shows_blank_rows_after_reapply()
    {
        using var file = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = "H";
            ws.Cell("A2").Value = "a";
            ws.Cell("A4").Value = "b";
            ws.Cell("A5").Value = "c";
            ws.Cell("A6").Style.Fill.BackgroundColor = XLColor.Red;
            ws.Cell("A7").FormulaA1 = "\"\"";
            ws.Cell("A8").Value = "  ";
            ws.Cell("A9").FormulaA1 = "A3";
            ws.Cell("A10").Value = 5;
            ws.Cell("A10").Style.NumberFormat.Format = ";;;";
            ws.Cell("A11").Value = "z";
            ws.Range("A1:A11").SetAutoFilter().Column(1).AddFilter("a");
            wb.RecalculateAllFormulas();
            wb.SaveAs(file);
        }

        using (var doc = SpreadsheetDocument.Open(file, true))
        {
            var worksheet = doc.WorkbookPart!.WorksheetParts.Single().Worksheet!;
            worksheet.Descendants<Filters>().Single().Blank = true;
            worksheet.Save();
        }

        await AssertVisibleAfterReapply(file, [true, true, false, false, true, true, true, false, true, false]);
    }

    /// <summary>
    /// A values filter with a date item is saved only in the <c>xlrd2</c> extension, where Excel
    /// writes "(Blanks)" as a <c>filter</c> child with <c>blank="1"</c> (#1224). Excel 16 shows
    /// the 2023-03-15 row and the blank rows.
    /// </summary>
    [Test]
    public async Task Rich_data_values_filter_keeping_blanks_shows_blank_rows_after_reapply()
    {
        using var file = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = "H";
            ws.Cell("A2").Value = "a";
            ws.Cell("A3").Value = XLCellValue.FromSerialDateTime(60);
            ws.Cell("A4").Value = XLCellValue.FromSerialDateTime(45000);
            ws.Cell("A6").Value = "b";
            ws.Cell("A7").Value = XLCellValue.FromSerialDateTime(61);
            ws.Cell("A8").Value = "z";
            ws.Cell("A9").FormulaA1 = "\"\"";
            ws.Cell("A10").Style.Fill.BackgroundColor = XLColor.Red;
            ws.Range("A1:A10").SetAutoFilter();
            wb.RecalculateAllFormulas();
            wb.SaveAs(file);
        }

        using (var doc = SpreadsheetDocument.Open(file, true))
        {
            var worksheet = doc.WorkbookPart!.WorksheetParts.Single().Worksheet!;
            worksheet.Descendants<AutoFilter>().Single().AppendChild(new FilterColumn(
                """<x:filterColumn colId="0" xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:extLst><x:ext uri="{1AD28BCE-077C-4C59-8B6E-1921CE8616D4}" xmlns:xlrd2="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2"><xlrd2:filterColumn><xlrd2:filters><xlrd2:filter blank="1"/><xlrd2:dateGroupItem year="2023" month="3" day="15" dateTimeGrouping="day"/></xlrd2:filters></xlrd2:filterColumn></x:ext></x:extLst></x:filterColumn>"""));
            worksheet.Save();
        }

        await AssertVisibleAfterReapply(file, [false, false, true, true, false, false, false, true, true]);
    }

    [Test]
    public async Task Loaded_blanks_item_is_saved_after_the_column_changes()
    {
        using var file = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new object[] { "H", "a", "b" })!.SetAutoFilter().Column(1).AddFilter("a");
            wb.SaveAs(file);
        }

        using (var doc = SpreadsheetDocument.Open(file, true))
        {
            var worksheet = doc.WorkbookPart!.WorksheetParts.Single().Worksheet!;
            worksheet.Descendants<Filters>().Single().Blank = true;
            worksheet.Save();
        }

        file.Position = 0;
        using var resaved = new MemoryStream();
        using (var wb = new XLWorkbook(file))
        {
            wb.Worksheet(1).AutoFilter.Column(1).AddFilter("b");
            wb.SaveAs(resaved);
        }

        using var saved = SpreadsheetDocument.Open(resaved, false);
        var filters = saved.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Filters>().Single();
        await Assert.That(filters.Blank?.Value).IsTrue();
        await Assert.That(filters.Elements<Filter>().Select(f => f.Val!.Value!)).IsEquivalentTo(["a", "b"], CollectionOrdering.Matching);
    }

    private static async Task AssertVisibleAfterReapply(MemoryStream file, bool[] expectedVisible)
    {
        file.Position = 0;
        using var loaded = new XLWorkbook(file);
        var ws = loaded.Worksheet(1);
        ws.AutoFilter.Reapply();

        var visible = ws.Rows(2, expectedVisible.Length + 1).Select(row => !row.IsHidden);
        await Assert.That(visible).IsEquivalentTo(expectedVisible, CollectionOrdering.Matching);
    }

    /// <summary>
    /// A <c>dateGroupItem</c> without the part its grouping names says nothing about which dates
    /// to keep, so it is dropped on load rather than kept as a filter that matches nothing.
    /// </summary>
    [Test]
    [Arguments(XLDateTimeGrouping.Year, "year")]
    [Arguments(XLDateTimeGrouping.Month, "month")]
    [Arguments(XLDateTimeGrouping.Day, "day")]
    [Arguments(XLDateTimeGrouping.Hour, "hour")]
    [Arguments(XLDateTimeGrouping.Minute, "minute")]
    [Arguments(XLDateTimeGrouping.Second, "second")]
    public async Task Date_group_item_missing_the_part_of_its_grouping_is_dropped_on_load(XLDateTimeGrouping grouping, string part)
    {
        using var file = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new object[] { "Date", new DateTime(2015, 8, 25, 10, 20, 30, DateTimeKind.Unspecified) })!
                .SetAutoFilter().Column(1)
                .AddDateGroupFilter(new DateTime(2015, 8, 25, 10, 20, 30, DateTimeKind.Unspecified), grouping);
            wb.SaveAs(file);
        }

        using (var doc = SpreadsheetDocument.Open(file, true))
        {
            var worksheet = doc.WorkbookPart!.WorksheetParts.Single().Worksheet!;
            var item = worksheet.Descendants<DateGroupItem>().Single();
            item.RemoveAttribute(part, string.Empty);
            worksheet.Save();
        }

        file.Position = 0;
        using var loaded = new XLWorkbook(file);
        var column = (XLFilterColumn)loaded.Worksheet(1).AutoFilter.Column(1);

        await Assert.That(column.Count()).IsEqualTo(0);
    }

    [Test]
    [SetCulture("cs-CZ")]
    public async Task Regular_number_value_is_compared_as_text_against_formatted_text()
    {
        await new AutoFilterTester(f => f.AddFilter(1.5))
            .Add(1.5, true)
            .Add("1.5", false)
            .Add("1,5", true)
            .Add("1,50", false)
            .Add(1.5, nf => nf.SetNumberFormatId((int)XLPredefinedFormat.Number.PercentPrecision2), false)
            .Add(700, nf => nf.SetFormat("\"1,5\""), true)
            .AssertVisibility();
    }

    [Test]
    [SetCulture("cs-CZ")]
    public async Task Regular_logical_value_is_compared_as_text_against_formatted_text()
    {
        await new AutoFilterTester(f => f.AddFilter(false))
            .Add(false, true)
            .Add(0, false)
            .Add("FALSE", true)
            .Add("TRUE", false)
            .Add(true, false)
            .Add(77, nf => nf.SetFormat("\"FALSE\""), true)
            .AssertVisibility();
    }

    [Test]
    [SetCulture("cs-CZ")]
    public async Task Regular_error_value_is_compared_as_text_against_formatted_text()
    {
        await new AutoFilterTester(f => f.AddFilter("#VALUE!"))
            .Add(XLError.IncompatibleValue, true)
            .Add(2, false)
            .Add("#VALUE!", true)
            .AssertVisibility();
    }

    /// <summary>
    /// Excel trims leading and trailing spaces (U+0020 only) from a cell's shown text before it
    /// compares the text with a value item, case-insensitively (#1259). Recorded with Excel 16.
    /// </summary>
    [Test]
    public async Task Regular_value_ignores_leading_and_trailing_spaces_of_shown_text()
    {
        await new AutoFilterTester(f => f.AddFilter("a"))
            .Add("a", true)
            .Add(" A ", true)
            .Add("a ", true)
            .Add(" a", true)
            .Add("\ta", false)
            .Add("a ", false)
            .Add("a\n", false)
            .Add("a b", false)
            .AssertVisibility();
    }

    [Test]
    public async Task Regular_number_value_ignores_spaces_added_by_number_format()
    {
        await new AutoFilterTester(f => f.AddFilter(1))
            .Add(1, nf => nf.SetFormat("0_)"), true)
            .Add(1, nf => nf.SetFormat("0\" \""), true)
            .Add(1, nf => nf.SetFormat("\" \"0"), true)
            .Add("1 ", true)
            .AssertVisibility();
    }

    [Test]
    public async Task Regular_value_keeps_inner_spaces_of_shown_text()
    {
        await new AutoFilterTester(f => f.AddFilter("a  b"))
            .Add("a  b", true)
            .Add(" a  b ", true)
            .Add("a b", false)
            .AssertVisibility();
    }

    /// <summary>
    /// Excel trims a value typed into the filter, but a saved <c>filter val=" a "</c> is compared
    /// as it is, so it matches no trimmed text.
    /// </summary>
    [Test]
    public async Task Regular_value_with_spaces_matches_no_trimmed_text()
    {
        await new AutoFilterTester(f => f.AddFilter(" a "))
            .Add("a", false)
            .Add(" a", false)
            .Add(" a ", false)
            .AssertVisibility();
    }

    [Test]
    public async Task Custom_equal_number_ignores_leading_and_trailing_spaces_of_shown_text()
    {
        await new AutoFilterTester(f => f.EqualTo(1))
            .Add("1 ", true)
            .Add(" 1", true)
            .Add(1, nf => nf.SetFormat("0\" \""), true)
            .Add("1\t", false)
            .AssertVisibility();
    }

    [Test]
    public async Task Pattern_is_not_interpreted_as_wildcard()
    {
        await new AutoFilterTester(f => f.AddFilter("A*"))
            .Add("A*", true)
            .Add("A", false)
            .Add("A something", false)
            .AssertVisibility();
    }
}
