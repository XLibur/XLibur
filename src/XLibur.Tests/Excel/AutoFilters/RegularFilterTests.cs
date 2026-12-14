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
