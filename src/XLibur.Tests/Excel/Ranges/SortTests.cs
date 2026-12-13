using XLibur.Excel;
using System.Threading.Tasks;
using TUnit.Assertions.Enums;

namespace XLibur.Tests.Excel.Ranges;

public class SortTests
{
    [Test]
    public async Task Values_are_sorted_by_type_first()
    {
        // The values in asc order are number, text, logical, error, blanks.
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var values = new XLCellValue[]
        {
            1,
            "",
            "#VALUE!",
            "1",
            "Text",
            "TRUE",
            true,
            XLError.IncompatibleValue,
            Blank.Value,
        };

        // Assign in reverse order
        for (var row = 1; row <= values.Length; ++row)
            ws.Cell(row, 1).Value = values[^row];

        ws.Range(1, 1, values.Length, 1).Sort("1 ASC");

        for (var row = 1; row <= values.Length; ++row)
        {
            var sortedValue = ws.Cell(row, 1).Value;
            await Assert.That(sortedValue).IsEqualTo(values[row - 1]);
        }
    }

    [Test]
    [Arguments(XLSortOrder.Ascending)]
    [Arguments(XLSortOrder.Descending)]
    public async Task Blanks_are_always_last(XLSortOrder sortOrder)
    {
        // When range contains blank, it is always last, no matter
        // if the sort order is ascending or descending
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var values = new XLCellValue[]
        {
            1,
            Blank.Value,
            2,
        };
        for (var row = 1; row <= values.Length; ++row)
            ws.Cell(row, 1).Value = values[row - 1];

        ws.Range(1, 1, values.Length, 1).Sort("1", sortOrder);

        await Assert.That(ws.Cell(3, 1).Value).IsEqualTo(Blank.Value);
    }

    [Test]
    public async Task IgnoreBlanks_set_to_false_treats_blanks_as_empty_strings()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();

        ws.Cell("A1").Value = "Text";
        ws.Cell("A2").Value = Blank.Value;
        ws.Cell("A3").Value = string.Empty;

        ws.Range("A1:A3").Sort(1, ignoreBlanks: false);

        // Since blank is treated as empty string, it is not shuffled to the end.
        await Assert.That(ws.Cell("A1").Value).IsEqualTo(Blank.Value);
        await Assert.That(ws.Cell("A2").Value).IsEqualTo(string.Empty);
        await Assert.That(ws.Cell("A3").Value).IsEqualTo("Text");
    }

    [Test]
    [Arguments(true, "a", "A")]
    [Arguments(false, "A", "a")]
    [Culture("en-US")]
    public async Task MatchCase_flag_determines_if_texts_are_compared_case_sensitive(bool matchCase, string expectedFirst,
        string expectedSecond)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();

        // In US locale, lower-case is before upper case.
        ws.Cell("A1").Value = "A";
        ws.Cell("A2").Value = "a";

        ws.Range("A1:A2").Sort(1, matchCase: matchCase);

        await Assert.That(ws.Cell("A1").Value).IsEqualTo(expectedFirst);
        await Assert.That(ws.Cell("A2").Value).IsEqualTo(expectedSecond);
    }

    [Test]
    public async Task Sort_can_use_multiple_columns()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.FirstCell().InsertData(new object[]
        {
            SortRow1,
            SortRow2,
            SortRow3,
        });

        ws.Range("A1:B4").Sort("2 ASC, 1 DESC");

        await Assert.That(ws.Cell("A1").Value).IsEqualTo(1);
        await Assert.That(ws.Cell("B1").Value).IsEqualTo(1);
        await Assert.That(ws.Cell("A2").Value).IsEqualTo(2);
        await Assert.That(ws.Cell("B2").Value).IsEqualTo(2);
        await Assert.That(ws.Cell("A3").Value).IsEqualTo(1);
        await Assert.That(ws.Cell("B3").Value).IsEqualTo(2);
    }

    private static readonly int[] Data = [2, 2, 1];
    private static readonly int[] DataArray = [1, 2, 1];
    private static readonly int[] SortRow1 = [1, 2];
    private static readonly int[] SortRow2 = [2, 2];
    private static readonly int[] SortRow3 = [1, 1];

    [Test]
    public async Task Sort_columns_in_range_by_rows()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.FirstCell().InsertData(new object[]
        {
            Data,
            DataArray,
        });

        // Doesn't have parameters, so it is first rows ASC, second row ASC.
        ws.Range("A1:C2").SortLeftToRight();

        await Assert.That(ws.Cell("A1").Value).IsEqualTo(1);
        await Assert.That(ws.Cell("A2").Value).IsEqualTo(1);
        await Assert.That(ws.Cell("B1").Value).IsEqualTo(2);
        await Assert.That(ws.Cell("B2").Value).IsEqualTo(1);
        await Assert.That(ws.Cell("C1").Value).IsEqualTo(2);
        await Assert.That(ws.Cell("C2").Value).IsEqualTo(2);
    }

    [Test]
    public async Task Date_on_1900_02_29_sorts_between_28_February_and_1_March()
    {
        // Excel sorts 61, 60.5, 60, 59 as 59, 60, 60.5, 61 (#1185).
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        double[] serials = [61, 60.5, 60, 59];
        for (var row = 1; row <= serials.Length; ++row)
            ws.Cell(row, 1).Value = XLCellValue.FromSerialDateTime(serials[row - 1]);

        ws.Range(1, 1, serials.Length, 1).Sort("1 ASC");

        var sorted = new double[serials.Length];
        for (var row = 1; row <= serials.Length; ++row)
            sorted[row - 1] = ws.Cell(row, 1).Value.GetUnifiedNumber();
        await Assert.That(sorted).IsEquivalentTo([59, 60, 60.5, 61], CollectionOrdering.Matching);
    }
}
