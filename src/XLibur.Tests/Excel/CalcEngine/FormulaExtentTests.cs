using System.Threading.Tasks;
using XLibur.Excel;
using XLibur.Excel.CalcEngine.Visitors;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>
/// The extent the shifter measures in the walk that collects its edits.
/// </summary>
public class FormulaExtentTests
{
    [Test]
    public async Task Measures_the_furthest_reference()
    {
        var extent = Measure("SUM(B3,D2)");

        await Assert.That(extent.MaxRow).IsEqualTo(3);
        await Assert.That(extent.MaxColumn).IsEqualTo(4);
    }

    [Test]
    public async Task Measures_a_reference_the_shift_does_not_reach()
    {
        // Other!Z1 is on a sheet the shift leaves alone, and still widens the extent.
        var extent = Measure("A1+Other!Z1");

        await Assert.That(extent.MaxRow).IsEqualTo(1);
        await Assert.That(extent.MaxColumn).IsEqualTo(26);
    }

    [Test]
    public async Task A_formula_the_parser_rejects_reaches_the_whole_sheet()
    {
        // A path-qualified external reference is text the parser cannot tokenize. Reporting the
        // whole sheet keeps it in front of the shifter and its fallback.
        var extent = Measure(@"'C:\x\[book.xlsx]Sheet1'!A1");

        await Assert.That(extent.MaxRow).IsEqualTo(XLHelper.MaxRowNumber);
        await Assert.That(extent.MaxColumn).IsEqualTo(XLHelper.MaxColumnNumber);
    }

    private static FormulaExtent Measure(string formula)
    {
        using var wb = new XLWorkbook();
        var sheet = (XLWorksheet)wb.AddWorksheet("Sheet1");
        wb.AddWorksheet("Other");
        var inserted = (XLRange)sheet.Range(2, 1, 3, XLHelper.MaxColumnNumber);
        XLCellFormulaShifter.ShiftFormulaRows(formula, sheet, inserted, 2, out var extent);
        return extent;
    }
}
