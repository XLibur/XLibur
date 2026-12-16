using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.Styles;

/// <summary>
/// Cases where <c>GetFormattedString</c> disagreed with Excel while the app used ExcelNumberFormat 1.1.0
/// (ClosedXML/ClosedXML#2898): exact halves rounded to even, and literals in the text section were dropped.
/// </summary>
public class NumberFormatExcelParityTests
{
    [Test]
    [Arguments(2.5, "0", "3")]
    [Arguments(0.5, "0", "1")]
    [Arguments(-2.5, "0", "-3")]
    [Arguments(1234.5, "#,##0", "1,235")]
    [Arguments(0.125, "0.00", "0.13")]
    [Arguments(-0.125, "0.00", "-0.13")]
    [Arguments(0.625, "0.00", "0.63")]
    public async Task Exact_halves_round_away_from_zero(double value, string format, string expected)
    {
        using var wb = new XLWorkbook();
        var cell = wb.AddWorksheet("S").Cell("A1");
        cell.Value = value;
        cell.Style.NumberFormat.Format = format;

        await Assert.That(cell.GetFormattedString()).IsEqualTo(expected);
    }

    // Excel 16.0.20625 rounds a date or time to the nearest second unless the format shows fractions
    // of a second (#1276).
    [Test]
    [Arguments(0.7601, "hh:mm:ss", "18:14:33")]
    [Arguments(0.7601, "[ss]", "65673")]
    [Arguments(1E-5, "hh:mm:ss", "00:00:01")]
    [Arguments(0.999995, "yyyy-mm-dd", "1900-01-01")]
    [Arguments(0.999995, "[h]:mm:ss", "24:00:00")]
    [Arguments(42369.999995, "yyyy-mm-dd hh:mm:ss", "2016-01-01 00:00:00")]
    [Arguments(42369.999995, "yyyy-mm-dd hh:mm", "2016-01-01 00:00")]
    [Arguments(1.0000289351851852, "[ss]", "86403")]
    [Arguments(0.7601, "mm:ss.0", "14:32.6")]
    public async Task A_time_is_rounded_to_the_second(double value, string format, string expected)
    {
        using var wb = new XLWorkbook();
        var cell = wb.AddWorksheet("S").Cell("A1");
        cell.Value = value;
        cell.Style.NumberFormat.Format = format;

        await Assert.That(cell.GetFormattedString()).IsEqualTo(expected);
    }

    [Test]
    [Arguments("\"Prefix: \"@", "abc", "Prefix: abc")]
    [Arguments("@\" suffix\"", "abc", "abc suffix")]
    [Arguments("0;-0;0;\"Note: \"@", "abc", "Note: abc")]
    public async Task Text_section_keeps_literals(string format, string text, string expected)
    {
        using var wb = new XLWorkbook();
        var cell = wb.AddWorksheet("S").Cell("A1");
        cell.Value = text;
        cell.Style.NumberFormat.Format = format;

        await Assert.That(cell.GetFormattedString()).IsEqualTo(expected);
    }
}
