using System.Globalization;
using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>
/// The operand of a text criterion is read as a number, a date or a time where the text is one, and
/// stays text otherwise. The parse results are cached (#1483), so each case is evaluated more than
/// once, and in more than one culture and date system, to show that a cached result never leaks
/// into a parse it doesn't belong to.
/// </summary>
[SetCulture("en-US")]
public class CriteriaOperandParseTests
{
    [Test]
    [Arguments("1/2/2022", "DATE(2022,1,2)")]
    [Arguments("2022-01-02", "DATE(2022,1,2)")]
    [Arguments("1/2", "DATE(YEAR(TODAY()),1,2)")]
    [Arguments("Jan-5", "DATE(YEAR(TODAY()),1,5)")]
    [Arguments("jan 2022", "DATE(2022,1,1)")]
    [Arguments("March 2022", "DATE(2022,3,1)")]
    [Arguments("1 mar", "DATE(YEAR(TODAY()),3,1)")]
    [Arguments("1-marc-2022", "DATE(2022,3,1)")]
    [Arguments("2-Jan-2022 10:30", "DATE(2022,1,2)+TIME(10,30,0)")]
    [Arguments("10 am", "TIME(10,0,0)")]
    [Arguments("10:30 PM", "TIME(22,30,0)")]
    [Arguments("10:30 p", "TIME(22,30,0)")]
    [Arguments("22:15", "TIME(22,15,0)")]
    [Arguments("$1,000", "1000")]
    [Arguments("50%", "0.5")]
    [Arguments("1 1/2", "1.5")]
    public async Task Text_that_is_a_number_date_or_time_matches_its_value(string operand, string expectedValue)
    {
        await AssertOperandIsNumber(operand, expectedValue);
    }

    [Test]
    [SetCulture("cs-CZ")]
    [Arguments("1.2.2022", "DATE(2022,2,1)")]
    [Arguments("led-5", "DATE(2005,1,1)")]
    [Arguments("led 2022", "DATE(2022,1,1)")]
    [Arguments("1-únor-2022", "DATE(2022,2,1)")]
    [Arguments("10:30 odp.", "TIME(22,30,0)")]
    [Arguments("1,5", "1.5")]
    public async Task Text_that_is_a_number_date_or_time_in_the_culture_matches_its_value(string operand, string expectedValue)
    {
        await AssertOperandIsNumber(operand, expectedValue);
    }

    [Test]
    [Arguments("P001")]
    [Arguments("P999")]
    [Arguments("North")]
    [Arguments("Jan")]
    [Arguments("March")]
    [Arguments("PM")]
    [Arguments("10am")]
    [Arguments("Jan-")]
    [Arguments("ma-5")]
    [Arguments("1/2/2022x")]
    [Arguments("13/32")]
    [Arguments("1:2:3:4")]
    [Arguments("1,00")]
    public async Task Text_that_is_almost_a_date_stays_text(string operand)
    {
        await AssertOperandIsText(operand);
    }

    [Test]
    [SetCulture("cs-CZ")]
    [Arguments("led")]
    [Arguments("odp.")]
    [Arguments("1.2.x")]
    [Arguments("1.5")]
    public async Task Text_that_is_almost_a_date_in_the_culture_stays_text(string operand)
    {
        await AssertOperandIsText(operand);
    }

    [Test]
    public async Task Same_text_follows_the_culture_of_each_parse()
    {
        var previous = CultureInfo.CurrentCulture;
        try
        {
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("en-US");
            await AssertOperandIsNumber("1/2/2022", "DATE(2022,1,2)");
            await AssertOperandIsText("led-5");

            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("en-GB");
            await AssertOperandIsNumber("1/2/2022", "DATE(2022,2,1)");

            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("cs-CZ");
            await AssertOperandIsNumber("led-5", "DATE(2005,1,1)");

            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("en-US");
            await AssertOperandIsNumber("1/2/2022", "DATE(2022,1,2)");
            await AssertOperandIsText("led-5");
        }
        finally
        {
            CultureInfo.CurrentCulture = previous;
        }
    }

    [Test]
    public async Task Same_text_follows_the_date_system_of_each_workbook()
    {
        await AssertDate1904("1/2/2022", use1904: false, expectedSerial: 44563);
        await AssertDate1904("1/2/2022", use1904: true, expectedSerial: 43101);
        await AssertDate1904("1903-12-31", use1904: false, expectedSerial: 1461);
        await AssertDate1904("1903-12-31", use1904: true, expectedSerial: null);
        await AssertDate1904("1/2/2022", use1904: false, expectedSerial: 44563);
    }

    private static async Task AssertDate1904(string text, bool use1904, double? expectedSerial)
    {
        using var wb = new XLWorkbook();
        wb.Use1904DateSystem = use1904;
        var ws = wb.AddWorksheet();
        var value = ws.Evaluate($"\"{text}\"*1");
        if (expectedSerial is null)
            await Assert.That(value).IsEqualTo(XLError.IncompatibleValue);
        else
            await Assert.That((double)value).IsEqualTo(expectedSerial.Value);
    }

    // The cell holds the value the operand should read as, so the equality criterion counts it only
    // when the operand was read as that number. Evaluated twice, the second time from the cache.
    private static async Task AssertOperandIsNumber(string operand, string expectedValue)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").FormulaA1 = expectedValue;
        for (var i = 0; i < 2; i++)
            await Assert.That(ws.Evaluate($"COUNTIF(A1,\"{operand}\")")).IsEqualTo(1);
    }

    // The cell holds a number bigger than any date or time, which is greater than every operand
    // read as a number, while a text operand never compares with a number.
    private static async Task AssertOperandIsText(string operand)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = 1e7;
        for (var i = 0; i < 2; i++)
            await Assert.That(ws.Evaluate($"COUNTIF(A1,\">{operand}\")")).IsEqualTo(0);
    }
}
