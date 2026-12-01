using System;
using System.Globalization;
using System.Text;
using System.Threading.Tasks;
using XLibur.Excel.IO;

namespace XLibur.Tests.Excel.IO;

/// <summary>
/// The text of a cell's number is that of the <c>"R"</c> format, for a whole number as for any other.
/// </summary>
public class CellNumberTextTests
{
    /// <summary>The serial of 31 December 9999, the last date a cell holds.</summary>
    private const int LastDateSerial = 2958465;

    [Test]
    public async Task Every_whole_date_serial_has_the_text_of_the_round_trip_format()
    {
        // From the first 1904 serial a 1900 date gives, 1 January 1900 less 1462 days.
        var different = FirstDifference(-CellXmlWriter.Date1904OffsetDays, LastDateSerial, 1);

        await Assert.That(different).IsNull();
    }

    [Test]
    public async Task Whole_numbers_across_the_int_range_have_the_text_of_the_round_trip_format()
    {
        const int stride = 4099;

        var different = FirstDifference(int.MinValue, int.MaxValue, stride)
                        ?? FirstDifference(int.MaxValue - 100_000L, int.MaxValue + 100_000L, 1)
                        ?? FirstDifference(int.MinValue - 100_000L, int.MinValue + 100_000L, 1)
                        ?? FirstDifference(-1_000_000, 1_000_000, 1);

        await Assert.That(different).IsNull();
    }

    [Test]
    [Arguments(-0d)]
    [Arguments(0.5)]
    [Arguments(-0.5)]
    [Arguments(1E+15)]
    [Arguments(9007199254740993d)]
    [Arguments(4294967296d)]
    [Arguments(-4294967296d)]
    [Arguments(double.Epsilon)]
    [Arguments(double.MaxValue)]
    [Arguments(double.MinValue)]
    [Arguments(double.NaN)]
    [Arguments(double.PositiveInfinity)]
    [Arguments(double.NegativeInfinity)]
    public async Task A_number_that_is_no_whole_int_has_the_text_of_the_round_trip_format(double value)
    {
        await Assert.That(Text(value)).IsEqualTo(value.ToString("R", CultureInfo.InvariantCulture));
    }

    private static string? FirstDifference(long first, long last, int stride)
    {
        Span<byte> buffer = stackalloc byte[32];
        Span<byte> expected = stackalloc byte[32];
        for (var whole = first; whole <= last; whole += stride)
        {
            double value = whole;
            var written = Utf8SheetDataWriter.WriteCellNumber(buffer, value);
            value.TryFormat(expected, out var length, "R", CultureInfo.InvariantCulture);
            if (!buffer[..written].SequenceEqual(expected[..length]))
                return $"{whole}: '{Encoding.ASCII.GetString(buffer[..written])}'";
        }

        return null;
    }

    private static string Text(double value)
    {
        Span<byte> buffer = stackalloc byte[32];
        return Encoding.ASCII.GetString(buffer[..Utf8SheetDataWriter.WriteCellNumber(buffer, value)]);
    }
}
