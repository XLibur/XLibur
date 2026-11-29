using System;
using System.Collections.Generic;
using System.Globalization;
using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.Cells;

/// <summary>
/// <see cref="XLCellValue.ToString(CultureInfo)"/>, and so <c>GetString()</c>, must print a number exactly as
/// <see cref="double.ToString(IFormatProvider)"/> does, whatever shortcut it takes to get there.
/// </summary>
public class XLCellValueNumberTextTests
{
    private static readonly string[] Cultures = ["", "en-US", "cs-CZ", "fr-FR", "sv-SE", "de-CH", "ar-SA", "fa-IR", "hi-IN", "ja-JP"];

    private static IEnumerable<double> Numbers()
    {
        double[] edges =
        [
            0, -0.0, 1, -1, 0.5, -0.5, 1e-300, double.Epsilon, -double.Epsilon,
            99, 100, 299, 300, -299, -300, 9_999, 32_767, 65_536,
            int.MaxValue, int.MinValue, (double)int.MaxValue + 1, (double)int.MinValue - 1,
            uint.MaxValue, 1e14, 1e15 - 1, 1e15, 1e15 + 1, -(1e15 - 1), -1e15, 1e16, 9_007_199_254_740_992,
            1e21, -1e21, long.MaxValue, long.MinValue, double.MaxValue, double.MinValue,
            123_456_789_012_345, 999_999_999_999_999, 0.1, 1.5, 2.5, -2.5, 1234.56, 0.0001,
        ];
        foreach (var edge in edges)
            yield return edge;

        var random = new Random(9);
        for (var i = 0; i < 2_000; i++)
        {
            var magnitude = Math.Pow(10, random.Next(0, 18));
            var whole = Math.Truncate(random.NextDouble() * magnitude);
            yield return random.Next(2) == 0 ? whole : -whole;
            yield return Math.Round(random.NextDouble() * magnitude, random.Next(0, 5));
        }
    }

    [Test]
    public async Task Number_text_is_the_double_text_in_every_culture()
    {
        var mismatches = new List<string>();
        foreach (var name in Cultures)
        {
            var culture = CultureInfo.GetCultureInfo(name);
            foreach (var number in Numbers())
            {
                var expected = number.ToString(culture);
                var actual = ((XLCellValue)number).ToString(culture);
                if (actual != expected)
                    mismatches.Add($"{name}: {number:R} gave '{actual}', expected '{expected}'");
            }
        }

        await Assert.That(mismatches).IsEmpty();
    }

    [Test]
    [SetCulture("sv-SE")]
    public async Task GetString_prints_a_whole_negative_number_with_the_culture_minus_sign()
    {
        using var wb = new XLWorkbook();
        var cell = wb.AddWorksheet().FirstCell();
        cell.Value = -42;

        await Assert.That(cell.GetString()).IsEqualTo((-42.0).ToString(CultureInfo.GetCultureInfo("sv-SE")));
    }
}
