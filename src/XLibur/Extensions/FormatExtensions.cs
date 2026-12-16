using System.Collections.Concurrent;
using System.Globalization;
using ExcelNumberFormat;

namespace XLibur.Extensions;

internal static class FormatExtensions
{
    // NumberFormat parses the format string in its constructor, so cache one instance per
    // distinct format string instead of re-parsing on every cell formatted for display.
    private static readonly ConcurrentDictionary<string, NumberFormat> FormatCache = new();

    public static string ToExcelFormat(this object o, string format, CultureInfo culture, bool isDate1904 = false)
    {
        var nf = FormatCache.GetOrAdd(format, static f => new NumberFormat(f));
        if (!nf.IsValid)
            return format;

        // Excel shows a negative date or time of the 1904 date system as a minus sign and the date
        // or time of its magnitude: -1 in yyyy-mm-dd is -1904-01-02 (#1265). A format with a section
        // for negative numbers shows the magnitude in that section, which ExcelNumberFormat does not
        // do for a date, so such a format is left to it.
        if (isDate1904 && o is double and < 0 and var number
            && (nf.IsDateTimeFormat || nf.IsTimeSpanFormat) && HasOneSection(format))
            return "-" + nf.Format(-number, culture, isDate1904: true);

        return nf.Format(o, culture, isDate1904);
    }

    private static bool HasOneSection(string format)
    {
        var quoted = false;
        for (var i = 0; i < format.Length; i++)
        {
            switch (format[i])
            {
                case '"':
                    quoted = !quoted;
                    break;
                case '\\' when !quoted:
                    i++;
                    break;
                case ';' when !quoted:
                    return false;
            }
        }

        return true;
    }
}
