using static XLibur.Excel.XLPredefinedFormat.DateTime;

namespace XLibur.Excel.IO;

/// <summary>
/// Classifies a number format as <see cref="XLDataType.Number"/>, <see cref="XLDataType.DateTime"/>
/// or <see cref="XLDataType.TimeSpan"/>: the type a numeric cell in that format loads as.
/// </summary>
internal static class NumberFormatKind
{
    /// <summary>The kind of the format a cell states as a built-in id and a format code.</summary>
    internal static XLDataType Of(int numberFormatId, string? format)
    {
        var predefined = (XLPredefinedFormat.DateTime)numberFormatId;
        var isTimeOnlyFormat = predefined is
            Hour12MinutesAmPm or
            Hour12MinutesSecondsAmPm or
            Hour24Minutes or
            Hour24MinutesSeconds or
            MinutesSeconds or
            Hour12MinutesSeconds or
            MinutesSecondsMillis1;

        if (isTimeOnlyFormat)
            return XLDataType.TimeSpan;

        var isDateTimeFormat = predefined is
            DayMonthYear4WithSlashes or
            DayMonthAbbrYear2WithDashes or
            DayMonthAbbrWithDash or
            MonthDayYear4WithDashesHour24Minutes;

        if (isDateTimeFormat)
            return XLDataType.DateTime;

        if (string.IsNullOrWhiteSpace(format)) return XLDataType.Number;

        return OfFormat(format) ?? XLDataType.Number;
    }

    /// <summary>The kind of a format code, or <c>null</c> when nothing in it decides one.</summary>
    internal static XLDataType? OfFormat(string format)
    {
        var length = format.Length;
        var i = 0;
        while (i < length)
        {
            var c = char.ToLowerInvariant(format[i]);
            if (c == '[' && IsElapsedTime(format, i))
                return XLDataType.TimeSpan;

            if (c is '"' or '[')
            {
                i = IndexPastSection(format, i, c);
                if (i == -1)
                    return null;
                continue;
            }

            var result = ClassifyFormatChar(c, format, i, length);
            if (result.HasValue)
                return result.Value;
            i++;
        }

        return null;
    }

    /// <summary>
    /// The index just past the end of a quoted literal or a bracketed section that opens at
    /// <paramref name="openIndex"/>, or -1 when the section is never closed.
    /// </summary>
    private static int IndexPastSection(string format, int openIndex, char open)
    {
        // #1742 We need to skip locale prefixes in DateTime formats [...]
        var close = open == '[' ? ']' : '"';
        var closeIndex = format.IndexOf(close, openIndex + 1);
        return closeIndex == -1 ? -1 : closeIndex + 1;
    }

    /// <summary>
    /// Is the bracketed section that opens at <paramref name="openIndex"/> an elapsed time, such as
    /// <c>[h]</c>, <c>[mm]</c> or <c>[ss]</c>? It shows a duration with no date (#1266).
    /// </summary>
    private static bool IsElapsedTime(string format, int openIndex)
    {
        var closeIndex = format.IndexOf(']', openIndex + 1);
        if (closeIndex <= openIndex + 1)
            return false;

        var unit = char.ToLowerInvariant(format[openIndex + 1]);
        if (unit is not ('h' or 'm' or 's'))
            return false;

        for (var j = openIndex + 2; j < closeIndex; j++)
        {
            if (char.ToLowerInvariant(format[j]) != unit)
                return false;
        }

        return true;
    }

    private static XLDataType? ClassifyFormatChar(char c, string format, int i, int length)
    {
        return c switch
        {
            '0' or '#' or '?' => XLDataType.Number,
            'y' or 'd' => XLDataType.DateTime,
            'h' or 's' => XLDataType.TimeSpan,
            'm' => ResolveMonthOrMinute(format, i, length),
            _ => null
        };
    }

    private static XLDataType ResolveMonthOrMinute(string format, int i, int length)
    {
        for (var j = i + 1; j < length; j++)
        {
            var cj = char.ToLowerInvariant(format[j]);
            switch (cj)
            {
                case 'm':
                    continue;
                case 's':
                    return XLDataType.TimeSpan;
                case >= 'a' and <= 'z' or >= '0' and <= '9':
                    return XLDataType.DateTime;
            }
        }

        return XLDataType.DateTime;
    }
}
