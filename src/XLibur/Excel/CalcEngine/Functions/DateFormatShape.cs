using System;

namespace XLibur.Excel.CalcEngine.Functions;

/// <summary>
/// What TEXT needs to know about the date and time tokens of a number format, beyond what
/// <see cref="ExcelNumberFormat.NumberFormat"/> tells.
/// </summary>
/// <param name="HasSubSeconds">The format shows fractions of a second, such as <c>ss.00</c>.</param>
/// <param name="IsElapsedOnly">
/// Every section with a date or time token has one elapsed token (<c>[h]</c>, <c>[mm]</c> or
/// <c>[ss]</c>) and nothing else that reads the date. Excel shows such a format as a count, so it
/// has no date limit: <c>TEXT(3000000,"[h]")</c> is 72000000 and <c>TEXT(-1,"[h]")</c> is -24.
/// </param>
internal readonly record struct DateFormatShape(bool HasSubSeconds, bool IsElapsedOnly)
{
    internal static DateFormatShape Of(string format)
    {
        var hasSubSeconds = false;
        var anyElapsed = false;
        var allElapsed = true;
        var elapsed = 0;
        var others = 0;
        for (var i = 0; i < format.Length; i++)
        {
            var c = format[i];
            switch (c)
            {
                case '"':
                    i = EndOf(format, '"', i);
                    break;
                case '\\' or '_' or '*':
                    i++;
                    break;
                case '[':
                    var end = EndOf(format, ']', i);
                    if (IsElapsedToken(format.AsSpan(i + 1, end - i - 1)))
                        elapsed++;
                    i = end;
                    break;
                case ';':
                    EndSection();
                    break;
                case '.' when i + 1 < format.Length && format[i + 1] == '0':
                    hasSubSeconds = true;
                    others++;
                    break;
                default:
                    if ("0#?yYmMdDhHsSeEgGbBaApP".Contains(c))
                        others++;
                    break;
            }
        }

        EndSection();
        return new DateFormatShape(hasSubSeconds, anyElapsed && allElapsed);

        void EndSection()
        {
            if (elapsed == 1 && others == 0)
                anyElapsed = true;
            else if (elapsed > 0 || others > 0)
                allElapsed = false;

            elapsed = 0;
            others = 0;
        }
    }

    private static int EndOf(string format, char close, int open)
    {
        var end = format.IndexOf(close, open + 1);
        return end < 0 ? format.Length : end;
    }

    private static bool IsElapsedToken(ReadOnlySpan<char> token)
    {
        if (token.IsEmpty || char.ToLowerInvariant(token[0]) is not ('h' or 'm' or 's'))
            return false;

        foreach (var c in token)
        {
            if (char.ToLowerInvariant(c) != char.ToLowerInvariant(token[0]))
                return false;
        }

        return true;
    }
}
