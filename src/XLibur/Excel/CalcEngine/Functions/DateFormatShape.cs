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
        var i = 0;
        while (i < format.Length)
        {
            var (kind, next) = ReadToken(format, i);
            i = next;
            switch (kind)
            {
                case TokenKind.Elapsed:
                    elapsed++;
                    break;
                case TokenKind.SubSeconds:
                    hasSubSeconds = true;
                    others++;
                    break;
                case TokenKind.DateOrDigit:
                    others++;
                    break;
                case TokenKind.SectionEnd:
                    EndSection();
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

    private enum TokenKind
    {
        Literal,
        Elapsed,
        SubSeconds,
        DateOrDigit,
        SectionEnd,
    }

    /// <summary>The kind of the token at <paramref name="start"/>, and where the next one starts.</summary>
    private static (TokenKind Kind, int Next) ReadToken(string format, int start)
    {
        var c = format[start];
        switch (c)
        {
            case '"':
                return (TokenKind.Literal, EndOf(format, '"', start) + 1);
            case '\\' or '_' or '*':
                return (TokenKind.Literal, start + 2);
            case '[':
                var end = EndOf(format, ']', start);
                var kind = IsElapsedToken(format.AsSpan(start + 1, end - start - 1)) ? TokenKind.Elapsed : TokenKind.Literal;
                return (kind, end + 1);
            case ';':
                return (TokenKind.SectionEnd, start + 1);
            case '.' when start + 1 < format.Length && format[start + 1] == '0':
                return (TokenKind.SubSeconds, start + 1);
            default:
                return ("0#?yYmMdDhHsSeEgGbBaApP".Contains(c) ? TokenKind.DateOrDigit : TokenKind.Literal, start + 1);
        }
    }

    private static int EndOf(string format, char close, int open)
    {
        var end = format.IndexOf(close, open + 1);
        return end < 0 ? format.Length : end;
    }

    internal static bool IsElapsedToken(ReadOnlySpan<char> token)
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
