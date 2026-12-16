using System;
using System.Collections.Generic;

namespace XLibur.Excel.CalcEngine.Functions;

/// <summary>
/// The code <c>CELL("format")</c> gives a number format, as Excel 16 does (#1372). The rules
/// below are read off the formats in <c>CellFormatCodes.tsv</c>, which Excel recorded.
/// </summary>
/// <remarks>
/// Only the first section decides the code. A format with a date or time token takes the code of
/// the longest pattern in <see cref="DateCodes"/> that its date and time tokens start with, else
/// <c>G</c>. A number format is <c>C</c> with a <c>$</c>, <c>S</c> with an exponent, <c>P</c> with
/// a <c>%</c>, <c>,</c> with a thousands separator, else <c>F</c>, in that order, followed by the
/// count of digits after the decimal point, at most 15. A fraction, or a section with no digit, is
/// <c>G</c>. Then <c>-</c> follows when the first or second of two or more sections has a color,
/// and <c>()</c> when the first section has a parenthesis.
/// </remarks>
internal static class CellFormatCode
{
    private enum DatePart : byte
    {
        Day,
        Month,
        Year,
        Hour,
        Minute,
        Second,
        AmPm,
        Other,
    }

    /// <summary>
    /// The format text of each built-in format id, as Excel gives it in English (United States).
    /// A file holds no text for these, only the id.
    /// </summary>
    private static readonly Dictionary<int, string> BuiltInFormats = new()
    {
        [1] = "0",
        [2] = "0.00",
        [3] = "#,##0",
        [4] = "#,##0.00",
        [5] = "$#,##0_);($#,##0)",
        [6] = "$#,##0_);[Red]($#,##0)",
        [7] = "$#,##0.00_);($#,##0.00)",
        [8] = "$#,##0.00_);[Red]($#,##0.00)",
        [9] = "0%",
        [10] = "0.00%",
        [11] = "0.00E+00",
        [12] = "# ?/?",
        [13] = "# ??/??",
        [14] = "m/d/yyyy",
        [15] = "d-mmm-yy",
        [16] = "d-mmm",
        [17] = "mmm-yy",
        [18] = "h:mm AM/PM",
        [19] = "h:mm:ss AM/PM",
        [20] = "h:mm",
        [21] = "h:mm:ss",
        [22] = "m/d/yyyy h:mm",
        [37] = "#,##0 ;(#,##0)",
        [38] = "#,##0 ;[Red](#,##0)",
        [39] = "#,##0.00;(#,##0.00)",
        [40] = "#,##0.00;[Red](#,##0.00)",
        [45] = "mm:ss",
        [46] = "[h]:mm:ss",
        [47] = "mmss.0",
        [48] = "##0.0E+0",
        [49] = "@",
    };

    private static readonly (DatePart[] Pattern, string Code)[] DateCodes =
    [
        ([DatePart.Day, DatePart.Month, DatePart.Year], "D1"),
        ([DatePart.Day, DatePart.Month], "D2"),
        ([DatePart.Month, DatePart.Year], "D3"),
        ([DatePart.Month, DatePart.Day, DatePart.Year], "D4"),
        ([DatePart.Month, DatePart.Day], "D5"),
        ([DatePart.Hour, DatePart.Minute, DatePart.Second, DatePart.AmPm], "D6"),
        ([DatePart.Hour, DatePart.Minute, DatePart.AmPm], "D7"),
        ([DatePart.Hour, DatePart.Minute, DatePart.Second], "D8"),
        ([DatePart.Hour, DatePart.Minute], "D9"),
    ];

    private static readonly string[] Colors = ["Black", "Blue", "Cyan", "Green", "Magenta", "Red", "White", "Yellow"];

    internal static string Of(XLNumberFormatValue numberFormat)
    {
        if (!string.IsNullOrEmpty(numberFormat.Format))
            return Of(numberFormat.Format);

        return Of(BuiltInFormats.GetValueOrDefault(numberFormat.NumberFormatId, "General"));
    }

    internal static string Of(string format)
    {
        var first = Section.Read(format, 0, out var next);
        var second = next < format.Length ? Section.Read(format, next, out _) : null;

        var code = first.Code();
        if (second is not null && (first.HasColor || second.HasColor))
            code += "-";
        if (first.HasParenthesis)
            code += "()";

        return code;
    }

    /// <summary>What one section of a number format has that decides its code.</summary>
    private sealed class Section
    {
        private readonly List<DatePart> _dateParts = [];
        private bool _hasDateToken;
        private bool _hasGeneral;
        private bool _hasCurrency;
        private bool _hasExponent;
        private bool _hasPercent;
        private bool _hasThousands;
        private bool _hasSlash;
        private bool _hasDecimalPoint;
        private int _digits;
        private int _decimals;

        public bool HasColor { get; private set; }

        public bool HasParenthesis { get; private set; }

        /// <summary>
        /// Reads the section that starts at <paramref name="start"/>, and sets <paramref name="next"/>
        /// to where the next one starts, past the end when there is none.
        /// </summary>
        public static Section Read(string format, int start, out int next)
        {
            var section = new Section();
            var i = start;
            while (i < format.Length && format[i] != ';')
                i = section.ReadToken(format, i);

            section.ResolveMinutes();
            next = i + 1;
            return section;
        }

        public string Code()
        {
            if (_hasGeneral)
                return "G";

            if (_hasDateToken)
                return DateCode();

            if (_digits == 0 || _hasSlash)
                return "G";

            var letter = _hasCurrency ? "C"
                : _hasExponent ? "S"
                : _hasPercent ? "P"
                : _hasThousands ? ","
                : "F";
            return letter + Math.Min(_decimals, 15);
        }

        private string DateCode()
        {
            var code = "G";
            var matched = 0;
            foreach (var (pattern, patternCode) in DateCodes)
            {
                if (pattern.Length > matched && StartsWith(pattern))
                    (code, matched) = (patternCode, pattern.Length);
            }

            return code;
        }

        private bool StartsWith(DatePart[] pattern)
        {
            if (_dateParts.Count < pattern.Length)
                return false;

            for (var i = 0; i < pattern.Length; ++i)
            {
                if (_dateParts[i] != pattern[i])
                    return false;
            }

            return true;
        }

        /// <summary>Reads the token at <paramref name="i"/>, and returns where the next one starts.</summary>
        private int ReadToken(string format, int i)
        {
            var c = format[i];
            switch (char.ToLowerInvariant(c))
            {
                case '"':
                    var close = EndOf(format, '"', i);
                    // Excel stores "$" as a bare $, so it is the currency sign. "US$" is not.
                    if (close == i + 2 && format[i + 1] == '$')
                        _hasCurrency = true;
                    return close + 1;
                case '\\':
                    if (i + 1 < format.Length && format[i + 1] == '(')
                        HasParenthesis = true;
                    return i + 2;
                case '_' or '*':
                    return i + 2;
                case '[':
                    var end = EndOf(format, ']', i);
                    ReadBracket(format.AsSpan(i + 1, Math.Max(end - i - 1, 0)));
                    return end + 1;
                case '(':
                    HasParenthesis = true;
                    break;
                case '$':
                    _hasCurrency = true;
                    break;
                case '%':
                    _hasPercent = true;
                    break;
                case '/':
                    _hasSlash = true;
                    break;
                case '.':
                    _hasDecimalPoint = true;
                    break;
                case ',':
                    if (!_hasDecimalPoint && _digits > 0 && i + 1 < format.Length && format[i + 1] is '0' or '#' or '?')
                        _hasThousands = true;
                    break;
                case '0' or '#' or '?':
                    _digits++;
                    if (_hasDecimalPoint && !_hasExponent)
                        _decimals++;
                    break;
                case 'e' when i + 1 < format.Length && format[i + 1] is '+' or '-':
                    _hasExponent = true;
                    return i + 2;
                case 'g' when string.Compare(format, i, "General", 0, 7, StringComparison.OrdinalIgnoreCase) == 0:
                    _hasGeneral = true;
                    return i + 7;
                case 'a' when string.Compare(format, i, "AM/PM", 0, 5, StringComparison.OrdinalIgnoreCase) == 0:
                    AddDatePart(DatePart.AmPm);
                    return i + 5;
                case 'a' when string.Compare(format, i, "A/P", 0, 3, StringComparison.OrdinalIgnoreCase) == 0:
                    AddDatePart(DatePart.AmPm);
                    return i + 3;
                case 'd' or 'm' or 'y' or 'e' or 'b' or 'h' or 's' or 'g':
                    AddDatePart(char.ToLowerInvariant(c) switch
                    {
                        'd' => DatePart.Day,
                        'm' => DatePart.Month,
                        'y' or 'e' or 'b' => DatePart.Year,
                        'h' => DatePart.Hour,
                        's' => DatePart.Second,
                        _ => DatePart.Other,
                    });
                    return SkipRun(format, i);
            }

            return i + 1;
        }

        /// <summary>
        /// A color, a condition, an elapsed time such as <c>[h]</c>, or a locale or currency tag
        /// such as <c>[$-409]</c>. Excel reads a locale tag in a date format as a day:
        /// <c>[$-409]mmm-yy</c> is <c>D1</c>, and <c>[$-409]d-mmm-yy</c> is <c>G</c>.
        /// </summary>
        private void ReadBracket(ReadOnlySpan<char> content)
        {
            if (content.StartsWith("$"))
            {
                _dateParts.Add(DatePart.Day);
                return;
            }

            if (DateFormatShape.IsElapsedToken(content))
            {
                AddDatePart(DatePart.Other);
                return;
            }

            foreach (var color in Colors)
            {
                if (content.Equals(color, StringComparison.OrdinalIgnoreCase))
                    HasColor = true;
            }

            if (content.StartsWith("Color", StringComparison.OrdinalIgnoreCase))
                HasColor = true;
        }

        private void AddDatePart(DatePart part)
        {
            _dateParts.Add(part);
            _hasDateToken = true;
        }

        /// <summary>
        /// An <c>m</c> after an hour or before a second is a minute, as in <c>h:mm</c> and
        /// <c>mm:ss</c>.
        /// </summary>
        private void ResolveMinutes()
        {
            for (var i = 0; i < _dateParts.Count; ++i)
            {
                if (_dateParts[i] != DatePart.Month)
                    continue;

                var afterHour = i > 0 && _dateParts[i - 1] is DatePart.Hour or DatePart.Other;
                var beforeSecond = i + 1 < _dateParts.Count && _dateParts[i + 1] == DatePart.Second;
                if (afterHour || beforeSecond)
                    _dateParts[i] = DatePart.Minute;
            }
        }

        /// <summary>A run of one letter, such as <c>yyyy</c>, is one token.</summary>
        private static int SkipRun(string format, int i)
        {
            var letter = char.ToLowerInvariant(format[i]);
            var end = i + 1;
            while (end < format.Length && char.ToLowerInvariant(format[end]) == letter)
                end++;

            return end;
        }

        private static int EndOf(string format, char close, int open)
        {
            var end = format.IndexOf(close, open + 1);
            return end < 0 ? format.Length : end;
        }
    }
}
