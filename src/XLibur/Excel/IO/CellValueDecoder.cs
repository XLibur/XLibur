using System;
using System.Globalization;
using XLibur.Excel.CalcEngine;
using XLibur.Excel.Coordinates;
using XLibur.Extensions;
using XLibur.Utils;

namespace XLibur.Excel.IO;

/// <summary>The cell types of the <c>t</c> attribute of a <c>&lt;c&gt;</c>.</summary>
internal enum CellKind : byte
{
    Number,
    SharedString,
    Boolean,
    Error,
    String,
    InlineString,
    Date
}

/// <summary>
/// The rules by which a cell's raw text becomes an <see cref="XLCellValue"/>. Every function is pure:
/// none touches a slice or a worksheet, so a caller decides where the value goes.
/// </summary>
internal static class CellValueDecoder
{
    /// <summary>
    /// The ISO 8601 forms a date cell (<c>t="d"</c>) is read in. The seconds take an optional
    /// fraction, and the time an optional <c>Z</c>; a date with neither seconds nor fraction failed
    /// the load (#1097).
    /// </summary>
    private static readonly string[] DateCellFormats =
    [
        "yyyy'-'MM'-'dd'T'HH':'mm':'ss.FFFFFFF", "yyyy'-'MM'-'dd'T'HH':'mm':'ss.FFFFFFF'Z'",
        "yyyy'-'MM'-'dd'T'HH':'mm", "yyyy'-'MM'-'dd'T'HH':'mm'Z'", "yyyy'-'MM'-'dd"
    ];

    /// <summary>
    /// The time of day alone that ECMA-376 Part 1 §18.17.4 also allows in a date cell. Excel reads
    /// it as the serial of that time on day zero, so <c>12:00</c> is 0.5 (#1154).
    /// </summary>
    private static readonly string[] TimeCellFormats = ["HH':'mm':'ss.FFFFFFF", "HH':'mm"];

    /// <summary>The most fraction digits <see cref="DateCellFormats"/> can parse.</summary>
    private const int MaxFractionDigits = 7;

    /// <summary>
    /// The earliest date a cell holds: <see cref="DateTime.ToOADate"/> refuses an earlier one.
    /// </summary>
    private static readonly DateTime MinCellDate = new(100, 1, 1, 0, 0, 0, DateTimeKind.Unspecified);

    /// <summary>
    /// Maps the <c>t</c> attribute to a cell kind. Dispatches on length first so the single-character
    /// forms — which is all Excel writes for the bulk of a sheet — avoid any sequence comparison.
    /// An absent attribute is <see cref="CellKind.Number"/>, and is handled by the caller's default.
    /// </summary>
    /// <exception cref="FormatException">The attribute names no cell type.</exception>
    internal static CellKind ParseKind(ReadOnlySpan<char> t)
    {
        switch (t.Length)
        {
            case 1:
                switch (t[0])
                {
                    case 's': return CellKind.SharedString;
                    case 'n': return CellKind.Number;
                    case 'b': return CellKind.Boolean;
                    case 'e': return CellKind.Error;
                    case 'd': return CellKind.Date;
                }

                break;

            case 3:
                if (t.SequenceEqual("str"))
                    return CellKind.String;
                break;

            case 9:
                if (t.SequenceEqual("inlineStr"))
                    return CellKind.InlineString;
                break;
        }

        throw new FormatException("Unknown cell type.");
    }

    /// <summary>
    /// The value of a numeric cell (<c>t="n"</c> or no <c>t</c>), given the
    /// <see cref="NumberFormatKind"/> of its format. The value counts from 1900, as the file's serial
    /// does in that date system.
    /// </summary>
    /// <returns>False when the text is not a number, and the cell then has no value.</returns>
    /// <exception cref="PartStructureException">The number is not finite.</exception>
    internal static bool TryDecodeNumber(ReadOnlySpan<char> text, XLDataType numberKind, out XLCellValue value)
    {
        if (!TryParseOoxmlDouble(text, out var number))
        {
            value = Blank.Value;
            return false;
        }

        // A literal like 1e309 is well-formed and parses to infinity, which no cell can hold.
        // Reject it deliberately: letting it through means XLCellValue's own precondition escapes
        // the public constructor as an ArgumentException naming the internal parameter 'number',
        // which tells a caller nothing about the file being at fault (D29).
        if (!double.IsFinite(number))
            throw PartStructureException.CellValueOutOfRange(text.ToString());

        // The number format says "this is a date", but the number may be one no date can be made
        // from — a cell holding 1e308 formatted as a date is well-formed OOXML, and Excel keeps it
        // as a number and renders ####. Typing it DateTime anyway loaded without complaint and
        // then threw ArgumentException("Not a legal OleAut date.") out of SaveAs, because
        // CellXmlWriter asked for GetDateTime() on the way out and DateTime.FromOADate refuses.
        // The writer now writes the serial itself, but GetDateTime() on such a cell would still
        // throw, so the range is checked here, with the same predicate XLCellValue.TryConvert
        // already uses (D39).
        if (numberKind is XLDataType.DateTime or XLDataType.TimeSpan && !number.IsValidOADateNumber())
            numberKind = XLDataType.Number;

        var cellNumber = numberKind switch
        {
            XLDataType.DateTime => XLCellValue.FromSerialDateTime(number),
            XLDataType.TimeSpan => XLCellValue.FromSerialTimeSpan(number),
            _ => number
        };
        value = cellNumber.ZeroIfSubnormal();
        return true;
    }

    /// <summary>
    /// Whether a date serial read from a 1904 workbook stays a date once counted from 1900.
    /// </summary>
    /// <remarks>
    /// A file serial near the end of the date range is past it in the 1900 date system, the one
    /// XLCellValue counts in. Like any number no date can be made from, it stays a number (D39).
    /// </remarks>
    internal static bool CanCountFrom1904(double fileSerial) =>
        CellXmlWriter.FromFileSerialDateTime(fileSerial, use1904DateSystem: true).IsValidOADateNumber();

    /// <summary>
    /// The value of a numeric cell of a 1904 workbook, from the one <see cref="TryDecodeNumber"/>
    /// gave: a date counted from 1900, or the plain number when <see cref="CanCountFrom1904"/> is
    /// false. Any other value is returned as it is.
    /// </summary>
    internal static XLCellValue ShiftFrom1904(XLCellValue loaded)
    {
        if (!loaded.IsDateTime)
            return loaded;

        var fileSerial = loaded.GetUnifiedNumber();
        return CanCountFrom1904(fileSerial)
            ? XLCellValue.FromSerialDateTime(CellXmlWriter.FromFileSerialDateTime(fileSerial, use1904DateSystem: true))
            : fileSerial;
    }

    /// <summary>The index of a shared string, or false, and the cell then holds empty text.</summary>
    internal static bool TryParseSharedStringIndex(ReadOnlySpan<char> text, out int index) =>
        TryParseOoxmlNonNegativeInt(text, out index);

    internal static bool DecodeBoolean(ReadOnlySpan<char> text) =>
        text.SequenceEqual("1") || text.Equals("TRUE", StringComparison.OrdinalIgnoreCase);

    /// <returns>False when the text names no error, and the cell then has no value.</returns>
    internal static bool TryDecodeError(ReadOnlySpan<char> text, out XLError error) =>
        XLErrorParser.TryParseError(text.ToString(), out error);

    /// <summary>The value of a date cell (<c>t="d"</c>).</summary>
    /// <exception cref="PartStructureException">The text is neither a date nor a time.</exception>
    internal static XLCellValue DecodeDate(ReadOnlySpan<char> text, string sheetName, Point cell)
    {
        const DateTimeStyles styles = DateTimeStyles.AllowLeadingWhite | DateTimeStyles.AllowTrailingWhite;
        var value = text.ToString();
        var truncated = TruncateFraction(value);
        if (DateTime.TryParseExact(truncated, DateCellFormats, XLHelper.ParseCulture, styles, out var date)
            && date >= MinCellDate)
            return date;

        if (DateTime.TryParseExact(truncated, TimeCellFormats, XLHelper.ParseCulture,
                styles | DateTimeStyles.NoCurrentDateDefault, out var time))
            return XLCellValue.FromSerialDateTime(time.TimeOfDay.TotalDays);

        throw PartStructureException.InvalidCellDate($"'{sheetName}'!{cell}", value);
    }

    /// <summary>The text of a <c>t="str"</c> cell.</summary>
    internal static string DecodeText(ReadOnlySpan<char> text) => XmlEncoder.DecodeString(text);

    /// <summary>
    /// Drops the fraction digits past the seventh, which .NET cannot parse. ECMA-376 says a fraction
    /// should have at most three, and the cell's serial holds about a millisecond anyway (#1154).
    /// </summary>
    private static string TruncateFraction(string value)
    {
        var dot = value.IndexOf('.');
        if (dot < 0)
            return value;

        var end = dot + 1;
        while (end < value.Length && char.IsAsciiDigit(value[end]))
            end++;

        return end - dot - 1 <= MaxFractionDigits
            ? value
            : string.Concat(value.AsSpan(0, dot + 1 + MaxFractionDigits), value.AsSpan(end));
    }

    // Exact power-of-10 divisors for up to 18 fraction digits. Using these instead of
    // Math.Pow(10, -n) ensures bit-exact results matching double.TryParse for simple decimals.
    private static readonly double[] Pow10 =
    [
        1E0, 1E1, 1E2, 1E3, 1E4, 1E5, 1E6, 1E7, 1E8, 1E9,
        1E10, 1E11, 1E12, 1E13, 1E14, 1E15, 1E16, 1E17, 1E18
    ];

    /// <summary>
    /// The largest mantissa every integer up to which a double holds exactly (2^53). A mantissa no
    /// larger, divided by an exact power of ten, is rounded once, so the result is the double
    /// nearest the decimal, as <see cref="double.TryParse(string, out double)"/> gives.
    /// </summary>
    private const long MaxExactMantissa = 1L << 53;

    /// <summary>
    /// Fast-path double parser for OOXML numeric cell values. Handles the common forms
    /// produced by Excel: optional minus, digits with optional decimal point.
    /// Falls back to <see cref="double.TryParse(string, NumberStyles, IFormatProvider, out double)"/>
    /// for exponents, leading whitespace, leading '+', overflow, or any non-standard format.
    /// </summary>
    private static bool TryParseOoxmlDouble(ReadOnlySpan<char> s, out double result)
    {
        var len = s.Length;
        if (len == 0)
        {
            result = 0;
            return false;
        }

        var i = 0;
        var first = s[0];

        // Leading whitespace, '+', or exponent numbers → fall back (rare in OOXML).
        if (first == ' ' || first == '+')
            return double.TryParse(s, XLHelper.NumberStyle, XLHelper.ParseCulture, out result);

        // Optional leading minus.
        bool negative = false;
        if (first == '-')
        {
            negative = true;
            i++;
            if (i >= len) { result = 0; return false; }
        }

        // Integer part — accumulate in long for exact precision.
        long mantissa = 0;
        var integerDigits = ScanDigits(s, ref i, ref mantissa);
        var fractionDigits = ScanFractionDigits(s, ref i, ref mantissa);
        var totalDigits = integerDigits + fractionDigits;

        // Must have consumed at least one digit and ALL characters.
        // Any remaining chars (exponent, whitespace, etc.) → fall back.
        // A mantissa above 2^53 is rounded once on its way to a double and again by the division,
        // which can land one bit off the nearest double: Excel's 9420.1999999999989 loaded as
        // 9420.199999999999 (#741). Excel writes up to 17 significant digits, so those fall back.
        if (totalDigits == 0 || i != len || totalDigits > 18 || mantissa > MaxExactMantissa)
            return double.TryParse(s, XLHelper.NumberStyle, XLHelper.ParseCulture, out result);

        result = AssembleDouble(mantissa, fractionDigits, negative);
        return true;
    }

    /// <summary>
    /// Consume an optional fractional part - a '.' and the digits after it - starting at
    /// <paramref name="i"/>, folding the digits into <paramref name="mantissa"/>. Returns the number
    /// of fraction digits consumed, zero when there is no '.'.
    /// </summary>
    private static int ScanFractionDigits(ReadOnlySpan<char> s, ref int i, ref long mantissa)
    {
        if (i >= s.Length || s[i] != '.')
            return 0;

        i++;
        return ScanDigits(s, ref i, ref mantissa);
    }

    /// <summary>
    /// Assemble the double using exact division by a power of ten.
    /// </summary>
    private static double AssembleDouble(long mantissa, int fractionDigits, bool negative)
    {
        double d = fractionDigits == 0
            ? mantissa
            : mantissa / Pow10[fractionDigits];

        return negative ? -d : d;
    }

    /// <summary>
    /// Consume the run of ASCII digits starting at <paramref name="i"/>, folding them into
    /// <paramref name="mantissa"/>. Advances <paramref name="i"/> past the digits and returns the
    /// number of digits consumed.
    /// </summary>
    private static int ScanDigits(ReadOnlySpan<char> s, ref int i, ref long mantissa)
    {
        var start = i;
        var len = s.Length;
        while (i < len && (uint)(s[i] - '0') <= 9)
        {
            mantissa = mantissa * 10 + (s[i] - '0');
            i++;
        }

        return i - start;
    }

    /// <summary>
    /// Fast-path parser for non-negative integer strings as found in OOXML shared string
    /// indices and similar attributes. Only accepts pure ASCII digit sequences with no
    /// whitespace or signs.
    /// </summary>
    internal static bool TryParseOoxmlNonNegativeInt(ReadOnlySpan<char> s, out int result)
    {
        result = 0;
        var len = s.Length;
        if (len == 0)
            return false;

        // Guard: strings with >9 digits cannot fit in a non-negative int (max 2,147,483,647 = 10 digits).
        // Fall back to the full parser which handles overflow correctly.
        if (len > 9)
            return int.TryParse(s, XLHelper.NumberStyle, XLHelper.ParseCulture, out result);

        for (var i = 0; i < len; i++)
        {
            var digit = (uint)(s[i] - '0');
            if (digit > 9)
            {
                // Not a pure digit string — fall back to full parser.
                return int.TryParse(s, XLHelper.NumberStyle, XLHelper.ParseCulture, out result);
            }

            result = result * 10 + (int)digit;
        }

        return true;
    }
}
