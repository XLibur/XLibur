using System;
using System.Globalization;

#pragma warning disable S1244 // Intentional exact float comparison: equal doubles round alike without the rounding

namespace XLibur.Excel.CalcEngine;

/// <summary>
/// How the comparison operators and the criteria of COUNTIF and its kin compare two numbers.
/// Excel rounds both to 15 significant digits, half away from zero, and compares those, so
/// <c>=0.1+0.2=0.3</c> is TRUE and 1 equals 1.0000000000000038. Lookups such as MATCH, XLOOKUP
/// and VLOOKUP compare every bit and do not use this.
/// </summary>
internal static class NumberComparison
{
    /// <summary>
    /// Numbers that round alike are at most 1E-14 of the larger apart, so a pair further apart
    /// needs no rounding.
    /// </summary>
    private const double MaxRelativeDifferenceOfAlike = 1e-14;

    /// <summary>"-d.dddddddddddddddE+ddd", a number in the "E14" format.</summary>
    private const int RoundedLength = 32;

    /// <summary>"-0.0000dddddddddddddddd" or "-d.ddddddddddddddddE-ddd", a number in the "R" format.</summary>
    private const int ShortestLength = 32;

    /// <summary>A double has at most 767 significant digits, so "E766" writes it exactly.</summary>
    private const string ExactFormat = "E766";
    private const int ExactLength = 800;

    public static int Compare(double left, double right)
    {
        if (left == right)
            return 0;

        var mayRoundAlike = Math.Abs(left - right) <= Math.Max(Math.Abs(left), Math.Abs(right)) * MaxRelativeDifferenceOfAlike;
        return mayRoundAlike && RoundAlike(left, right) ? 0 : left.CompareTo(right);
    }

    private static bool RoundAlike(double left, double right)
    {
        Span<char> leftRounded = stackalloc char[RoundedLength];
        Span<char> rightRounded = stackalloc char[RoundedLength];
        return RoundTo15Digits(left, leftRounded).SequenceEqual(RoundTo15Digits(right, rightRounded));
    }

    private static ReadOnlySpan<char> RoundTo15Digits(double number, Span<char> destination)
    {
        // "E14" rounds a number halfway between two 15 digit numbers to the even one. One step
        // away from zero is past the halfway point and well short of the next one.
        if (IsHalfway(number))
            number = number > 0 ? Math.BitIncrement(number) : Math.BitDecrement(number);

        number.TryFormat(destination, out var written, "E14", CultureInfo.InvariantCulture);
        return destination[..written];
    }

    /// <summary>Is the 16th significant digit a 5 with nothing after it?</summary>
    private static bool IsHalfway(double number)
    {
        // A halfway number is at least 5E-16 of itself from every number of 15 digits, more than
        // the spacing of doubles, so the shortest text that reads back as it is its own 16
        // digits. Writing all the digits costs microseconds, so that text screens out the rest.
        Span<char> shortest = stackalloc char[ShortestLength];
        number.TryFormat(shortest, out var shortestLength, "R", CultureInfo.InvariantCulture);
        ReadOnlySpan<char> significand = shortest[..shortestLength];
        var exponentAt = significand.IndexOf('E');
        if (exponentAt >= 0)
            significand = significand[..exponentAt];

        var significantDigits = significand.TrimStart("-0.");
        if (significand[^1] != '5' || significantDigits.Length - significantDigits.Count('.') != 16)
            return false;

        Span<char> exact = stackalloc char[ExactLength];
        number.TryFormat(exact, out var exactLength, ExactFormat, CultureInfo.InvariantCulture);
        var digits = exact[..exactLength];
        digits = digits[..digits.IndexOf('E')];
        var sixteenthDigit = digits.IndexOf('.') + 15;
        return digits[sixteenthDigit] == '5' && digits[(sixteenthDigit + 1)..].IndexOfAnyExcept('0') < 0;
    }
}
