using System;
using System.Collections.Generic;

namespace XLibur.Excel.CalcEngine;

/// <summary>
/// How Excel passes an argument written empty, as in <c>EDATE(,1)</c>, to a function of the
/// Analysis ToolPak: as missing, not as a blank value. Missing among the first
/// <paramref name="Required"/> arguments, it is <c>#N/A</c>, and Excel answers as it does for
/// <c>#N/A</c> written in its place. A later one takes its value in <paramref name="Defaults"/>, or
/// is left out when it is last. Only the formula tells a missing argument: a blank value, such as
/// an empty cell read through <c>VLOOKUP</c> or an array formula, is not missing.
/// </summary>
internal sealed record MissingArguments(int Required, IReadOnlyDictionary<int, double>? Defaults = null)
{
    /// <summary>
    /// How many arguments a mask of the arguments written empty covers, one bit each.
    /// </summary>
    public const int MaskSize = 32;

    /// <summary>
    /// The arguments as the function reads them, with each one written empty, a bit of
    /// <paramref name="writtenEmpty"/> by index, replaced. The trailing ones left out are cut off.
    /// </summary>
    public Span<AnyValue> Pass(Span<AnyValue> args, uint writtenEmpty)
    {
        var length = args.Length;
        for (var i = args.Length - 1; i >= 0; --i)
        {
            if (!IsSet(writtenEmpty, i))
                continue;

            if (i < Required)
                args[i] = XLError.NoValueAvailable;
            else if (Defaults is not null && Defaults.TryGetValue(i, out var value))
                args[i] = value;
            else if (i == length - 1)
                length = i;
        }

        return args[..length];
    }

    /// <summary>
    /// Sets bit <paramref name="index"/> of <paramref name="mask"/> when it is covered.
    /// </summary>
    public static uint With(uint mask, int index) => index < MaskSize ? mask | (1u << index) : mask;

    private static bool IsSet(uint mask, int index) => index < MaskSize && (mask & (1u << index)) != 0;
}
