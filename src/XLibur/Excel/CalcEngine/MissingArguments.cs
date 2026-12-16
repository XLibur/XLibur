using System;
using System.Collections.Generic;

namespace XLibur.Excel.CalcEngine;

/// <summary>
/// How Excel passes an argument written empty, as in <c>EDATE(,1)</c>, to a function of the
/// Analysis ToolPak: as missing, not as a blank value. Missing among the first
/// <paramref name="Required"/> arguments, it is <c>#N/A</c>, and Excel answers as it does for
/// <c>#N/A</c> written in its place. A later one takes its value in <paramref name="Defaults"/>, or
/// is left out when it is last. A missing argument is <see cref="AnyValue.Missing"/>: a blank value,
/// such as an empty cell read through <c>VLOOKUP</c> or an array formula, is not missing.
/// </summary>
internal sealed record MissingArguments(int Required, IReadOnlyDictionary<int, double>? Defaults = null)
{
    /// <summary>
    /// The arguments as the function reads them, with each missing one replaced. The trailing ones
    /// left out are cut off.
    /// </summary>
    public Span<AnyValue> Pass(Span<AnyValue> args)
    {
        var length = args.Length;
        for (var i = args.Length - 1; i >= 0; --i)
        {
            if (!args[i].IsMissing)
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
}
