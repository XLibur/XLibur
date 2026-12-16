using System;
using System.Collections.Generic;

namespace XLibur.Excel.CalcEngine;

/// <summary>
/// How Excel passes an argument written empty, as in <c>EDATE(,1)</c>, to a function of the
/// Analysis ToolPak: as missing, not as a blank value. Missing among the first
/// <paramref name="Required"/> arguments, it is <c>#N/A</c>, and Excel answers as it does for
/// <c>#N/A</c> written in its place. A later one takes its value in <paramref name="Defaults"/>, or
/// is left out wherever it is, so <c>GCD(4,,6)</c> is <c>GCD(4,6)</c>. A missing argument is
/// <see cref="AnyValue.Missing"/>: a blank value, such as an empty cell read through <c>VLOOKUP</c>
/// or an array formula, is not missing.
/// </summary>
internal sealed record MissingArguments(int Required, IReadOnlyDictionary<int, double>? Defaults = null)
{
    /// <summary>
    /// The arguments as the function reads them, with each missing one replaced or left out.
    /// </summary>
    public Span<AnyValue> Pass(Span<AnyValue> args)
    {
        var length = 0;
        for (var i = 0; i < args.Length; ++i)
        {
            if (args[i].IsMissing)
            {
                if (i < Required)
                    args[i] = XLError.NoValueAvailable;
                else if (Defaults is not null && Defaults.TryGetValue(i, out var value))
                    args[i] = value;
                else
                    continue;
            }

            args[length++] = args[i];
        }

        return args[..length];
    }
}
