using System;
using System.Collections.Generic;
using System.Linq;

namespace XLibur.Excel.CalcEngine;

/// <summary>
/// Whether an operator inside an argument of a function implicitly intersects a range operand, in
/// the normal formula of a cell. Excel 16 decides it by the parameter, and shows the decision as
/// the <c>@</c> it adds to a formula entered through <c>Range.Formula</c>.
/// </summary>
internal enum ArgumentContext : byte
{
    /// <summary>
    /// As where the function is called: <c>=SUM(A1:A3+1)</c> is <c>=SUM(@A1:A3+1)</c>, and inside
    /// <c>SUMPRODUCT</c> the <c>ABS</c> of <c>=SUMPRODUCT(ABS(A1:A3-2))</c> keeps the array.
    /// </summary>
    Inherit,

    /// <summary>
    /// Never, the parameter takes an array: <c>=SUMPRODUCT(A1:A3+1)</c> adds all three.
    /// </summary>
    Array,

    /// <summary>
    /// Always, even inside a parameter that takes an array: <c>=SUMPRODUCT(IF(A1:A3>0,1,0))</c> is
    /// <c>=SUMPRODUCT(IF(@A1:A3>0,1,0))</c>.
    /// </summary>
    Value,
}

/// <summary>
/// The <see cref="ArgumentContext"/> of each parameter of a function that has one other than
/// <see cref="ArgumentContext.Inherit"/>, as Excel 16 recorded them.
/// </summary>
/// <remarks>
/// <c>tools/excel-conformance/Record-ImplicitIntersection.ps1</c> records them, and
/// <c>ArgumentContextTests</c> compares this table with the recording.
/// </remarks>
internal static class ArgumentContexts
{
    /// <summary>
    /// One letter a parameter: <c>A</c> array, <c>V</c> value, <c>I</c> inherit. The last letter is
    /// also every later parameter.
    /// </summary>
    private static readonly Dictionary<string, string> Recorded = new(StringComparer.OrdinalIgnoreCase)
    {
        ["AGGREGATE"] = "IIAI",
        ["ARRAYTOTEXT"] = "AI",
        ["BYCOL"] = "AV",
        ["BYROW"] = "AV",
        ["CHISQ.TEST"] = "A",
        ["CHITEST"] = "A",
        ["CHOOSE"] = "V",
        ["CHOOSECOLS"] = "AV",
        ["CHOOSEROWS"] = "AV",
        ["COLUMNS"] = "A",
        ["CORREL"] = "A",
        ["COVAR"] = "A",
        ["COVARIANCE.P"] = "A",
        ["COVARIANCE.S"] = "A",
        ["DROP"] = "AV",
        ["EXPAND"] = "AV",
        ["F.TEST"] = "A",
        ["FILTER"] = "AAV",
        ["FORECAST"] = "IA",
        ["FORECAST.LINEAR"] = "IA",
        ["FREQUENCY"] = "A",
        ["FTEST"] = "A",
        ["GROWTH"] = "AAAV",
        ["HLOOKUP"] = "V",
        ["HSTACK"] = "A",
        ["HYPERLINK"] = "V",
        ["IF"] = "V",
        ["IFERROR"] = "V",
        ["IFNA"] = "V",
        ["IFS"] = "V",
        ["INDEX"] = "AV",
        ["INTERCEPT"] = "A",
        ["IRR"] = "AI",
        ["LINEST"] = "AAV",
        ["LOGEST"] = "AAV",
        ["LOOKUP"] = "IA",
        ["MAKEARRAY"] = "V",
        ["MAP"] = "AV",
        ["MDETERM"] = "A",
        ["MINVERSE"] = "A",
        ["MIRR"] = "AI",
        ["MMULT"] = "A",
        ["MODE"] = "A",
        ["MODE.MULT"] = "A",
        ["MODE.SNGL"] = "A",
        ["PEARSON"] = "A",
        ["PROB"] = "AAI",
        ["REDUCE"] = "VAV",
        ["ROWS"] = "A",
        ["RSQ"] = "A",
        ["SCAN"] = "VAV",
        ["SEQUENCE"] = "V",
        ["SLOPE"] = "A",
        ["SORT"] = "AAAV",
        // An array to sort by and its order, for as many pairs as a call can have.
        ["SORTBY"] = "A" + string.Concat(Enumerable.Repeat("AV", 127)),
        ["STEYX"] = "A",
        ["SUMPRODUCT"] = "A",
        ["SWITCH"] = "V",
        ["T.TEST"] = "AAI",
        ["TAKE"] = "AV",
        ["TEXTSPLIT"] = "V",
        ["TOCOL"] = "AV",
        ["TOROW"] = "AV",
        ["TRANSPOSE"] = "V",
        ["TREND"] = "AAAV",
        ["TTEST"] = "AAI",
        ["UNIQUE"] = "AV",
        ["VLOOKUP"] = "V",
        ["VSTACK"] = "A",
        ["WRAPCOLS"] = "AV",
        ["WRAPROWS"] = "AV",
        ["XLOOKUP"] = "VAAV",
        ["XMATCH"] = "IAI",
    };

    /// <summary>
    /// The contexts of the parameters of <paramref name="functionName"/>, the last one standing for
    /// every later parameter. Empty for a function whose parameters all inherit.
    /// </summary>
    public static ArgumentContext[] Of(string functionName)
    {
        if (!Recorded.TryGetValue(functionName, out var letters))
            return [];

        var contexts = new ArgumentContext[letters.Length];
        for (var i = 0; i < letters.Length; ++i)
        {
            contexts[i] = letters[i] switch
            {
                'A' => ArgumentContext.Array,
                'V' => ArgumentContext.Value,
                _ => ArgumentContext.Inherit,
            };
        }

        return contexts;
    }
}
