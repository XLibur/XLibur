using System;
using System.Collections.Generic;
using System.Linq;

namespace XLibur.Excel.CalcEngine;

/// <summary>
/// Whether the normal formula of a cell implicitly intersects inside an argument of a function.
/// Excel 16 decides it by the parameter, and shows the decision as the <c>@</c> it adds to a
/// formula entered through <c>Range.Formula</c>.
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

    /// <summary>
    /// For a constant only: as a range where the function is called. <c>=SUM(VLOOKUP(2,A1:B3,{1,2},0))</c>
    /// is <c>VLOOKUP(2,A1:B3,@{1,2},0)</c>, where <c>=SUM(ABS({1,-2}))</c> keeps its constant.
    /// </summary>
    AsRange,
}

/// <summary>
/// The two contexts of a parameter. Excel decides them apart: <c>=SUMPRODUCT(CHOOSE(A1:A2+0,5,7))</c>
/// is <c>CHOOSE(@A1:A2+0,5,7)</c>, and <c>=SUMPRODUCT(CHOOSE({2,1},5,7))</c> keeps its constant.
/// </summary>
/// <param name="Ranges">
/// For a range under an operator, and for the array a call with <see cref="CallResult.Operand"/>
/// returns.
/// </param>
/// <param name="Constants">
/// For an array constant, which is reduced to its top-left element, and for the array any other
/// call returns.
/// </param>
/// <param name="TakesValue">
/// Whether Excel reads a range given bare as one value, in a parameter XLibur registers as taking a
/// range: it intersects it where <paramref name="Ranges"/> intersects. <c>=SUM(TRANSPOSE(G1:G3))</c>
/// is <c>=SUM(TRANSPOSE(@G1:G3))</c>, where <c>=SUM(G1:G3)</c> keeps its range.
/// </param>
internal readonly record struct ParameterContext(ArgumentContext Ranges, ArgumentContext Constants, bool TakesValue = false);

/// <summary>
/// Which context decides whether Excel writes an <c>@</c> before a call of a function, and so
/// reduces the array it returns to its top-left element.
/// </summary>
internal enum CallResult : byte
{
    /// <summary>
    /// The context of constants: <c>=SUMPRODUCT(INDEX(A1:B3,SEQUENCE(2),1))</c> is
    /// <c>INDEX(A1:B3,@SEQUENCE(2),1)</c>, and <c>=SUM(SEQUENCE(3))</c> keeps the array.
    /// </summary>
    Constant,

    /// <summary>
    /// The context of ranges: <c>=SUM(ROW(A1:A2))</c> is <c>=SUM(@ROW(A1:A2))</c>.
    /// </summary>
    Operand,

    /// <summary>
    /// As <see cref="Constant"/>, and also where a range would be intersected, as the operand of
    /// an operator or the argument for one value: <c>=SUM(CHOOSE({1,2},5,7))</c> keeps the array,
    /// and <c>=SUM(CHOOSE({1,2},5,7)+0)</c> is <c>=SUM(@CHOOSE({1,2},5,7)+0)</c>.
    /// </summary>
    Reference,
}

/// <summary>
/// The <see cref="ParameterContext"/> of each parameter of a function that has one other than
/// <see cref="ArgumentContext.Inherit"/>, and the <see cref="CallResult"/> of a function that has
/// one other than <see cref="CallResult.Constant"/>, as Excel 16 recorded them.
/// </summary>
/// <remarks>
/// <c>tools/excel-conformance/Record-ImplicitIntersection.ps1</c> records them, and
/// <c>ArgumentContextTests</c> compares these tables with the recording.
/// </remarks>
internal static class ArgumentContexts
{
    /// <summary>
    /// Two letters a parameter, its context of ranges and then of constants: <c>A</c> array,
    /// <c>V</c> value, <c>I</c> inherit, <c>R</c> as a range. The last pair is also every later
    /// parameter.
    /// </summary>
    private static readonly Dictionary<string, string> Recorded = new(StringComparer.OrdinalIgnoreCase)
    {
        ["AGGREGATE"] = "IIIIAAII",
        ["AND"] = "IA",
        ["ARRAYTOTEXT"] = "AAII",
        ["AVEDEV"] = "IA",
        ["AVERAGE"] = "IA",
        ["AVERAGEA"] = "IA",
        ["BYCOL"] = "AAVV",
        ["BYROW"] = "AAVV",
        ["CHISQ.TEST"] = "AA",
        ["CHITEST"] = "AA",
        ["CHOOSE"] = "VA",
        ["CHOOSECOLS"] = "AAVA",
        ["CHOOSEROWS"] = "AAVA",
        ["COLUMNS"] = "AA",
        ["CONCAT"] = "IA",
        ["CORREL"] = "AA",
        ["COUNT"] = "IA",
        ["COUNTA"] = "IA",
        ["COVAR"] = "AA",
        ["COVARIANCE.P"] = "AA",
        ["COVARIANCE.S"] = "AA",
        ["DEVSQ"] = "IA",
        ["DROP"] = "AAVV",
        ["EXPAND"] = "AAVVVVVA",
        ["F.TEST"] = "AA",
        ["FILTER"] = "AAAAVA",
        ["FORECAST"] = "IIAA",
        ["FORECAST.LINEAR"] = "IIAA",
        ["FREQUENCY"] = "AA",
        ["FTEST"] = "AA",
        ["FVSCHEDULE"] = "IIIA",
        ["GCD"] = "IA",
        ["GEOMEAN"] = "IA",
        ["GROWTH"] = "AAAAAAVV",
        ["HARMEAN"] = "IA",
        ["HLOOKUP"] = "VVVAVRVV",
        ["HSTACK"] = "AA",
        ["HYPERLINK"] = "VVVA",
        ["IF"] = "VA",
        ["IFERROR"] = "VA",
        ["IFNA"] = "VA",
        ["IFS"] = "VA",
        ["IMPRODUCT"] = "IA",
        ["IMSUM"] = "IA",
        ["INDEX"] = "AAVV",
        ["INDIRECT"] = "IR",
        ["INTERCEPT"] = "AA",
        ["IRR"] = "AAII",
        ["ISREF"] = "IA",
        ["KURT"] = "IA",
        ["LARGE"] = "IAII",
        ["LCM"] = "IA",
        ["LINEST"] = "AAAAVV",
        ["LOGEST"] = "AAAAVV",
        ["LOOKUP"] = "IIAA",
        ["MAKEARRAY"] = "VVVVVA",
        ["MAP"] = "AAVA",
        ["MATCH"] = "IIIAII",
        ["MAX"] = "IA",
        ["MAXA"] = "IA",
        ["MDETERM"] = "AA",
        ["MEDIAN"] = "IA",
        ["MIN"] = "IA",
        ["MINA"] = "IA",
        ["MINVERSE"] = "AA",
        ["MIRR"] = "AAII",
        ["MMULT"] = "AA",
        ["MODE"] = "AA",
        ["MODE.MULT"] = "AA",
        ["MODE.SNGL"] = "AA",
        ["MULTINOMIAL"] = "IA",
        ["NETWORKDAYS"] = "IIIIIA",
        ["NETWORKDAYS.INTL"] = "IIIIIIIA",
        ["NPV"] = "IIIA",
        ["OR"] = "IA",
        ["PEARSON"] = "AA",
        ["PERCENTILE"] = "IAII",
        ["PERCENTILE.EXC"] = "IAII",
        ["PERCENTILE.INC"] = "IAII",
        ["PERCENTRANK"] = "IAII",
        ["PERCENTRANK.EXC"] = "IAII",
        ["PERCENTRANK.INC"] = "IAII",
        ["PROB"] = "AAAAII",
        ["PRODUCT"] = "IA",
        ["QUARTILE"] = "IAII",
        ["QUARTILE.EXC"] = "IAII",
        ["QUARTILE.INC"] = "IAII",
        ["REDUCE"] = "VAAAVV",
        ["ROWS"] = "AA",
        ["RSQ"] = "AA",
        ["SCAN"] = "VAAAVV",
        ["SEQUENCE"] = "VV",
        ["SERIESSUM"] = "IIIIIIIA",
        ["SKEW"] = "IA",
        ["SKEW.P"] = "IA",
        ["SLOPE"] = "AA",
        ["SMALL"] = "IAII",
        ["SORT"] = "AAAAAAVV",
        // An array to sort by and its order, for as many pairs as a call can have.
        ["SORTBY"] = "AA" + string.Concat(Enumerable.Repeat("AAVV", 127)),
        ["STDEV"] = "IA",
        ["STDEV.P"] = "IA",
        ["STDEV.S"] = "IA",
        ["STDEVA"] = "IA",
        ["STDEVP"] = "IA",
        ["STDEVPA"] = "IA",
        ["STEYX"] = "AA",
        ["SUM"] = "IA",
        ["SUMPRODUCT"] = "AA",
        ["SUMSQ"] = "IA",
        ["SUMX2MY2"] = "AA",
        ["SUMX2PY2"] = "AA",
        ["SUMXMY2"] = "AA",
        ["SWITCH"] = "VA",
        ["T.TEST"] = "AAAAII",
        ["TAKE"] = "AAVV",
        ["TEXTAFTER"] = "IIIAII",
        ["TEXTBEFORE"] = "IIIAII",
        ["TEXTJOIN"] = "IAIIIA",
        ["TEXTSPLIT"] = "VVVAVAVVVVVA",
        ["TOCOL"] = "AAVV",
        ["TOROW"] = "AAVV",
        ["TRANSPOSE"] = "VA",
        ["TREND"] = "AAAAAAVV",
        ["TRIMMEAN"] = "IAII",
        ["TTEST"] = "AAAAII",
        ["TYPE"] = "IA",
        ["UNIQUE"] = "AAVV",
        ["VAR"] = "IA",
        ["VAR.P"] = "IA",
        ["VAR.S"] = "IA",
        ["VARA"] = "IA",
        ["VARP"] = "IA",
        ["VARPA"] = "IA",
        ["VLOOKUP"] = "VVVAVRVV",
        ["VSTACK"] = "AA",
        ["WORKDAY"] = "IIIIIA",
        ["WORKDAY.INTL"] = "IIIIIIIA",
        ["WRAPCOLS"] = "AAVV",
        ["WRAPROWS"] = "AAVV",
        ["XIRR"] = "IAIAII",
        ["XLOOKUP"] = "VVAAAAVAVV",
        ["XMATCH"] = "IIAAII",
        ["XNPV"] = "IIIA",
        ["XOR"] = "IA",
        ["Z.TEST"] = "IAII",
        ["ZTEST"] = "IAII",
    };

    /// <summary>
    /// <see cref="ParameterContext.TakesValue"/>, a character a parameter: <c>@</c> where Excel
    /// writes an <c>@</c> before a range given bare. The last is also every later parameter.
    /// </summary>
    private static readonly Dictionary<string, string> RecordedValues = new(StringComparer.OrdinalIgnoreCase)
    {
        ["BYCOL"] = "-@",
        ["BYROW"] = "-@",
        ["CHOOSE"] = "@-",
        ["CHOOSECOLS"] = "-@",
        ["CHOOSEROWS"] = "-@",
        ["EXPAND"] = "---@",
        ["FILTER"] = "--@",
        ["IF"] = "@-",
        ["IFS"] = string.Concat(Enumerable.Repeat("@-", 127)),
        ["REDUCE"] = "--@",
        ["SCAN"] = "--@",
        ["SWITCH"] = "@" + string.Concat(Enumerable.Repeat("@-", 127)),
        ["TEXTAFTER"] = "@",
        ["TEXTBEFORE"] = "@",
        ["TEXTSPLIT"] = "@",
        ["TRANSPOSE"] = "@",
        ["TYPE"] = "@",
        ["VALUETOTEXT"] = "@-",
    };

    private static readonly Dictionary<string, CallResult> RecordedResults = new(StringComparer.OrdinalIgnoreCase)
    {
        ["CHOOSE"] = CallResult.Reference,
        ["COLUMN"] = CallResult.Operand,
        ["IF"] = CallResult.Reference,
        ["IFERROR"] = CallResult.Operand,
        ["IFNA"] = CallResult.Operand,
        ["INDEX"] = CallResult.Reference,
        ["INDIRECT"] = CallResult.Reference,
        ["ROW"] = CallResult.Operand,
    };

    /// <summary>
    /// The functions that can return a reference but whose call Excel reduces as it does a constant
    /// (<see cref="CallResult.Constant"/>). In a parameter that rejects a range Excel writes no
    /// <c>@</c> before them, as before a <see cref="CallResult.Reference"/> call: <c>=EDATE(TAKE({1,2},1,1),1)</c>
    /// is <c>#VALUE!</c> (#1329).
    /// </summary>
    private static readonly HashSet<string> OtherReferenceResults = new(StringComparer.OrdinalIgnoreCase)
    {
        "DROP", "IFS", "SWITCH", "TAKE", "XLOOKUP",
    };

    /// <summary>
    /// The contexts of the parameters of <paramref name="functionName"/>, the last one standing for
    /// every later parameter. Empty for a function whose parameters all inherit.
    /// </summary>
    public static ParameterContext[] Of(string functionName)
    {
        var contexts = Recorded.TryGetValue(functionName, out var letters) ? Parse(letters) : [];
        if (!RecordedValues.TryGetValue(functionName, out var values))
            return contexts;

        var merged = new ParameterContext[Math.Max(contexts.Length, values.Length)];
        for (var i = 0; i < merged.Length; ++i)
        {
            var context = contexts.Length == 0 ? default : contexts[Math.Min(i, contexts.Length - 1)];
            merged[i] = context with { TakesValue = values[Math.Min(i, values.Length - 1)] == '@' };
        }

        return merged;
    }

    public static CallResult ResultOf(string functionName)
        => RecordedResults.GetValueOrDefault(functionName);

    /// <summary>Whether a call of <paramref name="functionName"/> can return a reference.</summary>
    public static bool CanReturnReference(string functionName)
        => ResultOf(functionName) == CallResult.Reference || OtherReferenceResults.Contains(functionName);

    public static IEnumerable<string> RecordedFunctions => Recorded.Keys;

    /// <exception cref="ArgumentException">The letters are not pairs of <c>A</c>, <c>V</c>, <c>I</c> and <c>R</c>.</exception>
    public static ParameterContext[] Parse(string letters)
    {
        if (letters.Length % 2 != 0)
            throw new ArgumentException($"'{letters}' does not have two letters for each parameter.", nameof(letters));

        var contexts = new ParameterContext[letters.Length / 2];
        for (var i = 0; i < contexts.Length; ++i)
            contexts[i] = new ParameterContext(Parse(letters[2 * i]), Parse(letters[2 * i + 1]));

        return contexts;
    }

    private static ArgumentContext Parse(char letter) => letter switch
    {
        'I' => ArgumentContext.Inherit,
        'A' => ArgumentContext.Array,
        'V' => ArgumentContext.Value,
        'R' => ArgumentContext.AsRange,
        _ => throw new ArgumentException($"'{letter}' is no argument context.", nameof(letter)),
    };
}
