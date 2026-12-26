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
/// How a formula reduces an array to one value, in the places where Excel reduces one.
/// </summary>
internal enum ArrayReduction : byte
{
    /// <summary>
    /// Nowhere: an array formula over several cells that keeps no reference for each cell, a dynamic
    /// array formula, a defined name and a formula evaluated without a cell.
    /// </summary>
    None,

    /// <summary>
    /// The normal formula of a cell. A range gives the cell on the row or the column of the formula,
    /// where <see cref="ParameterContext.Ranges"/> says, and a constant its top-left element, where
    /// <see cref="ParameterContext.Constants"/> says.
    /// </summary>
    Intersection,

    /// <summary>
    /// An array formula evaluated for one of its cells. Where the normal formula reduces a constant,
    /// a constant, a range and the array of a call all give the element at the position of the cell
    /// in the range of the formula (<see cref="CalcContext.ElementOf(Array)"/>), which for a formula in
    /// one cell is the top-left one. Everywhere else the call is lifted, where the normal formula
    /// intersects a range: <c>{=SUM(VLOOKUP(A2:A3,A1:B3,2,0))}</c> looks up A2 alone, and
    /// <c>{=SUM(IF(A1:A3>1,1,0))}</c> counts in all three cells.
    /// </summary>
    /// <remarks>
    /// An array formula over several cells is evaluated this way, once for each cell, when it keeps
    /// a reference for each cell (<see cref="CalcContext.KeepsReferencePerCell"/>):
    /// <c>{=SUM(INDEX(A1:B3,{1;2},0))}</c> over K1:K3 is 11, 22 and <c>#N/A</c>. Otherwise it is
    /// evaluated once with <see cref="None"/>.
    /// </remarks>
    Element,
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
internal readonly record struct ParameterContext(ArgumentContext Ranges, ArgumentContext Constants, bool TakesValue = false)
{
    /// <summary>
    /// For the array constant of a call that returns an array of references, such as
    /// <c>INDIRECT</c>, which is reduced to its top-left element. It is <see cref="Ranges"/> unless
    /// Excel decides it apart: <c>=SUMPRODUCT(ROWS(INDIRECT({"A1";"B2"})))</c> keeps the constant,
    /// as <c>SUMPRODUCT</c> keeps a range, and <c>=SUMPRODUCT(INDEX(INDIRECT({"A1:A3";"B1:B3"}),2))</c>
    /// reduces it, where <c>INDEX</c> keeps a range.
    /// </summary>
    public ArgumentContext References { get => _references ?? Ranges; init => _references = value; }

    private readonly ArgumentContext? _references;
}

/// <summary>
/// Which context decides whether Excel writes an <c>@</c> before a call of a function, and so
/// reduces the array it returns to its top-left element.
/// </summary>
internal enum CallResult : byte
{
    /// <summary>
    /// None: the function returns one value, and Excel writes the <c>@</c> in its arguments, never
    /// before the call. An array the call still gives, as it is lifted over an array its argument
    /// keeps, is passed on whole: <c>=SUM(INDEX(A1:A3,N(IF(1,{1;2;3}))))</c> lifts <c>INDEX</c>
    /// over the array of <c>N</c>, and is 6.
    /// </summary>
    Value,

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
    /// Where a range would be intersected, as the operand of an operator or the argument for one
    /// value: <c>=SUM(CHOOSE({1,2},5,7))</c> keeps the array, and <c>=SUM(CHOOSE({1,2},5,7)+0)</c> is
    /// <c>=SUM(@CHOOSE({1,2},5,7)+0)</c>. A parameter that takes a reference keeps it, where it
    /// reduces a constant: <c>=SUM(INDEX(A1:A3,N(IF(1,{1;2;3}))))</c> keeps the array of <c>IF</c>.
    /// </summary>
    Reference,
}

/// <summary>
/// The <see cref="ParameterContext"/> of each parameter of a function that has one other than
/// <see cref="ArgumentContext.Inherit"/>, and the <see cref="CallResult"/> of a function that has
/// one other than <see cref="CallResult.Value"/>, as Excel 16 recorded them.
/// </summary>
/// <remarks>
/// <c>tools/excel-conformance/Record-ImplicitIntersection.ps1</c> records them, and
/// <c>ArgumentContextTests</c> compares these tables with the recording.
/// </remarks>
// S1192 counts each function name across the recorded tables below and each recorded signature
// within one. Every entry is a row of Excel's measured behaviour, keyed by the name Excel uses; a
// constant for BYCOL or IIIAII would make a reader look elsewhere to read one row of the table.
#pragma warning disable S1192
internal static class ArgumentContexts
{
    /// <summary>
    /// The contexts of <c>SUMIFS</c> and the like: the range to tally, then a criteria range and its
    /// criteria, for as many pairs as a call can have.
    /// </summary>
    private static readonly string IfsRanges = "IA" + string.Concat(Enumerable.Repeat("IAII", 127));

    /// <summary>
    /// Two letters a parameter, its context of ranges and then of constants: <c>A</c> array,
    /// <c>V</c> value, <c>I</c> inherit, <c>R</c> as a range. The last pair is also every later
    /// parameter. Excel refuses a constant in a parameter that takes only references, so the
    /// recording has none there. Such a parameter of <c>SUBTOTAL</c>, the <c>*IF</c> and <c>*IFS</c>
    /// functions, <c>RANK</c>, <c>COUNTBLANK</c>, <c>AREAS</c>, <c>ISFORMULA</c> and <c>OFFSET</c> keeps the array a call
    /// returns, as <c>=SUBTOTAL(9,LET(r,{#N/A},r))</c> and <c>=COUNTIF(LET(r,{#N/A},r),1)</c> are <c>#VALUE!</c>
    /// (#1385, #1390), and <c>=ROWS(OFFSET(LET(x,1,{3;4}),0,0))</c> is 2 (#1432).
    /// </summary>
    private static readonly Dictionary<string, string> Recorded = new(StringComparer.OrdinalIgnoreCase)
    {
        ["AGGREGATE"] = "IIIIAAII",
        ["AND"] = "IA",
        ["AREAS"] = "IA",
        ["ARRAYTOTEXT"] = "AAII",
        ["AVEDEV"] = "IA",
        ["AVERAGE"] = "IA",
        ["AVERAGEA"] = "IA",
        ["AVERAGEIF"] = "IAIIIA",
        ["AVERAGEIFS"] = IfsRanges,
        ["BYCOL"] = "AAVV",
        ["BYROW"] = "AAVV",
        ["CELL"] = "VVII",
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
        ["COUNTBLANK"] = "IA",
        ["COUNTIF"] = "IAII",
        ["COUNTIFS"] = string.Concat(Enumerable.Repeat("IAII", 128)),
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
        ["ISFORMULA"] = "IA",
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
        ["MAXIFS"] = IfsRanges,
        ["MDETERM"] = "AA",
        ["MEDIAN"] = "IA",
        ["MIN"] = "IA",
        ["MINA"] = "IA",
        ["MINIFS"] = IfsRanges,
        ["MINVERSE"] = "AA",
        ["MIRR"] = "AAII",
        ["MMULT"] = "AA",
        ["MODE"] = "AA",
        ["MODE.MULT"] = "AA",
        ["MODE.SNGL"] = "AA",
        ["MULTINOMIAL"] = "IA",
        ["MUNIT"] = "VV",
        ["NETWORKDAYS"] = "IIIIIA",
        ["NETWORKDAYS.INTL"] = "IIIIIIIA",
        ["NPV"] = "IIIA",
        ["OFFSET"] = "IAIR",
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
        ["RANK"] = "IIIAII",
        ["RANK.AVG"] = "IIIAII",
        ["RANK.EQ"] = "IIIAII",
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
        ["SUBTOTAL"] = "IIIA",
        ["SUM"] = "IA",
        ["SUMIF"] = "IAIIIA",
        ["SUMIFS"] = IfsRanges,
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
        ["IFERROR"] = "@-",
        ["IFNA"] = "@-",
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

    /// <summary>
    /// <see cref="ParameterContext.References"/>, a letter a parameter, as in <see cref="Recorded"/>,
    /// for a function with a parameter where it is not the context of ranges. The last is also every
    /// later parameter.
    /// </summary>
    private static readonly Dictionary<string, string> RecordedReferences = new(StringComparer.OrdinalIgnoreCase)
    {
        ["AGGREGATE"] = "I",
        ["BYCOL"] = "V",
        ["BYROW"] = "V",
        ["CELL"] = "VV",
        ["CHOOSECOLS"] = "V",
        ["CHOOSEROWS"] = "V",
        ["COLUMN"] = "V",
        ["COLUMNS"] = "I",
        ["DROP"] = "V",
        ["FILTER"] = "V",
        ["FREQUENCY"] = "V",
        ["GROWTH"] = "V",
        ["HSTACK"] = "V",
        ["INDEX"] = "V",
        ["INDIRECT"] = "R",
        ["IRR"] = "I",
        ["LINEST"] = "V",
        ["LOGEST"] = "V",
        ["LOOKUP"] = "I",
        ["MAP"] = "V",
        ["MIRR"] = "I",
        ["OFFSET"] = "R",
        ["REDUCE"] = "V",
        ["ROW"] = "V",
        ["ROWS"] = "I",
        ["SCAN"] = "V",
        ["TAKE"] = "V",
        ["TOCOL"] = "V",
        ["TOROW"] = "V",
        ["TREND"] = "V",
        ["VSTACK"] = "V",
        ["XLOOKUP"] = "V",
        ["XMATCH"] = "I",
    };

    private static readonly Dictionary<string, CallResult> RecordedResults = new(StringComparer.OrdinalIgnoreCase)
    {
        ["BYCOL"] = CallResult.Constant,
        ["BYROW"] = CallResult.Constant,
        ["CELL"] = CallResult.Operand,
        ["CHOOSE"] = CallResult.Reference,
        ["CHOOSECOLS"] = CallResult.Constant,
        ["CHOOSEROWS"] = CallResult.Constant,
        ["COLUMN"] = CallResult.Operand,
        ["DROP"] = CallResult.Constant,
        ["EXPAND"] = CallResult.Constant,
        ["FILTER"] = CallResult.Constant,
        ["FREQUENCY"] = CallResult.Constant,
        ["GROWTH"] = CallResult.Constant,
        ["HSTACK"] = CallResult.Constant,
        ["IF"] = CallResult.Reference,
        ["IFERROR"] = CallResult.Operand,
        ["IFNA"] = CallResult.Operand,
        ["IFS"] = CallResult.Constant,
        ["INDEX"] = CallResult.Reference,
        ["INDIRECT"] = CallResult.Reference,
        ["ISFORMULA"] = CallResult.Operand,
        ["LINEST"] = CallResult.Constant,
        ["LOGEST"] = CallResult.Constant,
        ["MAKEARRAY"] = CallResult.Constant,
        ["MAP"] = CallResult.Constant,
        ["MINVERSE"] = CallResult.Constant,
        ["MMULT"] = CallResult.Constant,
        ["MODE.MULT"] = CallResult.Constant,
        ["MUNIT"] = CallResult.Constant,
        ["OFFSET"] = CallResult.Reference,
        ["REDUCE"] = CallResult.Constant,
        ["ROW"] = CallResult.Operand,
        ["SCAN"] = CallResult.Constant,
        ["SEQUENCE"] = CallResult.Constant,
        ["SORT"] = CallResult.Constant,
        ["SORTBY"] = CallResult.Constant,
        ["SWITCH"] = CallResult.Constant,
        ["TAKE"] = CallResult.Constant,
        ["TEXTSPLIT"] = CallResult.Constant,
        ["TOCOL"] = CallResult.Constant,
        ["TOROW"] = CallResult.Constant,
        ["TRANSPOSE"] = CallResult.Constant,
        ["TREND"] = CallResult.Constant,
        ["UNIQUE"] = CallResult.Constant,
        ["VSTACK"] = CallResult.Constant,
        ["WRAPCOLS"] = CallResult.Constant,
        ["WRAPROWS"] = CallResult.Constant,
        ["XLOOKUP"] = CallResult.Constant,
    };

    /// <summary>
    /// The functions that can return a reference but whose call Excel reduces as it does a constant
    /// (<see cref="CallResult.Constant"/>). In a parameter that rejects a range Excel writes no
    /// <c>@</c> before them, as before a <see cref="CallResult.Reference"/> call: <c>=EDATE(TAKE({1,2},1,1),1)</c>
    /// is <c>#VALUE!</c> (#1329).
    /// </summary>
    private static readonly HashSet<string> OtherReferenceResults =
        new("DROP IFS SWITCH TAKE XLOOKUP".Split(' '), StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// The functions whose parameter for one value takes a reference too, as a place that takes a
    /// reference does (#1222): an array formula over several cells that reduces an array of
    /// references there is evaluated for each cell. <c>{=ISNA(SORT(INDIRECT({"B2";"A1"})))}</c> over
    /// K1:K3 is FALSE, FALSE and TRUE, where <c>ABS</c>, <c>N</c> and <c>ISEVEN</c> there are evaluated
    /// whole and give <c>#N/A</c> in K3 (#1412, #1456).
    /// </summary>
    private static readonly HashSet<string> ValuesTakingReferences =
        new("ISBLANK ISERR ISERROR ISLOGICAL ISNA ISNONTEXT ISNUMBER ISREF ISTEXT".Split(' '), StringComparer.OrdinalIgnoreCase);

    /// <summary>Whether the parameter of <paramref name="functionName"/> for one value takes a reference too.</summary>
    public static bool ValueTakesReference(string functionName) => ValuesTakingReferences.Contains(functionName);

    /// <summary>
    /// Whether a function tells what kind of value it is given: <c>ERROR.TYPE</c> and the IS functions
    /// (<see cref="CalcContext.IsInValueTest"/>).
    /// </summary>
    public static bool TestsValue(string functionName)
        => ValueTakesReference(functionName) || functionName.Equals("ERROR.TYPE", StringComparison.OrdinalIgnoreCase);

    /// <summary>
    /// The functions that read one thing of a reference, and so take one reference, as a parameter that
    /// rejects a range does: over K1:K3 <c>{=ROW(OFFSET(A1,N(IF(1,{0;1;2})),0))}</c> is <c>#VALUE!</c>, where
    /// <c>ROWS</c> there is 1 (#1222).
    /// </summary>
    private static readonly HashSet<string> OneReferenceFunctions =
        new("CELL COLUMN ROW".Split(' '), StringComparer.OrdinalIgnoreCase);

    /// <summary>Whether <paramref name="functionName"/> takes one reference (<see cref="OneReferenceFunctions"/>).</summary>
    public static bool TakesOneReference(string functionName) => OneReferenceFunctions.Contains(functionName);

    /// <summary>
    /// Whether the number a function gives is an array of one element: <c>ROW(A4)</c> is <c>{4}</c>, as
    /// <c>ROW(A4:A5)</c> is <c>{4;5}</c>.
    /// </summary>
    public static bool GivesArrayOfOne(string functionName)
        => functionName.Equals("ROW", StringComparison.OrdinalIgnoreCase) || functionName.Equals("COLUMN", StringComparison.OrdinalIgnoreCase);

    /// <summary>Whether a function gives its second argument where the first is an error.</summary>
    public static bool CatchesError(string functionName)
        => functionName.Equals("IFERROR", StringComparison.OrdinalIgnoreCase) || functionName.Equals("IFNA", StringComparison.OrdinalIgnoreCase);

    /// <summary>
    /// The contexts of the parameters of <paramref name="functionName"/>, the last one standing for
    /// every later parameter. Empty for a function whose parameters all inherit.
    /// </summary>
    public static ParameterContext[] Of(string functionName)
    {
        var contexts = Recorded.TryGetValue(functionName, out var letters) ? Parse(letters) : [];
        var hasValues = RecordedValues.TryGetValue(functionName, out var values);
        var hasReferences = RecordedReferences.TryGetValue(functionName, out var references);
        if (!hasValues && !hasReferences)
            return contexts;

        var merged = new ParameterContext[Math.Max(contexts.Length, Math.Max(values?.Length ?? 0, references?.Length ?? 0))];
        for (var i = 0; i < merged.Length; ++i)
        {
            var context = contexts.Length == 0 ? default : contexts[Math.Min(i, contexts.Length - 1)];
            if (hasValues)
                context = context with { TakesValue = values![Math.Min(i, values.Length - 1)] == '@' };
            if (hasReferences)
                context = context with { References = Parse(references![Math.Min(i, references.Length - 1)]) };

            merged[i] = context;
        }

        return merged;
    }

    public static CallResult ResultOf(string functionName)
        => RecordedResults.GetValueOrDefault(functionName);

    /// <summary>Whether a call of <paramref name="functionName"/> can return a reference.</summary>
    public static bool CanReturnReference(string functionName)
        => ResultOf(functionName) == CallResult.Reference || OtherReferenceResults.Contains(functionName);

    /// <summary>
    /// Whether an array formula over several cells keeps the reference a call of
    /// <paramref name="functionName"/> returns for each cell: the function can return a reference,
    /// and has a parameter that reduces a constant. <c>INDEX</c>, <c>INDIRECT</c>, <c>OFFSET</c>,
    /// <c>TAKE</c>, <c>DROP</c> and <c>XLOOKUP</c> do. <c>IF</c> and <c>CHOOSE</c> keep a constant,
    /// and are lifted over it.
    /// </summary>
    public static bool KeepsReferencePerCell(string functionName)
        => CanReturnReference(functionName)
           && System.Array.Exists(Of(functionName), x => x.Constants is ArgumentContext.Value or ArgumentContext.AsRange);

    /// <summary>
    /// Whether <paramref name="functionName"/> returns one of its arguments, which its conditions pick:
    /// it can return a reference, and reads a range given bare for a condition as one value
    /// (<see cref="ParameterContext.TakesValue"/>) but keeps one given for a result. <c>IF</c>,
    /// <c>CHOOSE</c>, <c>IFS</c> and <c>SWITCH</c> do.
    /// </summary>
    public static bool PicksArgument(string functionName)
        => CanReturnReference(functionName) && RecordedValues.TryGetValue(functionName, out var values) && values.Contains('-');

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
#pragma warning restore S1192
