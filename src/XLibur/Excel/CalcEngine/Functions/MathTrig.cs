using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Numerics;
using System.Text;
using XLibur.Excel.CalcEngine.Exceptions;
using XLibur.Excel.CalcEngine.Functions;
using static XLibur.Excel.CalcEngine.ArgumentRead;
using static XLibur.Excel.CalcEngine.Functions.SignatureAdapter;

#pragma warning disable S1244 // Intentional exact float comparison for Excel formula compatibility

namespace XLibur.Excel.CalcEngine;

internal static class MathTrig
{
    /// <summary>
    /// Maximum integer number that can be precisely represented in a double.
    /// Calculated as <c>Math.Pow(2, 53) - 1</c>, but use literal to make it
    /// constant (=usable in pattern matching).
    /// </summary>
    private const double MaxDoubleInt = 9007199254740991;

    private static readonly int[] SumIfsAllowedRangeParams = new[] { 0 }.Concat(Enumerable.Range(0, 128).Select(x => x * 2 + 1)).ToArray();

    /// <summary>
    /// Key: roman form. Value: A collection of subtract symbols and subtract value.
    /// Collection is sorted by subtract value in descending order.
    /// </summary>
    private static readonly Lazy<IReadOnlyDictionary<int, IReadOnlyList<(string Symbol, int Value)>>> RomanForms = new(BuildRomanForms);

    private static readonly Dictionary<char, int> RomanSymbolValues = new Dictionary<char, int>
    {
        {'I', 1},
        {'V', 5},
        {'X', 10},
        {'L', 50},
        {'C', 100},
        {'D', 500},
        {'M', 1000}
    };

    #region Register

    /// <summary>
    /// The parameters of AGGREGATE after its first range or data set. It is lifted over an array given
    /// for one, and over each reference of an array of references: <c>=SUM(AGGREGATE(9,6,B1:B3,INDIRECT({"A1";"A2"})))</c>
    /// adds two sums, and <c>=SUM(AGGREGATE(14,6,A1:A4,INDIRECT({"A1";"A2"})))</c> reads each k from its cell (#1432).
    /// </summary>
    private static readonly int[] AggregateLiftedParams = [.. Enumerable.Range(3, 252)];

    public static void Register(FunctionRegistry ce)
    {
        ce.RegisterFunction("ABS", 1, 1, Adapt(Abs), FunctionFlags.Scalar);
        ce.RegisterFunction("ACOS", 1, 1, Adapt(Acos), FunctionFlags.Scalar);
        ce.RegisterFunction("ACOSH", 1, 1, Adapt(Acosh), FunctionFlags.Scalar);
        ce.RegisterFunction("ACOT", 1, 1, Adapt(Acot), FunctionFlags.Scalar | FunctionFlags.Future);
        ce.RegisterFunction("ACOTH", 1, 1, Adapt(Acoth), FunctionFlags.Scalar | FunctionFlags.Future);
        ce.RegisterTakingReferences("AGGREGATE", 3, 255, Aggregate, AggregateLiftedParams, FunctionFlags.Range | FunctionFlags.Future, AllowRange.Except, 0, 1); // Applies one of nineteen aggregates, with control over what is ignored
        ce.RegisterFunction("ARABIC", 1, 1, Adapt(Arabic), FunctionFlags.Scalar | FunctionFlags.Future);
        ce.RegisterFunction("ASIN", 1, 1, Adapt(Asin), FunctionFlags.Scalar);
        ce.RegisterFunction("ASINH", 1, 1, Adapt(Asinh), FunctionFlags.Scalar);
        ce.RegisterFunction("ATAN", 1, 1, Adapt(Atan), FunctionFlags.Scalar);
        ce.RegisterFunction("ATAN2", 2, 2, Adapt(Atan2), FunctionFlags.Scalar);
        ce.RegisterFunction("ATANH", 1, 1, Adapt(Atanh), FunctionFlags.Scalar);
        ce.RegisterFunction("BASE", 2, 3, AdaptLastOptional(Base, 1), FunctionFlags.Scalar | FunctionFlags.Future);
        ce.RegisterFunction("CEILING", 2, 2, Adapt(Ceiling), FunctionFlags.Scalar);
        ce.RegisterFunction("CEILING.MATH", 1, 3, AdaptLastTwoOptional(CeilingMath, 1, 0), FunctionFlags.Scalar | FunctionFlags.Future);
        ce.RegisterFunction("CEILING.PRECISE", 1, 2, AdaptLastOptional(CeilingPrecise, 1), FunctionFlags.Scalar | FunctionFlags.Future);
        ce.RegisterFunction("COMBIN", 2, 2, Adapt(Combin), FunctionFlags.Scalar);
        ce.RegisterFunction("COMBINA", 2, 2, Adapt(CombinA), FunctionFlags.Scalar | FunctionFlags.Future);
        ce.RegisterFunction("COS", 1, 1, Adapt(Cos), FunctionFlags.Scalar);
        ce.RegisterFunction("COSH", 1, 1, Adapt(Cosh), FunctionFlags.Scalar);
        ce.RegisterFunction("COT", 1, 1, Adapt(Cot), FunctionFlags.Scalar | FunctionFlags.Future);
        ce.RegisterFunction("COTH", 1, 1, Adapt(Coth), FunctionFlags.Scalar | FunctionFlags.Future);
        ce.RegisterFunction("CSC", 1, 1, Adapt(Csc), FunctionFlags.Scalar | FunctionFlags.Future);
        ce.RegisterFunction("CSCH", 1, 1, Adapt(Csch), FunctionFlags.Scalar | FunctionFlags.Future);
        ce.RegisterFunction("DECIMAL", 2, 2, Adapt(Decimal), FunctionFlags.Scalar | FunctionFlags.Future);
        ce.RegisterFunction("DEGREES", 1, 1, Adapt(Degrees), FunctionFlags.Scalar);
        ce.RegisterFunction("EVEN", 1, 1, Adapt(Even), FunctionFlags.Scalar);
        ce.RegisterFunction("EXP", 1, 1, Adapt(Exp), FunctionFlags.Scalar);
        ce.RegisterFunction("FACT", 1, 1, Adapt(Fact), FunctionFlags.Scalar);
        ce.RegisterStrictNumeric("FACTDOUBLE", 1, 1, Adapt(FactDouble), [AsNumber(0)], FunctionFlags.Scalar);
        ce.RegisterFunction("FLOOR", 2, 2, Adapt(Floor), FunctionFlags.Scalar);
        ce.RegisterFunction("FLOOR.MATH", 1, 3, AdaptLastTwoOptional(FloorMath, 1, 0), FunctionFlags.Scalar | FunctionFlags.Future);
        ce.RegisterFunction("FLOOR.PRECISE", 1, 2, AdaptLastOptional(FloorPrecise, 1), FunctionFlags.Scalar | FunctionFlags.Future);
        ce.RegisterVariadicAddIn("GCD", 1, 255, Adapt(Gcd), FunctionFlags.Range, AllowRange.All);
        ce.RegisterFunction("INT", 1, 1, Adapt(Int), FunctionFlags.Scalar);
        ce.RegisterFunction("ISO.CEILING", 1, 2, AdaptLastOptional(CeilingPrecise, 1), FunctionFlags.Scalar);
        ce.RegisterVariadicAddIn("LCM", 1, 255, Adapt(Lcm), FunctionFlags.Range, AllowRange.All);
        ce.RegisterFunction("LN", 1, 1, Adapt(Ln), FunctionFlags.Scalar);
        ce.RegisterFunction("LOG", 1, 2, AdaptLastOptional(Log, 10), FunctionFlags.Scalar);
        ce.RegisterFunction("LOG10", 1, 1, Adapt(Log10), FunctionFlags.Scalar);
        ce.RegisterFunction("MDETERM", 1, 1, Adapt(MDeterm), FunctionFlags.Range, AllowRange.All);
        ce.RegisterFunction("MINVERSE", 1, 1, Adapt(MInverse), FunctionFlags.Range | FunctionFlags.ReturnsArray, AllowRange.All);
        ce.RegisterFunction("MMULT", 2, 2, MMult, FunctionFlags.Range | FunctionFlags.ReturnsArray, AllowRange.All);
        ce.RegisterFunction("MOD", 2, 2, Adapt(Mod), FunctionFlags.Scalar);
        ce.RegisterStrictNumeric("MROUND", 2, 2, Adapt(MRound), [AsNumber(0), AsNumber(1)], FunctionFlags.Scalar);
        ce.RegisterVariadicAddIn("MULTINOMIAL", 1, 255, AdaptMultinomial(Multinomial), FunctionFlags.Scalar, AllowRange.All);
        ce.RegisterFunction("MUNIT", 1, 1, MUnit, FunctionFlags.ReturnsArray, AllowRange.None);
        ce.RegisterFunction("ODD", 1, 1, Adapt(Odd), FunctionFlags.Scalar);
        ce.RegisterFunction("PI", 0, 0, Adapt(Pi), FunctionFlags.Scalar);
        ce.RegisterFunction("POWER", 2, 2, Adapt(Power), FunctionFlags.Scalar);
        ce.RegisterFunction("PRODUCT", 1, 255, Product, FunctionFlags.Range | FunctionFlags.ReadsReferencedCells, AllowRange.All);
        ce.RegisterStrictNumeric("QUOTIENT", 2, 2, Adapt(Quotient), [AsNumber(0), AsNumber(1)], FunctionFlags.Scalar);
        ce.RegisterFunction("RADIANS", 1, 1, Adapt(Radians), FunctionFlags.Scalar);
        ce.RegisterFunction("RAND", 0, 0, Adapt(Rand), FunctionFlags.Scalar | FunctionFlags.Volatile);
        ce.RegisterAddIn("RANDBETWEEN", 2, 2, Adapt(RandBetween), FunctionFlags.Scalar | FunctionFlags.Volatile);
        ce.RegisterFunction("ROMAN", 1, 2, AdaptLastOptional(Roman), FunctionFlags.Scalar);
        ce.RegisterFunction("ROUND", 2, 2, Adapt(Round), FunctionFlags.Scalar);
        ce.RegisterFunction("ROUNDDOWN", 2, 2, Adapt(RoundDown), FunctionFlags.Scalar);
        ce.RegisterFunction("ROUNDUP", 2, 2, Adapt(RoundUp), FunctionFlags.Scalar);
        ce.RegisterFunction("SEC", 1, 1, Adapt(Sec), FunctionFlags.Scalar | FunctionFlags.Future);
        ce.RegisterFunction("SECH", 1, 1, Adapt(Sech), FunctionFlags.Scalar | FunctionFlags.Future);
        ce.RegisterAddIn("SERIESSUM", 4, 4, AdaptSeriesSum(SeriesSum), FunctionFlags.Range, AllowRange.Only, 3);
        ce.RegisterFunction("SIGN", 1, 1, Adapt(Sign), FunctionFlags.Scalar);
        ce.RegisterFunction("SIN", 1, 1, Adapt(Sin), FunctionFlags.Scalar);
        ce.RegisterFunction("SINH", 1, 1, Adapt(Sinh), FunctionFlags.Scalar);
        ce.RegisterFunction("SQRT", 1, 1, Adapt(Sqrt), FunctionFlags.Scalar);
        ce.RegisterAddIn("SQRTPI", 1, 1, Adapt(SqrtPi), FunctionFlags.Scalar);
        ce.RegisterFunction("SUBTOTAL", 2, 255, Adapt(Subtotal), FunctionFlags.Range | FunctionFlags.TakesReferences, AllowRange.Except, 0);
        ce.RegisterFunction("SUM", 1, int.MaxValue, Sum, FunctionFlags.Range | FunctionFlags.ReadsReferencedCells, AllowRange.All);
        ce.RegisterFunction("SUMIF", 2, 3, AdaptLastOptional(SumIf), FunctionFlags.Range | FunctionFlags.TakesReferences, AllowRange.Only, 0, 2);
        ce.RegisterFunction("SUMIFS", 3, 255, AdaptIfs(SumIfs), FunctionFlags.Range | FunctionFlags.TakesReferences, AllowRange.Only, SumIfsAllowedRangeParams);
        ce.RegisterFunction("SUMPRODUCT", 1, 30, Adapt(SumProduct), FunctionFlags.Range, AllowRange.All);
        ce.RegisterFunction("SUMSQ", 1, 255, SumSq, FunctionFlags.Range | FunctionFlags.ReadsReferencedCells, AllowRange.All);
        ce.RegisterFunction("SUMX2MY2", 2, 2, SumX2My2, FunctionFlags.Range, AllowRange.All);
        ce.RegisterFunction("SUMX2PY2", 2, 2, SumX2Py2, FunctionFlags.Range, AllowRange.All);
        ce.RegisterFunction("SUMXMY2", 2, 2, SumXMy2, FunctionFlags.Range, AllowRange.All);
        ce.RegisterFunction("TAN", 1, 1, Adapt(Tan), FunctionFlags.Scalar);
        ce.RegisterFunction("TANH", 1, 1, Adapt(Tanh), FunctionFlags.Scalar);
        ce.RegisterFunction("TRUNC", 1, 2, AdaptLastOptional(Trunc, 0), FunctionFlags.Scalar);
    }

    #endregion Register

    public static double ASinh(double x)
    {
        return Math.Log(x + Math.Sqrt(x * x + 1.0));
    }

    public static double DegreesToGrads(double degrees)
    {
        return degrees / 9.0 * 10.0;
    }

    public static double DegreesToRadians(double degrees)
    {
        return Math.PI / 180.0 * degrees;
    }

    public static double GradsToDegrees(double grads)
    {
        return grads / 10.0 * 9.0;
    }

    public static double GradsToRadians(double grads)
    {
        return grads / 200.0 * Math.PI;
    }

    public static double RadiansToDegrees(double radians)
    {
        return 180.0 / Math.PI * radians;
    }

    public static double RadiansToGrads(double radians)
    {
        return radians / Math.PI * 200.0;
    }

    private static ScalarValue Abs(double number)
    {
        return Math.Abs(number);
    }

    private static ScalarValue Acos(double number)
    {
        if (Math.Abs(number) > 1)
            return XLError.NumberInvalid;

        return Math.Acos(number);
    }

    private static ScalarValue Acosh(double number)
    {
        if (number < 1)
            return XLError.NumberInvalid;

        return XLMath.ACosh(number);
    }

    private static ScalarValue Acot(double angle)
    {
        if (angle == 0)
            return Math.PI / 2;

        var acot = Math.Atan(1.0 / angle);

        // Acot in Excel calculates the modulus of the function above.
        // as the % operator is not the modulus, but the remainder, we have to calculate the modulus by hand:
        while (acot < 0)
            acot += Math.PI;

        return acot;
    }

    private static ScalarValue Acoth(double angle)
    {
        if (Math.Abs(angle) < 1)
            return XLError.NumberInvalid;

        return 0.5 * Math.Log((angle + 1) / (angle - 1));
    }

    private static ScalarValue Arabic(CalcContext ctx, string input)
    {
        if (input.Length > 255)
            return XLError.IncompatibleValue;

        var text = input.AsSpan().Trim();
        var minusSign = text.Length > 0 && text[0] == '-';
        if (minusSign)
            text = text[1..];

        if (!TrySumRomanSymbols(text, out var total, out var error))
            return error;

        if (minusSign && total == 0)
            return XLError.NumberInvalid;

        return minusSign ? -total : total;
    }

    private static bool TrySumRomanSymbols(ReadOnlySpan<char> text, out int total, out XLError error)
    {
        total = 0;
        error = default;
        for (var i = text.Length - 1; i >= 0; --i)
        {
            var addSymbol = char.ToUpperInvariant(text[i]);
            if (!RomanSymbolValues.TryGetValue(addSymbol, out var addValue))
            {
                error = XLError.IncompatibleValue;
                return false;
            }

            total += addValue;

            var subtractResult = AccumulateSubtractSymbols(text, ref i, addValue);
            if (!subtractResult.TryPickT0(out var subtracted, out error))
                return false;

            total -= subtracted;
        }

        return true;
    }

    private static OneOf<int, XLError> AccumulateSubtractSymbols(ReadOnlySpan<char> text, ref int i, int addValue)
    {
        var subtracted = 0;
        while (i > 0)
        {
            var subtractSymbol = char.ToUpperInvariant(text[i - 1]);
            if (!RomanSymbolValues.TryGetValue(subtractSymbol, out var subtractValue))
                return XLError.IncompatibleValue;

            if (subtractValue >= addValue)
                break;

            subtracted += subtractValue;
            --i;
        }

        return subtracted;
    }

    private static ScalarValue Asin(double number)
    {
        if (Math.Abs(number) > 1)
            return XLError.NumberInvalid;

        return Math.Asin(number);
    }

    private static ScalarValue Asinh(double number)
    {
        return XLMath.Asinh(number);
    }

    private static ScalarValue Atan(double number)
    {
        return Math.Atan(number);
    }

    private static ScalarValue Atan2(CalcContext ctx, double x, double y)
    {
        if (x == 0 && y == 0)
            return XLError.DivisionByZero;

        return Math.Atan2(y, x);
    }

    private static ScalarValue Atanh(double number)
    {
        if (Math.Abs(number) >= 1)
            return XLError.NumberInvalid;

        return XLMath.ATanh(number);
    }

    private static ScalarValue Base(double number, double radix, double minLength)
    {
        number = Math.Truncate(number);
        radix = Math.Truncate(radix);
        minLength = Math.Truncate(minLength);
        if (number is < 0 or > MaxDoubleInt || radix is < 2 or > 36 || minLength is < 0 or > 255)
            return XLError.NumberInvalid;

        var sb = new StringBuilder();
        while (number > 0)
        {
            var digit = (int)(number % radix);
            number = Math.Floor(number / radix);

            var digitChar = digit < 10
                ? (char)(digit + '0')
                : (char)(digit - 10 + 'A');
            sb.Insert(0, digitChar);
        }

        return sb.ToString().PadLeft((int)minLength, '0');
    }

    private static ScalarValue Ceiling(CalcContext ctx, double number, double significance)
    {
        if (significance == 0)
            return 0;

        if (significance < 0 && number > 0)
            return XLError.NumberInvalid;

        return Math.Ceiling(RoundedQuotient(number, significance)) * significance;
    }

    private static ScalarValue CeilingMath(double number, double significance, double mode)
    {
        if (significance == 0)
            return 0;

        significance = Math.Abs(significance);
        var quotient = RoundedQuotient(number, significance);

        // Mode 1 very similar to behavior of CEILING function, i.e. ceil
        // away from zero even for negative numbers. Mode 1 is not the same
        // as CEILING, e.g. CEILING(-5.5, 2.1) vs CEILING.MATH(-5.5, 2.1, 1)).
        if (number < 0 && mode != 0)
            return Math.Floor(quotient) * significance;

        return Math.Ceiling(quotient) * significance;
    }

    // Excel rounds the quotient to 15 significant digits, half away from zero, before it rounds
    // to a multiple, so 0.3 / 0.1 = 2.9999999999999996 counts as 3.
    private static double RoundedQuotient(double number, double significance)
    {
        var quotient = number / significance;
        var magnitude = Math.Abs(quotient);
        var tooSmallToRoundToAnInteger = magnitude < 0.1;
        if (tooSmallToRoundToAnInteger || !double.IsFinite(quotient))
            return quotient;

        var digits = 14 - (int)Math.Floor(Math.Log10(magnitude));
        if (digits < 0)
            return XLMath.Round(quotient, digits);

        var scale = XLMath.Power10[digits];
        return RoundExactProductHalfAwayFromZero(quotient, scale) / scale;
    }

    private static double RoundExactProductHalfAwayFromZero(double value, double scale)
    {
        var product = value * scale;
        var productRoundingError = Math.FusedMultiplyAdd(value, scale, -product);
        var exactProductFallsShortOfTheHalf = Math.Abs(product - Math.Truncate(product)) == 0.5
            && productRoundingError * product < 0;
        return exactProductFallsShortOfTheHalf
            ? Math.Truncate(product)
            : Math.Round(product, MidpointRounding.AwayFromZero);
    }

    private static ScalarValue CeilingPrecise(CalcContext ctx, double number, double significance)
    {
        return CeilingMath(number, significance, 0);
    }

    private static ScalarValue Combin(CalcContext ctx, double number, double numberChosen)
    {
        var combinationsResult = XLMath.CombinChecked(number, numberChosen);
        if (!combinationsResult.TryPickT0(out var combinations, out var error))
            return error;

        return combinations;
    }

    private static ScalarValue CombinA(CalcContext ctx, double number, double chosen)
    {
        number = Math.Truncate(number); // casting truncates towards 0 as specified
        chosen = Math.Truncate(chosen);

        if (number < 0)
            return XLError.NumberInvalid;

        if (chosen < 0)
            return XLError.NumberInvalid;

        var n = number + chosen - 1;
        if (n > int.MaxValue)
            return XLError.NumberInvalid;

        var k = number - 1;
        return chosen == 0 || k == 0
            ? 1
            : XLMath.Combin(n, k);
    }

    private static ScalarValue Cos(double number)
    {
        if (ExceedsTrigLimit(number))
            return XLError.NumberInvalid;

        return Math.Cos(number);
    }

    private static ScalarValue Cosh(double number)
    {
        var cosh = Math.Cosh(number);
        if (double.IsInfinity(cosh))
            return XLError.NumberInvalid;

        return cosh;
    }

    private static ScalarValue Cot(double angle)
    {
        var tan = Math.Tan(angle);
        if (tan == 0)
            return XLError.DivisionByZero;

        return 1 / tan;
    }

    private static ScalarValue Coth(double angle)
    {
        if (angle == 0)
            return XLError.DivisionByZero;

        return 1 / Math.Tanh(angle);
    }

    private static ScalarValue Csc(double angle)
    {
        if (angle == 0)
            return XLError.DivisionByZero;

        return 1 / Math.Sin(angle);
    }

    private static ScalarValue Csch(double angle)
    {
        if (angle == 0)
            return XLError.DivisionByZero;

        return 1 / Math.Sinh(angle);
    }

    private static ScalarValue Decimal(string text, double radix)
    {
        radix = Math.Truncate(radix);
        if (radix is < 2 or > 36)
            return XLError.NumberInvalid;

        if (text.Length > 255)
            return XLError.IncompatibleValue;

        var result = 0d;
        foreach (var digit in text.AsSpan().TrimStart())
        {
            var digitNumber = digit switch
            {
                >= '0' and <= '9' => digit - '0',
                >= 'A' and <= 'Z' => digit - 'A' + 10,
                >= 'a' and <= 'z' => digit - 'a' + 10,
                _ => int.MaxValue,
            };

            if (digitNumber > radix - 1)
                return XLError.NumberInvalid;

            result = result * radix + digitNumber;

            if (double.IsInfinity(result))
                return XLError.NumberInvalid;
        }

        return result;
    }

    private static ScalarValue Degrees(double number)
    {
        return number * (180.0 / Math.PI);
    }

    private static ScalarValue Even(double number)
    {
        var num = Math.Ceiling(number);
        var addValue = num >= 0 ? 1 : -1;
        return XLMath.IsEven(num) ? num : num + addValue;
    }

    private static ScalarValue Exp(double number)
    {
        var exp = Math.Exp(number);
        if (double.IsInfinity(exp))
            return XLError.NumberInvalid;

        return exp;
    }

    private static ScalarValue Fact(double n)
    {
        if (n is < 0 or >= 171)
            return XLError.NumberInvalid;

        return XLMath.Factorial((int)Math.Floor(n));
    }

    private static ScalarValue FactDouble(double n)
    {
        var num = Math.Floor(n);
        if (num < -1)
            return XLError.NumberInvalid;

        var fact = 1.0;

        if (num > 1)
        {
            var start = XLMath.IsEven(num) ? 2 : 1;
            for (var i = start; i <= num; i += 2)
            {
                fact *= i;
                if (double.IsInfinity(fact))
                    return XLError.NumberInvalid;
            }
        }

        return fact;
    }

    private static ScalarValue Floor(CalcContext ctx, double number, double significance)
    {
        // Rounding down, to zero. If we are at the zero, there is nowhere to go.
        if (number == 0)
            return 0;

        if (number > 0 && significance < 0)
            return XLError.NumberInvalid;

        if (significance == 0)
            return XLError.DivisionByZero;

        return Math.Floor(RoundedQuotient(number, significance)) * significance;
    }

    private static ScalarValue FloorMath(double number, double significance, double mode)
    {
        if (significance == 0)
            return 0d;

        significance = Math.Abs(significance);
        var quotient = RoundedQuotient(number, significance);
        if (number >= 0)
            return Math.Floor(quotient) * significance;

        // Mode 0 floors numbers to lower number.
        if (mode == 0)
            return Math.Floor(quotient) * significance;

        // Mode !0 truncates negative number, i.e. closer to zero
        return Math.Truncate(quotient) * significance;
    }

    private static ScalarValue FloorPrecise(CalcContext ctx, double number, double significance)
    {
        return FloorMath(number, significance, 0);
    }

    /// <summary>
    /// GCD, and <see cref="Lcm(CalcContext, List{Array})"/>, skip an argument that is one empty cell:
    /// <c>LCM(4,A1)</c> is 4, and <c>GCD(A1)</c>, with no number left, is <c>#VALUE!</c>. An empty cell
    /// in a larger range is 0, so <c>LCM(A1:A3)</c> with A3 empty is 0.
    /// </summary>
    private static ScalarValue Gcd(CalcContext ctx, List<Array> arrays)
    {
        var result = 0d;
        var hasOperand = false;
        foreach (var array in arrays)
        {
            if (IsSingleBlankCell(array, array.Width, array.Height))
                continue;

            foreach (var scalar in array)
            {
                ctx.ThrowIfCancelled();
                if (!TryGetGcdLcmOperand(ctx, scalar, out var number, out var error))
                    return error;

                result = Gcd(number, Math.Truncate(result));
                hasOperand = true;
            }
        }

        return hasOperand ? result : XLError.IncompatibleValue;
    }

    private static double Gcd(double a, double b)
    {
        a = Math.Truncate(a);
        b = Math.Truncate(b);
        while (b != 0)
            (a, b) = (b, a % b);

        return a;
    }

    /// <summary>
    /// Read one operand of GCD/LCM: a non-logical value convertible to a number between 0 and <see cref="MaxDoubleInt"/>.
    /// </summary>
    private static bool TryGetGcdLcmOperand(CalcContext ctx, ScalarValue scalar, out double number, out XLError error)
    {
        if (scalar.IsLogical)
        {
            number = 0;
            error = XLError.IncompatibleValue;
            return false;
        }

        if (!scalar.ToNumber(ctx).TryPickT0(out number, out error))
            return false;

        if (number is < 0 or > MaxDoubleInt)
        {
            error = XLError.NumberInvalid;
            return false;
        }

        return true;
    }

    private static OneOf<double[,], XLError> GetArray(AnyValue value, CalcContext ctx)
    {
        if (value.TryPickSingleOrMultiValue(out var scalar, out var array, ctx))
            array = new ScalarArray(scalar, 1, 1);

        var rows = array!.Height;
        var cols = array.Width;
        if (Array.IsTooLarge(rows, cols))
            return XLError.NumberInvalid;

        var arr = new double[rows, cols];

        for (var row = 0; row < rows; row++)
        {
            for (var col = 0; col < cols; col++)
            {
                if (!array[row, col].TryPickNumber(out var number, out var error))
                    return error;

                arr[row, col] = number;
            }
        }

        return arr;
    }

    private static ScalarValue Int(double number)
    {
        return Math.Floor(number);
    }

    private static ScalarValue Lcm(CalcContext ctx, List<Array> arrays)
    {
        var result = 1d;
        var hasOperand = false;
        foreach (var array in arrays)
        {
            if (IsSingleBlankCell(array, array.Width, array.Height))
                continue;

            foreach (var scalar in array)
            {
                ctx.ThrowIfCancelled();
                if (!TryGetGcdLcmOperand(ctx, scalar, out var number, out var error))
                    return error;

                result = Lcm(result, Math.Truncate(number));
                hasOperand = true;
            }
        }

        return hasOperand ? result : XLError.IncompatibleValue;
    }

    private static double Lcm(double a, double b)
    {
        if (a == 0 || b == 0) return 0;
        return a * (b / Gcd(a, b));
    }

    private static ScalarValue Ln(double x)
    {
        if (x <= 0)
            return XLError.NumberInvalid;

        return Math.Log(x);
    }

    private static ScalarValue Log(CalcContext ctx, double x, double @base)
    {
        if (x <= 0 || @base <= 0)
            return XLError.NumberInvalid;

        if (Math.Abs(@base - 1.0) < XLHelper.Epsilon)
            return XLError.DivisionByZero;

        return Math.Log(x, @base);
    }

    private static ScalarValue Log10(double x)
    {
        if (x <= 0)
            return XLError.NumberInvalid;

        return Math.Log10(x);
    }

    private static AnyValue MDeterm(CalcContext ctx, AnyValue value)
    {
        if (!GetArray(value, ctx).TryPickT0(out var array, out var error))
            return error;

        var isSquare = array.GetLength(0) == array.GetLength(1);
        if (!isSquare)
            return XLError.IncompatibleValue;

        var matrix = new XLMatrix(array);
        try
        {
            return matrix.Determinant();
        }
        catch (SingularMatrixException)
        {
            // No pivot means a column of zeros on and below the diagonal, so the determinant is
            // exactly zero.
            return 0.0;
        }
    }

    private static AnyValue MInverse(CalcContext ctx, AnyValue value)
    {
        if (!GetArray(value, ctx).TryPickT0(out var array, out var error))
            return error;

        var isSquare = array.GetLength(0) == array.GetLength(1);
        if (!isSquare)
            return XLError.IncompatibleValue;

        var matrix = new XLMatrix(array);
        XLMatrix inverse;
        try
        {
            inverse = matrix.Invert();
        }
        catch (SingularMatrixException)
        {
            return XLError.NumberInvalid;
        }

        if (inverse.IsSingular())
            return XLError.NumberInvalid;

        return new NumberArray(inverse.Mat);
    }

    private static AnyValue MMult(CalcContext ctx, Span<AnyValue> args)
    {
        if (!GetArray(args[0], ctx).TryPickT0(out var matrixA, out var errorA))
            return errorA;

        if (!GetArray(args[1], ctx).TryPickT0(out var matrixB, out var errorB))
            return errorB;

        if (matrixA.GetLength(1) != matrixB.GetLength(0))
            return XLError.IncompatibleValue;

        if (Array.IsTooLarge(matrixA.GetLength(0), matrixB.GetLength(1)))
            return XLError.NumberInvalid;

        var matrixC = new double[matrixA.GetLength(0), matrixB.GetLength(1)];
        for (var i = 0; i < matrixA.GetLength(0); i++)
        {
            for (var j = 0; j < matrixB.GetLength(1); j++)
            {
                for (var k = 0; k < matrixA.GetLength(1); k++)
                {
                    matrixC[i, j] += XLMath.ZeroIfSubnormal(matrixA[i, k] * matrixB[k, j]);
                }
            }
        }

        return new NumberArray(matrixC);
    }

    private static AnyValue MUnit(CalcContext ctx, Span<AnyValue> args)
    {
        if (!args[0].TryReduceToNumber(ctx, out var dimension, out var error))
            return error;

        dimension = Math.Truncate(dimension);
        if (dimension < 1)
            return XLError.IncompatibleValue;

        if (dimension > int.MaxValue || Array.IsTooLarge((int)dimension, (int)dimension))
            return XLError.NumberInvalid;

        return new IdentityArray((int)dimension);
    }

    private static ScalarValue Mod(CalcContext ctx, double number, double divisor)
    {
        if (divisor == 0)
            return XLError.DivisionByZero;

        if (double.IsSubnormal(divisor))
            return ModBySubnormal(number, divisor);

        // Excel's limit, measured: 1125899999999.75 still has a result, 1125900000000 is #NUM!.
        var quotient = Math.Abs(number / divisor);
        if (quotient >= 1.1259e12)
            return XLError.NumberInvalid;

        var remainder = number % divisor;
        if (remainder == 0)
            return 0;

        var signsDiffer = (remainder < 0) != (divisor < 0);
        if (double.IsSubnormal(remainder))
        {
            // A number smaller than the divisor is its own remainder, not a division:
            // MOD(-1.67E-308, 1E-307) is 8.33E-308 (#1349).
            var isDivided = remainder != number;
            if (isDivided && !(signsDiffer && KeepsSubnormalRemainder(quotient, divisor)))
                return XLError.NumberInvalid;

            // Excel adds a remainder below 2^-1026 to the divisor where it takes a larger one from
            // it: MOD(-(3*2^-1021+2^-1072), 2^-1021) is 2^-1021+2^-1072 (#1369). The top 16 bits of
            // such a double are zero, so Excel seems to read it as zero and leave it without the
            // sign of the number.
            if (signsDiffer && Math.Abs(remainder) < SmallestWithTopSixteenBits)
                remainder = -remainder;
        }

        var result = signsDiffer ? remainder + divisor : remainder;

        // Excel has no subnormal numbers.
        if (double.IsSubnormal(result))
            return XLError.NumberInvalid;

        // Excel gives 0, not the divisor, when moving the sign rounds to the divisor.
        return result == divisor ? 0 : result;
    }

    /// <summary>
    /// Excel's MOD when the divisor is a subnormal number, measured in Excel 16 to the bit (#1436).
    /// </summary>
    /// <remarks>
    /// <para>
    /// A positive divisor below 2^-1026 is #DIV/0! for every number: the top 16 bits of such a double
    /// are zero, the same zero test #1369 found for the remainder. A negative one has its sign bit
    /// set, so it passes. Otherwise a number of 0, or one the size of the divisor, is 0, and a
    /// subnormal number is #NUM!.
    /// </para>
    /// <para>
    /// A normal number is #DIV/0! when it is a multiple of the divisor as Excel misreads it, and
    /// #NUM! otherwise (#1450). Excel reads the subnormal's bits as a normal double's: its mantissa
    /// with a leading 1, at the smallest exponent, which is (2^52 + mantissa) * 2^-1075. Any other
    /// remainder by that is below 2^-1022, so subnormal. The signs do not matter, and neither does the
    /// quotient limit of 1.1259e12: 2^41 times the misread divisor is still #DIV/0!.
    /// </para>
    /// </remarks>
    private static ScalarValue ModBySubnormal(double number, double divisor)
    {
        if (divisor > 0 && divisor < SmallestWithTopSixteenBits)
            return XLError.DivisionByZero;

        if (number == 0 || Math.Abs(number) == Math.Abs(divisor))
            return 0;

        if (double.IsSubnormal(number))
            return XLError.NumberInvalid;

        const long mantissaBits = (1L << 52) - 1;
        var misread = (1L << 52) + (BitConverter.DoubleToInt64Bits(divisor) & mantissaBits);
        return IsMultipleOf(number, misread) ? XLError.DivisionByZero : XLError.NumberInvalid;
    }

    /// <summary>
    /// Whether the normal number <paramref name="number"/> is a whole multiple of
    /// <paramref name="units"/> * 2^-1075, counted exactly.
    /// </summary>
    private static bool IsMultipleOf(double number, long units)
    {
        // A normal double is its 53-bit mantissa times 2^(exponent field - 1075), so in units of
        // 2^-1075 it is the mantissa shifted left by the exponent field.
        var bits = BitConverter.DoubleToInt64Bits(number);
        var exponent = (int)((bits >> 52) & 0x7FF);
        var mantissa = (bits & ((1L << 52) - 1)) | (1L << 52);
        return BigInteger.ModPow(2, exponent, units) * (mantissa % units) % units == 0;
    }

    /// <summary>2^-1026, the smallest positive double with a bit set in its top 16 bits.</summary>
    private static readonly double SmallestWithTopSixteenBits = BitConverter.Int64BitsToDouble(1L << 48);

    /// <summary>
    /// Whether Excel's MOD has a result when the division leaves a subnormal remainder with the sign
    /// opposite to the divisor. Measured in Excel 16 to the bit (#1369): it does when the quotient is
    /// below 2^26 and the low 27 bits of the divisor's mantissa, read as a number of their own, are
    /// zero or a normal number. A quotient of 26 bits times a divisor cut into 26 and 27 bits is two
    /// exact products, so the limits fit a division done in one exact step. Otherwise MOD is #NUM!,
    /// as it is for a subnormal divisor (#1436).
    /// </summary>
    private static bool KeepsSubnormalRemainder(double quotient, double divisor)
    {
        const long low27Bits = (1L << 27) - 1;
        var highPart = BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(divisor) & ~low27Bits);
        return quotient < 1 << 26 && double.IsNormal(divisor) && !double.IsSubnormal(divisor - highPart);
    }

    private static ScalarValue MRound(CalcContext ctx, double number, double multiple)
    {
        if (multiple == 0 || number == 0)
            return 0;

        if (Math.Sign(number) != Math.Sign(multiple))
            return XLError.NumberInvalid;

        // Excel rounds the fraction of the quotient to 14 decimal places, not the quotient to 15
        // significant digits as CEILING and FLOOR do, so MROUND(0.15, 0.1) is 0.2 but
        // MROUND(1.005, 0.01) is 1.
        var quotient = number / multiple;
        var whole = Math.Floor(quotient);
        var reachesTheHalf = RoundFractionTo14Decimals(quotient - whole) >= 0.5;
        return (reachesTheHalf ? whole + 1 : whole) * multiple;
    }

    // Not Math.Round(fraction, 14, ...): from .NET 11 that rounds the exact binary value, not the scaled one Excel rounds.
    private static double RoundFractionTo14Decimals(double fraction) => XLMath.Round(fraction, 14);

    private static ScalarValue Multinomial(CalcContext ctx, List<IEnumerable<ScalarValue>> numberCollections)
    {
        var numbersSum = 0.0;
        var denominator = 1.0;
        foreach (var numberCollection in numberCollections)
        {
            foreach (var scalar in numberCollection)
            {
                ctx.ThrowIfCancelled();

                if (!ProcessMultinomialScalar(scalar, ctx, ref numbersSum, ref denominator))
                    return GetMultinomialScalarError(scalar, ctx);
            }
        }

        var numerator = XLMath.Factorial(numbersSum);
        if (double.IsInfinity(numerator))
            return XLError.NumberInvalid;

        return numerator / denominator;
    }

    private static bool ProcessMultinomialScalar(ScalarValue scalar, CalcContext ctx, ref double numbersSum, ref double denominator)
    {
        if (scalar.IsLogical)
            return false;

        if (!scalar.ToNumber(ctx).TryPickT0(out var number, out _))
            return false;

        if (number < 0)
            return false;

        number = Math.Truncate(number);
        numbersSum += number;
        denominator *= XLMath.Factorial(number);
        return !double.IsInfinity(denominator);
    }

    private static ScalarValue GetMultinomialScalarError(ScalarValue scalar, CalcContext ctx)
    {
        if (scalar.IsLogical)
            return XLError.IncompatibleValue;

        if (!scalar.ToNumber(ctx).TryPickT0(out var number, out var error))
            return error;

        if (number < 0)
            return XLError.NumberInvalid;

        // denominator overflow
        return XLError.NumberInvalid;
    }

    private static ScalarValue Odd(double number)
    {
        var num = Math.Ceiling(number);
        var addValue = num >= 0 ? 1 : -1;
        return XLMath.IsOdd(num) ? num : num + addValue;
    }

    private static ScalarValue Pi()
    {
        return Math.PI;
    }

    private static ScalarValue Power(CalcContext ctx, double x, double y)
    {
        return XLMath.Power(x, y).Match<ScalarValue>(power => power, error => error);
    }

    private static AnyValue Product(CalcContext ctx, Span<AnyValue> args)
    {
        return Product(ctx, args, TallyNumbers.WithoutScalarBlank);
    }

    private static AnyValue Product(CalcContext ctx, Span<AnyValue> args, TallyNumbers tally)
    {
        var result = tally.Tally(ctx, args, new ProductState(1, false));
        if (!result.TryPickT0(out var state, out var error))
            return error;

        return state.HasValues ? state.Result : 0;
    }

    private static ScalarValue Quotient(CalcContext ctx, double dividend, double divisor)
    {
        if (divisor == 0)
            return XLError.DivisionByZero;

        return Math.Truncate(dividend / divisor);
    }

    private static ScalarValue Radians(double angle)
    {
        var radians = angle * Math.PI / 180.0;

        // The product overflows for angles near the top of the range even though the result does not.
        return double.IsFinite(radians) ? radians : angle / 180.0 * Math.PI;
    }

    private static ScalarValue Rand()
    {
        return Random.Shared.NextDouble();
    }

    private static ScalarValue RandBetween(CalcContext ctx, double lowerBound, double upperBound)
    {
        if (lowerBound > upperBound)
            return XLError.NumberInvalid;

        lowerBound = Math.Ceiling(lowerBound);
        upperBound = Math.Ceiling(upperBound);

        var range = upperBound - lowerBound;
        return lowerBound + Math.Round(Random.Shared.NextDouble() * range, MidpointRounding.AwayFromZero);
    }

    /// <summary>
    /// <c>ROMAN(number, [form])</c>. The form is a number from 0 (classic) to 4 (simplified), or a
    /// logical: TRUE is the classic form 0 and FALSE the simplified form 4, so <c>ROMAN(1999,TRUE)</c>
    /// is MCMXCIX, not form 1.
    /// </summary>
    private static ScalarValue Roman(CalcContext ctx, ScalarValue numberValue, ScalarValue formValue)
    {
        if (!numberValue.ToNumber(ctx).TryPickT0(out var number, out var numberError))
            return numberError;

        double formNumber;
        if (formValue.TryPickLogical(out var classic))
            formNumber = classic ? 0 : 4;
        else if (!formValue.ToNumber(ctx).TryPickT0(out formNumber, out var formError))
            return formError;

        if (number == 0)
            return string.Empty;

        if (number is < 0 or > 3999)
            return XLError.IncompatibleValue;

        var form = (int)Math.Truncate(formNumber);
        if (form is < 0 or > 4)
            return XLError.IncompatibleValue;

        // The result can have at most 15 chars
        var result = new StringBuilder(15);
        var subtractValues = RomanForms.Value[form];
        foreach (var subtract in subtractValues)
        {
            // While the number is larger than the current value, append the symbol
            while (number >= subtract.Value)
            {
                result.Append(subtract.Symbol);
                number -= subtract.Value;
            }
        }

        return result.ToString();
    }

    /// <summary>
    /// Excel rounds the 15-significant-digit decimal form of the value, the number it shows, not the
    /// binary double: 1.005 is stored as 1.00499999999999989..., but <c>ROUND(1.005,2)</c> is 1.01.
    /// </summary>
    private static ScalarValue Round(CalcContext ctx, double value, double digits) => Round(value, digits);

    /// <summary>ROUND: the 15 significant digit form of the value rounded half away from zero.</summary>
    internal static double Round(double value, double digits)
    {
        digits = Math.Truncate(digits);
        var magnitude = Math.Abs(value);

        // Decimal holds 28 decimal places, so the form has all 15 digits from 1e-13 up; from 1e15
        // the form has no fraction to round.
        if (digits < 0 || magnitude is < 1e-13 or >= 1e15)
            return XLMath.Round(value, digits);

        var placesOf15Digits = 14 - (int)Math.Floor(Math.Log10(magnitude));
        var shown = Math.Round((decimal)value, placesOf15Digits, MidpointRounding.AwayFromZero);
        return (double)Math.Round(shown, (int)Math.Min(digits, 28), MidpointRounding.AwayFromZero);
    }

    private static ScalarValue RoundDown(CalcContext ctx, double value, double digits)
        => RoundTowards(value, digits, awayFromZero: false);

    private static ScalarValue RoundUp(CalcContext ctx, double value, double digits)
        => RoundTowards(value, digits, awayFromZero: true);

    /// <summary>
    /// ROUNDUP, ROUNDDOWN and TRUNC. Excel works on the 15 significant digit decimal form of the value,
    /// which is what <c>(decimal)double</c> gives, so <c>ROUNDUP(2.345,5)</c> is 2.345 and not the
    /// 2.34501 that scaling the binary value by 100000 and taking the ceiling gives.
    /// </summary>
    private static double RoundTowards(double value, double digits, bool awayFromZero)
    {
        var places = Math.Truncate(digits);

        // No digit is left to round: a double holds 15 to 17 significant digits.
        if (places > 27 || (places >= 0 && Math.Abs(value) >= 1e15))
            return value;

        if (TryRoundAsDecimal(value, places, awayFromZero, out var result))
            return result;

        var coef = Math.Pow(10, places);
        if (!awayFromZero)
            return Math.Truncate(value * coef) / coef;

        return (value >= 0 ? Math.Ceiling(value * coef) : Math.Floor(value * coef)) / coef;
    }

    /// <summary>
    /// The decimal path of <see cref="RoundTowards"/>. It gives <c>false</c> when the value has no
    /// decimal form to round: too large for a decimal, or so small that it converts to 0.
    /// </summary>
    private static bool TryRoundAsDecimal(double value, double places, bool awayFromZero, out double result)
    {
        result = 0;
        try
        {
            var exact = (decimal)value;

            // A magnitude below a decimal's 28 places converts to 0; the binary path still rounds it.
            if (exact == 0 && value != 0)
                return false;

            var factor = 1m;
            for (var i = 0; i < Math.Abs(places); i++)
                factor *= 10m;

            var scaled = places >= 0 ? exact * factor : exact / factor;
            var rounded = RoundDecimalTowards(scaled, awayFromZero);

            result = (double)(places >= 0 ? rounded / factor : rounded * factor);
            return true;
        }
        catch (OverflowException)
        {
            // Too large for a decimal: the caller takes the binary path.
            return false;
        }
    }

    private static decimal RoundDecimalTowards(decimal scaled, bool awayFromZero)
    {
        if (!awayFromZero)
            return decimal.Truncate(scaled);

        return scaled >= 0 ? decimal.Ceiling(scaled) : decimal.Floor(scaled);
    }

    private static ScalarValue Sec(double angle)
    {
        // Cos is actually never 0, because PI/2 can't be represented
        // as a double. It's just a really small number and the result
        // is thus never infinity.
        return 1.0 / Math.Cos(angle);
    }

    private static ScalarValue Sech(double angle)
    {
        return 1.0 / Math.Cosh(angle);
    }

    private static ScalarValue SeriesSum(CalcContext ctx, double input, double initial, double step, Array coefficients)
    {
        var total = 0d;
        var i = 0;
        foreach (var coefScalar in coefficients)
        {
            ctx.ThrowIfCancelled();
            if (!coefScalar.TryPickNumberOrBlank(out var coef, out var error))
                return error;

            total += coef * Math.Pow(input, initial + i * step);
            if (double.IsInfinity(total))
                return XLError.NumberInvalid;

            i++;
        }

        return total;
    }

    private static ScalarValue Sign(double number)
    {
        return Math.Sign(number);
    }

    private static ScalarValue Sin(double radians)
    {
        if (ExceedsTrigLimit(radians))
            return XLError.NumberInvalid;

        return Math.Sin(radians);
    }

    private static ScalarValue Sinh(double number)
    {
        var sinh = Math.Sinh(number);
        if (double.IsInfinity(sinh))
            return XLError.NumberInvalid;

        return sinh;
    }

    private static ScalarValue Sqrt(double number)
    {
        if (number < 0)
            return XLError.NumberInvalid;

        return Math.Sqrt(number);
    }

    private static ScalarValue SqrtPi(double number)
    {
        if (number < 0)
            return XLError.NumberInvalid;

        return Math.Sqrt(Math.PI * number);
    }

    private static AnyValue Subtotal(CalcContext ctx, double number, AnyValue[] fnArgs)
    {
        // 1..11 include manually hidden rows, 101..111 skip them. Both ignore nested SUBTOTALs.
        if (number is >= 1 and < 12)
            return ApplySubtotalFunction(ctx, (int)number, fnArgs, TallyNumbers.Subtotal10, TallyAll.Subtotal10);

        if (number is >= 101 and < 112)
            return ApplySubtotalFunction(ctx, (int)number - 100, fnArgs, TallyNumbers.Subtotal100, TallyAll.Subtotal100);

        return XLError.IncompatibleValue;
    }

    /// <summary>
    /// The function table SUBTOTAL (1..11) and AGGREGATE (1..13) share. The caller chooses the
    /// tallies, so it decides which cells are left out: <paramref name="numbers"/> reads the data for
    /// every function but COUNTA, and <paramref name="countA"/> reads it for COUNTA (function 3).
    /// </summary>
    private static AnyValue ApplySubtotalFunction(CalcContext ctx, int functionNumber, Span<AnyValue> args, TallyNumbers numbers, ITally countA)
    {
        if (!TryCheckReferences(args, out var error))
            return error;

        return functionNumber switch
        {
            1 => Statistical.Average(ctx, args, numbers),
            2 => Statistical.Count(ctx, args, numbers),
            3 => Statistical.Count(ctx, args, countA),
            4 => Statistical.Max(ctx, args, numbers),
            5 => Statistical.Min(ctx, args, numbers),
            6 => Product(ctx, args, numbers),
            7 => Statistical.StDev(ctx, args, numbers),
            8 => Statistical.StDevP(ctx, args, numbers),
            9 => Sum(ctx, args, numbers),
            10 => Statistical.Var(ctx, args, numbers),
            11 => Statistical.VarP(ctx, args, numbers),
            12 => Statistical.Median(ctx, args, numbers),
            13 => Statistical.Mode(ctx, args, numbers),
            _ => throw new UnreachableException(),
        };
    }

    /// <summary>
    /// SUBTOTAL and AGGREGATE 1..13 take references only. Measured in Excel 16 (#1341), the first
    /// error given as an argument is the result, even after an array and whatever the options say;
    /// otherwise an array, a single value or a missing argument is <c>#VALUE!</c>. Excel refuses
    /// most such SUBTOTAL formulas at entry.
    /// </summary>
    private static bool TryCheckReferences(Span<AnyValue> args, out XLError error)
    {
        foreach (var arg in args)
        {
            if (arg.TryPickError(out error))
                return false;
        }

        foreach (var arg in args)
        {
            if (!arg.TryPickReference(out _, out error))
                return false;
        }

        error = default;
        return true;
    }

    /// <summary>
    /// AGGREGATE(function_num, options, …) — one of nineteen aggregates over the remaining
    /// arguments, with the <c>options</c> argument choosing what is left out of the data set.
    /// Functions 1..13 take any number of ranges; 14..19 take one array and a k, because they pick
    /// a position within a single ordered set.
    /// </summary>
    private static AnyValue Aggregate(CalcContext ctx, Span<AnyValue> args)
    {
        // Only the data parameters are marked as taking a range, so the function number, the
        // options and the k arrive unreduced and have to be reduced to a number here.
        if (!args[0].TryReduceToNumber(ctx, out var functionArgument, out var functionError))
            return functionError;
        if (!args[1].TryReduceToNumber(ctx, out var optionsArgument, out var optionsError))
            return optionsError;

        var functionNumber = Math.Truncate(functionArgument);
        var options = Math.Truncate(optionsArgument);
        if (functionNumber is < 1 or > 19 || options is < 0 or > 7)
            return XLError.IncompatibleValue;

        // Options 0 to 3 skip nested SUBTOTAL and AGGREGATE; 4 to 7 skip nothing nested. Options
        // 1, 3, 5 and 7 hide rows; 2, 3, 6 and 7 ignore errors.
        var skipNested = options is <= 3;
        var skipHiddenRows = options is 1 or 3 or 5 or 7;
        var ignoreErrors = options is 2 or 3 or 6 or 7;
        var tally = TallyNumbers.Aggregate(skipNested, skipHiddenRows, ignoreErrors);

        // Functions 1..13 take any number of ranges.
        if (functionNumber <= 13)
        {
            var countA = TallyAll.AggregateCountA(skipNested, skipHiddenRows, ignoreErrors);
            return LiftedOverLaterRanges(ctx, (int)functionNumber, args[2..], tally, countA);
        }

        return AggregateOrderStatistic(ctx, functionNumber, args, tally);
    }

    /// <summary>
    /// AGGREGATE functions 1..13, once for each element of the arrays among the ranges after the first:
    /// <c>=SUM(AGGREGATE(9,6,B1:B3,INDIRECT({"A1";"A2"})))</c> adds two sums. MODE is not lifted, and is
    /// <c>#VALUE!</c> over more than one reference.
    /// </summary>
    private static AnyValue LiftedOverLaterRanges(CalcContext ctx, int function, Span<AnyValue> ranges, TallyNumbers tally, ITally countA)
    {
        var (rows, columns, holdsReference) = SizeOfArrays(ranges[1..]);
        if (rows == 0)
            return ApplySubtotalFunction(ctx, function, ranges, tally, countA);

        if (function == 13 && holdsReference && rows * columns > 1)
            return XLError.IncompatibleValue;

        var elements = ranges.ToArray();
        var totals = new ScalarValue[rows, columns];
        for (var y = 0; y < rows; ++y)
        {
            for (var x = 0; x < columns; ++x)
            {
                for (var i = 1; i < ranges.Length; ++i)
                {
                    if (ranges[i].TryPickArray(out var array))
                        elements[i] = ArrayOfReferences.GetBroadcastElement(array!, y, x);
                }

                totals[y, x] = ApplySubtotalFunction(ctx, function, elements, tally, countA).ReduceToScalar(ctx);
            }
        }

        return new ConstArray(totals);
    }

    /// <summary>The size the arrays among the ranges broadcast to, 0 when there is none, and whether one holds a reference.</summary>
    private static (int Rows, int Columns, bool HoldsReference) SizeOfArrays(Span<AnyValue> ranges)
    {
        var (rows, columns, holdsReference) = (0, 0, false);
        foreach (var range in ranges)
        {
            if (!range.TryPickArray(out var array))
                continue;

            rows = Math.Max(rows, array!.Height);
            columns = Math.Max(columns, array.Width);
            holdsReference |= ArrayOfReferences.HoldsReference(range);
        }

        return (rows, columns, holdsReference);
    }

    /// <summary>
    /// AGGREGATE functions 14..19, which take one array and a k. An error given as the data set is the
    /// result even where errors are ignored, and a missing data set is <c>#VALUE!</c>, both before an error
    /// in k. AGGREGATE is not lifted over an array of references there, which is <c>#VALUE!</c>:
    /// <c>=SUM(AGGREGATE(14,6,INDIRECT({"A1";"A2"}),1))</c>. Any other single value is no number, as in an
    /// array: <c>AGGREGATE(14,6,"5",1)</c> is <c>#NUM!</c>.
    /// </summary>
    private static AnyValue AggregateOrderStatistic(CalcContext ctx, double functionNumber, Span<AnyValue> args, TallyNumbers tally)
    {
        // The order statistics need the whole data set materialized, and a k to index it with.
        if (args.Length != 4)
            return XLError.IncompatibleValue;

        var data = OrderStatisticData(ctx, args[2], tally);
        if (!args[3].TryPickArray(out var ks))
            return OrderStatisticOf(ctx, functionNumber, args[2], data, args[3]);

        // Each element of an array k is an answer over the one data set:
        // =SUM(AGGREGATE(14,6,A1:A4,LET(x,1,{1;2}))) adds the largest and the second largest.
        var results = new ScalarValue[ks!.Height, ks.Width];
        for (var y = 0; y < ks.Height; ++y)
        {
            for (var x = 0; x < ks.Width; ++x)
                results[y, x] = OrderStatisticOf(ctx, functionNumber, args[2], data, ArrayOfReferences.GetBroadcastElement(ks, y, x)).ReduceToScalar(ctx);
        }

        return new ConstArray(results);
    }

    private static OneOf<List<double>, XLError> OrderStatisticData(CalcContext ctx, AnyValue data, TallyNumbers tally)
    {
        if (data.IsBlank || ArrayOfReferences.HoldsReference(data))
            return XLError.IncompatibleValue;

        if (data.TryPickError(out var error))
            return error;

        if (!data.IsLambda && data.TryPickScalar(out var single, out _) && !single.IsNumber)
            return XLError.NumberInvalid;

        return Statistical.CollectNumbers(ctx, [data], tally);
    }

    private static AnyValue OrderStatisticOf(CalcContext ctx, double functionNumber, AnyValue data,
        OneOf<List<double>, XLError> numbers, AnyValue k)
    {
        var hasNumbers = numbers.TryPickT0(out var values, out var dataError);
        if (!hasNumbers && (data.IsBlank || data.IsError))
            return dataError;

        if (!TryReduceToK(ctx, k, out var position, out var kError))
            return kError;

        return hasNumbers ? OrderStatistic(functionNumber, values!, position) : dataError;
    }

    /// <summary>
    /// The k of AGGREGATE. An array formula reads the cell of a range at the position of its own cell. A cell
    /// that is no number is <c>#VALUE!</c>, whatever error it holds, where an error given directly is itself.
    /// </summary>
    private static bool TryReduceToK(CalcContext ctx, AnyValue value, out double k, out XLError error)
    {
        var cell = ctx.Reduction == ArrayReduction.Element ? ctx.IntersectionOf(value, XLError.IncompatibleValue) : value;
        if (cell.TryReduceToNumber(ctx, out k, out error))
            return true;

        if (value.IsReference)
            error = XLError.IncompatibleValue;

        return false;
    }

    private static AnyValue OrderStatistic(double functionNumber, List<double> numbers, double k)
    {
        return functionNumber switch
        {
            14 => Statistical.NthLargest(numbers, k),
            15 => Statistical.NthSmallest(numbers, k),
            16 => Statistical.PercentileInclusive(numbers, k),
            17 => Statistical.QuartileInclusive(numbers, k),
            18 => Statistical.PercentileExclusive(numbers, k),
            _ => Statistical.QuartileExclusive(numbers, k),
        };
    }

    private static AnyValue Sum(CalcContext ctx, Span<AnyValue> args)
    {
        return Sum(ctx, args, TallyNumbers.Default);
    }

    /// <summary>
    /// SUM, and SUBTOTAL and AGGREGATE function 9. Measured in Excel 16 (#1323), the numbers are added
    /// in order, a range row by row, and the last addition is 0 when it cancels, as a <c>+</c> at the
    /// root of a formula is (see <see cref="XLMath.ZeroIfCancelled"/>). SUMIF and SUMIFS keep the residue.
    /// </summary>
    private static AnyValue Sum(CalcContext ctx, Span<AnyValue> args, TallyNumbers tally)
    {
        var result = tally.Tally(ctx, args, new SumState(0, 0));
        if (!result.TryPickT0(out var state, out var error))
            return error;

        return XLMath.ZeroIfCancelled(state.PreviousTotal, state.Total);
    }

    private static AnyValue SumOfMatches(CalcContext ctx, AnyValue sumRange, TallyCriteria tally)
    {
        var result = tally.Tally(ctx, [sumRange], new SumState(0, 0));
        if (!result.TryPickT0(out var state, out var error))
            return error;

        return state.Total;
    }

    private static AnyValue SumIf(CalcContext ctx, AnyValue range, ScalarValue selectionCriteria, AnyValue sumRange)
    {
        // Sum range is optional. If not specified, use the range as the sum range.
        if (sumRange.IsBlank)
            sumRange = range;

        if (!TallyCriteria.TryCreateSingle(ctx, range, selectionCriteria, sumRange, null, out var tally, out var error))
            return error;

        return SumOfMatches(ctx, sumRange, tally);
    }

    private static AnyValue SumIfs(CalcContext ctx, AnyValue sumRange, List<(AnyValue Range, ScalarValue Criteria)> criteriaRanges)
    {
        if (!TallyCriteria.TryCreate(ctx, sumRange, criteriaRanges, null, out var tally, out var error))
            return error;

        return SumOfMatches(ctx, sumRange, tally);
    }

    private static AnyValue SumProduct(CalcContext _, Array[] areas)
    {
        if (areas.Length < 1)
            return XLError.IncompatibleValue;

        // Excel multiplies a reference in an array of references as no number, not as #VALUE!:
        // SUMPRODUCT(INDIRECT({"A1";"B2"})) is 0.
        for (var i = 0; i < areas.Length; ++i)
        {
            if (areas[i] is ArrayOfReferences references)
                areas[i] = references.WithReferencesAsText();
        }

        // An error argument is the result before any size check: SUMPRODUCT(A1:A3,#N/A) is #N/A.
        foreach (var area in areas)
        {
            if (area.Width == 1 && area.Height == 1 && area[0, 0].TryPickError(out var error))
                return error;
        }

        if (!ValidateSumProductDimensions(areas, out var width, out var height))
            return XLError.IncompatibleValue;

        return CalculateSumProduct(areas, width, height);
    }

    private static bool ValidateSumProductDimensions(Array[] areas, out int width, out int height)
    {
        width = 0;
        height = 0;

        foreach (var area in areas)
        {
            var areaWidth = area.Width;
            var areaHeight = area.Height;

            if (IsSingleBlankCell(area, areaWidth, areaHeight))
                return false;

            if (!MatchesSumProductDimensions(areaWidth, areaHeight, ref width, ref height))
                return false;
        }

        return true;
    }

    private static bool IsSingleBlankCell(Array area, int areaWidth, int areaHeight)
    {
        return areaWidth == 1 && areaHeight == 1 && area[0, 0].IsBlank;
    }

    /// <summary>
    /// Adopt the dimensions of the first area, then check every other area has the same ones.
    /// </summary>
    private static bool MatchesSumProductDimensions(int areaWidth, int areaHeight, ref int width, ref int height)
    {
        if (width == 0) width = areaWidth;
        if (height == 0) height = areaHeight;

        return width == areaWidth && height == areaHeight;
    }

    private static AnyValue CalculateSumProduct(Array[] areas, int width, int height)
    {
        var sum = 0.0;
        for (var rowIdx = 0; rowIdx < height; ++rowIdx)
        {
            for (var colIdx = 0; colIdx < width; ++colIdx)
            {
                if (!TryMultiplyCells(areas, rowIdx, colIdx, out var product, out var error))
                    return error;

                sum += product;
            }
        }

        return sum;
    }

    /// <summary>
    /// Multiply the cells at the same position of all areas. Non-numbers count as 0, errors stop the product.
    /// </summary>
    private static bool TryMultiplyCells(Array[] areas, int rowIdx, int colIdx, out double product, out XLError error)
    {
        product = 0;
        for (var i = 0; i < areas.Length; i++)
        {
            var scalar = areas[i][rowIdx, colIdx];

            if (scalar.TryPickError(out error))
                return false;

            if (!scalar.TryPickNumber(out var number))
                number = 0;

            product = i == 0 ? number : XLMath.ZeroIfSubnormal(product * number);
        }

        error = default;
        return true;
    }

    private static AnyValue SumX2My2(CalcContext ctx, Span<AnyValue> args)
        => SumOfPairs(ctx, args, static (x, y) => x * x - y * y);

    private static AnyValue SumX2Py2(CalcContext ctx, Span<AnyValue> args)
        => SumOfPairs(ctx, args, static (x, y) => x * x + y * y);

    private static AnyValue SumXMy2(CalcContext ctx, Span<AnyValue> args)
        => SumOfPairs(ctx, args, static (x, y) => (x - y) * (x - y));

    /// <summary>
    /// The sum of <paramref name="term"/> over the pairs of values at the same place in two arrays,
    /// read row by row, so the arrays need the same count of values but not the same shape. A pair
    /// that is not two numbers is skipped, and with no pair left the result is <c>#DIV/0!</c>. An
    /// error anywhere is the answer, the first in x before any in y, but only once the counts match:
    /// SUMXMY2({1,#DIV/0!,3},{4,5}) is <c>#N/A</c>.
    /// </summary>
    private static AnyValue SumOfPairs(CalcContext ctx, Span<AnyValue> args, Func<double, double, double> term)
    {
        if (!TryPickPairArray(ctx, args[0], out var xs, out var error) ||
            !TryPickPairArray(ctx, args[1], out var ys, out error))
            return error;

        long count = (long)xs.Width * xs.Height;
        if ((long)ys.Width * ys.Height != count)
            return XLError.NoValueAvailable;

        if (TryFindError(xs, out error) || TryFindError(ys, out error))
            return error;

        var sum = 0.0;
        var pairs = 0;
        for (long i = 0; i < count; i++)
        {
            if (xs[(int)(i / xs.Width), (int)(i % xs.Width)].TryPickNumber(out var x) &&
                ys[(int)(i / ys.Width), (int)(i % ys.Width)].TryPickNumber(out var y))
            {
                sum += term(x, y);
                pairs++;
            }
        }

        if (pairs == 0)
            return XLError.DivisionByZero;

        return double.IsFinite(sum) ? sum : XLError.NumberInvalid;
    }

    /// <summary>
    /// An argument of SUMX2MY2 and its kin as an array. A single value, a single cell included, is
    /// checked before the counts are compared: an error is the answer and a blank cell is
    /// <c>#VALUE!</c>, as in SUMPRODUCT. A reference of several areas is <c>#VALUE!</c>. A reference
    /// an array of references holds is a missing element, so <c>#NUM!</c>.
    /// </summary>
    private static bool TryPickPairArray(CalcContext ctx, in AnyValue arg, out Array array, out XLError error)
    {
        error = default;
        if (!arg.TryPickSingleOrMultiValue(out var scalar, out var collection, ctx))
        {
            array = collection is ArrayOfReferences references ? references.WithReferencesMissing() : collection!;
            return true;
        }

        array = new ScalarArray(scalar, 1, 1);
        if (scalar.TryPickError(out error))
            return false;

        if (scalar.IsBlank)
        {
            error = XLError.IncompatibleValue;
            return false;
        }

        return true;
    }

    /// <summary>The first error of the array, where a missing element is <c>#NUM!</c> (#1342).</summary>
    internal static bool TryFindError(Array array, out XLError error)
    {
        foreach (var value in array)
        {
            if (value.IsMissing)
            {
                error = XLError.NumberInvalid;
                return true;
            }

            if (value.TryPickError(out error))
                return true;
        }

        error = default;
        return false;
    }

    private static AnyValue SumSq(CalcContext ctx, Span<AnyValue> args)
    {
        var result = TallyNumbers.Default.Tally(ctx, args, new SumSqState(0.0));
        if (!result.TryPickT0(out var sumSq, out var error))
            return error;

        return sumSq.Total;
    }

    private static ScalarValue Tan(double radians)
    {
        if (ExceedsTrigLimit(radians))
            return XLError.NumberInvalid;

        return Math.Tan(radians);
    }

    /// <summary>
    /// Cutoff point for Excel's SIN, COS and TAN: 2^27 radians and above is <c>#NUM!</c>, and the
    /// largest value below it still has a result. .NET Core allows all values and .NET Fx ~&lt; 1e+19.
    /// To ensure consistent behavior for all platforms, respect Excel limit. It's lower than both the
    /// .NET Core and the .NET Fx one, and without it the result for a huge angle differs between
    /// operating systems.
    /// </summary>
    private static bool ExceedsTrigLimit(double radians) => Math.Abs(radians) >= 134217728;

    private static ScalarValue Tanh(double number)
    {
        return Math.Tanh(number);
    }

    private static ScalarValue Trunc(CalcContext ctx, double number, double digits)
        => RoundTowards(number, digits, awayFromZero: false);

    private static Dictionary<int, IReadOnlyList<(string Symbol, int Value)>> BuildRomanForms()
    {
        // Roman numbers can have several forms and each one has a different set of possible values.
        // In Excel, each successive one has more subtract values than previous one.
        var allForms = new Dictionary<int, IReadOnlyList<(string Symbol, int Value)>>();
        var form0 = new List<(string Symbol, int Value)>
        {
            ("M", 1000), ("CM", 900),
            ("D", 500), ("CD", 400),
            ("C", 100), ("XC", 90),
            ("L", 50), ("XL", 40),
            ("X", 10), ("IX", 9),
            ("V", 5), ("IV", 4),
            ("I", 1),
        };
        allForms.Add(0, form0);

        var form1Additions = new (string Symbol, int Value)[]
        {
            ("LM", 950),
            ("LD", 450),
            ("VC", 95),
            ("VL", 45),
        };
        var form1 = form0.Concat(form1Additions).OrderByDescending(x => x.Value).ToArray();
        allForms.Add(1, form1);

        var form2Additions = new (string Symbol, int Value)[]
        {
            ("XM", 990),
            ("XD", 490),
            ("IC", 99),
            ("IL", 49),
        };
        var form2 = form1.Concat(form2Additions).OrderByDescending(x => x.Value).ToArray();
        allForms.Add(2, form2);

        var form3Additions = new (string Symbol, int Value)[]
        {
            ("VM", 995),
            ("VD", 495),
        };
        var form3 = form2.Concat(form3Additions).OrderByDescending(x => x.Value).ToArray();
        allForms.Add(3, form3);

        var form4Additions = new (string Symbol, int Value)[]
        {
            ("IM", 999),
            ("ID", 499),
        };
        var form4 = form3.Concat(form4Additions).OrderByDescending(x => x.Value).ToArray();
        allForms.Add(4, form4);
        return allForms;
    }

    private readonly record struct SumState(double Total, double PreviousTotal) : ITallyState<SumState>
    {
        public SumState Tally(double number) => new(Total + number, Total);
    }

    private readonly record struct SumSqState(double Total) : ITallyState<SumSqState>
    {
        public SumSqState Tally(double number)
        {
            return new SumSqState(Total + number * number);
        }
    }

    private readonly record struct ProductState(double Result, bool HasValues) : ITallyState<ProductState>
    {
        public ProductState Tally(double number) => new(HasValues ? XLMath.ZeroIfSubnormal(Result * number) : number, true);
    }
}
