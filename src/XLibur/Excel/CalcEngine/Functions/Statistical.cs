using System;
using System.Collections.Generic;
using System.Linq;
using XLibur.Excel.CalcEngine.Functions;
using static XLibur.Excel.CalcEngine.Functions.SignatureAdapter;

#pragma warning disable S1244 // Intentional exact float comparison for Excel formula compatibility

namespace XLibur.Excel.CalcEngine;

// S4136 wants every overload group adjacent. Members here are ordered by the Excel function they implement,
// which is the order a reader follows; regrouping by name would break it.
#pragma warning disable S4136
internal static class Statistical
{
    // Argument positions that may be ranges in *IFS functions that take a leading value range:
    // the value range at position 0, then the criteria ranges at odd positions (criteria values,
    // at even positions, are scalars). Mirrors MathTrig.SumIfsAllowedRangeParams.
    private static readonly int[] ValueAndCriteriaRangeParams =
        new[] { 0 }.Concat(Enumerable.Range(0, 128).Select(x => x * 2 + 1)).ToArray();

    public static void Register(FunctionRegistry ce)
    {
        ce.RegisterFunction("AVERAGE", 1, int.MaxValue, Average, FunctionFlags.Range | FunctionFlags.ReadsReferencedCells, AllowRange.All); // Returns the average (arithmetic mean) of the arguments
        ce.RegisterFunction("AVERAGEA", 1, int.MaxValue, AverageA, FunctionFlags.Range | FunctionFlags.ReadsReferencedCells, AllowRange.All);
        ce.RegisterFunction("AVERAGEIF", 2, 3, AdaptLastOptional(AverageIf), FunctionFlags.Range | FunctionFlags.TakesReferences, AllowRange.Only, 0, 2); // Returns the average of cells that meet a criterion
        ce.RegisterFunction("AVERAGEIFS", 3, 255, AdaptIfs(AverageIfs), FunctionFlags.Range | FunctionFlags.TakesReferences, AllowRange.Only, ValueAndCriteriaRangeParams); // Returns the average of cells that meet multiple criteria
        //BETADIST	Returns the beta cumulative distribution function
        //BETAINV   Returns the inverse of the cumulative distribution function for a specified beta distribution
        ce.RegisterFunction("BINOM.DIST.RANGE", 3, 4, AdaptLastOptional(BinomDistRange, double.NaN), FunctionFlags.Scalar | FunctionFlags.Future); // Probability of a trial result using a binomial distribution
        ce.RegisterFunction("BINOMDIST", 4, 4, Adapt(BinomDist), FunctionFlags.Scalar); //BINOMDIST	Returns the individual term binomial distribution probability
        ce.RegisterFunction("BINOM.DIST", 4, 4, Adapt(BinomDist), FunctionFlags.Scalar); // In theory more precise BINOMDIST.
        //CHIDIST	Returns the one-tailed probability of the chi-squared distribution
        //CHIINV	Returns the inverse of the one-tailed probability of the chi-squared distribution
        //CHITEST	Returns the test for independence
        //CONFIDENCE	Returns the confidence interval for a population mean
        //CORREL	Returns the correlation coefficient between two data sets
        ce.RegisterFunction("COUNT", 1, int.MaxValue, Count, FunctionFlags.Range, AllowRange.All);
        ce.RegisterFunction("COUNTA", 1, 255, CountA, FunctionFlags.Range, AllowRange.All);
        ce.RegisterFunction("COUNTBLANK", 1, 1, Adapt(CountBlank), FunctionFlags.Range | FunctionFlags.TakesReferences, AllowRange.All);
        ce.RegisterFunction("COUNTIF", 2, 2, Adapt((Func<CalcContext, AnyValue, ScalarValue, AnyValue>)CountIf), FunctionFlags.Range | FunctionFlags.TakesReferences, AllowRange.Only, 0);
        ce.RegisterFunction("COUNTIFS", 2, 255, AdaptIfs(CountIfs), FunctionFlags.Range | FunctionFlags.TakesReferences, AllowRange.Only, Enumerable.Range(0, 128).Select(x => x * 2).ToArray());
        //COVAR	Returns covariance, the average of the products of paired deviations
        //CRITBINOM	Returns the smallest value for which the cumulative binomial distribution is less than or equal to a criterion value
        ce.RegisterFunction("DEVSQ", 1, 255, DevSq, FunctionFlags.Range | FunctionFlags.ReadsReferencedCells, AllowRange.All); // Returns the sum of squares of deviations
        //EXPONDIST	Returns the exponential distribution
        //FDIST	Returns the F probability distribution
        //FINV	Returns the inverse of the F probability distribution
        ce.RegisterFunction("FISHER", 1, 1, Adapt(Fisher), FunctionFlags.Scalar); // Returns the Fisher transformation
        ce.RegisterFunction("FISHERINV", 1, 1, Adapt(FisherInv), FunctionFlags.Scalar); // Returns the inverse of the Fisher transformation
        //FORECAST	Returns a value along a linear trend
        //FREQUENCY	Returns a frequency distribution as a vertical array
        //FTEST	Returns the result of an F-test
        //GAMMADIST	Returns the gamma distribution
        //GAMMAINV	Returns the inverse of the gamma cumulative distribution
        //GAMMALN	Returns the natural logarithm of the gamma function, Γ(x)
        ce.RegisterFunction("GEOMEAN", 1, 255, GeoMean, FunctionFlags.Range | FunctionFlags.ReadsReferencedCells, AllowRange.All); // Returns the geometric mean
        //GROWTH	Returns values along an exponential trend
        //HARMEAN	Returns the harmonic mean
        //HYPGEOMDIST	Returns the hypergeometric distribution
        //INTERCEPT	Returns the intercept of the linear regression line
        //KURT	Returns the kurtosis of a data set
        //LARGE	Returns the k-th largest value in a data set
        ce.RegisterFunction("LARGE", 2, 2, AdaptArrayErrorFirst(Large), FunctionFlags.Range, AllowRange.Only, 0);
        //LINEST	Returns the parameters of a linear trend
        //LOGEST	Returns the parameters of an exponential trend
        //LOGINV	Returns the inverse of the lognormal distribution
        //LOGNORMDIST	Returns the cumulative lognormal distribution
        ce.RegisterFunction("MAX", 1, 255, Max, FunctionFlags.Range | FunctionFlags.ReadsReferencedCells, AllowRange.All);
        ce.RegisterFunction("MAXA", 1, int.MaxValue, MaxA, FunctionFlags.Range | FunctionFlags.ReadsReferencedCells, AllowRange.All);
        ce.RegisterFunction("MAXIFS", 3, 255, AdaptIfs(MaxIfs), FunctionFlags.Range | FunctionFlags.TakesReferences, AllowRange.Only, ValueAndCriteriaRangeParams); // Returns the maximum of cells that meet multiple criteria
        ce.RegisterFunction("MEDIAN", 1, int.MaxValue, Median, FunctionFlags.Range, AllowRange.All);
        ce.RegisterFunction("MIN", 1, int.MaxValue, Min, FunctionFlags.Range | FunctionFlags.ReadsReferencedCells, AllowRange.All);
        ce.RegisterFunction("MINA", 1, int.MaxValue, MinA, FunctionFlags.Range | FunctionFlags.ReadsReferencedCells, AllowRange.All);
        ce.RegisterFunction("MINIFS", 3, 255, AdaptIfs(MinIfs), FunctionFlags.Range | FunctionFlags.TakesReferences, AllowRange.Only, ValueAndCriteriaRangeParams); // Returns the minimum of cells that meet multiple criteria
        ce.RegisterFunction("MODE", 1, 255, Mode, FunctionFlags.Range, AllowRange.All); // Returns the most common value in a data set
        ce.RegisterFunction("MODE.SNGL", 1, 255, Mode, FunctionFlags.Range, AllowRange.All);
        ce.RegisterFunction("MODE.MULT", 1, 255, ModeMult, FunctionFlags.Range | FunctionFlags.Future | FunctionFlags.ReturnsArray, AllowRange.All); // Returns every value tied for most common
        //NEGBINOMDIST	Returns the negative binomial distribution
        //NORMDIST	Returns the normal cumulative distribution
        //NORMINV	Returns the inverse of the normal cumulative distribution
        //NORMSDIST	Returns the standard normal cumulative distribution
        //NORMSINV	Returns the inverse of the standard normal cumulative distribution
        //PEARSON	Returns the Pearson product moment correlation coefficient
        ce.RegisterFunction("PERCENTILE", 2, 2, AdaptArrayErrorFirst(Percentile), FunctionFlags.Range, AllowRange.Only, 0); // Returns the k-th percentile of values in a range
        ce.RegisterFunction("PERCENTILE.INC", 2, 2, AdaptArrayErrorFirst(Percentile), FunctionFlags.Range, AllowRange.Only, 0);
        ce.RegisterFunction("PERCENTILE.EXC", 2, 2, Adapt(PercentileExc), FunctionFlags.Range | FunctionFlags.Future, AllowRange.Only, 0); // The k-th percentile, exclusive of the endpoints
        ce.RegisterFunction("PERCENTRANK", 2, 3, PercentRankInc, FunctionFlags.Range, AllowRange.Only, 0); // Returns the percentage rank of a value in a data set
        ce.RegisterFunction("PERCENTRANK.INC", 2, 3, PercentRankInc, FunctionFlags.Range | FunctionFlags.Future, AllowRange.Only, 0);
        ce.RegisterFunction("PERCENTRANK.EXC", 2, 3, PercentRankExc, FunctionFlags.Range | FunctionFlags.Future, AllowRange.Only, 0);
        ce.RegisterFunction("PERMUT", 2, 2, Adapt(Permut), FunctionFlags.Scalar); // Returns the number of permutations for a given number of objects
        ce.RegisterFunction("PERMUTATIONA", 2, 2, Adapt(PermutationA), FunctionFlags.Scalar | FunctionFlags.Future); // Permutations of a number of objects, with repetition
        //POISSON	Returns the Poisson distribution
        //PROB	Returns the probability that values in a range are between two limits
        ce.RegisterFunction("QUARTILE", 2, 2, AdaptArrayErrorFirst(Quartile), FunctionFlags.Range, AllowRange.Only, 0); // Returns the quartile of a data set
        ce.RegisterFunction("QUARTILE.INC", 2, 2, AdaptArrayErrorFirst(Quartile), FunctionFlags.Range, AllowRange.Only, 0);
        ce.RegisterFunction("QUARTILE.EXC", 2, 2, Adapt(QuartileExc), FunctionFlags.Range | FunctionFlags.Future, AllowRange.Only, 0); // The quartile, exclusive of the endpoints
        ce.RegisterFunction("RANK", 2, 3, Rank, FunctionFlags.Range | FunctionFlags.TakesReferences, AllowRange.Only, 1); // Returns the rank of a number in a list of numbers
        ce.RegisterFunction("RANK.EQ", 2, 3, Rank, FunctionFlags.Range | FunctionFlags.TakesReferences, AllowRange.Only, 1);
        ce.RegisterFunction("RANK.AVG", 2, 3, RankAvg, FunctionFlags.Range | FunctionFlags.TakesReferences | FunctionFlags.Future, AllowRange.Only, 1); // Rank, with tied values sharing the average of the ranks they span
        //RSQ	Returns the square of the Pearson product moment correlation coefficient
        //SKEW	Returns the skewness of a distribution
        //SLOPE	Returns the slope of the linear regression line
        ce.RegisterFunction("SMALL", 2, 2, AdaptArrayErrorFirst(Small), FunctionFlags.Range, AllowRange.Only, 0); // Returns the k-th smallest value in a data set
        ce.RegisterFunction("STANDARDIZE", 3, 3, Adapt(Standardize), FunctionFlags.Scalar); // Returns a normalized value
        ce.RegisterFunction("STDEV", 1, int.MaxValue, StDev, FunctionFlags.Range | FunctionFlags.ReadsReferencedCells, AllowRange.All);
        ce.RegisterFunction("STDEVA", 1, int.MaxValue, StDevA, FunctionFlags.Range | FunctionFlags.ReadsReferencedCells, AllowRange.All);
        ce.RegisterFunction("STDEVP", 1, int.MaxValue, StDevP, FunctionFlags.Range | FunctionFlags.ReadsReferencedCells, AllowRange.All);
        ce.RegisterFunction("STDEVPA", 1, int.MaxValue, StDevPA, FunctionFlags.Range | FunctionFlags.ReadsReferencedCells, AllowRange.All);
        ce.RegisterFunction("STDEV.S", 1, int.MaxValue, StDev, FunctionFlags.Range | FunctionFlags.ReadsReferencedCells, AllowRange.All);
        ce.RegisterFunction("STDEV.P", 1, int.MaxValue, StDevP, FunctionFlags.Range | FunctionFlags.ReadsReferencedCells, AllowRange.All);
        //STEYX	Returns the standard error of the predicted y-value for each x in the regression
        //TDIST	Returns the Student's t-distribution
        ce.RegisterFunction("TINV", 2, 2, Adapt(TInv2S), FunctionFlags.Scalar); // Returns the two-tailed inverse of the Student's t-distribution (legacy)
        ce.RegisterFunction("T.INV", 2, 2, Adapt(TInv), FunctionFlags.Scalar); // Returns the left-tailed inverse of the Student's t-distribution
        ce.RegisterFunction("T.INV.2T", 2, 2, Adapt(TInv2S), FunctionFlags.Scalar); // Returns the two-tailed inverse of the Student's t-distribution
        //TREND	Returns values along a linear trend
        //TRIMMEAN	Returns the mean of the interior of a data set
        //TTEST	Returns the probability associated with a Student's t-test
        ce.RegisterFunction("VAR", 1, int.MaxValue, Var, FunctionFlags.Range | FunctionFlags.ReadsReferencedCells, AllowRange.All);
        ce.RegisterFunction("VARA", 1, int.MaxValue, VarA, FunctionFlags.Range | FunctionFlags.ReadsReferencedCells, AllowRange.All);
        ce.RegisterFunction("VARP", 1, int.MaxValue, VarP, FunctionFlags.Range | FunctionFlags.ReadsReferencedCells, AllowRange.All);
        ce.RegisterFunction("VARPA", 1, int.MaxValue, VarPA, FunctionFlags.Range | FunctionFlags.ReadsReferencedCells, AllowRange.All);
        ce.RegisterFunction("VAR.S", 1, int.MaxValue, Var, FunctionFlags.Range | FunctionFlags.ReadsReferencedCells, AllowRange.All);
        ce.RegisterFunction("VAR.P", 1, int.MaxValue, VarP, FunctionFlags.Range | FunctionFlags.ReadsReferencedCells, AllowRange.All);
        //WEIBULL	Returns the Weibull distribution
        //ZTEST	Returns the one-tailed probability-value of a z-test
    }

    private static AnyValue Average(CalcContext ctx, Span<AnyValue> args)
    {
        return Average(ctx, args, TallyNumbers.Default);
    }

    /// <summary>
    /// AVERAGE, AVERAGEA, and SUBTOTAL and AGGREGATE function 1 divide the sum SUM gives, whose last
    /// addition is 0 when it cancels (#1323). AVERAGEIF and AVERAGEIFS keep the residue.
    /// </summary>
    internal static AnyValue Average(CalcContext ctx, Span<AnyValue> args, ITally tally)
    {
        return Average(ctx, args, tally, static state => XLMath.ZeroIfCancelled(state.PreviousSum, state.Sum));
    }

    private static AnyValue AverageOfMatches(CalcContext ctx, AnyValue averageRange, ITally tally)
    {
        return Average(ctx, [averageRange], tally, static state => state.Sum);
    }

    private static AnyValue Average(CalcContext ctx, Span<AnyValue> args, ITally tally, Func<SumState, double> sum)
    {
        if (args.Length < 1)
            return XLError.IncompatibleValue;

        if (!tally.Tally(ctx, args, new SumState()).TryPickT0(out var state, out var error))
            return error;

        if (state.SampleCount == 0)
            return XLError.DivisionByZero;

        return XLMath.ZeroIfSubnormal(sum(state) / state.SampleCount);
    }

    private static AnyValue AverageA(CalcContext ctx, Span<AnyValue> args)
    {
        return Average(ctx, args, TallyAll.WithArrayText);
    }

    private static AnyValue BinomDist(double numberSuccesses, double numberTrials, double successProbability, bool cumulativeFlag)
    {
        if (successProbability is < 0 or > 1)
            return XLError.NumberInvalid;

        if (cumulativeFlag)
            return BinomCumulativeDist(numberSuccesses, numberTrials, successProbability);

        var result = BinomDist(numberSuccesses, numberTrials, successProbability);
        if (!result.TryPickT0(out var binomDist, out var error))
            return error;

        return binomDist;
    }

    private static ScalarValue BinomDistRange(CalcContext ctx, double trials, double probability, double lower, double upper)
    {
        trials = Math.Truncate(trials);
        lower = Math.Truncate(lower);
        upper = double.IsNaN(upper) ? lower : Math.Truncate(upper);
        if (trials < 0 || probability is < 0 or > 1 || lower < 0 || lower > trials || upper < lower || upper > trials)
            return XLError.NumberInvalid;

        var sum = 0d;
        for (var x = lower; x <= upper; ++x)
        {
            if (!BinomDist(x, trials, probability).TryPickT0(out var term, out var error))
                return error;

            sum += term;
        }

        return Math.Min(sum, 1);
    }

    private static AnyValue BinomCumulativeDist(double numberSuccesses, double numberTrials, double successProbability)
    {
        var cdf = 0d;
        for (var y = 0; y <= numberSuccesses; ++y)
        {
            var termResult = BinomDist(y, numberTrials, successProbability);
            if (!termResult.TryPickT0(out var pf, out var termError))
                return termError;

            cdf += pf;
        }

        if (double.IsNaN(cdf) || double.IsInfinity(cdf))
            return XLError.NumberInvalid;

        return cdf;
    }

    private static OneOf<double, XLError> BinomDist(double x, double n, double p)
    {
        if (x < 0 || n < 0)
            return XLError.NumberInvalid;

        x = Math.Floor(x);
        n = Math.Floor(n);

        // Excel allows at most int.MaxValue multiplications.
        if (n >= int.MaxValue || x > n)
            return XLError.NumberInvalid;

        var binomDist = n <= 1000 && TryDirectBinomTerm(x, n, p, out var direct)
            ? direct
            : Math.Exp(BinomLogTerm(x, n, p));
        if (double.IsNaN(binomDist) || double.IsInfinity(binomDist))
            return XLError.NumberInvalid;

        return binomDist;
    }

    /// <summary>
    /// <c>COMBIN(n, x) p^x (1-p)^(n-x)</c> as written, false when a factor overflows or underflows.
    /// Only for small n: the rounding of 1-p grows n-fold in its power, so at n = 1E9 it costs eight
    /// digits. The saddle-point formula avoids that, and also a difference of LnGamma values, which
    /// loses about as many digits as n has.
    /// </summary>
    private static bool TryDirectBinomTerm(double x, double n, double p, out double term)
    {
        var pPower = Math.Pow(p, x);
        var qPower = Math.Pow(1 - p, n - x);
        term = XLMath.Combin(n, x) * pPower * qPower;
        return double.IsNormal(pPower) && double.IsNormal(qPower) && double.IsNormal(term);
    }

    /// <summary>Loader's saddle-point evaluation of <c>ln(COMBIN(n, x) p^x (1-p)^(n-x))</c>, for 0 &lt; p &lt; 1.</summary>
    private static double BinomLogTerm(double x, double n, double p)
    {
        var q = 1 - p;
        if (x == 0)
            return n * Math.Log(q);
        if (x == n)
            return n * Math.Log(p);

        return StirlingError(n) - StirlingError(x) - StirlingError(n - x)
               - DeviancePart(x, n * p) - DeviancePart(n - x, n * q)
               + 0.5 * Math.Log(n / (2 * Math.PI * x * (n - x)));
    }

    private static double StirlingError(double n)
    {
        if (n <= 15)
            return XLMath.LnGamma(n + 1) - (n + 0.5) * Math.Log(n) + n - 0.5 * Math.Log(2 * Math.PI);

        var nn = n * n;
        return (1d / 12 - (1d / 360 - (1d / 1260 - (1d / 1680 - 1d / 1188 / nn) / nn) / nn) / nn) / n;
    }

    private static double DeviancePart(double x, double np)
    {
        if (Math.Abs(x - np) >= 0.1 * (x + np))
            return x * Math.Log(x / np) + np - x;

        var v = (x - np) / (x + np);
        var sum = (x - np) * v;
        var term = 2 * x * v;
        v *= v;
        for (var j = 1; j < 1000; ++j)
        {
            term *= v;
            var next = sum + term / (2 * j + 1);
            if (next == sum)
                break;

            sum = next;
        }

        return sum;
    }

    private static AnyValue Count(CalcContext ctx, Span<AnyValue> args)
    {
        return Count(ctx, args, TallyNumbers.Count);
    }

    internal static AnyValue Count(CalcContext ctx, Span<AnyValue> args, ITally tally)
    {
        if (args.Length < 1)
            return XLError.IncompatibleValue;

        var result = tally.Tally(ctx, args, new CountState(0));
        if (!result.TryPickT0(out var state, out var error))
            return error;

        return state.TallyCount;
    }

    private static AnyValue CountA(CalcContext ctx, Span<AnyValue> args)
    {
        return Count(ctx, args, TallyAll.CountA);
    }

    private static AnyValue CountBlank(CalcContext ctx, AnyValue arg)
    {
        if (!arg.TryPickArea(out var area, out var error))
            return error;

        // To be efficient for cases like whole sheet with only few values, calculate
        // the blank count as number of total area size without non-blank cells.
        var nonBlankCount = ctx.GetNonBlankValues(new Reference(area))
            .LongCount(static value => !value.IsBlank && !(value.IsText && value.GetText().Length == 0));

        return area.Size - nonBlankCount;
    }

    private static AnyValue CountIf(CalcContext ctx, AnyValue countRange, ScalarValue selectionCriteria)
    {
        if (!TallyCriteria.TryCreateSingle(ctx, countRange, selectionCriteria, countRange, CountEveryMatch, out var tally, out var createError))
            return createError;

        return CountMatches(ctx, countRange, tally);
    }

    private static AnyValue CountIfs(CalcContext ctx, List<(AnyValue Range, ScalarValue Criteria)> criteriaRanges)
    {
        // The values of the tallied range aren't used, so the first criteria range stands in for it.
        var countRange = criteriaRanges[0].Range;
        if (!TallyCriteria.TryCreate(ctx, countRange, criteriaRanges, CountEveryMatch, out var tally, out var createError))
            return createError;

        return CountMatches(ctx, countRange, tally);
    }

    /// <summary>A <c>COUNTIF(S)</c> tally counts a matching cell whatever its value.</summary>
    private static readonly Func<ScalarValue, double?> CountEveryMatch = static _ => 1;

    private static AnyValue CountMatches(CalcContext ctx, AnyValue countRange, TallyCriteria tally)
    {
        var result = tally.Tally(ctx, new[] { countRange }, new CountState(0));
        if (!result.TryPickT0(out var state, out var error))
            return error;

        return state.TallyCount;
    }

    private static AnyValue AverageIf(CalcContext ctx, AnyValue range, ScalarValue selectionCriteria, AnyValue averageRange)
    {
        // Average range is optional. If not specified, use the criteria range as the average range.
        if (averageRange.IsBlank)
            averageRange = range;

        if (!TallyCriteria.TryCreateSingle(ctx, range, selectionCriteria, averageRange, null, out var tally, out var error))
            return error;

        // Average returns #DIV/0! when no cell satisfies the criterion, matching Excel.
        return AverageOfMatches(ctx, averageRange, tally);
    }

    private static AnyValue AverageIfs(CalcContext ctx, AnyValue averageRange, List<(AnyValue Range, ScalarValue Criteria)> criteriaRanges)
    {
        if (!TallyCriteria.TryCreate(ctx, averageRange, criteriaRanges, null, out var tally, out var error))
            return error;

        // #DIV/0! when nothing matches, matching Excel.
        return AverageOfMatches(ctx, averageRange, tally);
    }

    private static AnyValue MaxIfs(CalcContext ctx, AnyValue maxRange, List<(AnyValue Range, ScalarValue Criteria)> criteriaRanges)
    {
        if (!TallyCriteria.TryCreate(ctx, maxRange, criteriaRanges, null, out var tally, out var error))
            return error;

        // Max returns 0 when nothing matches, matching Excel.
        return Max(ctx, new[] { maxRange }, tally);
    }

    private static AnyValue MinIfs(CalcContext ctx, AnyValue minRange, List<(AnyValue Range, ScalarValue Criteria)> criteriaRanges)
    {
        if (!TallyCriteria.TryCreate(ctx, minRange, criteriaRanges, null, out var tally, out var error))
            return error;

        // Min returns 0 when nothing matches, matching Excel.
        return Min(ctx, new[] { minRange }, tally);
    }

    private static AnyValue DevSq(CalcContext ctx, Span<AnyValue> args)
    {
        var result = GetSquareDiffSum(ctx, args, TallyNumbers.Default);
        if (!result.TryPickT0(out var squareDiff, out var error))
            return error;

        // An outlier, most others return #DIV/0! when they can't calculate mean.
        if (squareDiff.SampleCount == 0)
            return XLError.NumberInvalid;

        return squareDiff.Sum;
    }

    private static ScalarValue Fisher(CalcContext ctx, double x)
    {
        if (x is <= -1 or >= 1)
            return XLError.NumberInvalid;

        return 0.5 * Math.Log((1 + x) / (1 - x));
    }

    private static ScalarValue FisherInv(CalcContext ctx, double y) => Math.Tanh(y);

    private static ScalarValue Standardize(CalcContext ctx, double x, double mean, double standardDeviation)
    {
        if (standardDeviation <= 0)
            return XLError.NumberInvalid;

        return (x - mean) / standardDeviation;
    }

    private static ScalarValue Permut(CalcContext ctx, double number, double numberChosen)
    {
        var n = Math.Truncate(number);
        var k = Math.Truncate(numberChosen);

        // Excel returns #NUM! from n = 2147483647, the same int.MaxValue limit as BINOM.DIST.
        if (n < 0 || k < 0 || k > n || n >= int.MaxValue)
            return XLError.NumberInvalid;

        var result = 1d;
        for (var i = 0; i < k && double.IsFinite(result); ++i)
            result *= n - i;

        return double.IsFinite(result) ? result : XLError.NumberInvalid;
    }

    private static ScalarValue PermutationA(CalcContext ctx, double number, double numberChosen)
    {
        var n = Math.Truncate(number);
        var k = Math.Truncate(numberChosen);
        if (n < 0 || k < 0 || n >= int.MaxValue || k >= int.MaxValue)
            return XLError.NumberInvalid;

        var result = Math.Pow(n, k);
        return double.IsFinite(result) ? result : XLError.NumberInvalid;
    }

    private static ScalarValue TInv(CalcContext ctx, double probability, double degreesOfFreedom)
    {
        // T.INV: left-tailed inverse. probability in (0, 1), df >= 1.
        if (probability is <= 0 or >= 1)
            return XLError.NumberInvalid;

        var df = Math.Floor(degreesOfFreedom);
        if (df < 1)
            return XLError.NumberInvalid;

        return XLMath.StudentTInv(probability, df);
    }

    private static ScalarValue TInv2S(CalcContext ctx, double probability, double degreesOfFreedom)
    {
        // TINV / T.INV.2T: two-tailed inverse. probability in (0, 1), df >= 1.
        if (probability is <= 0 or >= 1)
            return XLError.NumberInvalid;

        var df = Math.Floor(degreesOfFreedom);
        if (df < 1)
            return XLError.NumberInvalid;

        // Two-tailed: result is always positive.
        // TINV(p, df) = T.INV(1 - p/2, df)
        return XLMath.StudentTInv(1.0 - probability / 2.0, df);
    }

    private static AnyValue GeoMean(CalcContext ctx, Span<AnyValue> args)
    {
        // Rather than interrupting a cycle early, just add it all
        // go through all values anyway. I don't want to code same
        // loop 1000 times and non-positive numbers will be rare.
        var tally = TallyNumbers.Default.Tally(ctx, args, new LogSumState(0.0, 0));
        if (!tally.TryPickT0(out var geoMean, out var error))
            return error;

        if (geoMean.SampleCount == 0)
            return XLError.NumberInvalid;

        // Some value was negative or zero. NaN plus whatever is NaN, infinity
        // plus whatever is also infinity.
        if (double.IsInfinity(geoMean.LogSum) || double.IsNaN(geoMean.LogSum))
            return XLError.NumberInvalid;

        return Math.Exp(geoMean.LogSum / geoMean.SampleCount);
    }

    private static AnyValue Max(CalcContext ctx, Span<AnyValue> args)
    {
        return Max(ctx, args, TallyNumbers.Default);
    }

    internal static AnyValue Max(CalcContext ctx, Span<AnyValue> args, ITally tally)
    {
        var result = tally.Tally(ctx, args, new MaxState());
        if (!result.TryPickT0(out var state, out var error))
            return error;

        if (!state.HasValues)
            return 0;

        return state.MaxValue;
    }

    private static AnyValue MaxA(CalcContext ctx, Span<AnyValue> args)
    {
        return Max(ctx, args, TallyAll.Default);
    }

    private static AnyValue Median(CalcContext ctx, Span<AnyValue> args)
    {
        return Median(ctx, args, TallyNumbers.Default);
    }

    internal static AnyValue Median(CalcContext ctx, Span<AnyValue> args, ITally tally)
    {
        // There is a better median algorithm that uses two heaps, but NetFx
        // doesn't have heap structure.
        var result = tally.Tally(ctx, args, new ValuesState([]));
        if (!result.TryPickT0(out var state, out var error))
            return error;

        var allNumbers = state.Values;
        if (allNumbers.Count == 0)
            return XLError.NumberInvalid;

        allNumbers.Sort();

        var halfIndex = allNumbers.Count / 2;
        var hasEvenCount = allNumbers.Count % 2 == 0;
        if (hasEvenCount)
        {
            var lower = allNumbers[halfIndex - 1];
            var upper = allNumbers[halfIndex];
            var sum = lower + upper;

            // Halve first only when the sum overflows, so ordinary results keep their exact bits. A
            // subnormal mean is 0 (#1349).
            return double.IsFinite(sum) ? XLMath.ZeroIfSubnormal(sum / 2) : lower / 2 + upper / 2;
        }

        return allNumbers[halfIndex];
    }

    private static AnyValue Min(CalcContext ctx, Span<AnyValue> args)
    {
        return Min(ctx, args, TallyNumbers.Default);
    }

    internal static AnyValue Min(CalcContext ctx, Span<AnyValue> args, ITally tally)
    {
        var result = tally.Tally(ctx, args, new MinState());

        if (!result.TryPickT0(out var state, out var error))
            return error;

        // Not even one non-ignored value found, return 0.
        if (!state.HasValues)
            return 0;

        return state.MinValue;
    }

    private static AnyValue MinA(CalcContext ctx, Span<AnyValue> args)
    {
        return Min(ctx, args, TallyAll.Default);
    }

    private static AnyValue StDev(CalcContext ctx, Span<AnyValue> args)
    {
        return StDev(ctx, args, TallyNumbers.Default);
    }

    internal static AnyValue StDev(CalcContext ctx, Span<AnyValue> args, ITally tally)
    {
        if (!GetSquareDiffSum(ctx, args, tally).TryPickT0(out var squareDiff, out var error))
            return error;

        if (squareDiff.SampleCount <= 1)
            return XLError.DivisionByZero;

        return Math.Sqrt(squareDiff.Sum / (squareDiff.SampleCount - 1));
    }

    private static AnyValue StDevA(CalcContext ctx, Span<AnyValue> args)
    {
        return StDev(ctx, args, TallyAll.Default);
    }

    private static AnyValue StDevP(CalcContext ctx, Span<AnyValue> args)
    {
        return StDevP(ctx, args, TallyNumbers.Default);
    }

    internal static AnyValue StDevP(CalcContext ctx, Span<AnyValue> args, ITally tally)
    {
        if (!GetSquareDiffSum(ctx, args, tally).TryPickT0(out var squareDiff, out var error))
            return error;

        if (squareDiff.SampleCount < 1)
            return XLError.DivisionByZero;

        return Math.Sqrt(squareDiff.Sum / squareDiff.SampleCount);
    }

    private static AnyValue StDevPA(CalcContext ctx, Span<AnyValue> args)
    {
        return StDevP(ctx, args, TallyAll.Default);
    }

    private static AnyValue Var(CalcContext ctx, Span<AnyValue> args)
    {
        return Var(ctx, args, TallyNumbers.Default);
    }

    internal static AnyValue Var(CalcContext ctx, Span<AnyValue> args, ITally tally)
    {
        if (!GetSquareDiffSum(ctx, args, tally).TryPickT0(out var squareDiff, out var error))
            return error;

        if (squareDiff.SampleCount <= 1)
            return XLError.DivisionByZero;

        return squareDiff.Sum / (squareDiff.SampleCount - 1);
    }

    private static AnyValue VarA(CalcContext ctx, Span<AnyValue> args)
    {
        return Var(ctx, args, TallyAll.Default);
    }

    private static AnyValue VarP(CalcContext ctx, Span<AnyValue> args)
    {
        return VarP(ctx, args, TallyNumbers.Default);
    }

    internal static AnyValue VarP(CalcContext ctx, Span<AnyValue> args, ITally tally)
    {
        if (!GetSquareDiffSum(ctx, args, tally).TryPickT0(out var squareDiff, out var error))
            return error;

        if (squareDiff.SampleCount < 1)
            return XLError.DivisionByZero;

        return squareDiff.Sum / squareDiff.SampleCount;
    }

    private static AnyValue VarPA(CalcContext ctx, Span<AnyValue> args)
    {
        return VarP(ctx, args, TallyAll.Default);
    }

    private static AnyValue Large(CalcContext ctx, AnyValue arrayParam, double kParam)
    {
        if (!TryGetNumbers(ctx, arrayParam, out var total, out var error))
            return error;

        return NthLargest(total, kParam);
    }

    private static AnyValue Small(CalcContext ctx, AnyValue arrayParam, double kParam)
    {
        if (!TryGetNumbers(ctx, arrayParam, out var total, out var error))
            return error;

        return NthSmallest(total, kParam);
    }

    /// <summary>
    /// Materialize every number a tally would see. The order statistics need the whole data set in
    /// hand rather than a running total, and AGGREGATE needs them read through its own tally so
    /// that its ignore options apply.
    /// </summary>
    internal static OneOf<List<double>, XLError> CollectNumbers(CalcContext ctx, Span<AnyValue> args, ITally tally)
    {
        var result = tally.Tally(ctx, args, new ValuesState([]));
        if (!result.TryPickT0(out var state, out var error))
            return error;

        return state.Values;
    }

    /// <summary>The k-th largest of a materialized list, as LARGE and AGGREGATE function 14 return it.</summary>
    internal static AnyValue NthLargest(List<double> numbers, double kParam)
    {
        if (kParam < 1)
            return XLError.NumberInvalid;

        var k = (int)Math.Ceiling(kParam);
        if (k > numbers.Count)
            return XLError.NumberInvalid;

        numbers.Sort();
        return numbers[^k];
    }

    /// <summary>
    /// The k-th smallest of a materialized list, as SMALL and AGGREGATE function 15 return it.
    /// SMALL truncates a fractional k, where LARGE rounds it up: SMALL(A1:A5,2.5) is the second
    /// smallest and LARGE(A1:A5,2.5) the third largest.
    /// </summary>
    internal static AnyValue NthSmallest(List<double> numbers, double kParam)
    {
        if (kParam < 1)
            return XLError.NumberInvalid;

        var k = (int)Math.Truncate(kParam);
        if (k > numbers.Count)
            return XLError.NumberInvalid;

        numbers.Sort();
        return numbers[k - 1];
    }

    private static AnyValue Rank(CalcContext ctx, Span<AnyValue> args)
    {
        return Rank(ctx, args, averageTies: false);
    }

    private static AnyValue RankAvg(CalcContext ctx, Span<AnyValue> args)
    {
        return Rank(ctx, args, averageTies: true);
    }

    private static AnyValue Rank(CalcContext ctx, Span<AnyValue> args, bool averageTies)
    {
        // RANK(number, ref, [order]). number and order are scalars: a single-cell reference reads
        // the cell and an array its first element. number coerces text, even from a cell, as "5"
        // ranks as 5. order is a logical, so text, even "5", is #VALUE! and a blank cell is FALSE.
        // FALSE ranks descending, TRUE ascending.
        if (!ToNumber(args[0], ctx).TryPickT0(out var number, out var numberError))
            return numberError;

        // ref is "a reference to a list of numbers": Excel refuses an array constant at entry, so any
        // value that is not a reference is #VALUE!. A reference may have several areas.
        if (!args[1].TryPickReference(out _, out var notReferenceError))
            return notReferenceError;

        if (!TryGetNumbers(ctx, args[1], out var numbers, out var refError))
            return refError;

        var ascending = false;
        if (args.Length > 2 && !CoerceToLogical(args[2], ctx).TryPickT0(out ascending, out var orderError))
            return orderError;

        if (!numbers.Contains(number))
            return XLError.NoValueAvailable;

        // Tied values share the top rank of their group.
        var rank = ascending
            ? numbers.Count(v => v < number) + 1
            : numbers.Count(v => v > number) + 1;

        if (!averageTies)
            return rank;

        // RANK.AVG spreads the ranks a tied group occupies evenly across its members: a pair tied
        // for third takes ranks three and four, so both are reported as 3.5.
        var tied = numbers.Count(v => v == number);
        return rank + (tied - 1) / 2.0;
    }

    /// <summary>
    /// Read a scalar argument as a number. Anything that is not a scalar is <c>#VALUE!</c>.
    /// </summary>
    private static bool TryPickScalarNumber(CalcContext ctx, in AnyValue value, out double number, out XLError error)
    {
        if (!value.TryPickScalar(out var scalar, out _))
        {
            number = 0;
            error = XLError.IncompatibleValue;
            return false;
        }

        return scalar.ToNumber(ctx).TryPickT0(out number, out error);
    }

    private static AnyValue Mode(CalcContext ctx, Span<AnyValue> args)
    {
        if (!TryReadModeArguments(ctx, args, out var arrays, out var error))
            return error;

        return Mode(ctx, arrays, TallyNumbers.Default);
    }

    /// <summary>
    /// MODE reads every argument as an array: a value given directly is a one-element array, so
    /// text in it is skipped rather than converted and MODE(A1:A5,"x") is the mode of A1:A5. A
    /// single blank cell is <c>#VALUE!</c>.
    /// </summary>
    private static bool TryReadModeArguments(CalcContext ctx, Span<AnyValue> args, out AnyValue[] arrays, out XLError error)
    {
        arrays = new AnyValue[args.Length];
        error = default;
        for (var i = 0; i < args.Length; i++)
        {
            if (IsBlankCell(ctx, args[i]))
            {
                error = XLError.IncompatibleValue;
                return false;
            }

            arrays[i] = args[i].TryPickScalar(out var scalar, out _) && !scalar.IsError
                ? new ScalarArray(scalar, 1, 1)
                : args[i];
        }

        return true;
    }

    internal static bool IsBlankCell(CalcContext ctx, in AnyValue arg)
    {
        return arg.TryPickReference(out var reference, out _)
               && reference!.TryGetSingleCellValue(out var value, ctx)
               && value.IsBlank;
    }

    internal static AnyValue Mode(CalcContext ctx, Span<AnyValue> args, ITally tally)
    {
        var result = tally.Tally(ctx, args, new ValuesState([]));
        if (!result.TryPickT0(out var state, out var error))
            return error;

        var values = state.Values;
        var counts = new Dictionary<double, int>();
        var maxCount = 0;
        foreach (var value in values)
        {
            var count = counts.GetValueOrDefault(value) + 1;
            counts[value] = count;
            if (count > maxCount)
                maxCount = count;
        }

        // No value repeats (or there are no numbers) -> no mode.
        if (maxCount <= 1)
            return XLError.NoValueAvailable;

        // Among the tied modes, return the one whose first occurrence is earliest (Excel order).
        foreach (var value in values)
        {
            if (counts[value] == maxCount)
                return value;
        }

        return XLError.NoValueAvailable;
    }

    /// <summary>
    /// MODE.MULT — every value tied for most common, as a column. MODE.SNGL returns only the first
    /// of them, which is the whole difference between the two.
    /// </summary>
    private static AnyValue ModeMult(CalcContext ctx, Span<AnyValue> args)
    {
        if (!TryReadModeArguments(ctx, args, out var arrays, out var argumentError))
            return argumentError;

        var result = TallyNumbers.Default.Tally(ctx, arrays, new ValuesState([]));
        if (!result.TryPickT0(out var state, out var error))
            return error;

        var values = state.Values;
        var counts = new Dictionary<double, int>();
        var maxCount = 0;
        foreach (var value in values)
        {
            var count = counts.GetValueOrDefault(value) + 1;
            counts[value] = count;
            if (count > maxCount)
                maxCount = count;
        }

        if (maxCount <= 1)
            return XLError.NoValueAvailable;

        // Report them in order of first appearance, which is the order Excel uses.
        var modes = new List<double>();
        var seen = new HashSet<double>();
        foreach (var value in values)
        {
            if (counts[value] == maxCount && seen.Add(value))
                modes.Add(value);
        }

        var data = new ScalarValue[modes.Count, 1];
        for (var i = 0; i < modes.Count; i++)
            data[i, 0] = modes[i];

        return new ConstArray(data);
    }

    private static AnyValue Percentile(CalcContext ctx, AnyValue arrayParam, double k)
    {
        if (!TryGetNumbers(ctx, arrayParam, out var numbers, out var error))
            return error;

        return PercentileInclusive(numbers, k);
    }

    private static AnyValue PercentileExc(CalcContext ctx, AnyValue arrayParam, double k)
    {
        if (!TryGetNumbers(ctx, arrayParam, out var numbers, out var error))
            return error;

        return PercentileExclusive(numbers, k);
    }

    private static AnyValue QuartileExc(CalcContext ctx, AnyValue arrayParam, double quartParam)
    {
        if (!TryGetNumbers(ctx, arrayParam, out var numbers, out var error))
            return error;

        return QuartileExclusive(numbers, quartParam);
    }

    private static AnyValue PercentRankInc(CalcContext ctx, Span<AnyValue> args)
        => PercentRank(ctx, args, exclusive: false);

    private static AnyValue PercentRankExc(CalcContext ctx, Span<AnyValue> args)
        => PercentRank(ctx, args, exclusive: true);

    /// <summary>
    /// PERCENTRANK(array, x, [significance]) — where <c>x</c> sits within the data set, as a
    /// fraction between 0 and 1. It is the inverse of PERCENTILE, and comes in the same inclusive
    /// and exclusive flavours: inclusive spreads the n values over 0…1, exclusive over
    /// 1/(n+1)…n/(n+1). The result is truncated, not rounded, to <c>significance</c> decimals.
    /// </summary>
    private static AnyValue PercentRank(CalcContext ctx, Span<AnyValue> args, bool exclusive)
    {
        if (!TryGetNumbers(ctx, args[0], out var numbers, out var arrayError))
            return arrayError;

        if (!TryPickScalarNumber(ctx, args[1], out var x, out var xError))
            return xError;

        if (!TryGetPercentRankSignificance(ctx, args, out var significance, out var significanceError))
            return significanceError;

        if (numbers.Count == 0)
            return XLError.NumberInvalid;

        numbers.Sort();
        if (x < numbers[0] || x > numbers[^1])
            return XLError.NoValueAvailable;

        var position = InterpolatedPosition(numbers, x);
        var rank = PercentRankOfPosition(position, numbers.Count, exclusive);

        if (exclusive && (rank <= 0 || rank >= 1))
            return XLError.NoValueAvailable;

        var scale = Math.Pow(10, significance);
        return Math.Truncate(rank * scale) / scale;
    }

    /// <summary>
    /// The rank of the interpolated <paramref name="position"/> among <paramref name="count"/> sorted values.
    /// </summary>
    private static double PercentRankOfPosition(double position, int count, bool exclusive)
    {
        // A single observation has no spread to place x within, so it ranks at the top.
        var inclusiveRank = count > 1 ? position / (count - 1) : 1d;
        return exclusive
            ? (position + 1) / (count + 1)
            : inclusiveRank;
    }

    /// <summary>
    /// Read the optional significance argument of PERCENTRANK: the number of decimals to keep,
    /// truncated to a whole number and at least 1. Defaults to 3.
    /// </summary>
    private static bool TryGetPercentRankSignificance(CalcContext ctx, Span<AnyValue> args, out double significance, out XLError error)
    {
        significance = 3d;
        error = default;
        if (args.Length <= 2)
            return true;

        if (!args[2].TryPickScalar(out var significanceScalar, out _))
        {
            error = XLError.IncompatibleValue;
            return false;
        }

        if (!significanceScalar.ToNumber(ctx).TryPickT0(out significance, out error))
            return false;

        significance = Math.Truncate(significance);
        if (significance < 1)
        {
            error = XLError.NumberInvalid;
            return false;
        }

        return true;
    }

    /// <summary>
    /// Position of <paramref name="x"/> within the sorted values, interpolating between the two
    /// that straddle it. The caller guarantees x lies within the range of the values.
    /// </summary>
    private static double InterpolatedPosition(List<double> sortedNumbers, double x)
    {
        var below = 0;
        while (below + 1 < sortedNumbers.Count && sortedNumbers[below + 1] <= x)
            below++;

        var position = (double)below;
        if (sortedNumbers[below] < x && below + 1 < sortedNumbers.Count)
            position += (x - sortedNumbers[below]) / (sortedNumbers[below + 1] - sortedNumbers[below]);

        return position;
    }

    private static AnyValue Quartile(CalcContext ctx, AnyValue arrayParam, double quartParam)
    {
        if (!TryGetNumbers(ctx, arrayParam, out var numbers, out var error))
            return error;

        return QuartileInclusive(numbers, quartParam);
    }

    /// <summary>
    /// PERCENTILE.INC over a materialized list: the <paramref name="k"/>-th percentile
    /// (<c>k</c> in <c>[0, 1]</c>) with linear interpolation between the two closest ranks.
    /// </summary>
    internal static AnyValue PercentileInclusive(List<double> numbers, double k)
    {
        if (numbers.Count == 0 || k < 0 || k > 1)
            return XLError.NumberInvalid;

        numbers.Sort();

        var rank = k * (numbers.Count - 1);
        var low = (int)Math.Floor(rank);
        if (low + 1 >= numbers.Count)
            return numbers[low];

        var fraction = rank - low;
        return numbers[low] + fraction * (numbers[low + 1] - numbers[low]);
    }

    /// <summary>
    /// PERCENTILE.EXC over a materialized list. The exclusive variant places the n values at ranks
    /// 1/(n+1) … n/(n+1) rather than at 0 … 1, so the extremes of the range are not attainable and
    /// a <paramref name="k"/> outside them is a domain error rather than the smallest or largest value.
    /// </summary>
    internal static AnyValue PercentileExclusive(List<double> numbers, double k)
    {
        var count = numbers.Count;
        if (count == 0)
            return XLError.NumberInvalid;

        var rank = k * (count + 1);
        if (rank < 1 || rank > count)
            return XLError.NumberInvalid;

        numbers.Sort();

        var low = (int)Math.Floor(rank);
        if (low >= count)
            return numbers[count - 1];

        var fraction = rank - low;
        return numbers[low - 1] + fraction * (numbers[low] - numbers[low - 1]);
    }

    /// <summary>QUARTILE.INC — the quartile as a percentile of 0, 0.25, 0.5, 0.75 or 1.</summary>
    internal static AnyValue QuartileInclusive(List<double> numbers, double quartParam)
    {
        // Excel truncates the quart argument toward zero and accepts only 0..4.
        var quart = (int)quartParam;
        if (quart < 0 || quart > 4)
            return XLError.NumberInvalid;

        return PercentileInclusive(numbers, quart * 0.25);
    }

    /// <summary>
    /// QUARTILE.EXC — only the three inner quartiles exist, since the exclusive percentile cannot
    /// reach 0 or 1.
    /// </summary>
    internal static AnyValue QuartileExclusive(List<double> numbers, double quartParam)
    {
        var quart = (int)quartParam;
        if (quart < 1 || quart > 3)
            return XLError.NumberInvalid;

        return PercentileExclusive(numbers, quart * 0.25);
    }

    /// <summary>
    /// Collect the numeric values of an array/range/scalar argument (skipping blanks and text,
    /// short-circuiting on an error value), mirroring how <see cref="Large"/> reads its data set.
    /// </summary>
    internal static bool TryGetNumbers(CalcContext ctx, AnyValue arrayParam, out List<double> numbers, out XLError error)
    {
        // A scalar is converted to a number; an array or reference contributes its numbers only.
        if (!CollectNumbers(ctx, [arrayParam], TallyNumbers.Default).TryPickT0(out var collected, out error))
        {
            numbers = null!;
            return false;
        }

        numbers = collected;
        return true;
    }

    /// <summary>
    /// Calculate <c>SUM((x_i - mean_x)^2)</c> and number of samples. This method uses two-pass algorithm.
    /// There are several one-pass algorithms, but they are not numerically stable. In this case, accuracy
    /// takes precedence (plus VAR/STDEV are not a very frequently used function). Excel might have used
    /// those one-pass formulas in the past (see <em>Statistical flaws in Excel</em>), but doesn't seem to
    /// be using them anymore.
    /// </summary>
    private static OneOf<SquareDiff, XLError> GetSquareDiffSum(CalcContext ctx, Span<AnyValue> args, ITally tally)
    {
        if (!tally.Tally(ctx, args, new SumState(0.0, 0)).TryPickT0(out var sumState, out var sumError))
            return sumError;

        if (sumState.SampleCount == 0)
            return new SquareDiff(0.0, 0, double.NaN);

        var sampleMean = sumState.Sum / sumState.SampleCount;

        // Calculate sum of squares of deviations from sample mean
        var initialSquareDiffState = new SquareDiff(Sum: 0.0, SampleCount: 0, SampleMean: sampleMean);
        var result = tally.Tally(ctx, args, initialSquareDiffState);

        if (!result.TryPickT0(out var squareDiff, out var error))
            return error;

        return squareDiff;
    }

    private readonly record struct SumState(double Sum, int SampleCount, double PreviousSum = 0) : ITallyState<SumState>
    {
        public SumState Tally(double number) => new(Sum + number, SampleCount + 1, Sum);
    }

    private readonly record struct SquareDiff(double Sum, int SampleCount, double SampleMean) : ITallyState<SquareDiff>
    {
        public SquareDiff Tally(double number)
        {
            var diff = number - SampleMean;
            var sum = Sum + diff * diff;
            return new SquareDiff(sum, SampleCount + 1, SampleMean);
        }
    }

    private readonly record struct MinState(double MinValue, bool HasValues) : ITallyState<MinState>
    {
        public MinState() : this(double.MaxValue, false)
        {
        }

        public MinState Tally(double number) => new(Math.Min(MinValue, number), true);
    }

    private readonly record struct MaxState(double MaxValue, bool HasValues) : ITallyState<MaxState>
    {
        public MaxState() : this(double.MinValue, false)
        {
        }

        public MaxState Tally(double number) => new(Math.Max(MaxValue, number), true);
    }

    private readonly record struct LogSumState(double LogSum, int SampleCount) : ITallyState<LogSumState>
    {
        public LogSumState Tally(double number)
        {
            var logSum = LogSum + Math.Log(number);
            return new LogSumState(logSum, SampleCount + 1);
        }
    }

    private readonly record struct ValuesState(List<double> Values) : ITallyState<ValuesState>
    {
        public ValuesState Tally(double number)
        {
            Values.Add(number);
            return new ValuesState(Values);
        }
    }

    private readonly record struct CountState(int TallyCount) : ITallyState<CountState>
    {
        public CountState Tally(double number) => new(TallyCount + 1);
    }
}
