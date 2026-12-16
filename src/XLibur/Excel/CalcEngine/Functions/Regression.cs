using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using XLibur.Excel.CalcEngine.Functions;
using static XLibur.Excel.CalcEngine.Functions.SampleStatistics;
using static XLibur.Excel.CalcEngine.Functions.SignatureAdapter;

namespace XLibur.Excel.CalcEngine;

/// <summary>
/// Regression and the descriptive statistics that go with it.
/// <para>
/// The paired-sample functions (CORREL, SLOPE, RSQ, …) all read the same three sums — of the
/// squared deviations in x, in y, and of their product — so they share one pass over the data and
/// differ only in what they do with those three numbers.
/// </para>
/// <para>
/// LINEST, LOGEST, TREND and GROWTH are one least-squares fit behind four names: the exponential
/// pair is the linear pair applied to the logarithm of y. All four return arrays and spill.
/// </para>
/// </summary>
internal static class Regression
{
    /// <summary>
    /// How much of its own length a predictor column has to keep, as a share of its sum of squares,
    /// after the columns before it are taken out, not to count as a combination of them. Excel 16
    /// drops a predictor that keeps 4.52E-13 of it and fits one that keeps 4.57E-13, with or without
    /// an intercept and at any scale or shift of the data.
    /// </summary>
    private const double CollinearityTolerance = 4.55e-13;

    public static void Register(FunctionRegistry ce)
    {
        ce.RegisterFunction("AVEDEV", 1, 255, AveDev, FunctionFlags.Range | FunctionFlags.ReadsReferencedCells, AllowRange.All); // Average of the absolute deviations from the mean
        ce.RegisterFunction("CORREL", 2, 2, Correl, FunctionFlags.Range, AllowRange.All); // Correlation coefficient between two data sets
        ce.RegisterFunction("COVAR", 2, 2, CovarianceP, FunctionFlags.Range, AllowRange.All); // Population covariance
        ce.RegisterFunction("COVARIANCE.P", 2, 2, CovarianceP, FunctionFlags.Range | FunctionFlags.Future, AllowRange.All);
        ce.RegisterFunction("COVARIANCE.S", 2, 2, CovarianceS, FunctionFlags.Range | FunctionFlags.Future, AllowRange.All); // Sample covariance
        ce.RegisterFunction("FORECAST", 3, 3, Forecast, FunctionFlags.Range, AllowRange.Only, 1, 2); // A value along a linear trend
        ce.RegisterFunction("FORECAST.LINEAR", 3, 3, Forecast, FunctionFlags.Range | FunctionFlags.Future, AllowRange.Only, 1, 2);
        ce.RegisterFunction("FREQUENCY", 2, 2, Frequency, FunctionFlags.Range | FunctionFlags.ReadsReferencedCells | FunctionFlags.ReturnsArray, AllowRange.All); // Distribution of values across bins
        ce.RegisterFunction("GROWTH", 1, 4, Growth, FunctionFlags.Range | FunctionFlags.ReturnsArray, AllowRange.All); // Values along an exponential trend
        ce.RegisterFunction("HARMEAN", 1, 255, HarMean, FunctionFlags.Range, AllowRange.All); // Harmonic mean
        ce.RegisterFunction("INTERCEPT", 2, 2, Intercept, FunctionFlags.Range, AllowRange.All); // Where the regression line meets the y axis
        ce.RegisterFunction("KURT", 1, 255, Kurt, FunctionFlags.Range, AllowRange.All); // Kurtosis of a data set
        ce.RegisterFunction("LINEST", 1, 4, Linest, FunctionFlags.Range | FunctionFlags.ReturnsArray, AllowRange.All); // Parameters of a linear trend
        ce.RegisterFunction("LOGEST", 1, 4, Logest, FunctionFlags.Range | FunctionFlags.ReturnsArray, AllowRange.All); // Parameters of an exponential trend
        ce.RegisterFunction("PEARSON", 2, 2, Correl, FunctionFlags.Range, AllowRange.All); // The same coefficient CORREL returns
        ce.RegisterFunction("PROB", 3, 4, Prob, FunctionFlags.Range, AllowRange.Only, 0, 1); // Probability that values fall between two limits
        ce.RegisterFunction("RSQ", 2, 2, RSq, FunctionFlags.Range, AllowRange.All); // Square of the correlation coefficient
        ce.RegisterFunction("SKEW", 1, 255, Skew, FunctionFlags.Range, AllowRange.All); // Skewness of a distribution
        ce.RegisterFunction("SKEW.P", 1, 255, SkewP, FunctionFlags.Range | FunctionFlags.Future, AllowRange.All); // Skewness of a whole population
        ce.RegisterFunction("SLOPE", 2, 2, Slope, FunctionFlags.Range, AllowRange.All); // Slope of the regression line
        ce.RegisterFunction("STEYX", 2, 2, SteyX, FunctionFlags.Range, AllowRange.All); // Standard error of the predicted y
        ce.RegisterFunction("TREND", 1, 4, Trend, FunctionFlags.Range | FunctionFlags.ReturnsArray, AllowRange.All); // Values along a linear trend
        ce.RegisterFunction("TRIMMEAN", 2, 2, Adapt(TrimMean), FunctionFlags.Range, AllowRange.Only, 0); // Mean of the interior of a data set
    }

    #region Paired-sample statistics

    /// <summary>
    /// The sums every paired-sample function is built from: the count, both means, the two sums of
    /// squared deviations and the sum of their products. One pass, six numbers, and each function
    /// is a line of arithmetic over them.
    /// </summary>
    private readonly record struct PairedSums(int Count, double MeanX, double MeanY, double SumXX, double SumYY, double SumXY);

    private static AnyValue Correl(CalcContext ctx, Span<AnyValue> args)
    {
        if (!TryGetPairedSums(ctx, args[0], args[1], out var sums, out var error))
            return error;

        if (sums.Count < 2 || sums.SumXX == 0 || sums.SumYY == 0)
            return XLError.DivisionByZero;

        return sums.SumXY / Math.Sqrt(sums.SumXX * sums.SumYY);
    }

    private static AnyValue RSq(CalcContext ctx, Span<AnyValue> args)
    {
        if (!TryGetPairedSums(ctx, args[0], args[1], out var sums, out var error))
            return error;

        if (sums.Count < 2 || sums.SumXX == 0 || sums.SumYY == 0)
            return XLError.DivisionByZero;

        var correlation = sums.SumXY / Math.Sqrt(sums.SumXX * sums.SumYY);
        return correlation * correlation;
    }

    private static AnyValue CovarianceP(CalcContext ctx, Span<AnyValue> args)
        => Covariance(ctx, args, population: true);

    private static AnyValue CovarianceS(CalcContext ctx, Span<AnyValue> args)
        => Covariance(ctx, args, population: false);

    private static AnyValue Covariance(CalcContext ctx, Span<AnyValue> args, bool population)
    {
        if (!TryGetPairedSums(ctx, args[0], args[1], out var sums, out var error))
            return error;

        if (sums.Count < 1 || (!population && sums.Count < 2))
            return XLError.DivisionByZero;

        return sums.SumXY / (population ? sums.Count : sums.Count - 1);
    }

    /// <summary>SLOPE(known_y, known_x) — note that y comes first, as it does in every Excel regression function.</summary>
    private static AnyValue Slope(CalcContext ctx, Span<AnyValue> args)
    {
        if (!TryGetRegressionSums(ctx, args[0], args[1], out var sums, out var error))
            return error;

        if (sums.Count < 2 || sums.SumXX == 0)
            return XLError.DivisionByZero;

        return sums.SumXY / sums.SumXX;
    }

    private static AnyValue Intercept(CalcContext ctx, Span<AnyValue> args)
    {
        if (!TryGetRegressionSums(ctx, args[0], args[1], out var sums, out var error))
            return error;

        if (sums.Count < 2 || sums.SumXX == 0)
            return XLError.DivisionByZero;

        return sums.MeanY - sums.SumXY / sums.SumXX * sums.MeanX;
    }

    /// <summary>
    /// STEYX(known_y, known_x) — the standard error of the y the regression predicts: the spread of
    /// y that the line does not account for, over the n−2 degrees of freedom left after fitting it.
    /// </summary>
    private static AnyValue SteyX(CalcContext ctx, Span<AnyValue> args)
    {
        if (!TryGetRegressionSums(ctx, args[0], args[1], out var sums, out var error))
            return error;

        if (sums.Count < 3 || sums.SumXX == 0)
            return XLError.DivisionByZero;

        var residual = sums.SumYY - sums.SumXY * sums.SumXY / sums.SumXX;
        return Math.Sqrt(Math.Max(residual, 0) / (sums.Count - 2));
    }

    private static AnyValue Forecast(CalcContext ctx, Span<AnyValue> args)
    {
        if (!args[0].TryReduceToNumber(ctx, out var x, out var xError))
            return xError;
        if (!TryGetRegressionSums(ctx, args[1], args[2], out var sums, out var error))
            return error;

        if (sums.Count < 1 || sums.SumXX == 0)
            return XLError.DivisionByZero;

        var slope = sums.SumXY / sums.SumXX;
        return sums.MeanY - slope * sums.MeanX + slope * x;
    }

    /// <summary>
    /// Read two equally sized ranges as paired observations. A pair is used only when both of its
    /// values are numbers, which is how Excel skips a row with a gap in it rather than pairing
    /// values that do not belong together.
    /// </summary>
    private static bool TryGetPairedSums(CalcContext ctx, in AnyValue xArg, in AnyValue yArg, out PairedSums sums, out XLError error, bool yWrittenFirst = false)
    {
        sums = default;
        error = default;

        if (!TryGetPairs(ctx, xArg, yArg, out var xs, out var ys, out error, yWrittenFirst))
            return false;

        var count = xs.Count;
        if (count == 0)
        {
            error = XLError.DivisionByZero;
            return false;
        }

        double sumX = 0, sumY = 0;
        for (var i = 0; i < count; i++)
        {
            sumX += xs[i];
            sumY += ys[i];
        }

        var meanX = sumX / count;
        var meanY = sumY / count;

        double sumXX = 0, sumYY = 0, sumXY = 0;
        for (var i = 0; i < count; i++)
        {
            var dx = xs[i] - meanX;
            var dy = ys[i] - meanY;
            sumXX += dx * dx;
            sumYY += dy * dy;
            sumXY += dx * dy;
        }

        sums = new PairedSums(count, meanX, meanY, sumXX, sumYY, sumXY);
        return true;
    }

    /// <summary>
    /// Excel reads known_y before known_x, so an error given as known_y wins over one given as known_x.
    /// </summary>
    private static bool TryGetRegressionSums(CalcContext ctx, in AnyValue yArg, in AnyValue xArg, out PairedSums sums, out XLError error)
    {
        if (yArg.TryPickError(out error))
        {
            sums = default;
            return false;
        }

        return TryGetPairedSums(ctx, xArg, yArg, out sums, out error, yWrittenFirst: true);
    }

    /// <summary>
    /// Measured in Excel 16 (#1342), a missing element of the array written first is <c>#NUM!</c>,
    /// and one of the array written second is skipped with its pair, as any other non-number is.
    /// </summary>
    internal static bool TryGetPairs(CalcContext ctx, in AnyValue xArg, in AnyValue yArg, out List<double> xs, out List<double> ys, out XLError error, bool yWrittenFirst = false)
    {
        xs = [];
        ys = [];
        error = default;

        if (!TryPickPairArray(ctx, xArg, out var xArray, out error) || !TryPickPairArray(ctx, yArg, out var yArray, out error))
            return false;

        var xValues = Flatten(xArray!);
        var yValues = Flatten(yArray!);
        if (xValues.Count != yValues.Count)
        {
            error = XLError.NoValueAvailable;
            return false;
        }

        for (var i = 0; i < xValues.Count; i++)
        {
            if (TryPickElementError(xValues[i], !yWrittenFirst, out error) || TryPickElementError(yValues[i], yWrittenFirst, out error))
                return false;

            if (xValues[i].TryPickNumber(out var x) && yValues[i].TryPickNumber(out var y))
            {
                xs.Add(x);
                ys.Add(y);
            }
        }

        return true;
    }

    private static bool TryPickElementError(in ScalarValue value, bool missingIsError, out XLError error)
    {
        if (missingIsError && value.IsMissing)
        {
            error = XLError.NumberInvalid;
            return true;
        }

        return value.TryPickError(out error);
    }

    /// <summary>
    /// Excel reads a single value given for an array as a one-element array, so SLOPE(5,6) is
    /// #DIV/0! and COVAR(5,6) is 0. An error stays an error. A single blank cell is #VALUE!. A
    /// reference an array of references holds is a missing element (#1373).
    /// </summary>
    private static bool TryPickPairArray(CalcContext ctx, in AnyValue arg, out Array? array, out XLError error)
    {
        error = default;
        if (Statistical.IsBlankCell(ctx, arg))
        {
            array = null;
            error = XLError.IncompatibleValue;
            return false;
        }

        if (arg.TryPickCollectionArray(out array, ctx))
        {
            if (array is ArrayOfReferences references)
                array = references.WithReferencesMissing();

            return true;
        }

        if (arg.TryPickError(out error))
            return false;

        if (arg.TryPickScalar(out var scalar, out _))
        {
            array = new ScalarArray(scalar, 1, 1);
            return true;
        }

        error = XLError.IncompatibleValue;
        return false;
    }

    #endregion

    #region Shape statistics

    private static AnyValue AveDev(CalcContext ctx, Span<AnyValue> args)
    {
        if (!Statistical.CollectNumbers(ctx, args, TallyNumbers.Default).TryPickT0(out var numbers, out var error))
            return error;
        if (numbers.Count == 0)
            return XLError.NumberInvalid;

        var mean = Mean(numbers);
        var total = 0d;
        foreach (var value in numbers)
            total += Math.Abs(value - mean);

        return total / numbers.Count;
    }

    private static AnyValue HarMean(CalcContext ctx, Span<AnyValue> args)
    {
        if (!Statistical.CollectNumbers(ctx, args, TallyNumbers.Default).TryPickT0(out var numbers, out var error))
            return error;
        if (numbers.Count == 0)
            return XLError.NumberInvalid;

        var reciprocals = 0d;
        foreach (var value in numbers)
        {
            // The harmonic mean is the reciprocal of a mean of reciprocals, so a zero or negative
            // value has no meaning in it.
            if (value <= 0)
                return XLError.NumberInvalid;

            reciprocals += 1 / value;
        }

        return numbers.Count / reciprocals;
    }

    /// <summary>
    /// SKEW — the sample skewness, which carries the n/((n−1)(n−2)) correction that makes it an
    /// unbiased estimate of the population's.
    /// </summary>
    private static AnyValue Skew(CalcContext ctx, Span<AnyValue> args)
    {
        if (!Statistical.CollectNumbers(ctx, args, TallyNumbers.Default).TryPickT0(out var numbers, out var error))
            return error;

        var n = numbers.Count;
        if (n < 3)
            return XLError.DivisionByZero;

        var mean = Mean(numbers);
        var standardDeviation = Math.Sqrt(SumOfSquaredDeviations(numbers, mean) / (n - 1));
        if (standardDeviation == 0)
            return XLError.DivisionByZero;

        var total = 0d;
        foreach (var value in numbers)
            total += Math.Pow((value - mean) / standardDeviation, 3);

        return (double)n / ((n - 1) * (n - 2)) * total;
    }

    /// <summary>SKEW.P — the population skewness, with no small-sample correction.</summary>
    private static AnyValue SkewP(CalcContext ctx, Span<AnyValue> args)
    {
        if (!Statistical.CollectNumbers(ctx, args, TallyNumbers.Default).TryPickT0(out var numbers, out var error))
            return error;

        var n = numbers.Count;
        if (n < 1)
            return XLError.DivisionByZero;

        var mean = Mean(numbers);
        var standardDeviation = Math.Sqrt(SumOfSquaredDeviations(numbers, mean) / n);
        if (standardDeviation == 0)
            return XLError.DivisionByZero;

        var total = 0d;
        foreach (var value in numbers)
            total += Math.Pow((value - mean) / standardDeviation, 3);

        return total / n;
    }

    /// <summary>
    /// KURT — the excess kurtosis, so a normal distribution scores zero rather than three. The
    /// second term is what subtracts that three, adjusted for the sample size.
    /// </summary>
    private static AnyValue Kurt(CalcContext ctx, Span<AnyValue> args)
    {
        if (!Statistical.CollectNumbers(ctx, args, TallyNumbers.Default).TryPickT0(out var numbers, out var error))
            return error;

        var n = numbers.Count;
        if (n < 4)
            return XLError.DivisionByZero;

        var mean = Mean(numbers);
        var standardDeviation = Math.Sqrt(SumOfSquaredDeviations(numbers, mean) / (n - 1));
        if (standardDeviation == 0)
            return XLError.DivisionByZero;

        var total = 0d;
        foreach (var value in numbers)
            total += Math.Pow((value - mean) / standardDeviation, 4);

        var scale = (double)n * (n + 1) / ((n - 1.0) * (n - 2) * (n - 3));
        var correction = 3.0 * (n - 1) * (n - 1) / ((n - 2.0) * (n - 3));
        return scale * total - correction;
    }

    /// <summary>
    /// TRIMMEAN(array, percent) — the mean after discarding the extremes. The count discarded is
    /// rounded down to an even number so that the same many come off each end.
    /// </summary>
    private static AnyValue TrimMean(CalcContext ctx, AnyValue arrayParam, double percent)
    {
        if (percent < 0 || percent >= 1)
            return XLError.NumberInvalid;

        if (!Statistical.TryGetNumbers(ctx, arrayParam, out var numbers, out var error))
            return error;
        if (numbers.Count == 0)
            return XLError.NumberInvalid;

        numbers.Sort();

        var discarded = (int)Math.Floor(numbers.Count * percent / 2) * 2;
        var kept = numbers.Count - discarded;
        var from = discarded / 2;

        var total = 0d;
        for (var i = from; i < from + kept; i++)
            total += numbers[i];

        return XLMath.ZeroIfSubnormal(total / kept);
    }

    /// <summary>
    /// PROB(x_range, prob_range, lower, [upper]) — the total probability of the outcomes that fall
    /// within the limits. With no upper limit only the outcomes equal to <c>lower</c> count.
    /// </summary>
    private static AnyValue Prob(CalcContext ctx, Span<AnyValue> args)
    {
        if (!TryGetPairs(ctx, args[0], args[1], out var values, out var probabilities, out var error))
            return error;
        if (!args[2].TryReduceToNumber(ctx, out var lowerLimit, out var lowerError))
            return lowerError;

        var upperLimit = lowerLimit;
        if (args.Length > 3 && !args[3].TryReduceToNumber(ctx, out upperLimit, out var upperError))
            return upperError;

        if (!TrySumProbabilities(values, probabilities, lowerLimit, upperLimit, out var total, out var matched))
            return XLError.NumberInvalid;

        // The probabilities have to describe a whole distribution, up to the rounding that summing
        // them introduces.
        if (Math.Abs(total - 1) > 1e-7)
            return XLError.NumberInvalid;

        return matched;
    }

    /// <summary>
    /// Sum all <paramref name="probabilities"/> into <paramref name="total"/> and those of the values
    /// within the limits into <paramref name="matched"/>. Fails on a probability outside (0, 1].
    /// </summary>
    private static bool TrySumProbabilities(List<double> values, List<double> probabilities, double lowerLimit, double upperLimit, out double total, out double matched)
    {
        total = 0d;
        matched = 0d;
        for (var i = 0; i < values.Count; i++)
        {
            var probability = probabilities[i];
            if (probability <= 0 || probability > 1)
                return false;

            total += probability;
            if (values[i] >= lowerLimit && values[i] <= upperLimit)
                matched += probability;
        }

        return true;
    }

    #endregion

    #region Frequency

    /// <summary>
    /// FREQUENCY(data, bins) — how many values fall into each bin, as a column one longer than the
    /// bins: one count per bin, plus everything above the last. A bin counts the values above the
    /// next lower bin and at or below its own, and its count stays where the bin was written, so
    /// FREQUENCY({1,5,7},{2,1}) is {0;1;2}. Of two equal bins the first takes the values. Every
    /// area of a reference is read, in the order written.
    /// </summary>
    private static AnyValue Frequency(CalcContext ctx, Span<AnyValue> args)
    {
        var data = new List<double>();
        foreach (var value in ctx.GetAllValues(args[0]))
        {
            if (value.IsMissing)
                return XLError.NoValueAvailable;

            if (value.TryPickError(out var dataError))
                return dataError;

            if (value.TryPickNumber(out var number))
                data.Add(number);
        }

        // An error given as the bins is the answer, but an error in a cell or element of the bins
        // is no bin: FREQUENCY(5,NA()) is #N/A and FREQUENCY(5,{#N/A}) is 0.
        if (args[1].TryPickScalar(out var binScalar, out _) && binScalar.TryPickError(out var binError))
            return binError;

        var bins = ReadBins(ctx, args[1]);
        var order = new List<int>(bins.Count);
        for (var i = 0; i < bins.Count; i++)
            order.Add(i);

        order.Sort((a, b) =>
        {
            var byValue = bins[a].CompareTo(bins[b]);
            return byValue != 0 ? byValue : a.CompareTo(b);
        });
        var sorted = order.ConvertAll(i => bins[i]);

        var counts = new ScalarValue[bins.Count + 1, 1];
        for (var k = 0; k < sorted.Count; k++)
            counts[order[k], 0] = CountInBin(data, sorted, k);

        counts[bins.Count, 0] = CountInBin(data, sorted, sorted.Count);
        return new ConstArray(counts);
    }

    /// <summary>
    /// The numbers of the bins. Measured in Excel 16 (#1342), they end at a missing element:
    /// FREQUENCY(x,{2,missing,6}) has the one bin 2. With no numeric bin Excel still returns two
    /// counts, nothing and then every value, as if the one bin were below every number.
    /// </summary>
    private static List<double> ReadBins(CalcContext ctx, in AnyValue binsArg)
    {
        var bins = new List<double>();
        foreach (var value in ctx.GetAllValues(binsArg))
        {
            if (value.IsMissing)
                break;

            if (value.TryPickNumber(out var bin))
                bins.Add(bin);
        }

        if (bins.Count == 0)
            bins.Add(double.NegativeInfinity);

        return bins;
    }

    /// <summary>
    /// How many values fall into bin <paramref name="i"/> of the ascending <paramref name="bins"/>:
    /// above the previous bin and at or below its own. The bin one past the last has no upper limit.
    /// </summary>
    private static int CountInBin(List<double> data, List<double> bins, int i)
    {
        var count = 0;
        foreach (var value in data)
        {
            var aboveLower = i == 0 || value > bins[i - 1];
            var atOrBelowUpper = i == bins.Count || value <= bins[i];
            if (aboveLower && atOrBelowUpper)
                count++;
        }

        return count;
    }

    #endregion

    #region Least squares

    private static AnyValue Linest(CalcContext ctx, Span<AnyValue> args)
        => LinearFit(ctx, args, exponential: false);

    private static AnyValue Logest(CalcContext ctx, Span<AnyValue> args)
        => LinearFit(ctx, args, exponential: true);

    private static AnyValue Trend(CalcContext ctx, Span<AnyValue> args)
        => Predict(ctx, args, exponential: false);

    private static AnyValue Growth(CalcContext ctx, Span<AnyValue> args)
        => Predict(ctx, args, exponential: true);

    /// <summary>
    /// The observations of a fit, laid out as a design matrix. Excel lets the caller orient the data
    /// either way — y down a column with each predictor in its own column, or y across a row with
    /// each predictor in its own row — so both are read into the same shape here.
    /// <c>Fitted</c> lists the predictors that take part in the fit, in order.
    /// </summary>
    private readonly record struct Design(double[,] X, double[] Y, int Observations, int Predictors, bool Vertical, int[] Fitted);

    private static AnyValue LinearFit(CalcContext ctx, Span<AnyValue> args, bool exponential)
    {
        // LINEST(known_y, [known_x], [const], [stats]).
        if (!TryReadDesign(ctx, args, exponential, constIndex: 2, out var design, out var constant, out var error))
            return error;

        var wantsStatistics = false;
        if (args.Length > 3 && !args[3].TryReduceToLogical(ctx, out wantsStatistics, out var statsError))
            return statsError;

        if (!TrySolve(design, constant, out var coefficients))
            return XLError.NumberInvalid;

        var row = ReportedCoefficients(design.Predictors, coefficients, exponential);
        if (!wantsStatistics)
            return SingleRow(row);

        return BuildStatistics(design, constant, coefficients, row);
    }

    /// <summary>
    /// Excel reports the coefficients from the last predictor back to the first, then the
    /// intercept, which is the reverse of how the fit produces them.
    /// </summary>
    private static double[] ReportedCoefficients(int predictors, double[] coefficients, bool exponential)
    {
        var width = predictors + 1;
        var row = new double[width];
        for (var i = 0; i < predictors; i++)
            row[i] = coefficients[predictors - i];
        row[predictors] = coefficients[0];

        if (exponential)
        {
            // LOGEST fits ln(y), so the coefficients come back as logarithms of the factors.
            for (var i = 0; i < width; i++)
                row[i] = Math.Exp(row[i]);
        }

        return row;
    }

    private static ConstArray SingleRow(double[] row)
    {
        var simple = new ScalarValue[1, row.Length];
        for (var i = 0; i < row.Length; i++)
            simple[0, i] = row[i];

        return new ConstArray(simple);
    }

    private static AnyValue Predict(CalcContext ctx, Span<AnyValue> args, bool exponential)
    {
        // TREND(known_y, [known_x], [new_x], [const]) — the flag sits one place later than in LINEST.
        if (!TryReadDesign(ctx, args, exponential, constIndex: 3, out var design, out var constant, out var error))
            return error;

        if (!TrySolve(design, constant, out var coefficients))
            return XLError.NumberInvalid;

        if (!TryReadNewPredictors(ctx, args, design, out var newX, out var newCount, out var newError))
            return newError;

        var predictions = new double[newCount];
        for (var i = 0; i < newCount; i++)
            predictions[i] = PredictAt(coefficients, design.Predictors, newX, i, exponential);

        return OrientedArray(predictions, design.Vertical);
    }

    /// <summary>
    /// Read new_x, the points to predict at. They default to the ones the fit was made from.
    /// </summary>
    private static bool TryReadNewPredictors(CalcContext ctx, Span<AnyValue> args, in Design design, out double[,] newX, out int newCount, out XLError error)
    {
        if (args.Length <= 2 || args.IsOmitted(2))
        {
            newX = design.X;
            newCount = design.Observations;
            error = default;
            return true;
        }

        if (!TryPickArray(ctx, args[2], out var newArray))
        {
            newX = new double[0, 0];
            newCount = 0;
            error = XLError.CellReference;
            return false;
        }

        return TryReadPredictors(newArray, design.Predictors, design.Vertical, out newX, out newCount, out error);
    }

    /// <summary>The value the fit predicts for row <paramref name="i"/> of <paramref name="newX"/>.</summary>
    private static double PredictAt(double[] coefficients, int predictors, double[,] newX, int i, bool exponential)
    {
        var value = coefficients[0];
        for (var p = 1; p <= predictors; p++)
            value += coefficients[p] * newX[i, p - 1];

        return exponential ? Math.Exp(value) : value;
    }

    /// <summary>Lay the values out as a column when <paramref name="vertical"/>, otherwise as a row.</summary>
    private static ConstArray OrientedArray(double[] values, bool vertical)
    {
        var count = values.Length;
        var data = vertical ? new ScalarValue[count, 1] : new ScalarValue[1, count];
        for (var i = 0; i < count; i++)
        {
            if (vertical)
                data[i, 0] = values[i];
            else
                data[0, i] = values[i];
        }

        return new ConstArray(data);
    }

    /// <summary>
    /// Read known_y and known_x into a design matrix. When known_x is left out the predictor is the
    /// sequence 1, 2, 3, … , which is what makes TREND(known_y) a fit against position.
    /// </summary>
    private static bool TryReadDesign(CalcContext ctx, Span<AnyValue> args, bool exponential, int constIndex, out Design design, out bool constant, out XLError error)
    {
        design = default;
        constant = true;
        error = default;

        if (constIndex < args.Length && !args.IsOmitted(constIndex)
            && !args[constIndex].TryReduceToLogical(ctx, out constant, out error))
        {
            return false;
        }

        if (!TryPickArray(ctx, args[0], out var yArray))
        {
            // A reference of several areas, which Excel answers with #REF! in every array of a fit.
            error = XLError.CellReference;
            return false;
        }

        // A column of y means each predictor is a column too; a row of y means each is a row.
        var vertical = yArray.Width == 1;
        var observations = vertical ? yArray.Height : yArray.Width;

        if (!TryReadResponse(yArray, vertical, exponential, out var y, out error))
            return false;

        if (!TryReadDesignMatrix(ctx, args, vertical, observations, out var x, out var predictors, out error))
            return false;

        design = new Design(x, y, observations, predictors, vertical, IndependentPredictors(x, constant));
        return true;
    }

    /// <summary>
    /// The predictors that are no linear combination of the others, or of the intercept when there
    /// is one. Excel leaves the rest out of the fit and reports each with a coefficient and a
    /// standard error of zero, so TREND(5) is 5: one observation leaves nothing for a slope.
    /// </summary>
    /// <remarks>
    /// Gram-Schmidt on the predictor columns, centred when the fit has an intercept, taking the
    /// longest remaining column first. Of two collinear predictors that keeps the larger, as Excel
    /// does: LINEST({1;2;3;5},{1,2;2,4;3,6;4,8}) drops the first.
    /// </remarks>
    private static int[] IndependentPredictors(double[,] x, bool constant)
    {
        var predictors = x.GetLength(1);
        var columns = new double[predictors][];
        var lengths = new double[predictors];
        var remaining = new List<int>();
        for (var p = 0; p < predictors; p++)
        {
            columns[p] = PredictorColumn(x, p, constant);
            lengths[p] = SumOfSquares(columns[p]);
            remaining.Add(p);
        }

        var fitted = new List<int>();
        while (true)
        {
            // A column left with nothing of its own is a combination of the ones already taken.
            remaining.RemoveAll(p => SumOfSquares(columns[p]) <= CollinearityTolerance * lengths[p]);
            if (remaining.Count == 0)
                break;

            var longest = Longest(columns, remaining);
            remaining.Remove(longest);
            fitted.Add(longest);

            foreach (var p in remaining)
                RemoveProjection(columns[p], columns[longest]);
        }

        fitted.Sort();
        return fitted.ToArray();
    }

    /// <summary>The one of the <paramref name="candidates"/> whose column has the largest sum of squares.</summary>
    private static int Longest(double[][] columns, List<int> candidates)
    {
        var longest = candidates[0];
        foreach (var p in candidates)
        {
            if (SumOfSquares(columns[p]) > SumOfSquares(columns[longest]))
                longest = p;
        }

        return longest;
    }

    /// <summary>Take out of <paramref name="column"/> its projection on <paramref name="basis"/>.</summary>
    private static void RemoveProjection(double[] column, double[] basis)
    {
        var projection = 0d;
        for (var i = 0; i < column.Length; i++)
            projection += column[i] * basis[i];

        projection /= SumOfSquares(basis);
        for (var i = 0; i < column.Length; i++)
            column[i] -= projection * basis[i];
    }

    /// <summary>Predictor <paramref name="p"/> as a column, less its mean when the fit has an intercept.</summary>
    private static double[] PredictorColumn(double[,] x, int p, bool constant)
    {
        var observations = x.GetLength(0);
        var column = new double[observations];
        var mean = 0d;
        for (var i = 0; i < observations; i++)
        {
            column[i] = x[i, p];
            mean += column[i];
        }

        if (constant)
        {
            mean /= observations;
            for (var i = 0; i < observations; i++)
                column[i] -= mean;
        }

        return column;
    }

    private static double SumOfSquares(double[] values)
    {
        var total = 0d;
        foreach (var value in values)
            total += value * value;

        return total;
    }

    /// <summary>
    /// Read known_y into the response vector. LOGEST and GROWTH fit the logarithm of y rather than y
    /// itself, so for those the values are logged on the way in.
    /// </summary>
    private static bool TryReadResponse(Array yArray, bool vertical, bool exponential, out double[] y, out XLError error)
    {
        error = default;
        var observations = vertical ? yArray.Height : yArray.Width;
        y = new double[observations];

        for (var i = 0; i < observations; i++)
        {
            if (!TryReadNumber(OrientedCell(yArray, i, 0, vertical), out var value, out error))
                return false;

            if (exponential)
            {
                // Fitting y = b·m^x means fitting ln(y) linearly, which needs a positive y.
                if (value <= 0)
                {
                    error = XLError.NumberInvalid;
                    return false;
                }

                value = Math.Log(value);
            }

            y[i] = value;
        }

        return true;
    }

    /// <summary>
    /// Read known_x into the design matrix. Left out, the predictor is the sequence 1, 2, 3, … ,
    /// which is what makes TREND(known_y) a fit against position.
    /// </summary>
    private static bool TryReadDesignMatrix(CalcContext ctx, Span<AnyValue> args, bool vertical, int observations, out double[,] x, out int predictors, out XLError error)
    {
        error = default;

        if (args.Length <= 1 || args.IsOmitted(1))
        {
            predictors = 1;
            x = new double[observations, 1];
            for (var i = 0; i < observations; i++)
                x[i, 0] = i + 1;

            return true;
        }

        predictors = 0;
        if (!TryPickArray(ctx, args[1], out var xArray))
        {
            x = new double[0, 0];
            error = XLError.CellReference;
            return false;
        }

        if (!TryReadPredictors(xArray, 0, vertical, out x, out var xObservations, out error))
            return false;

        if (xObservations != observations)
        {
            error = XLError.CellReference;
            return false;
        }

        predictors = x.GetLength(1);
        return true;
    }

    /// <summary>
    /// Read a block of predictor values. <paramref name="expected"/> is the number of predictors to
    /// insist on, or zero to take whatever the block holds.
    /// </summary>
    private static bool TryReadPredictors(Array array, int expected, bool vertical, out double[,] x, out int observations, out XLError error)
    {
        error = default;
        observations = vertical ? array.Height : array.Width;
        var predictors = vertical ? array.Width : array.Height;

        // A single-vector block that runs the other way is still one predictor read along its length.
        if (expected == 1 && predictors != 1 && observations == 1)
        {
            (observations, predictors) = (predictors, 1);
            vertical = !vertical;
        }

        if (expected > 0 && predictors != expected)
        {
            x = new double[0, 0];
            error = XLError.CellReference;
            return false;
        }

        x = new double[observations, predictors];
        return TryFillPredictors(array, vertical, x, out error);
    }

    /// <summary>
    /// Read the block into <paramref name="x"/>, one row per observation and one column per predictor.
    /// </summary>
    private static bool TryFillPredictors(Array array, bool vertical, double[,] x, out XLError error)
    {
        error = default;
        var observations = x.GetLength(0);
        var predictors = x.GetLength(1);
        for (var i = 0; i < observations; i++)
        {
            for (var p = 0; p < predictors; p++)
            {
                if (!TryReadNumber(OrientedCell(array, i, p, vertical), out var value, out error))
                    return false;

                x[i, p] = value;
            }
        }

        return true;
    }

    /// <summary>
    /// Cell of an observation/predictor block: <paramref name="observation"/> runs down the rows when
    /// <paramref name="vertical"/>, otherwise across the columns.
    /// </summary>
    private static ScalarValue OrientedCell(Array array, int observation, int predictor, bool vertical)
    {
        return vertical ? array[observation, predictor] : array[predictor, observation];
    }

    /// <summary>
    /// A value of the fit's data, which has to be a number: Excel does not convert a logical, a
    /// numeric text or a blank, and each is <c>#VALUE!</c>.
    /// </summary>
    private static bool TryReadNumber(in ScalarValue scalar, out double value, out XLError error)
    {
        if (scalar.TryPickNumber(out value))
        {
            error = default;
            return true;
        }

        if (!scalar.TryPickError(out error))
            error = XLError.IncompatibleValue;

        return false;
    }

    /// <summary>
    /// Solve the normal equations XᵀX·β = Xᵀy. <paramref name="constant"/> false pins the intercept
    /// at zero by dropping its column from the fit and reporting it as zero. A predictor left out of
    /// the fit is reported as zero too.
    /// </summary>
    private static bool TrySolve(in Design design, bool constant, out double[] coefficients)
    {
        coefficients = new double[design.Predictors + 1];

        var columns = FitColumns(design, constant);
        var normal = NormalMatrix(design, constant, columns);
        var rhs = new XLMatrix(columns, 1);
        for (var a = 0; a < columns; a++)
            rhs[a, 0] = DotProductWithY(design, constant, a);

        try
        {
            var solution = normal.SolveWith(rhs);
            CopySolution(solution, constant, design.Fitted, coefficients);
        }
        catch (InvalidOperationException)
        {
            return false;
        }

        return true;
    }

    /// <summary>XᵀX over the <paramref name="columns"/> columns of the design matrix taking part in the fit.</summary>
    private static XLMatrix NormalMatrix(in Design design, bool constant, int columns)
    {
        var normal = new XLMatrix(columns, columns);
        for (var a = 0; a < columns; a++)
        {
            for (var b = 0; b < columns; b++)
                normal[a, b] = DotProduct(design, constant, a, b);
        }

        return normal;
    }

    /// <summary>
    /// Copy the solved β into <paramref name="coefficients"/>. Without a constant the solution has no
    /// intercept, which stays zero, and so does the coefficient of a predictor not in the fit.
    /// </summary>
    private static void CopySolution(XLMatrix solution, bool constant, int[] fitted, double[] coefficients)
    {
        var first = constant ? 1 : 0;
        if (constant)
            coefficients[0] = solution[0, 0];

        for (var i = 0; i < fitted.Length; i++)
            coefficients[fitted[i] + 1] = solution[first + i, 0];
    }

    /// <summary>How many columns of the design matrix take part in the fit: the intercept's, then each fitted predictor's.</summary>
    private static int FitColumns(in Design design, bool constant) => (constant ? 1 : 0) + design.Fitted.Length;

    /// <summary>Column <paramref name="index"/> of the fit, where column zero is the intercept's constant one.</summary>
    private static double Column(in Design design, bool constant, int index, int observation)
    {
        var fitted = constant ? index - 1 : index;
        return fitted < 0 ? 1 : design.X[observation, design.Fitted[fitted]];
    }

    private static double DotProduct(in Design design, bool constant, int a, int b)
    {
        var total = 0d;
        for (var i = 0; i < design.Observations; i++)
            total += Column(design, constant, a, i) * Column(design, constant, b, i);

        return total;
    }

    private static double DotProductWithY(in Design design, bool constant, int a)
    {
        var total = 0d;
        for (var i = 0; i < design.Observations; i++)
            total += Column(design, constant, a, i) * design.Y[i];

        return total;
    }

    /// <summary>
    /// The five-row statistics block LINEST and LOGEST return when asked for it: the coefficients
    /// and their standard errors, then r² and the standard error of y, then the F statistic and its
    /// degrees of freedom, then the regression and residual sums of squares. The cells to the right
    /// of the short rows are <c>#N/A</c>, as Excel leaves them.
    /// </summary>
    private static AnyValue BuildStatistics(in Design design, bool constant, double[] coefficients, double[] reportedRow)
    {
        var width = design.Predictors + 1;
        var n = design.Observations;
        var fitted = design.Fitted.Length;
        var degreesOfFreedom = n - FitColumns(design, constant);

        SumsOfSquares(design, constant, coefficients, out var residualSumOfSquares, out var totalSumOfSquares);

        var regressionSumOfSquares = totalSumOfSquares - residualSumOfSquares;
        var standardErrorOfY = degreesOfFreedom > 0 ? Math.Sqrt(residualSumOfSquares / degreesOfFreedom) : 0;

        // Excel gives a flat y an r² of 1, and a fit with no residual an F of #NUM!, as there is
        // nothing to divide by: LINEST({5,5,5},,TRUE,TRUE).
        var rSquared = totalSumOfSquares > 0 ? regressionSumOfSquares / totalSumOfSquares : 1;
        ScalarValue fStatistic = fitted > 0 && degreesOfFreedom > 0 && residualSumOfSquares > 0
            ? regressionSumOfSquares / fitted / (residualSumOfSquares / degreesOfFreedom)
            : XLError.NumberInvalid;

        var standardErrors = StandardErrors(design, constant, standardErrorOfY);

        var data = new ScalarValue[5, width];
        for (var column = 0; column < width; column++)
        {
            data[0, column] = reportedRow[column];
            data[1, column] = standardErrors[column];
            data[2, column] = PairCell(column, rSquared, standardErrorOfY);
            data[3, column] = PairCell(column, fStatistic, degreesOfFreedom);
            data[4, column] = PairCell(column, regressionSumOfSquares, residualSumOfSquares);
        }

        return new ConstArray(data);
    }

    /// <summary>A cell of the statistics rows that hold only two values; the rest of such a row is <c>#N/A</c>.</summary>
    private static ScalarValue PairCell(int column, ScalarValue first, ScalarValue second)
    {
        return column switch { 0 => first, 1 => second, _ => XLError.NoValueAvailable };
    }

    /// <summary>
    /// The residual sum of squares of the fit and the total sum of squares of y, the latter about
    /// the mean of y when the fit has an intercept and about zero when it doesn't.
    /// </summary>
    private static void SumsOfSquares(in Design design, bool constant, double[] coefficients, out double residualSumOfSquares, out double totalSumOfSquares)
    {
        var n = design.Observations;
        var meanY = 0d;
        foreach (var value in design.Y)
            meanY += value;
        meanY /= n;

        residualSumOfSquares = 0;
        totalSumOfSquares = 0;
        for (var i = 0; i < n; i++)
        {
            var residual = design.Y[i] - FittedValue(design, constant, coefficients, i);
            residualSumOfSquares += residual * residual;
            totalSumOfSquares += constant ? (design.Y[i] - meanY) * (design.Y[i] - meanY) : design.Y[i] * design.Y[i];
        }
    }

    /// <summary>The value the fitted coefficients predict for <paramref name="observation"/>.</summary>
    private static double FittedValue(in Design design, bool constant, double[] coefficients, int observation)
    {
        var fitted = constant ? coefficients[0] : 0;
        for (var p = 1; p <= design.Predictors; p++)
            fitted += coefficients[p] * design.X[observation, p - 1];

        return fitted;
    }

    /// <summary>
    /// Standard errors of the coefficients, in the same reversed order as the coefficients: the
    /// square roots of the diagonal of (XᵀX)⁻¹ scaled by the standard error of y. When the
    /// intercept is pinned at zero its error is reported as <c>#N/A</c>, and a predictor left out of
    /// the fit has an error of zero, as Excel does.
    /// </summary>
    private static ScalarValue[] StandardErrors(in Design design, bool constant, double standardErrorOfY)
    {
        var errors = new ScalarValue[design.Predictors + 1];
        for (var i = 0; i < design.Predictors; i++)
            errors[i] = 0d;
        errors[design.Predictors] = XLError.NoValueAvailable;

        var columns = FitColumns(design, constant);
        var normal = NormalMatrix(design, constant, columns);
        if (!TryInvert(normal, columns, out var inverse))
            return errors;

        var first = constant ? 1 : 0;
        for (var i = 0; i < design.Fitted.Length; i++)
        {
            var index = first + i;
            errors[design.Predictors - 1 - design.Fitted[i]] = standardErrorOfY * Math.Sqrt(Math.Abs(inverse[index, index]));
        }

        if (constant)
            errors[design.Predictors] = standardErrorOfY * Math.Sqrt(Math.Abs(inverse[0, 0]));

        return errors;
    }

    /// <summary>Invert a square matrix into a plain array; false when it is singular.</summary>
    private static bool TryInvert(XLMatrix matrix, int columns, out double[,] inverse)
    {
        try
        {
            var inverted = matrix.Invert();
            inverse = new double[columns, columns];
            for (var a = 0; a < columns; a++)
            {
                for (var b = 0; b < columns; b++)
                    inverse[a, b] = inverted[a, b];
            }
        }
        catch (InvalidOperationException)
        {
            inverse = new double[0, 0];
            return false;
        }

        return true;
    }

    #endregion

    #region Shared helpers

    /// <summary>
    /// An array argument as an array. Excel reads a single value given for one as a one-element
    /// array, so TREND(5) is 5. False only for a reference of several areas.
    /// </summary>
    private static bool TryPickArray(CalcContext ctx, in AnyValue arg, [NotNullWhen(true)] out Array? array)
    {
        if (arg.TryPickCollectionArray(out var collection, ctx))
        {
            array = collection!;
            return true;
        }

        array = null;
        if (!arg.TryPickScalar(out var scalar, out _))
            return false;

        array = new ScalarArray(scalar, 1, 1);
        return true;
    }

    private static List<ScalarValue> Flatten(Array array)
    {
        var values = new List<ScalarValue>(array.Height * array.Width);
        foreach (var value in array)
            values.Add(value);

        return values;
    }

    #endregion
}
