using System;
using static XLibur.Excel.CalcEngine.Functions.Bonds;
using DateParts = XLibur.Excel.CalcEngine.Functions.DateAndTime.DateParts;

#pragma warning disable S1244 // Intentional exact float comparison for Excel formula compatibility

namespace XLibur.Excel.CalcEngine.Functions;

/// <summary>
/// AMORDEGRC and AMORLINC: depreciation by the French accounting system. Period 0 runs from the
/// purchase to the end of the first period and is charged for that part of a year. Each later
/// period is a whole year.
/// </summary>
internal static class FrenchDepreciation
{
    public static void Register(FunctionRegistry ce)
    {
        ce.RegisterRejectingRanges("AMORDEGRC", 6, 7, Degressive, [0, 1, 2, 3, 4, 5, 6], FunctionFlags.Scalar); // Returns the depreciation for each accounting period by using a depreciation coefficient
        ce.RegisterRejectingRanges("AMORLINC", 6, 7, Linear, [0, 1, 2, 3, 4, 5, 6], FunctionFlags.Scalar); // Returns the depreciation for each accounting period
    }

    /// <summary>
    /// AMORLINC(cost, date_purchased, first_period, salvage, period, rate, [basis]): the cost times
    /// the rate each period, until what is left above the salvage value runs out.
    /// </summary>
    private static AnyValue Linear(CalcContext ctx, Span<AnyValue> args)
    {
        if (!Asset.TryRead(ctx, args, out var asset, out var error))
            return error;

        var life = Math.Ceiling(1 / asset.Rate);
        if (asset.Salvage >= asset.Cost || asset.Period > life)
            return 0d;

        var first = asset.FirstPeriod(ctx, asset.Rate, out _);
        if (asset.Period == 0)
            return first;

        // A period between 0 and 1 is not capped: Excel answers the full charge for 0.45.
        var depreciation = ZeroIfOverflow(asset.Rate * asset.Cost);
        var available = asset.Cost - asset.Salvage - first;
        for (var period = 1d; period <= asset.Period; period++)
        {
            depreciation = Math.Min(depreciation, available);
            available = Math.Max(0, available - depreciation);
        }

        return depreciation;
    }

    /// <summary>
    /// AMORDEGRC: the rate times a coefficient that grows with the life of the asset, charged on what
    /// is left of the cost. The period two before the last charges half of what is left and the next
    /// charges the rest. Once what is left is below the salvage value, a period charges nothing.
    /// Every charge is rounded to a whole number, as ROUND rounds.
    /// </summary>
    private static AnyValue Degressive(CalcContext ctx, Span<AnyValue> args)
    {
        if (!Asset.TryRead(ctx, args, out var asset, out var error))
            return error;

        var life = Math.Ceiling(1 / asset.Rate);
        if (!TryGetCoefficient(life, out var coefficient))
            return XLError.NumberInvalid;

        if (asset.Salvage >= asset.Cost || asset.Period > life)
            return 0d;

        var rate = asset.Rate * coefficient;
        var first = MathTrig.Round(asset.FirstPeriod(ctx, rate, out var wholeYear), 0);
        if (asset.Period == 0)
            return first;

        var periods = wholeYear ? life : life + 1;
        var depreciation = 0d;
        var remaining = asset.Cost - first;
        for (var period = 1d; period <= asset.Period;)
        {
            period++;
            var charge = rate * remaining;
            if (periods - period == 2)
            {
                charge = remaining * 0.5;
                rate = 1;
            }

            depreciation = remaining < asset.Salvage ? 0 : charge;
            remaining -= depreciation;
        }

        return MathTrig.Round(depreciation, 0);
    }

    /// <summary>
    /// The AMORDEGRC coefficient for an asset life of 1/rate rounded up: 1.5 for 3 or 4 years, 2 for
    /// 5 or 6 and 2.5 for more. A life of 2 years or less is <c>#NUM!</c>.
    /// </summary>
    private static bool TryGetCoefficient(double life, out double coefficient)
    {
        coefficient = life switch
        {
            <= 2 => 0,
            <= 4 => 1.5,
            <= 6 => 2,
            _ => 2.5,
        };
        return coefficient > 0;
    }

    /// <summary>The arguments, read and checked. The dates are truncated serial dates.</summary>
    private readonly record struct Asset(double Cost, int Purchased, int FirstPeriodEnd, double Salvage, double Period, double Rate, DayCountBasis Basis)
    {
        /// <summary>
        /// Excel reads the first six arguments in order and checks each date as it reads it, so
        /// <c>AMORLINC(c,-1,f,s,p,"x")</c> is <c>#NUM!</c>. It checks the other four and the order of
        /// the dates once it has read all six, so <c>AMORLINC(c,d,f,-1,TRUE,r)</c> is <c>#VALUE!</c>,
        /// and the basis last, so <c>AMORLINC(-1,d,f,s,p,r,TRUE)</c> is <c>#NUM!</c>. It has no basis 2.
        /// </summary>
        public static bool TryRead(CalcContext ctx, Span<AnyValue> args, out Asset asset, out XLError error)
        {
            asset = default;
            Span<double> numbers = stackalloc double[6];
            for (var i = 0; i < numbers.Length; i++)
            {
                if (!TryGetRequiredNumber(ctx, args, i, out numbers[i], out error))
                    return false;

                if (i is 1 or 2 && !IsDate(ctx, numbers[i]))
                {
                    error = XLError.NumberInvalid;
                    return false;
                }
            }

            var (cost, purchased, firstPeriodEnd, salvage, period, rate) = (numbers[0], numbers[1], numbers[2], numbers[3], numbers[4], numbers[5]);
            error = XLError.NumberInvalid;
            if (cost <= 0 || salvage < 0 || salvage > cost || period < 0 || rate <= 0)
                return false;

            if (Math.Truncate(purchased) > Math.Truncate(firstPeriodEnd))
                return false;

            if (!TryGetBasis(ctx, args, 6, out var basis, out error))
                return false;

            if (basis == DayCountBasis.Actual360)
            {
                error = XLError.NumberInvalid;
                return false;
            }

            // Late in a 1904 workbook a date can be past 9999 here. It counts no days, so
            // AMORLINC(1000,2954079,2956000,10,1,0.2) is 200, the charge of a whole year. Basis 1 needs
            // the year of purchase, and is #NUM! without it.
            var hasPurchaseYear = TryReadDate(ctx, ref purchased);
            if (!hasPurchaseYear && basis == DayCountBasis.ActualActual)
            {
                error = XLError.NumberInvalid;
                return false;
            }

            if (!TryReadDate(ctx, ref firstPeriodEnd))
                purchased = firstPeriodEnd = 0;

            asset = new Asset(cost, (int)purchased, (int)firstPeriodEnd, salvage, period, rate, basis);
            return true;
        }

        /// <summary>
        /// The charge for period 0 at <paramref name="rate"/>, at most the cost less the salvage value.
        /// A charge of 0 becomes a whole year: an asset bought on the day the first period ends, a
        /// span that counts 0 days, and a charge that overflows. With basis 1 and 3 a date on 28 or 29
        /// February of a leap year counts as the 28th, and basis 1 divides by the days in the year of
        /// purchase.
        /// </summary>
        public double FirstPeriod(CalcContext ctx, double rate, out bool wholeYear)
        {
            var purchased = DateParts.From(ctx, Purchased);
            var firstPeriodEnd = DateParts.From(ctx, FirstPeriodEnd);
            var days = Basis switch
            {
                DayCountBasis.Us30360 => DateAndTime.UsDays360(purchased, firstPeriodEnd),
                DayCountBasis.European30360 => DateAndTime.Days360(ctx, Purchased, FirstPeriodEnd, true),
                _ => FromLeapFebruary28(firstPeriodEnd).Serial1900 - FromLeapFebruary28(purchased).Serial1900,
            };
            var daysInYear = Basis switch
            {
                DayCountBasis.ActualActual => DateTime.IsLeapYear(purchased.Year) ? 366 : 365,
                DayCountBasis.Actual365 => 365,
                _ => 360,
            };

            var depreciation = ZeroIfOverflow(days / (double)daysInYear * rate * Cost);
            wholeYear = depreciation == 0;
            if (wholeYear)
                depreciation = ZeroIfOverflow(Cost * rate);

            return Math.Min(depreciation, Cost - Salvage);
        }

        private static DateParts FromLeapFebruary28(DateParts date)
            => date.Month == 2 && date.Day >= 28 && DateTime.IsLeapYear(date.Year) ? date with { Day = 28 } : date;

        private static bool IsDate(CalcContext ctx, double date) => date >= 0 && date < ctx.DateSystemUpperLimit;
    }
}
