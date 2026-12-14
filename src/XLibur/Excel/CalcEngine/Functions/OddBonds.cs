using System;
using static XLibur.Excel.CalcEngine.Functions.Bonds;
using DateParts = XLibur.Excel.CalcEngine.Functions.DateAndTime.DateParts;

namespace XLibur.Excel.CalcEngine.Functions;

/// <summary>
/// The functions for a bond whose first or last coupon period is not a regular one. An odd period
/// longer than a regular one is split into quasi-coupon periods: periods of the regular length,
/// stepped from the coupon date at the regular end of the odd period. Each step starts from the
/// date before it, so a day clamped in a short month stays clamped.
/// </summary>
internal static class OddBonds
{
    private const int FirstPeriodDates = 4;
    private const int LastPeriodDates = 3;
    private const int LastYear = 9999;

    public static void Register(FunctionRegistry ce)
    {
        ce.RegisterFunction("ODDFPRICE", 8, 9, OddFirstPrice, FunctionFlags.Scalar); // Returns the price per $100 face value of a security with an odd first period
        ce.RegisterFunction("ODDFYIELD", 8, 9, OddFirstYield, FunctionFlags.Scalar); // Returns the yield of a security with an odd first period
        ce.RegisterFunction("ODDLPRICE", 7, 8, OddLastPrice, FunctionFlags.Scalar); // Returns the price per $100 face value of a security with an odd last period
        ce.RegisterFunction("ODDLYIELD", 7, 8, OddLastYield, FunctionFlags.Scalar); // Returns the yield of a security with an odd last period
    }

    /// <summary>
    /// The arguments before the basis, then the basis. Excel reads them from left to right and
    /// stops at the first that is not a number or is a date outside the date system. It checks the
    /// frequency after them and reads the basis after that, so a frequency of 3 is <c>#NUM!</c>
    /// even when the basis is text. The frequency is the last of <paramref name="numbers"/>.
    /// </summary>
    private static bool TryGetArguments(CalcContext ctx, Span<AnyValue> args, int dateCount, Span<double> numbers,
        out DayCountBasis basis, out XLError error)
    {
        basis = default;
        for (var i = 0; i < numbers.Length; i++)
        {
            if (!TryGetNumber(ctx, args[i], out numbers[i], out error))
                return false;

            if (i < dateCount && (numbers[i] < 0 || numbers[i] >= ctx.DateSystemUpperLimit))
            {
                error = XLError.NumberInvalid;
                return false;
            }
        }

        if (!BondTerms.IsFrequency(numbers[^1]))
        {
            error = XLError.NumberInvalid;
            return false;
        }

        return TryGetBasis(ctx, args, numbers.Length, out basis, out error);
    }

    private static int Days(DayCountBasis basis, DateParts start, DateParts end)
    {
        return basis switch
        {
            DayCountBasis.Us30360 => DateAndTime.UsDays360(start, end),
            DayCountBasis.European30360 => DateAndTime.EuropeanDays360(start, end),
            _ => end.SerialDate - start.SerialDate,
        };
    }

    /// <summary>
    /// Days in a period that ends on a coupon date. With US 30/360 a coupon date on the 31st or on
    /// the last day of February is the 30th, as it is for COUPDAYS.
    /// </summary>
    private static int DaysToCouponDate(DayCountBasis basis, DateParts start, DateParts couponDate)
        => basis == DayCountBasis.Us30360 ? UsDaysInPeriod(start, couponDate) : Days(basis, start, couponDate);

    private static DateParts Earlier(DateParts date, DateParts other) => IsAfter(date, other) ? other : date;

    private static DateParts Later(DateParts date, DateParts other) => IsAfter(date, other) ? date : other;

    /// <summary>
    /// ODDFPRICE(settlement, maturity, issue, first_coupon, rate, yld, redemption, frequency, [basis]).
    /// </summary>
    private static AnyValue OddFirstPrice(CalcContext ctx, Span<AnyValue> args)
    {
        Span<double> numbers = stackalloc double[8];
        if (!TryGetArguments(ctx, args, FirstPeriodDates, numbers, out var basis, out var error))
            return error;

        var (rate, yld, redemption) = (numbers[4], numbers[5], numbers[6]);
        if (rate < 0 || yld < 0 || redemption <= 0 || !OddFirstPeriod.TryCreate(ctx, numbers, basis, out var period))
            return XLError.NumberInvalid;

        // Excel has no answer when the discount factor of the redemption is too large for a number:
        // with 24 coupons to come it answers for a yield of 1E12 and not for 1E13.
        if (double.IsInfinity(Math.Pow(1 + yld / period.Frequency, period.ToFirstCoupon + period.CouponsAfterFirst)))
            return XLError.NumberInvalid;

        var coupon = 100 * rate / period.Frequency;
        return FiniteOrNumberError(period.DiscountedPayments(coupon, yld, redemption).Value - coupon * period.Accrued);
    }

    /// <summary>
    /// ODDFYIELD(settlement, maturity, issue, first_coupon, rate, pr, redemption, frequency, [basis]):
    /// the yield at which ODDFPRICE gives the price. It is solved as YIELD is.
    /// </summary>
    private static AnyValue OddFirstYield(CalcContext ctx, Span<AnyValue> args)
    {
        Span<double> numbers = stackalloc double[8];
        if (!TryGetArguments(ctx, args, FirstPeriodDates, numbers, out var basis, out var error))
            return error;

        var (rate, price, redemption) = (numbers[4], numbers[5], numbers[6]);
        if (rate < 0 || price <= 0 || redemption <= 0 || !OddFirstPeriod.TryCreate(ctx, numbers, basis, out var period))
            return XLError.NumberInvalid;

        var coupon = 100 * rate / period.Frequency;
        var target = price + coupon * period.Accrued;
        return TrySolveYield(Excess, rate, -period.Frequency, out var yld) ? yld : XLError.NumberInvalid;

        (double Value, double Derivative) Excess(double candidate)
        {
            var (value, slope) = period.DiscountedPayments(coupon, candidate, redemption);
            return (value - target, slope);
        }
    }

    /// <summary>
    /// Where settlement falls in an odd first period, in coupon periods: the time to the first
    /// coupon, the regular coupons after it, the size of the first coupon and the interest accrued
    /// since issue. A first period of one regular coupon has <c>FirstCoupon</c> 1.
    /// </summary>
    private readonly record struct OddFirstPeriod(int Frequency, double ToFirstCoupon, int CouponsAfterFirst, double FirstCoupon, double Accrued)
    {
        /// <summary>
        /// False is Excel's <c>#NUM!</c>: for dates out of order, a first coupon that is not one of
        /// the coupon dates counted back from maturity, a quasi-coupon date before the date system,
        /// and a first period that counts exactly the days of a regular one.
        /// </summary>
        public static bool TryCreate(CalcContext ctx, ReadOnlySpan<double> numbers, DayCountBasis basis, out OddFirstPeriod period)
        {
            period = default;
            var (settlement, maturity, issue, first) = ((int)numbers[0], (int)numbers[1], (int)numbers[2], (int)numbers[3]);
            var frequency = (int)numbers[7];
            if (issue >= settlement || settlement >= first || first >= maturity)
                return false;

            var afterFirst = CouponPeriod.Containing(ctx, new BondTerms(first, maturity, frequency, basis));
            if (afterFirst.Previous != first)
                return false;

            var toFirst = new BondTerms(settlement, first, frequency, basis);
            var around = CouponPeriod.Containing(ctx, toFirst);
            if (!around.StartsInDateSystem)
                return false;

            var timing = CouponTiming.From(ctx, toFirst, around);
            var regular = timing.DaysInPeriod;
            var (issueDate, settlementDate, firstDate) = (DateParts.From(ctx, issue), DateParts.From(ctx, settlement), DateParts.From(ctx, first));
            var issueToFirst = Days(basis, issueDate, firstDate);
            if (issueToFirst < regular)
            {
                // Excel counts the coupons from settlement. With a 30/360 basis that is one more
                // than from the first coupon when settlement is before the quasi-coupon date: an
                // issue on 29 August and a first coupon on 28 February are 179 days apart.
                var toMaturity = CouponPeriod.Containing(ctx, new BondTerms(settlement, maturity, frequency, basis));
                period = new OddFirstPeriod(frequency, Days(basis, settlementDate, firstDate) / regular, toMaturity.CouponsRemaining - 1,
                    issueToFirst / regular, Days(basis, issueDate, settlementDate) / regular);
                return true;
            }

            var quasiCoupons = CouponPeriod.Containing(ctx, new BondTerms(issue, first, frequency, basis));
            if (issueToFirst <= regular || !quasiCoupons.StartsInDateSystem)
                return false;

            // Only basis 1 counts the days of each quasi-coupon period. The others take the regular
            // length. The steps back can end before the issue date, and that period then counts no days.
            var months = 12 / frequency;
            var firstCoupon = 0.0;
            var accrued = 0.0;
            var late = firstDate;
            for (var index = quasiCoupons.CouponsRemaining; index >= 1; index--)
            {
                var early = late.AddMonths(-months);
                var normal = basis == DayCountBasis.ActualActual ? Days(basis, early, late) : regular;
                firstCoupon += (index > 1 ? normal : Math.Max(0, Days(basis, issueDate, late))) / normal;
                accrued += Math.Max(0, Days(basis, Later(issueDate, early), Earlier(settlementDate, late))) / normal;
                late = early;
            }

            // Bases 2 and 3 count the days to the next quasi-coupon date. The others take the
            // regular length minus the days passed, as PRICE does.
            var toNext = basis is DayCountBasis.Actual360 or DayCountBasis.Actual365
                ? (around.Next - settlement) / regular
                : timing.ToNextCoupon;
            period = new OddFirstPeriod(frequency, WholeQuasiCoupons(settlementDate, firstDate, months) + toNext,
                afterFirst.CouponsRemaining, firstCoupon, accrued);
            return true;
        }

        /// <summary>
        /// The present value of the first coupon, the regular coupons and the redemption, and its
        /// slope against the yield. Regular coupon <c>k</c> is paid <c>k</c> periods after the first.
        /// </summary>
        public (double Value, double Slope) DiscountedPayments(double coupon, double yld, double redemption)
        {
            var frequency = Frequency;
            var discount = 1 + yld / frequency;
            var value = 0.0;
            var slope = 0.0;
            Add(coupon * FirstCoupon, ToFirstCoupon);
            for (var k = 1; k <= CouponsAfterFirst; k++)
                Add(coupon, ToFirstCoupon + k);

            Add(redemption, ToFirstCoupon + CouponsAfterFirst);
            return (value, slope);

            void Add(double payment, double periods)
            {
                var presentValue = payment / Math.Pow(discount, periods);
                value += presentValue;
                slope -= periods * presentValue / (discount * frequency);
            }
        }
    }

    /// <summary>
    /// The whole quasi-coupon periods from settlement to the first coupon, as Excel counts them. It
    /// steps forward from settlement, so the count is not always the quasi-coupon dates between the
    /// two. When the first coupon is on the last day of a month, the steps start from the end of
    /// settlement's month and the rest of that month counts as a period: from 30 August to a first
    /// coupon on 30 April, with four coupons a year, Excel counts 3 periods where 2 quasi-coupon
    /// dates lie between. A first coupon on the 29th or 30th does the same when settlement is on the
    /// last day of its month.
    /// </summary>
    private static int WholeQuasiCoupons(DateParts settlement, DateParts first, int months)
    {
        var atMonthEnd = first.IsLastDayOfMonth() || (first.Day > 28 && settlement.IsLastDayOfMonth());
        var date = atMonthEnd ? settlement.EndOfMonth() : settlement;
        var count = IsAfter(date, settlement) ? 1 : 0;
        for (date = Step(date); IsAfter(first, date); date = Step(date))
            count++;

        return count;

        DateParts Step(DateParts from)
        {
            var next = from.AddMonths(months);
            return atMonthEnd ? next.EndOfMonth() : next;
        }
    }

    /// <summary>
    /// ODDLPRICE(settlement, maturity, last_interest, rate, yld, redemption, frequency, [basis]): the
    /// redemption and the last coupon, discounted with simple interest, less the interest accrued.
    /// </summary>
    private static AnyValue OddLastPrice(CalcContext ctx, Span<AnyValue> args)
    {
        Span<double> numbers = stackalloc double[7];
        if (!TryGetArguments(ctx, args, LastPeriodDates, numbers, out var basis, out var error))
            return error;

        var (rate, yld, redemption) = (numbers[3], numbers[4], numbers[5]);
        if (rate < 0 || yld < 0 || redemption <= 0 || !OddLastPeriod.TryCreate(ctx, numbers, basis, out var period))
            return XLError.NumberInvalid;

        var coupon = 100 * rate / period.Frequency;
        var price = (redemption + coupon * period.Coupon) / (1 + period.ToMaturity * yld / period.Frequency) - coupon * period.Accrued;
        return FiniteOrNumberError(price);
    }

    /// <summary>
    /// ODDLYIELD(settlement, maturity, last_interest, rate, pr, redemption, frequency, [basis]): the
    /// simple interest earned from settlement to maturity, as a yearly rate. Excel answers 0 when
    /// that is not a number, as it is when the count of days to maturity is 0: 30 to 31 December
    /// with a 30/360 basis.
    /// </summary>
    private static AnyValue OddLastYield(CalcContext ctx, Span<AnyValue> args)
    {
        Span<double> numbers = stackalloc double[7];
        if (!TryGetArguments(ctx, args, LastPeriodDates, numbers, out var basis, out var error))
            return error;

        var (rate, price, redemption) = (numbers[3], numbers[4], numbers[5]);
        if (rate < 0 || price <= 0 || redemption <= 0 || !OddLastPeriod.TryCreate(ctx, numbers, basis, out var period))
            return XLError.NumberInvalid;

        var coupon = 100 * rate / period.Frequency;
        var cost = price + coupon * period.Accrued;
        var yld = (redemption + coupon * period.Coupon - cost) / cost * period.Frequency / period.ToMaturity;
        return double.IsFinite(yld) ? yld : 0;
    }

    /// <summary>
    /// Where settlement falls in an odd last period, in coupon periods: the size of the last
    /// coupon, the interest accrued since the last interest date and the time to maturity.
    /// </summary>
    private readonly record struct OddLastPeriod(int Frequency, double Coupon, double Accrued, double ToMaturity)
    {
        /// <summary>
        /// False is Excel's <c>#NUM!</c>: for dates out of order, for a coupon date before the date
        /// system among those counted back from maturity to the last interest date, and for a
        /// quasi-coupon date after it. The count back from maturity is the number of quasi-coupon
        /// periods. They are stepped forward from the last interest date, so the last of them can
        /// end before maturity. It still counts every day to maturity.
        /// </summary>
        public static bool TryCreate(CalcContext ctx, ReadOnlySpan<double> numbers, DayCountBasis basis, out OddLastPeriod period)
        {
            period = default;
            var (settlement, maturity, last) = ((int)numbers[0], (int)numbers[1], (int)numbers[2]);
            var frequency = (int)numbers[6];
            if (last >= settlement || settlement >= maturity)
                return false;

            var quasiCoupons = CouponPeriod.Containing(ctx, new BondTerms(last, maturity, frequency, basis));
            if (!quasiCoupons.StartsInDateSystem)
                return false;

            var (settlementDate, maturityDate) = (DateParts.From(ctx, settlement), DateParts.From(ctx, maturity));
            var months = 12 / frequency;
            var coupon = 0.0;
            var accrued = 0.0;
            var toMaturity = 0.0;
            var early = DateParts.From(ctx, last);
            for (var index = 1; index <= quasiCoupons.CouponsRemaining; index++)
            {
                var late = early.AddMonths(months);
                if (late.Year > LastYear)
                    return false;

                double normal = DaysToCouponDate(basis, early, late);
                var counted = index < quasiCoupons.CouponsRemaining ? normal : DaysToCouponDate(basis, early, maturityDate);
                coupon += counted / normal;
                if (IsAfter(settlementDate, late))
                    accrued += counted / normal;
                else if (IsAfter(settlementDate, early))
                    accrued += Days(basis, early, settlementDate) / normal;

                toMaturity += Math.Max(0, Days(basis, Later(settlementDate, early), Earlier(maturityDate, late))) / normal;
                early = late;
            }

            period = new OddLastPeriod(frequency, coupon, accrued, toMaturity);
            return true;
        }
    }
}
