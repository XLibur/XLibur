using System;
using DateParts = XLibur.Excel.CalcEngine.Functions.DateAndTime.DateParts;

namespace XLibur.Excel.CalcEngine.Functions;

/// <summary>
/// The functions for a bond that pays a regular coupon. All of them take a settlement date, a
/// maturity date, a coupon frequency and a day-count basis, and share one coupon schedule.
/// ACCRINT is here too: it has no maturity, and its coupon dates step from the first interest date.
/// </summary>
internal static class Bonds
{
    private const int SettlementAndMaturity = 2;

    public static void Register(FunctionRegistry ce)
    {
        ce.RegisterRejectingRanges("ACCRINT", 6, 8, AccruedInterest, [0, 1, 2, 3, 4, 5, 6, 7], FunctionFlags.Scalar); // Returns the accrued interest for a security that pays periodic interest
        ce.RegisterAddIn("COUPDAYBS", 3, 4, Coupon(static (ctx, terms, period) => DaysFromPreviousCoupon(ctx, terms, period)), FunctionFlags.Scalar); // Returns the number of days from the beginning of the coupon period to the settlement date
        ce.RegisterAddIn("COUPDAYS", 3, 4, Coupon(static (ctx, terms, _) => DaysInCouponPeriod(ctx, terms)), FunctionFlags.Scalar); // Returns the number of days in the coupon period that contains the settlement date
        ce.RegisterAddIn("COUPDAYSNC", 3, 4, Coupon(DaysToNextCoupon), FunctionFlags.Scalar); // Returns the number of days from the settlement date to the next coupon date
        ce.RegisterAddIn("COUPNCD", 3, 4, Coupon(static (ctx, _, period) => ctx.DateSystem.FromSecuritySerial(period.Next)), FunctionFlags.Scalar); // Returns the next coupon date after the settlement date
        ce.RegisterAddIn("COUPNUM", 3, 4, Coupon(CouponCount), FunctionFlags.Scalar); // Returns the number of coupons payable between the settlement date and maturity date
        ce.RegisterAddIn("COUPPCD", 3, 4, Coupon(static (ctx, _, period) => ctx.DateSystem.FromSecuritySerial(period.Previous)), FunctionFlags.Scalar); // Returns the previous coupon date before the settlement date
        ce.RegisterAddIn("DURATION", 5, 6, Duration, FunctionFlags.Scalar); // Returns the annual duration of a security with periodic interest payments
        ce.RegisterAddIn("MDURATION", 5, 6, ModifiedDuration, FunctionFlags.Scalar); // Returns the Macauley modified duration for a security with an assumed par value of $100
        ce.RegisterAddIn("PRICE", 6, 7, Price, FunctionFlags.Scalar); // Returns the price per $100 face value of a security that pays periodic interest
        ce.RegisterAddIn("YIELD", 6, 7, Yield, FunctionFlags.Scalar); // Returns the yield on a security that pays periodic interest
    }

    /// <summary>Excel's <c>basis</c> argument: how days in a month and in a year are counted.</summary>
    internal enum DayCountBasis
    {
        Us30360 = 0,
        ActualActual = 1,
        Actual360 = 2,
        Actual365 = 3,
        European30360 = 4,
    }

    /// <summary>
    /// The four arguments every function here shares, truncated and validated. Dates are serial
    /// dates with settlement before maturity, and the frequency is 1, 2 or 4 coupons a year.
    /// </summary>
    internal readonly record struct BondTerms(int Settlement, int Maturity, int Frequency, DayCountBasis Basis)
    {
        public int MonthsPerCoupon => 12 / Frequency;

        /// <summary>False is Excel's <c>#NUM!</c>.</summary>
        public static bool TryCreate(CalcContext ctx, double settlement, double maturity, double frequency, DayCountBasis basis, out BondTerms terms)
        {
            if (!AreDates(ctx, settlement, maturity) || !IsFrequency(frequency))
            {
                terms = default;
                return false;
            }

            terms = new BondTerms((int)settlement, (int)maturity, (int)frequency, basis);
            return true;
        }

        public static bool AreDates(CalcContext ctx, double settlement, double maturity)
            => settlement >= 0 && maturity < ctx.DateSystemUpperLimit && Math.Truncate(settlement) < Math.Truncate(maturity);

        public static bool IsFrequency(double frequency) => Math.Truncate(frequency) is 1 or 2 or 4;
    }

    /// <summary>A number from an argument. Excel does not take a logical value for a bond argument.</summary>
    internal static bool TryGetNumber(CalcContext ctx, in AnyValue value, out double number, out XLError error)
    {
        number = 0;
        if (!value.TryReduceToScalar(ctx, out var scalar, out error))
            return false;

        if (scalar.IsLogical)
        {
            error = XLError.IncompatibleValue;
            return false;
        }

        return scalar.ToNumber(ctx).TryPickT0(out number, out error);
    }

    /// <summary>
    /// The number of a required argument. Excel answers <c>#N/A</c> for one left empty, as in
    /// <c>ACCRINT(i,f,s,,p,2)</c>, where an optional argument left empty takes its default.
    /// </summary>
    internal static bool TryGetRequiredNumber(CalcContext ctx, Span<AnyValue> args, int index, out double number, out XLError error)
    {
        if (args.IsOmitted(index))
        {
            number = 0;
            error = XLError.NoValueAvailable;
            return false;
        }

        return TryGetNumber(ctx, args[index], out number, out error);
    }

    /// <summary>The basis at <paramref name="index"/>, or US 30/360 when the argument is left out.</summary>
    internal static bool TryGetBasis(CalcContext ctx, Span<AnyValue> args, int index, out DayCountBasis basis, out XLError error)
    {
        basis = DayCountBasis.Us30360;
        error = default;
        if (args.Length <= index)
            return true;

        if (!TryGetNumber(ctx, args[index], out var number, out error))
            return false;

        // Not truncated first: Excel answers #NUM! for a basis of -0.5.
        if (number is < 0 or >= 5)
        {
            error = XLError.NumberInvalid;
            return false;
        }

        basis = (DayCountBasis)(int)number;
        return true;
    }

    /// <summary>
    /// The numbers of the first <paramref name="numbers"/>.Length arguments, of which the first
    /// <paramref name="dateCount"/> are dates. Excel reads them from left to right and stops at the
    /// first that is not a number or is a date outside the date system, so
    /// <c>PRICE(-1,NA(),r,y,100,2)</c> is <c>#NUM!</c>. A date is read by <see cref="TryReadDate"/>.
    /// </summary>
    internal static bool TryGetNumbers(CalcContext ctx, Span<AnyValue> args, int dateCount, Span<double> numbers, out XLError error)
    {
        error = default;
        for (var i = 0; i < numbers.Length; i++)
        {
            if (!TryGetNumber(ctx, args[i], out numbers[i], out error))
                return false;

            if (i < dateCount && !TryReadDate(ctx, ref numbers[i]))
            {
                error = XLError.NumberInvalid;
                return false;
            }
        }

        return true;
    }

    /// <summary>
    /// Turns the serial of an argument into the one a function of securities counts with
    /// (<see cref="DateSystem.ToSecuritySerial"/>). False is <c>#NUM!</c>: a serial below 0 or past 9999.
    /// </summary>
    internal static bool TryReadDate(CalcContext ctx, ref double date)
    {
        if (date < 0)
            return false;

        date = ctx.DateSystem.ToSecuritySerial(date);
        return date < ctx.DateSystemUpperLimit;
    }

    /// <summary>
    /// The coupon period that contains settlement: the coupon date on or before settlement, the
    /// coupon date after it, and the number of coupons from settlement to maturity. Excel reports a
    /// previous coupon date before the date system as serial 0.
    /// </summary>
    internal readonly record struct CouponPeriod(int Previous, int Next, int CouponsRemaining, bool StartsInDateSystem)
    {
        /// <summary>
        /// Coupon dates step back from maturity by whole coupon periods. Each one is computed from
        /// maturity itself, so a day clamped in a short month does not shorten the later dates. When
        /// maturity is the last day of its month, every coupon date is the last day of its month.
        /// </summary>
        public static CouponPeriod Containing(CalcContext ctx, BondTerms terms)
        {
            var settlement = DateParts.From(ctx, terms.Settlement);
            var maturity = DateParts.From(ctx, terms.Maturity);
            var atMonthEnd = maturity.IsLastDayOfMonth();

            var monthsToMaturity = 12 * (maturity.Year - settlement.Year) + maturity.Month - settlement.Month;
            var remaining = Math.Max(1, monthsToMaturity / terms.MonthsPerCoupon);
            while (IsAfter(CouponDate(remaining), settlement))
                remaining++;

            while (!IsAfter(CouponDate(remaining - 1), settlement))
                remaining--;

            var previous = CouponDate(remaining).ToSerial(ctx);
            var next = CouponDate(remaining - 1).ToSerial(ctx);
            var beforeJanuary1900 = ctx.DateSystem.BeforeJanuary1900;
            return new CouponPeriod(Math.Max(beforeJanuary1900, previous), next, remaining, previous > beforeJanuary1900);

            DateParts CouponDate(int couponsBeforeMaturity)
            {
                // Not through EndOfMonth, which has no 1900-02-29 to return for a maturity on serial 60.
                if (couponsBeforeMaturity == 0)
                    return maturity;

                var date = maturity.AddMonths(-couponsBeforeMaturity * terms.MonthsPerCoupon);
                return atMonthEnd ? date.EndOfMonth() : date;
            }
        }
    }

    internal static bool IsAfter(DateParts date, DateParts other)
        => (date.Year, date.Month, date.Day).CompareTo((other.Year, other.Month, other.Day)) > 0;

    /// <summary>
    /// The coupon functions check their arguments in order and stop at the first one that fails, so
    /// a settlement after maturity is <c>#NUM!</c> even when the frequency or the basis is text.
    /// </summary>
    private static CalcEngineFunction Coupon(Func<CalcContext, BondTerms, CouponPeriod, ScalarValue> function)
    {
        return (ctx, args) =>
        {
            Span<double> dates = stackalloc double[SettlementAndMaturity];
            if (!TryGetNumbers(ctx, args, SettlementAndMaturity, dates, out var error))
                return error;

            if (!BondTerms.AreDates(ctx, dates[0], dates[1]))
                return XLError.NumberInvalid;

            if (!TryGetNumber(ctx, args[2], out var frequency, out error))
                return error;

            if (!BondTerms.IsFrequency(frequency))
                return XLError.NumberInvalid;

            if (!TryGetBasis(ctx, args, 3, out var basis, out error))
                return error;

            if (!BondTerms.TryCreate(ctx, dates[0], dates[1], frequency, basis, out var terms))
                return XLError.NumberInvalid;

            return function(ctx, terms, CouponPeriod.Containing(ctx, terms)).ToAnyValue();
        };
    }

    private static ScalarValue CouponCount(CalcContext ctx, BondTerms terms, CouponPeriod period)
    {
        if (period.Previous < ctx.DateSystem.FirstDay)
            return XLError.NumberInvalid;

        return period.CouponsRemaining;
    }

    /// <summary>COUPDAYBS: days from the previous coupon date to settlement.</summary>
    private static int DaysFromPreviousCoupon(CalcContext ctx, BondTerms terms, CouponPeriod period)
    {
        return terms.Basis switch
        {
            DayCountBasis.Us30360 => DateAndTime.UsDays360(DateParts.From(ctx, period.Previous), DateParts.From(ctx, terms.Settlement)),
            DayCountBasis.European30360 => DateAndTime.Days360(ctx, period.Previous, terms.Settlement, true),
            _ => terms.Settlement - period.Previous,
        };
    }

    /// <summary>COUPDAYSNC: days from settlement to the next coupon date.</summary>
    private static ScalarValue DaysToNextCoupon(CalcContext ctx, BondTerms terms, CouponPeriod period)
    {
        return terms.Basis switch
        {
            DayCountBasis.Us30360 => UsDaysInPeriod(ctx, period) - DateAndTime.UsDays360(DateParts.From(ctx, period.Previous), DateParts.From(ctx, terms.Settlement)),
            DayCountBasis.European30360 => DateAndTime.Days360(ctx, terms.Settlement, period.Next, true),
            _ => period.Next - terms.Settlement,
        };
    }

    /// <summary>
    /// US 30/360 days in the whole coupon period. Here a next coupon date on the 31st or on the last
    /// day of February is always the 30th, whatever the previous coupon date. It is 360 / frequency
    /// except around February: 28 February to 28 February of a leap year is 362 days, because only
    /// the second date is the end of its month.
    /// </summary>
    private static int UsDaysInPeriod(CalcContext ctx, CouponPeriod period)
        => UsDaysInPeriod(DateParts.From(ctx, period.Previous), DateParts.From(ctx, period.Next));

    internal static int UsDaysInPeriod(DateParts previous, DateParts next)
    {
        if (next.Day == 31 || next.IsLastDayOfFebruary())
            next = next with { Day = 30 };

        return DateAndTime.UsDays360(previous, next);
    }

    /// <summary>COUPDAYS: days in the coupon period that contains settlement.</summary>
    private static double DaysInCouponPeriod(CalcContext ctx, BondTerms terms)
    {
        return terms.Basis switch
        {
            DayCountBasis.ActualActual => ActualDaysInPeriod(ctx, terms),
            DayCountBasis.Actual365 => 365.0 / terms.Frequency,
            _ => 360.0 / terms.Frequency,
        };
    }

    /// <summary>
    /// COUPDAYS for basis 1. Excel does not count the days between COUPPCD and COUPNCD here. It
    /// finds the period with two walks back from maturity, and both forget the maturity day:
    /// <list type="number">
    ///   <item>Step back one coupon period at a time while the earlier date is after settlement. Each
    ///   step starts from the date before it, so a day clamped in a short month stays clamped: from
    ///   31 August, the dates are 28 February, 28 August, 28 February.</item>
    ///   <item>From the date found, step back until a date is on or before settlement. A step from
    ///   the last day of a month goes to the last day of the month, so 30 April steps to 31 January,
    ///   whatever the maturity day was.</item>
    /// </list>
    /// The answer is the days between the last two dates. For a maturity on the 28th or later it
    /// can differ from COUPNCD - COUPPCD by up to three days, and it can change inside one coupon
    /// period. Measured against Excel 16.0.20527 for every settlement day over several years.
    /// </summary>
    private static int ActualDaysInPeriod(CalcContext ctx, BondTerms terms)
    {
        var settlement = DateParts.From(ctx, terms.Settlement);
        var months = -terms.MonthsPerCoupon;

        var next = DateParts.From(ctx, terms.Maturity);
        for (var earlier = next.AddMonths(months); IsAfter(earlier, settlement); earlier = next.AddMonths(months))
            next = earlier;

        var previous = StepBack(next);
        while (IsAfter(previous, settlement))
        {
            next = previous;
            previous = StepBack(next);
        }

        var days = next.Serial1900 - previous.Serial1900;

        // Serial dates count a 29 February 1900. Excel counts a period that starts before 1900 on the
        // real calendar, which has no such day.
        const int nonExistentLeapDay = 60;
        if (previous.Year < 1900 && next.Serial1900 > nonExistentLeapDay)
            days--;

        return days;

        DateParts StepBack(DateParts date)
        {
            var earlier = date.AddMonths(months);
            return date.IsLastDayOfMonth() ? earlier.EndOfMonth() : earlier;
        }
    }

    /// <summary>
    /// Where settlement falls in the coupon schedule, as the pricing formulas need it: the coupons
    /// still to be paid, and how much of the current coupon period has passed. The formulas take
    /// the days to the next coupon as the days in the period minus the days passed, not as
    /// COUPDAYSNC, so with basis 2 or 3 the time to the next coupon can be negative.
    /// </summary>
    internal readonly record struct CouponTiming(int Frequency, int Coupons, double DaysPassed, double DaysInPeriod)
    {
        public double Passed => DaysPassed / DaysInPeriod;

        public double ToNextCoupon => (DaysInPeriod - DaysPassed) / DaysInPeriod;

        /// <summary>
        /// Excel has no answer when the discount factor of the redemption is too large for a number,
        /// even though the price would still be finite. With 25 half-yearly coupons to come, that is
        /// a yield above 6.7E12.
        /// </summary>
        public bool RedemptionDiscountOverflows(double yld)
            => double.IsInfinity(Math.Pow(1 + yld / Frequency, Coupons - 1 + ToNextCoupon));

        /// <summary>
        /// With basis 1 the period is the days from COUPPCD to COUPNCD. That is not always the
        /// COUPDAYS answer: see <see cref="ActualDaysInPeriod"/>.
        /// </summary>
        public static CouponTiming From(CalcContext ctx, BondTerms terms, CouponPeriod period)
        {
            var daysInPeriod = terms.Basis == DayCountBasis.ActualActual ? period.Next - period.Previous : DaysInCouponPeriod(ctx, terms);
            return new CouponTiming(terms.Frequency, period.CouponsRemaining, DaysFromPreviousCoupon(ctx, terms, period), daysInPeriod);
        }
    }

    /// <summary>
    /// The coupon period for arguments that are already numbers. False is Excel's <c>#NUM!</c>,
    /// which the pricing functions also answer for a previous coupon date before the date system.
    /// </summary>
    private static bool TryGetPeriod(CalcContext ctx, double settlement, double maturity, double frequency, DayCountBasis basis,
        out BondTerms terms, out CouponPeriod period)
    {
        period = default;
        if (!BondTerms.TryCreate(ctx, settlement, maturity, frequency, basis, out terms))
            return false;

        period = CouponPeriod.Containing(ctx, terms);
        return period.StartsInDateSystem;
    }

    /// <summary>
    /// PRICE(settlement, maturity, rate, yld, redemption, frequency, [basis]). Excel reads the basis
    /// first, then the other arguments from left to right, checking each date as it reads it. It
    /// checks the other ranges and the order of the dates after every argument is read.
    /// </summary>
    private static AnyValue Price(CalcContext ctx, Span<AnyValue> args)
    {
        if (!TryGetBasis(ctx, args, 6, out var basis, out var error))
            return error;

        Span<double> numbers = stackalloc double[6];
        if (!TryGetNumbers(ctx, args, SettlementAndMaturity, numbers, out error))
            return error;

        var (rate, yld, redemption) = (numbers[2], numbers[3], numbers[4]);
        if (rate < 0 || yld < 0 || redemption <= 0)
            return XLError.NumberInvalid;

        if (!TryGetPeriod(ctx, numbers[0], numbers[1], numbers[5], basis, out var terms, out var period))
            return XLError.NumberInvalid;

        var timing = CouponTiming.From(ctx, terms, period);
        if (timing.Coupons > 1 && timing.RedemptionDiscountOverflows(yld))
            return XLError.NumberInvalid;

        return FiniteOrNumberError(PriceAt(timing, rate, yld, redemption));
    }

    /// <summary>
    /// Price per 100 of face value: the redemption and the coupons discounted at the yield, less
    /// the interest accrued since the previous coupon. With one coupon left, Excel discounts with
    /// simple interest over the part of the period that remains.
    /// </summary>
    private static double PriceAt(CouponTiming timing, double rate, double yld, double redemption)
    {
        var coupon = 100 * rate / timing.Frequency;
        var accrued = coupon * timing.Passed;
        if (timing.Coupons == 1)
            return (redemption + coupon) / (1 + yld / timing.Frequency * timing.ToNextCoupon) - accrued;

        return DiscountedPayments(timing, coupon, yld, redemption).Value - accrued;
    }

    /// <summary>
    /// The present value of the redemption and the remaining coupons, and its slope against the
    /// yield. Payment <c>k</c> is discounted over <c>k + ToNextCoupon</c> coupon periods.
    /// </summary>
    private static (double Value, double Slope) DiscountedPayments(CouponTiming timing, double coupon, double yld, double redemption)
    {
        var discount = 1 + yld / timing.Frequency;
        var value = 0.0;
        var slope = 0.0;
        for (var k = 0; k < timing.Coupons; k++)
            Add(coupon, k + timing.ToNextCoupon);

        Add(redemption, timing.Coupons - 1 + timing.ToNextCoupon);
        return (value, slope);

        void Add(double payment, double periods)
        {
            var presentValue = payment / Math.Pow(discount, periods);
            value += presentValue;
            slope -= periods * presentValue / (discount * timing.Frequency);
        }
    }

    /// <summary>
    /// YIELD(settlement, maturity, rate, pr, redemption, frequency, [basis]). The arguments are
    /// checked in the same order as for PRICE.
    /// </summary>
    private static AnyValue Yield(CalcContext ctx, Span<AnyValue> args)
    {
        if (!TryGetBasis(ctx, args, 6, out var basis, out var error))
            return error;

        Span<double> numbers = stackalloc double[6];
        if (!TryGetNumbers(ctx, args, SettlementAndMaturity, numbers, out error))
            return error;

        var (rate, price, redemption) = (numbers[2], numbers[3], numbers[4]);
        if (rate < 0 || price <= 0 || redemption <= 0)
            return XLError.NumberInvalid;

        if (!TryGetPeriod(ctx, numbers[0], numbers[1], numbers[5], basis, out var terms, out var period))
            return XLError.NumberInvalid;

        if (period.CouponsRemaining == 1)
            return FiniteOrNumberError(YieldOfLastCoupon(ctx, terms, period, rate, price, redemption));

        return TrySolveYield(CouponTiming.From(ctx, terms, period), rate, price, redemption, out var yld) ? yld : XLError.NumberInvalid;
    }

    /// <summary>
    /// The yield with one coupon left: the simple interest earned from settlement to maturity, as a
    /// yearly rate. Excel does not count the days here as PRICE does. The days to maturity are
    /// counted from settlement, not taken as the period minus the days passed, and with basis 2 or
    /// 3 the period is its actual length, not 360 or 365 days over the frequency. So YIELD of a
    /// PRICE can differ from the yield that PRICE was given. Excel answers 0 when the count of days
    /// to maturity is 0, as for 30 to 31 December with a 30/360 basis.
    /// </summary>
    private static double YieldOfLastCoupon(CalcContext ctx, BondTerms terms, CouponPeriod period, double rate, double price, double redemption)
    {
        double daysPassed = DaysFromPreviousCoupon(ctx, terms, period);
        var (daysInPeriod, daysToMaturity) = terms.Basis switch
        {
            DayCountBasis.Us30360 => (360.0 / terms.Frequency, DateAndTime.UsDays360(DateParts.From(ctx, terms.Settlement), DateParts.From(ctx, terms.Maturity))),
            DayCountBasis.European30360 => (360.0 / terms.Frequency, DateAndTime.Days360(ctx, terms.Settlement, terms.Maturity, true)),
            _ => (period.Next - period.Previous, terms.Maturity - terms.Settlement),
        };
        if (daysToMaturity == 0)
            return 0;

        var coupon = rate / terms.Frequency;
        var cost = price / 100 + daysPassed / daysInPeriod * coupon;
        return (redemption / 100 + coupon - cost) / cost * terms.Frequency * daysInPeriod / daysToMaturity;
    }

    /// <summary>
    /// The yield at which <see cref="PriceAt"/> gives <paramref name="price"/>. The price has no
    /// value at or below a yield of <c>-frequency</c>, where the discount factor is zero.
    /// </summary>
    private static bool TrySolveYield(CouponTiming timing, double rate, double price, double redemption, out double yld)
    {
        var coupon = 100 * rate / timing.Frequency;
        var target = price + coupon * timing.Passed;
        return TrySolveYield(Excess, rate, -timing.Frequency, out yld);

        (double Value, double Derivative) Excess(double candidate)
        {
            var (value, slope) = DiscountedPayments(timing, coupon, candidate, redemption);
            return (value - target, slope);
        }
    }

    /// <summary>
    /// The yield above <paramref name="floor"/> at which <paramref name="excess"/>, the discounted
    /// payments less what the buyer pays, is zero. The excess falls as the yield rises. Newton's
    /// method from <paramref name="guess"/>, the coupon rate, finds a root near par in a few steps.
    /// A root far from it, such as a negative yield for a price far above par, is bracketed and
    /// bisected.
    /// </summary>
    internal static bool TrySolveYield(Func<double, (double Value, double Derivative)> excess, double guess, double floor, out double yld)
    {
        if (Financial.TryNewtonRoot(excess, guess, out yld, floor) && yld > floor)
            return true;

        // A yield at or below the floor has no price, so a value that is not a number counts as too low.
        var low = floor;
        var high = 1.0;
        while (!(excess(high).Value <= 0))
        {
            high *= 2;
            if (double.IsInfinity(high))
                return false;
        }

        while (true)
        {
            yld = low + (high - low) / 2;
            if (yld <= low || yld >= high)
                return true;

            if (excess(yld).Value <= 0)
                high = yld;
            else
                low = yld;
        }
    }

    private static AnyValue Duration(CalcContext ctx, Span<AnyValue> args) => DurationOf(ctx, args, modified: false);

    private static AnyValue ModifiedDuration(CalcContext ctx, Span<AnyValue> args) => DurationOf(ctx, args, modified: true);

    /// <summary>
    /// DURATION and MDURATION(settlement, maturity, coupon, yld, frequency, [basis]). Unlike PRICE,
    /// Excel reads the basis last, after it has checked the frequency. It checks the coupon, the
    /// yield and the order of the dates after the basis, so <c>DURATION(s,m,-1,y,2,NA())</c> is
    /// <c>#N/A</c>.
    /// </summary>
    private static AnyValue DurationOf(CalcContext ctx, Span<AnyValue> args, bool modified)
    {
        Span<double> numbers = stackalloc double[5];
        if (!TryGetNumbers(ctx, args, SettlementAndMaturity, numbers, out var error))
            return error;

        var (settlement, maturity, coupon, yld, frequency) = (numbers[0], numbers[1], numbers[2], numbers[3], numbers[4]);
        if (!BondTerms.IsFrequency(frequency))
            return XLError.NumberInvalid;

        if (!TryGetBasis(ctx, args, 5, out var basis, out error))
            return error;

        if (coupon < 0 || yld < 0 || !TryGetPeriod(ctx, settlement, maturity, frequency, basis, out var terms, out var period))
            return XLError.NumberInvalid;

        var timing = CouponTiming.From(ctx, terms, period);
        if (timing.RedemptionDiscountOverflows(yld))
            return XLError.NumberInvalid;

        var duration = MacaulayDuration(timing, coupon, yld);
        return FiniteOrNumberError(modified ? duration / (1 + yld / timing.Frequency) : duration);
    }

    /// <summary>
    /// Macaulay duration in years, for 100 of face value redeemed at 100: the time to each payment,
    /// weighted by the payment's present value.
    /// </summary>
    private static double MacaulayDuration(CouponTiming timing, double couponRate, double yld)
    {
        var discount = 1 + yld / timing.Frequency;
        var coupon = 100 * couponRate / timing.Frequency;
        var weighted = 0.0;
        var total = 0.0;
        for (var k = 0; k < timing.Coupons; k++)
            Add(coupon, k + timing.ToNextCoupon);

        Add(100, timing.Coupons - 1 + timing.ToNextCoupon);
        return weighted / total / timing.Frequency;

        void Add(double payment, double periods)
        {
            var presentValue = payment / Math.Pow(discount, periods);
            weighted += periods * presentValue;
            total += presentValue;
        }
    }

    /// <summary>
    /// ACCRINT(issue, first_interest, settlement, rate, par, frequency, [basis], [calc_method]).
    /// Excel reads calc_method first, then the other arguments in order. It checks each date and the
    /// frequency as it reads them, and the order of the dates, the rate and the par last, so
    /// <c>ACCRINT(-1,f,s,"x",p,2)</c> is <c>#NUM!</c> and <c>ACCRINT(i,f,s,r,-1,2,"x")</c> is <c>#VALUE!</c>.
    /// </summary>
    private static AnyValue AccruedInterest(CalcContext ctx, Span<AnyValue> args)
    {
        if (!TryGetCalcMethod(ctx, args, out var fromIssue, out var error))
            return error;

        Span<int> dates = stackalloc int[3];
        if (!TryGetDates(ctx, args, dates, out error))
            return error;

        if (!TryGetRequiredNumber(ctx, args, 3, out var rate, out error))
            return error;

        // An empty par, as in ACCRINT(i,f,s,r,,2), is 1000, as for ACCRINTM.
        var par = 1000.0;
        if (!args.IsOmitted(4) && !TryGetNumber(ctx, args[4], out par, out error))
            return error;

        if (!TryGetRequiredNumber(ctx, args, 5, out var frequency, out error))
            return error;

        if (!BondTerms.IsFrequency(frequency))
            return XLError.NumberInvalid;

        if (!TryGetBasis(ctx, args, 6, out var basis, out error))
            return error;

        var (issue, firstInterest, settlement) = (dates[0], dates[1], dates[2]);
        if (settlement <= issue || rate <= 0 || par <= 0)
            return XLError.NumberInvalid;

        var coupons = (int)frequency;
        var schedule = new QuasiCoupons(DateParts.From(ctx, firstInterest), firstInterest, coupons, basis);
        if (!schedule.TryCountAccruedPeriods(ctx, issue, settlement, fromIssue, out var periods))
            return XLError.NumberInvalid;

        return ZeroIfOverflow(par * rate / coupons * periods);
    }

    /// <summary>The first <c>dates.Length</c> arguments, each a date in the date system.</summary>
    private static bool TryGetDates(CalcContext ctx, Span<AnyValue> args, Span<int> dates, out XLError error)
    {
        for (var i = 0; i < dates.Length; i++)
        {
            if (!TryGetRequiredNumber(ctx, args, i, out var date, out error))
                return false;

            if (!TryReadDate(ctx, ref date))
            {
                error = XLError.NumberInvalid;
                return false;
            }

            dates[i] = (int)date;
        }

        error = default;
        return true;
    }

    /// <summary>
    /// In ACCRINT, AMORDEGRC and AMORLINC a product that overflows is 0 in Excel, not <c>#NUM!</c>:
    /// <c>ACCRINT(i,f,s,1E+200,1E+200,2)</c> is 0.
    /// </summary>
    internal static double ZeroIfOverflow(double value) => double.IsFinite(value) ? value : 0;

    /// <summary>
    /// calc_method, TRUE when it is left out or left empty. A number is read as a logical value, but
    /// text is <c>#VALUE!</c>, even "TRUE", and an empty cell is FALSE.
    /// </summary>
    private static bool TryGetCalcMethod(CalcContext ctx, Span<AnyValue> args, out bool fromIssue, out XLError error)
    {
        fromIssue = true;
        error = default;
        if (args.IsOmitted(7))
            return true;

        if (!args[7].TryReduceToScalar(ctx, out var scalar, out error))
            return false;

        if (scalar.TryPickError(out error))
            return false;

        if (scalar.IsText)
        {
            error = XLError.IncompatibleValue;
            return false;
        }

        fromIssue = scalar.TryPickLogical(out var logical) ? logical : scalar.TryPickNumber(out var number) && number is not 0;
        return true;
    }

    /// <summary>
    /// The quasi-coupon dates of ACCRINT: first_interest and the dates whole coupon periods before and
    /// after it. Each date is one period from the date next to it, not from first_interest, so a day
    /// clamped in a short month stays clamped: three months before 30 May is 28 February, and six
    /// months before it is 28 November. When first_interest is the last day of its month, every date is.
    /// </summary>
    private readonly record struct QuasiCoupons(DateParts First, int FirstSerial, int Frequency, DayCountBasis Basis)
    {
        /// <summary>
        /// The coupon periods accrued from issue to settlement, as Excel counts them. It measures
        /// settlement from a quasi-coupon date: the last one before settlement when calc_method is
        /// TRUE and settlement is after first_interest, and the one before first_interest otherwise.
        /// That part is divided by the length of the period that ends on first_interest, whichever
        /// period settlement is in, and it is negative when settlement is before that date. Each
        /// earlier period back to issue adds 1, or 0 when calc_method is FALSE, and the period that
        /// holds issue adds the part of it after issue. False is <c>#NUM!</c>: issue or first_interest
        /// is 0 in the 1900 date system, or the date settlement is measured from falls before the first day of the date
        /// system. Excel 16.0.20625 counts 0 periods when a period it steps back through to reach
        /// issue starts before that day, and with basis 1 it takes a date before first_interest
        /// that is before serial 0 as serial 0. Excel 16.0.20527 gave <c>#NUM!</c> for both (#1457).
        /// </summary>
        public bool TryCountAccruedPeriods(CalcContext ctx, int issue, int settlement, bool fromIssue, out double periods)
        {
            var issueDate = DateParts.From(ctx, issue);
            var settlementDate = DateParts.From(ctx, settlement);
            var beforeFirst = Step(First, -1);

            var start = fromIssue && settlement > FirstSerial ? LastBefore(settlementDate) : beforeFirst;

            periods = 0;
            var firstDay = ctx.DateSystem.FirstDay;
            if (issue <= 0 || FirstSerial <= 0 || Serial(start) < firstDay)
                return false;

            var accrualStart = Serial(start) < issue ? issueDate : start;
            periods = Days(accrualStart, settlementDate) / LengthBefore(beforeFirst);

            var periodStart = start;
            while (Serial(periodStart) > issue)
            {
                var periodEnd = periodStart;
                periodStart = Step(periodEnd, -1);
                if (Serial(periodStart) < firstDay)
                {
                    periods = 0;
                    return true;
                }

                if (Serial(periodStart) >= issue)
                    periods += fromIssue ? 1 : 0;
                else
                    periods += Days(issueDate, periodEnd) / Length(periodStart, periodEnd);
            }

            return true;
        }

        /// <summary>The last quasi-coupon date before a settlement that is after first_interest.</summary>
        private DateParts LastBefore(DateParts settlement)
        {
            var last = First;
            for (var next = Step(First, 1); IsAfter(settlement, next); next = Step(next, 1))
                last = next;

            return last;
        }

        /// <summary>
        /// Excel takes 28 February 1900 as the last day of its month here, so ACCRINT(i,59,s,r,p,4)
        /// has its coupons on 31 May, 31 August and so on. It does not take serial 60, the
        /// 29 February 1900 that the calendar lacks, as one: ACCRINT(i,60,s,r,p,4) has its coupons on
        /// 29 May, 29 August and 29 November, then on 28 February 1901 and the 28th from there on.
        /// A step back from 29 May 1900 is 28 February, serial 59, not first_interest.
        /// </summary>
        private DateParts Step(DateParts date, int coupons)
        {
            var stepped = date.AddMonths(coupons * 12 / Frequency);
            return First == First.EndOfMonth() ? stepped.EndOfMonth() : stepped;
        }

        /// <summary>The distance to first_interest is the same in both date systems.</summary>
        private int Serial(DateParts date) => FirstSerial - (First.Serial1900 - date.Serial1900);

        private double Days(DateParts start, DateParts end) => Basis switch
        {
            DayCountBasis.Us30360 => DateAndTime.UsDays360(start, end),
            DayCountBasis.European30360 => Days360(start, end, EuropeanDay),
            _ => end.Serial1900 - start.Serial1900,
        };

        /// <summary>The length of the quasi-coupon period that ends on first_interest.</summary>
        private double LengthBefore(DateParts beforeFirst) => Basis switch
        {
            DayCountBasis.ActualActual => FirstSerial - Math.Max(Serial(beforeFirst), 0),
            DayCountBasis.Actual365 => 365.0 / Frequency,
            _ => 360.0 / Frequency,
        };

        /// <summary>
        /// The length of a quasi-coupon period before first_interest. With basis 0 and 2 the 31st and
        /// the last day of February count as the 30th at both ends, so 28 November to 28 February is
        /// 92 days.
        /// </summary>
        private double Length(DateParts start, DateParts end) => Basis switch
        {
            DayCountBasis.ActualActual => end.Serial1900 - start.Serial1900,
            DayCountBasis.Actual365 => 365.0 / Frequency,
            DayCountBasis.European30360 => Days360(start, end, EuropeanDay),
            _ => Days360(start, end, UsPeriodDay),
        };

        private static int EuropeanDay(DateParts date) => Math.Min(date.Day, 30);

        private static int UsPeriodDay(DateParts date) => date.Day == 31 || date.IsLastDayOfFebruary() ? 30 : date.Day;

        private static int Days360(DateParts start, DateParts end, Func<DateParts, int> day)
            => 360 * (end.Year - start.Year) + 30 * (end.Month - start.Month) + day(end) - day(start);
    }

    internal static AnyValue FiniteOrNumberError(double value) => double.IsFinite(value) ? value : XLError.NumberInvalid;
}
