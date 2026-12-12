using System;
using DateParts = XLibur.Excel.CalcEngine.Functions.DateAndTime.DateParts;

namespace XLibur.Excel.CalcEngine.Functions;

/// <summary>
/// The functions for a bond that pays a regular coupon. All of them take a settlement date, a
/// maturity date, a coupon frequency and a day-count basis, and share one coupon schedule.
/// </summary>
internal static class Bonds
{
    public static void Register(FunctionRegistry ce)
    {
        ce.RegisterFunction("COUPDAYBS", 3, 4, Coupon(DaysFromPreviousCoupon), FunctionFlags.Scalar); // Returns the number of days from the beginning of the coupon period to the settlement date
        ce.RegisterFunction("COUPDAYS", 3, 4, Coupon(DaysInCouponPeriod), FunctionFlags.Scalar); // Returns the number of days in the coupon period that contains the settlement date
        ce.RegisterFunction("COUPDAYSNC", 3, 4, Coupon(DaysToNextCoupon), FunctionFlags.Scalar); // Returns the number of days from the settlement date to the next coupon date
        ce.RegisterFunction("COUPNCD", 3, 4, Coupon(static (_, _, period) => period.Next), FunctionFlags.Scalar); // Returns the next coupon date after the settlement date
        ce.RegisterFunction("COUPNUM", 3, 4, Coupon(CouponCount), FunctionFlags.Scalar); // Returns the number of coupons payable between the settlement date and maturity date
        ce.RegisterFunction("COUPPCD", 3, 4, Coupon(static (_, _, period) => period.Previous), FunctionFlags.Scalar); // Returns the previous coupon date before the settlement date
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
    /// The four arguments every coupon function shares, truncated and validated. Dates are serial
    /// dates with settlement before maturity, and the frequency is 1, 2 or 4 coupons a year.
    /// </summary>
    internal readonly record struct BondTerms(int Settlement, int Maturity, int Frequency, DayCountBasis Basis)
    {
        public int MonthsPerCoupon => 12 / Frequency;

        /// <summary>
        /// Excel checks the arguments in order and stops at the first one that fails, so a
        /// settlement after maturity is <c>#NUM!</c> even when the basis is text or an error.
        /// </summary>
        public static bool TryCreate(CalcContext ctx, in AnyValue settlement, in AnyValue maturity, in AnyValue frequency, in AnyValue basis,
            out BondTerms terms, out XLError error)
        {
            terms = default;
            if (!TryGetDate(ctx, settlement, out var settlementDate, out error) ||
                !TryGetDate(ctx, maturity, out var maturityDate, out error))
                return false;

            error = XLError.NumberInvalid;
            if (settlementDate >= maturityDate)
                return false;

            if (!TryGetNumber(ctx, frequency, out var frequencyNumber, out error))
                return false;

            error = XLError.NumberInvalid;
            if (Math.Truncate(frequencyNumber) is not (1 or 2 or 4))
                return false;

            if (!TryGetNumber(ctx, basis, out var basisNumber, out error))
                return false;

            error = XLError.NumberInvalid;
            if (basisNumber is < 0 or >= 5)
                return false;

            terms = new BondTerms(settlementDate, maturityDate, (int)frequencyNumber, (DayCountBasis)(int)basisNumber);
            return true;
        }

        private static bool TryGetDate(CalcContext ctx, in AnyValue value, out int serialDate, out XLError error)
        {
            serialDate = 0;
            if (!TryGetNumber(ctx, value, out var number, out error))
                return false;

            if (number < 0 || number >= ctx.DateSystemUpperLimit)
            {
                error = XLError.NumberInvalid;
                return false;
            }

            serialDate = (int)number;
            return true;
        }

        private static bool TryGetNumber(CalcContext ctx, in AnyValue value, out double number, out XLError error)
        {
            number = 0;
            if (!value.TryReduceToScalar(ctx, out var scalar, out error))
                return false;

            if (scalar.IsLogical)
            {
                error = XLError.IncompatibleValue;
                return false;
            }

            return scalar.ToNumber(ctx.Culture).TryPickT0(out number, out error);
        }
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

            // DateParts numbers days in the 1900 date system. The distance to maturity is the same in
            // both date systems.
            var previous = terms.Maturity - (maturity.SerialDate - CouponDate(remaining).SerialDate);
            var next = terms.Maturity - (maturity.SerialDate - CouponDate(remaining - 1).SerialDate);
            return new CouponPeriod(Math.Max(0, previous), next, remaining, previous > 0);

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

    private static bool IsAfter(DateParts date, DateParts other)
        => (date.Year, date.Month, date.Day).CompareTo((other.Year, other.Month, other.Day)) > 0;

    private static CalcEngineFunction Coupon(Func<CalcContext, BondTerms, CouponPeriod, ScalarValue> function)
    {
        return (ctx, args) =>
        {
            if (!BondTerms.TryCreate(ctx, args[0], args[1], args[2], args.Length > 3 ? args[3] : 0, out var terms, out var error))
                return error;

            return function(ctx, terms, CouponPeriod.Containing(ctx, terms)).ToAnyValue();
        };
    }

    private static ScalarValue CouponCount(CalcContext ctx, BondTerms terms, CouponPeriod period)
    {
        if (!period.StartsInDateSystem)
            return XLError.NumberInvalid;

        return period.CouponsRemaining;
    }

    /// <summary>COUPDAYBS: days from the previous coupon date to settlement.</summary>
    private static ScalarValue DaysFromPreviousCoupon(CalcContext ctx, BondTerms terms, CouponPeriod period)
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
    {
        var next = DateParts.From(ctx, period.Next);
        if (next.Day == 31 || next.IsLastDayOfFebruary())
            next = next with { Day = 30 };

        return DateAndTime.UsDays360(DateParts.From(ctx, period.Previous), next);
    }

    /// <summary>COUPDAYS: days in the coupon period that contains settlement.</summary>
    private static ScalarValue DaysInCouponPeriod(CalcContext ctx, BondTerms terms, CouponPeriod period)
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

        var days = next.SerialDate - previous.SerialDate;

        // Serial dates count a 29 February 1900. Excel counts a period that starts before 1900 on the
        // real calendar, which has no such day.
        const int nonExistentLeapDay = 60;
        if (previous.Year < 1900 && next.SerialDate > nonExistentLeapDay)
            days--;

        return days;

        DateParts StepBack(DateParts date)
        {
            var earlier = date.AddMonths(months);
            return date.IsLastDayOfMonth() ? earlier.EndOfMonth() : earlier;
        }
    }
}
