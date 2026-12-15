using System;

namespace XLibur.Excel;

/// <summary>
/// The <c>maxDate</c> attribute of a cache field's shared items is not the latest value of the
/// field. Excel folds it over the dates in record order (#1216): a date replaces it when the date
/// is not before it, and a date with no time of day is written as the day after it, but never a
/// day past 9999-12-31 (#1192). So 45000 then 45000.5 gives 45001, but 45000.5 then 45000 gives
/// 45000.5. The model keeps the folded value, so a loaded attribute is kept as it is.
/// </summary>
internal static class PivotCacheMaxDate
{
    private static readonly DateTime LastExcelDay = new(9999, 12, 31, 0, 0, 0, DateTimeKind.Unspecified);

    internal static long Fold(long? maxDateTicks, DateTime value)
    {
        return maxDateTicks is { } current && value.Ticks < current ? current : ToAttribute(value).Ticks;
    }

    internal static DateTime ToAttribute(DateTime value)
    {
        return value.TimeOfDay == TimeSpan.Zero && value < LastExcelDay
            ? value.AddDays(1)
            : value;
    }
}
