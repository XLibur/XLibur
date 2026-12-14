using System;

namespace XLibur.Excel.IO;

/// <summary>
/// The <c>maxDate</c> attribute of a cache field's shared items is not the latest value of the
/// field. When the latest value has no time of day, Excel writes the day after it, but never a day
/// past 9999-12-31 (#1192). The model keeps the latest value, so the attribute is converted here.
/// </summary>
internal static class PivotCacheMaxDate
{
    private static readonly DateTime LastExcelDay = new(9999, 12, 31, 0, 0, 0, DateTimeKind.Unspecified);

    internal static DateTime ToAttribute(DateTime latestValue)
    {
        return latestValue.TimeOfDay == TimeSpan.Zero && latestValue < LastExcelDay
            ? latestValue.AddDays(1)
            : latestValue;
    }

    internal static DateTime FromAttribute(DateTime maxDate)
    {
        return maxDate.TimeOfDay == TimeSpan.Zero && maxDate > DateTime.MinValue
            ? maxDate.AddDays(-1)
            : maxDate;
    }
}
