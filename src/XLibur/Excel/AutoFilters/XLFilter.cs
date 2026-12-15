using System;
using System.Globalization;
using XLibur.Excel.AutoFilters;
using XLibur.Excel.CalcEngine;
using XLibur.Extensions;

namespace XLibur.Excel;

internal enum XLConnector { And, Or }

internal enum XLFilterOperator { Equal, NotEqual, GreaterThan, LessThan, EqualOrGreaterThan, EqualOrLessThan }

/// <summary>
/// A single filter condition for auto filter.
/// </summary>
internal sealed class XLFilter
{
    private XLFilter()
    {
    }

    public XLConnector Connector { get; set; }

    public XLDateTimeGrouping DateTimeGrouping { get; set; }

    /// <summary>
    /// Value for <see cref="XLFilterType.Custom"/> that is compared using <see cref="Operator"/>.
    /// </summary>
    public XLCellValue CustomValue { get; init; }

    public Func<IXLCell, XLFilterColumn, bool> Condition { get; init; } = null!;

    public XLFilterOperator Operator { get; init; } = XLFilterOperator.Equal;

    /// <summary>
    /// Value for <see cref="XLFilterType.Regular"/> filter.
    /// </summary>
    public object? Value { get; set; }

    internal static XLFilter CreateCustomFilter(XLCellValue value, XLFilterOperator op, XLConnector connector)
    {
        // Keep in closure, so it doesn't have to be checked for every cell.
        var comparer = StringComparer.CurrentCultureIgnoreCase;
        return new XLFilter
        {
            CustomValue = value,
            Operator = op,
            Connector = connector,
            Condition = (cell, _) => CustomFilterSatisfied(cell.CachedValue, op, value, comparer),
        };
    }

    internal static XLFilter CreateCustomPatternFilter(string filterValue, bool match, XLConnector connector)
    {
        // Excel really parses value in current culture to detect type (e.g. 1,00 is detected as a number in cs-CZ).
        var testValue = XLCellValue.FromText(filterValue, CultureInfo.CurrentCulture);
        if (testValue.Type == XLDataType.Text)
        {
            // Custom filter Equal matches strings with a pattern. Custom uses it mostly for filters like begin-with (e.g. `ABC*`).
            var wildcard = filterValue;
            return new XLFilter
            {
                CustomValue = wildcard,
                Operator = match ? XLFilterOperator.Equal : XLFilterOperator.NotEqual,
                Connector = connector,
                Condition = match ? (c, _) => TextMatchesWildcard(wildcard, c) : (c, _) => !TextMatchesWildcard(wildcard, c),
            };
        }

        // Keep in closure, so it doesn't have to be checked for every cell.
        var comparer = StringComparer.CurrentCultureIgnoreCase;
        return new XLFilter
        {
            CustomValue = filterValue,
            Operator = match ? XLFilterOperator.Equal : XLFilterOperator.NotEqual,
            Connector = connector,
            Condition = match ? (c, _) => ContentMatches(c, filterValue)
                : (c, _) => !CustomFilterSatisfied(c.CachedValue, XLFilterOperator.Equal, testValue, comparer),
        };

        static bool TextMatchesWildcard(string pattern, IXLCell cell)
        {
            var cachedValue = cell.CachedValue;
            if (!cachedValue.IsText)
                return false;

            var wildcard = new Wildcard(pattern);
            var position = wildcard.Search(cachedValue.GetText().AsSpan());
            return position >= 0;
        }
    }

    internal static XLFilter CreateRegularFilter(string filterValue)
    {
        return new XLFilter
        {
            Value = filterValue,
            Operator = XLFilterOperator.Equal,
            Connector = XLConnector.Or,
            Condition = (cell, _) => ContentMatches(cell, filterValue)
        };
    }

    /// <summary>
    /// The "(Blanks)" item of a values filter. Excel keeps a cell whose shown text is empty or
    /// only spaces, so a <c>=""</c> result or a value hidden by its format counts too.
    /// </summary>
    internal static XLFilter CreateBlankFilter()
    {
        return new XLFilter
        {
            Value = Blank.Value,
            Operator = XLFilterOperator.Equal,
            Connector = XLConnector.Or,
            Condition = (cell, _) => GetFormattedString(cell).AsSpan().Trim(' ').IsEmpty,
        };
    }

    /// <summary>
    /// A filter keyed on the group's date parts rather than a <see cref="DateTime"/>, so a group
    /// on 1900-02-29, which <see cref="DateTime"/> cannot hold, stays apart from 1 March.
    /// </summary>
    internal static XLFilter CreateDateGroupFilter(XLDateGroupCriteria group)
    {
        return new XLFilter
        {
            Value = group,
            Condition = HasSameGroup,
            Operator = XLFilterOperator.Equal,
            Connector = XLConnector.Or,
            DateTimeGrouping = group.Grouping
        };

        bool HasSameGroup(IXLCell cell, XLFilterColumn _)
        {
            var cachedValue = cell.CachedValue;
            return cachedValue.IsDateTime && IsMatch(group, cachedValue.GetUnifiedNumber());
        }

        static bool IsMatch(XLDateGroupCriteria group, double serial)
        {
            // Serial 60 is Excel's 1900-02-29 and serial 0 its 1900-01-00, which DateTime can't
            // hold. Their time of day is that of the next serial.
            var isJan0 = serial is >= 0 and < 1;
            var isFeb29 = serial is >= 60 and < 61;
            var time = (isJan0 || isFeb29 ? serial + 1 : serial).ToSerialDateTime();
            var (year, month, day) = (time.Year, time.Month, time.Day);
            if (isJan0)
                day = 0;
            else if (isFeb29)
                (month, day) = (2, 29);
            var grouping = group.Grouping;
            return group.Year == year
                && (grouping < XLDateTimeGrouping.Month || group.Month == month)
                && (grouping < XLDateTimeGrouping.Day || group.Day == day)
                && (grouping < XLDateTimeGrouping.Hour || group.Hour == time.Hour)
                && (grouping < XLDateTimeGrouping.Minute || group.Minute == time.Minute)
                && (grouping < XLDateTimeGrouping.Second || group.Second == time.Second);
        }
    }

    // Excel trims only the shown text; a filter value saved with spaces matches nothing.
    private static bool ContentMatches(IXLCell cell, string filterValue)
        => GetFormattedString(cell).AsSpan().Trim(' ').Equals(filterValue, StringComparison.OrdinalIgnoreCase);

    // IXLCell.GetFormattedString() could trigger formula evaluation.
    private static string GetFormattedString(IXLCell cell) => ((XLCell)cell).GetFormattedString(cell.CachedValue);

    private static bool CustomFilterSatisfied(XLCellValue cellValue, XLFilterOperator op, XLCellValue filterValue, StringComparer textComparer)
    {
        // Blanks are rather strange case. Excel parsing logic for custom filter value into
        // XLCellValue is very inconsistent. E.g. 'does not equal' for empty string ignores
        // blanks and empty strings.
        // For custom compare filters, blank never matches.
        if (cellValue.IsBlank || filterValue.IsBlank)
            return false;

        // Types are different, but could still be unified numbers and thus comparable.
        if (cellValue.Type != filterValue.Type && !(cellValue.IsUnifiedNumber && filterValue.IsUnifiedNumber))
            return false;

        // Note that custom filter even error values, basically everything as a number.
        var comparison = cellValue.Type switch
        {
            XLDataType.Text => textComparer.Compare(cellValue.GetText(), filterValue.GetText()),
            XLDataType.Boolean => cellValue.GetBoolean().CompareTo(filterValue.GetBoolean()),
            XLDataType.Error => cellValue.GetError().CompareTo(filterValue.GetError()),
            _ => cellValue.GetUnifiedNumber().CompareTo(filterValue.GetUnifiedNumber())
        };

        // !!! Deviation from Excel !!!
        // Excel interprets custom filter with `equal` operator (and *only* equal operator) as
        // comparison of formatted string of a cell value with wildcard represented by custom
        // value filter value.
        // We do the sane thing and compare them for equality, so $10 is equal to 10.
        return op switch
        {
            XLFilterOperator.LessThan => comparison < 0,
            XLFilterOperator.EqualOrLessThan => comparison <= 0,
            XLFilterOperator.Equal => comparison == 0,
            XLFilterOperator.NotEqual => comparison != 0,
            XLFilterOperator.EqualOrGreaterThan => comparison >= 0,
            XLFilterOperator.GreaterThan => comparison > 0,
            _ => throw new NotSupportedException(),
        };
    }

    internal static XLFilter CreateTopBottom(bool takeTop, int percentsOrItemCount)
    {
        static bool TopFilter(IXLCell cell, XLFilterColumn filterColumn)
        {
            var cachedValue = cell.CachedValue;
            return cachedValue.IsUnifiedNumber && cachedValue.GetUnifiedNumber() >= filterColumn.TopBottomFilterValue;
        }
        static bool BottomFilter(IXLCell cell, XLFilterColumn filterColumn)
        {
            var cachedValue = cell.CachedValue;
            return cachedValue.IsUnifiedNumber && cachedValue.GetUnifiedNumber() <= filterColumn.TopBottomFilterValue;
        }

        return new XLFilter
        {
            Value = percentsOrItemCount,
            Operator = XLFilterOperator.Equal,
            Connector = XLConnector.Or,
            Condition = takeTop ? TopFilter : BottomFilter,
        };
    }

    internal static XLFilter CreateColorFilter(XLColor color, bool byCellColor)
    {
        return new XLFilter
        {
            Value = color,
            Operator = XLFilterOperator.Equal,
            Connector = XLConnector.Or,
            Condition = byCellColor
                ? (cell, _) => cell.Style.Fill.BackgroundColor == color
                : (cell, _) => cell.Style.Font.FontColor == color,
        };
    }

    internal static XLFilter CreateAverage(double initialAverage, bool aboveAverage)
    {
        static bool AboveAverage(IXLCell cell, XLFilterColumn filterColumn)
        {
            var cachedValue = cell.CachedValue;
            var average = filterColumn.DynamicValue;
            return cachedValue.IsUnifiedNumber && cachedValue.GetUnifiedNumber() > average;
        }
        static bool BelowAverage(IXLCell cell, XLFilterColumn filterColumn)
        {
            var cachedValue = cell.CachedValue;
            var average = filterColumn.DynamicValue;
            return cachedValue.IsUnifiedNumber && cachedValue.GetUnifiedNumber() < average;
        }

        return new XLFilter
        {
            Value = initialAverage,
            Operator = XLFilterOperator.Equal,
            Connector = XLConnector.Or,
            Condition = aboveAverage ? AboveAverage : BelowAverage,
        };
    }
}
