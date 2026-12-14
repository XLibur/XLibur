using System;
using System.Collections;
using System.Collections.Generic;
using System.Linq;

namespace XLibur.Excel.AutoFilters;

internal sealed class XLFilterColumn : IXLFilterColumn, IXLFilteredColumn, IEnumerable<XLFilter>
{
    private readonly XLAutoFilter _autoFilter;
    private readonly int _column;
    private readonly List<XLFilter> _filters = [];

    public XLFilterColumn(XLAutoFilter autoFilter, int column)
    {
        _autoFilter = autoFilter;
        _column = column;
    }

    /// <summary>
    /// The criteria this column was loaded from, kept until the column is changed.
    /// </summary>
    /// <remarks>
    /// <para>
    /// The runtime state below is a lossy view of a <c>filterColumn</c>: it has no room for an
    /// <c>iconFilter</c>, for the button attributes, for <c>extLst</c>, or for the three dozen
    /// <c>dynamicFilter</c> types beyond above- and below-average. Writing an untouched column
    /// back from the criteria instead of from that state is what keeps those from being dropped
    /// by a load and save.
    /// </para>
    /// <para>
    /// Every mutation clears it, so a column the caller has changed is written from what the
    /// caller asked for, not from what the file used to say.
    /// </para>
    /// </remarks>
    internal XLFilterColumnCriteria? SourceCriteria { get; private set; }

    /// <summary>
    /// Record the criteria the column was loaded from. Called after the runtime state has been
    /// populated, because populating it goes through <see cref="AddFilter(XLFilter, bool)"/>,
    /// which clears the criteria again.
    /// </summary>
    internal void SetSourceCriteria(XLFilterColumnCriteria criteria) => SourceCriteria = criteria;

    #region IXLFilterColumn Members

    public void Clear(bool reapply = true)
    {
        _filters.Clear();
        FilterType = XLFilterType.None;
        SourceCriteria = null;
        if (reapply)
            _autoFilter.Reapply();
    }

    public IXLFilteredColumn AddFilter(XLCellValue value, bool reapply = true)
    {
        SwitchFilter(XLFilterType.Regular);
        AddFilter(XLFilter.CreateRegularFilter(value.ToString()), reapply);
        return this;
    }

    public IXLFilteredColumn AddDateGroupFilter(DateTime date, XLDateTimeGrouping dateTimeGrouping, bool reapply = true)
    {
        SwitchFilter(XLFilterType.Regular);
        AddFilter(XLFilter.CreateDateGroupFilter(XLDateGroupCriteria.FromDate(date, dateTimeGrouping)), reapply);
        return this;
    }

    public void Top(int value, XLTopBottomType type = XLTopBottomType.Items, bool reapply = true)
    {
        SetTopBottom(value, type, takeTop: true, reapply);
    }

    public void Bottom(int value, XLTopBottomType type = XLTopBottomType.Items, bool reapply = true)
    {
        SetTopBottom(value, type, takeTop: false, reapply);
    }

    public void AboveAverage(bool reapply = true)
    {
        SetAverage(aboveAverage: true, reapply);
    }

    public void BelowAverage(bool reapply = true)
    {
        SetAverage(aboveAverage: false, reapply);
    }

    public void ColorFilter(XLColor color, bool reapply = true)
    {
        SetColorFilter(color, byCellColor: true, reapply);
    }

    public void FontColorFilter(XLColor color, bool reapply = true)
    {
        SetColorFilter(color, byCellColor: false, reapply);
    }

    public IXLFilterConnector EqualTo(XLCellValue value, bool reapply = true)
    {
        return AddCustomFilter(value.ToString(), true, reapply);
    }

    public IXLFilterConnector NotEqualTo(XLCellValue value, bool reapply = true)
    {
        return AddCustomFilter(value.ToString(), false, reapply);
    }

    public IXLFilterConnector GreaterThan(XLCellValue value, bool reapply = true)
    {
        return AddCustomFilter(value, XLFilterOperator.GreaterThan, reapply);
    }

    public IXLFilterConnector LessThan(XLCellValue value, bool reapply = true)
    {
        return AddCustomFilter(value, XLFilterOperator.LessThan, reapply);
    }

    public IXLFilterConnector EqualOrGreaterThan(XLCellValue value, bool reapply = true)
    {
        return AddCustomFilter(value, XLFilterOperator.EqualOrGreaterThan, reapply);
    }

    public IXLFilterConnector EqualOrLessThan(XLCellValue value, bool reapply = true)
    {
        return AddCustomFilter(value, XLFilterOperator.EqualOrLessThan, reapply);
    }

    public void Between(XLCellValue minValue, XLCellValue maxValue, bool reapply = true)
    {
        EqualOrGreaterThan(minValue, false).And.EqualOrLessThan(maxValue, reapply);
    }

    public void NotBetween(XLCellValue minValue, XLCellValue maxValue, bool reapply = true)
    {
        LessThan(minValue, false).Or.GreaterThan(maxValue, reapply);
    }

    public IXLFilterConnector BeginsWith(string value, bool reapply = true)
    {
        return AddCustomFilter(value + "*", true, reapply);
    }

    public IXLFilterConnector NotBeginsWith(string value, bool reapply = true)
    {
        return AddCustomFilter(value + "*", false, reapply);
    }

    public IXLFilterConnector EndsWith(string value, bool reapply = true)
    {
        return AddCustomFilter("*" + value, true, reapply);
    }

    public IXLFilterConnector NotEndsWith(string value, bool reapply = true)
    {
        return AddCustomFilter("*" + value, false, reapply);
    }

    public IXLFilterConnector Contains(string value, bool reapply = true)
    {
        return AddCustomFilter("*" + value + "*", true, reapply);
    }

    public IXLFilterConnector NotContains(string value, bool reapply = true)
    {
        return AddCustomFilter("*" + value + "*", false, reapply);
    }

    public XLFilterType FilterType { get; set; }

    public int TopBottomValue { get; set; }
    public XLTopBottomType TopBottomType { get; set; }
    public XLTopBottomPart TopBottomPart { get; set; }

    public XLFilterDynamicType DynamicType { get; set; }

    /// <summary>
    /// Basically average for dynamic filters. Value is refreshed during filter reapply.
    /// </summary>
    public double DynamicValue { get; set; } = double.NaN;

    public XLColor FilterColor { get; set; } = XLColor.Automatic;

    public bool FilterByCellColor { get; set; }

    #endregion IXLFilterColumn Members

    /// <summary>
    /// A filter value used by top/bottom filter to compare with cell value.
    /// </summary>
    internal double TopBottomFilterValue { get; private set; } = double.NaN;

    public IEnumerator<XLFilter> GetEnumerator() => _filters.GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

    private void SetTopBottom(int percentOrItemCount, XLTopBottomType type, bool takeTop, bool reapply)
    {
        if (percentOrItemCount is < 1 or > 500)
            throw new ArgumentOutOfRangeException(nameof(percentOrItemCount), "Value must be between 1 and 500.");

        ResetFilter(XLFilterType.TopBottom);
        TopBottomValue = percentOrItemCount;
        TopBottomType = type;
        TopBottomPart = takeTop ? XLTopBottomPart.Top : XLTopBottomPart.Bottom;

        AddFilter(XLFilter.CreateTopBottom(takeTop, percentOrItemCount), reapply);
    }

    private double GetTopBottomFilterValue(XLTopBottomType type, int value, bool takeTop)
    {
        var column = _autoFilter.Range.Column(_column);
        var subColumn = column.Column(2, column.CellCount());
        var columnNumbers = subColumn.CellsUsed(c => c.CachedValue.IsUnifiedNumber).Select(c => c.CachedValue.GetUnifiedNumber());
        var comparer = takeTop
            ? Comparer<double>.Create((x, y) => -x.CompareTo(y))
            : Comparer<double>.Create((x, y) => x.CompareTo(y));

        switch (type)
        {
            case XLTopBottomType.Items:
                var itemCount = value;
                return columnNumbers.OrderBy(d => d, comparer).Take(itemCount).DefaultIfEmpty(double.NaN).LastOrDefault();
            case XLTopBottomType.Percent:
                var percent = value;
                var materializedNumbers = columnNumbers.ToArray();

                // Ceiling, so there is always at least one item.
                var itemCountByPercents = (int)Math.Ceiling(materializedNumbers.Length * (double)percent / 100);
                return materializedNumbers.OrderBy(d => d, comparer).Take(itemCountByPercents).DefaultIfEmpty(double.NaN).LastOrDefault();
            default:
                throw new NotSupportedException();
        }
    }

    private void SetColorFilter(XLColor color, bool byCellColor, bool reapply)
    {
        ResetFilter(XLFilterType.Color);
        FilterColor = color;
        FilterByCellColor = byCellColor;
        AddFilter(XLFilter.CreateColorFilter(color, byCellColor), reapply);
    }

    private void SetAverage(bool aboveAverage, bool reapply)
    {
        ResetFilter(XLFilterType.Dynamic);
        DynamicType = aboveAverage
            ? XLFilterDynamicType.AboveAverage
            : XLFilterDynamicType.BelowAverage;

        // `Average` is recalculated during reapply, so no need to calculate it twice.
        DynamicValue = reapply ? double.NaN : GetAverageFilterValue();
        AddFilter(XLFilter.CreateAverage(DynamicValue, aboveAverage), reapply);
    }

    private double GetAverageFilterValue()
    {
        var column = _autoFilter.Range.Column(_column);
        var subColumn = column.Column(2, column.CellCount());
        return subColumn.CellsUsed(c => c.CachedValue.IsUnifiedNumber)
            .Select(c => c.CachedValue.GetUnifiedNumber())
            .DefaultIfEmpty(double.NaN)
            .Average();
    }

    private XLFilterConnector AddCustomFilter(XLCellValue value, XLFilterOperator op, bool reapply)
    {
        ResetFilter(XLFilterType.Custom);
        AddFilter(XLFilter.CreateCustomFilter(value, op, XLConnector.Or), reapply);
        return new XLFilterConnector(this);
    }

    private XLFilterConnector AddCustomFilter(string pattern, bool match, bool reapply)
    {
        ResetFilter(XLFilterType.Custom);
        AddFilter(XLFilter.CreateCustomPatternFilter(pattern, match, XLConnector.Or), reapply);
        return new XLFilterConnector(this);
    }

    private void ResetFilter(XLFilterType type)
    {
        Clear(false);
        _autoFilter.IsEnabled = true;
        FilterType = type;
    }

    private void SwitchFilter(XLFilterType type)
    {
        _autoFilter.IsEnabled = true;
        if (FilterType == type)
            return;

        Clear(false);
        FilterType = type;
    }

    internal void AddFilter(XLFilter filter, bool reapply = false)
    {
        var maxFilters = FilterType switch
        {
            XLFilterType.None => 0,
            XLFilterType.Regular => int.MaxValue,
            XLFilterType.Custom => 2,
            XLFilterType.TopBottom => 1,
            XLFilterType.Dynamic => 1,
            XLFilterType.Color => 1,
            _ => throw new NotSupportedException()
        };
        if (_filters.Count >= maxFilters)
            throw new InvalidOperationException($"{FilterType} filter can have max {maxFilters} conditions.");

        _filters.Add(filter);
        SourceCriteria = null;
        if (reapply)
            _autoFilter.Reapply();
    }

    internal void Refresh()
    {
        if (FilterType == XLFilterType.Dynamic)
        {
            // Update average value of a filter, so it is saved correctly and filter uses
            // correct value, even is cell values changed and avg was stale.
            DynamicValue = GetAverageFilterValue();
            _filters[0].Value = DynamicValue;

            // The recomputed average is what should be saved, so the loaded criteria — which
            // carry the stale one — no longer describe the column.
            SourceCriteria = null;
        }

        if (FilterType == XLFilterType.TopBottom)
        {
            var takeTop = TopBottomPart == XLTopBottomPart.Top;
            TopBottomFilterValue = GetTopBottomFilterValue(TopBottomType, TopBottomValue, takeTop);
        }
    }

    internal bool Check(IXLCell cell)
    {
        if (_filters.Count == 0)
            return true;

        if (_filters.Count == 1)
            return _filters[0].Condition(cell, this);

        // All filter conditions are connected by a single type of logical condition. Regular
        // filters use 'Or', custom has up to two clauses connected by 'And'/'Or' and rest is
        // single clause.
        var connector = _filters[1].Connector;
        return connector switch
        {
            XLConnector.And => _filters.All(filter => filter.Condition(cell, this)),
            XLConnector.Or => _filters.Any(filter => filter.Condition(cell, this)),
            _ => throw new NotSupportedException(),
        };
    }
}
