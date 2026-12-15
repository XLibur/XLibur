using System;

namespace XLibur.Excel;

/// <summary>
/// Statistics about a <see cref="XLPivotCacheValues">pivot cache field
/// value</see>. These statistics are available, even if the cache field
/// doesn't have any record values.
/// </summary>
internal readonly struct XLPivotCacheValuesStats
{
    internal bool ContainsBlank { get; init; }

    internal bool ContainsNumber { get; init; }

    /// <summary>
    /// Are all numbers in the field integers? Doesn't have to fit into int32/64, just no fractions.
    /// </summary>
    internal bool ContainsInteger { get; init; }

    internal double? MinValue { get; init; }

    internal double? MaxValue { get; init; }

    /// <summary>
    /// Does the field contain any string, boolean, or error?
    /// </summary>
    internal bool ContainsString { get; init; }

    /// <summary>
    /// Is any text longer than 255 chars?
    /// </summary>
    internal bool LongText { get; init; }

    /// <summary>
    /// Is any value <c>DateTime</c> or <c>TimeSpan</c>? TimeSpan is converted to a date counted from <em>1899-12-30</em>, see <see cref="XLPivotCacheValue.ToCacheDateTime"/>.
    /// </summary>
    internal bool ContainsDate { get; init; }

    internal DateTime? MinDate { get; init; }

    /// <summary>
    /// The <c>maxDate</c> attribute as Excel writes it, not the latest date, see <see cref="PivotCacheMaxDate"/>.
    /// </summary>
    internal DateTime? MaxDate { get; init; }

    /// <summary>
    /// Does the field hold any value that is not a date or a blank? Excel sets it from the records, so
    /// a field whose records are all blank has it false although its unused items hold text.
    /// </summary>
    internal bool ContainsNonDate { get; init; }
}
