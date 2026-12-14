using System;

namespace XLibur.Excel;

/// <summary>
/// A field displayed in the filters part of a pivot table.
/// </summary>
internal sealed class XLPivotPageField
{
    internal XLPivotPageField(int field)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(field);

        Field = field;
    }

    /// <summary>
    /// Field index to <see cref="XLPivotTable.PivotFields"/>. Can't contain
    /// <see cref="XLConstants.PivotTable.ValuesSentinalLabel">'data'</see>
    /// field <c>-2</c>.
    /// </summary>
    internal int Field { get; }

    /// <summary>
    /// If a single item is selected, its position in <see cref="XLPivotTableField.Items"/>, not an
    /// index to the pivot cache shared items. Null, if nothing selected or multiple selected.
    /// Multiple selected values are indicated directly in <see cref="XLPivotTableField.Items"/>
    /// through <see cref="XLPivotFieldItem.Hidden"/> flags. Items that are not selected are hidden,
    /// rest isn't.
    /// </summary>
    internal int? ItemIndex { get; set; }

    // OLAP
    internal int? HierarchyIndex { get; init; }

    // OLAP
    internal string? HierarchyUniqueName { get; init; }

    // OLAP
    internal string? HierarchyDisplayName { get; init; }
}
