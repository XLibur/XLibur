using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using XLibur.Extensions;

namespace XLibur.Excel;

/// <summary>
/// One field in a <see cref="XLPivotTable"/>. Pivot table must contain field for each entry of
/// pivot cache and both are accessed through same index. Pivot field contains items, which are
/// cache field values referenced anywhere in the pivot table (e.g. caption, axis value ect.).
/// </summary>
/// <remarks>
/// See <em>[OI-29500] 18.10.1.69 pivotField(PivotTable Field)</em> for details.
/// </remarks>
internal sealed class XLPivotTableField
{
    private readonly XLPivotTable _pivotTable;
    private readonly List<XLPivotFieldItem> _items = [];

    public XLPivotTableField(XLPivotTable pivotTable)
    {
        _pivotTable = pivotTable;
        ShowAll = false; // The XML default value is true, but Excel always has false, so let's follow Excel.
        Subtotals = [];
    }

    internal XLPivotTable PivotTable => _pivotTable;

    /// <summary>
    /// Pivot field item, doesn't contain value, only indexes to <see cref="XLPivotCache"/> shared items.
    /// </summary>
    internal IReadOnlyList<XLPivotFieldItem> Items => _items;

    #region XML attributes

    /// <summary>
    /// Custom name of the field.
    /// </summary>
    /// <remarks>
    /// [MS-OI29500] Office requires @name to be unique for non-OLAP PivotTables. Ignored by data
    /// fields that use <see cref="XLPivotDataField.DataFieldName"/>.
    /// </remarks>
    internal string? Name { get; set; }

    /// <summary>
    /// If the value is set, the field must also be in <c>rowFields</c>/<c>colFields</c>/
    /// <c>pageFields</c>/<c>dataFields</c> collection in the pivot table part (otherwise Excel
    /// will consider it a corrupt file).
    /// </summary>
    /// <remarks>
    /// [MS-OI29500] In Office, axisValues shall not be used for the axis attribute.
    /// </remarks>
    internal XLPivotAxis? Axis { get; set; }

    /// <summary>
    /// Is this field a data field (i.e. it is referenced the <c>pivotTableDefinition.
    /// dataFields</c>)? Excel will crash, unless these two things both set correctly.
    /// </summary>
    internal bool DataField { get; set; } = false;

    internal string SubtotalCaption { get; set; } = string.Empty;

    internal bool ShowDropDowns { get; init; } = true;

    internal bool HiddenLevel { get; init; } = false;

    internal string? UniqueMemberProperty { get; init; }

    /// <summary>
    /// <para>
    /// Should the headers be displayed in a same column. This field has meaning only when
    /// <see cref="Outline"/> is set to <c>true</c>. Excel displays the flag in <em>Field settings
    /// - Layout &amp; Print - Display labels from next field in the same column</em>.
    /// </para>
    /// <para>
    /// The value doesn't affect anything individually per field. When <em>ALL</em> fields of the pivot table
    /// are <c>false</c>, the headers are displayed individually. If <em>ANY</em> field is <c>true</c>, headers
    /// are grouped to single column.
    /// </para>
    /// </summary>
    internal bool Compact { get; set; } = true;

    /// <summary>
    /// Are all items expanded?
    /// </summary>
    internal bool AllDrilled { get; set; }

    internal XLNumberFormatValue? NumberFormatValue { get; init; }

    /// <summary>
    /// <para>
    /// A flag that determines if field is in tabular form (<c>false</c>) or outline form
    /// (<c>true</c>). If it is in outline form, the <see cref="Compact"/> can also switch
    /// to <see cref="XLPivotLayout.Compact"/> form.
    /// </para>
    /// <para>
    /// Excel displays it on <em>Field Settings - Layout &amp; Print</em> as a radio box.
    /// </para>
    /// </summary>
    internal bool Outline { get; set; } = true;

    internal bool SubtotalTop { get; set; } = true;

    internal bool DragToRow { get; init; } = true;

    internal bool DragToColumn { get; init; } = true;

    internal bool MultipleItemSelectionAllowed { get; set; } = false;

    internal bool DragToPage { get; init; } = true;

    internal bool DragToData { get; init; } = true;

    internal bool DragOff { get; init; } = true;

    /// <summary>
    /// A flag that indicates whether to show all items for this field.
    /// </summary>
    internal bool ShowAll { get; set; }

    /// <summary>
    /// Insert empty row below every item if the field is row/column axis. The last field in axis
    /// doesn't add extra item at the end. If multiple fields in axis have extra item, only once
    /// blank row is inserted.
    /// </summary>
    internal bool InsertBlankRow { get; set; } = false;

    internal bool ServerField { get; init; } = false;

    internal bool InsertPageBreak { get; set; } = false;

    internal bool AutoShow { get; init; } = false;

    internal bool TopAutoShow { get; init; } = true;

    internal bool HideNewItems { get; init; } = false;

    internal bool MeasureFilter { get; init; } = false;

    internal bool IncludeNewItemsInFilter { get; set; } = false;

    internal uint ItemPageCount { get; init; } = 10;

    internal XLPivotSortType SortType { get; set; } = XLPivotSortType.Default;

    internal bool? DataSourceSort { get; init; }

    internal bool NonAutoSortDefault { get; init; } = false;

    /// <summary>
    /// Scope of automatic sorting. Only meaningful when <see cref="SortType"/> is ascending or descending.
    /// </summary>
    internal XLPivotArea? AutoSortScope { get; set; }

    internal uint? RankBy { get; init; }

    /// <summary>
    /// Subtotal functions represented in XML. It's kind of convoluted mess, because
    /// it represents three possible results:
    /// <list type="bullet">
    ///   <item>None - Collection is empty.</item>
    ///   <item>Automatic - Collection contains only <see cref="XLSubtotalFunction.Automatic"/>.</item>
    ///   <item>Custom - Collection contains subtotal functions other than <see cref="XLSubtotalFunction.Automatic"/>.
    ///       The <see cref="XLSubtotalFunction.Automatic"/> is ignored in that case, even if it is present.</item>
    /// </list>.
    /// </summary>
    /// <remarks>
    /// Excel requires that pivot field contains a item if and only if  there is a declared subtotal function.
    /// The subtotal items must be kept at the end of the <see cref="_items"/>, otherwise Excel will try to repair
    /// workbook.
    /// </remarks>
    internal HashSet<XLSubtotalFunction> Subtotals { get; init; }

    /// <summary>
    /// Did a file state the field's <see cref="Subtotals"/>? Such a field keeps them when it goes on an
    /// axis, including when it has none, instead of getting the automatic subtotal that a field built in
    /// code gets. Excel saves a field on an axis with <c>defaultSubtotal="0"</c> and no subtotal item,
    /// and that field must not gain a subtotal it never had (#562).
    /// </summary>
    /// <remarks>
    /// Only a field that a file had on an axis states its subtotals. A field starts with no subtotal at
    /// all, and the writer writes <c>defaultSubtotal="0"</c> whenever the automatic subtotal is absent,
    /// so XLibur writes that attribute for every field it never put on an axis. A field that a file had
    /// on no axis therefore says nothing about its subtotals, and gets the automatic default when it
    /// goes on an axis, exactly as a field built in code does.
    /// </remarks>
    internal bool SubtotalsFromFile { get; init; }

    internal bool ShowPropCell { get; init; } = false;

    internal bool ShowPropTip { get; init; } = false;

    internal bool ShowPropAsCaption { get; init; } = false;

    internal bool DefaultAttributeDrillState { get; init; } = false;

    /// <summary>
    /// Are item labels on row/column axis repeated for each nested item?
    /// </summary>
    /// <remarks>
    /// Also called <c>FillDownLabels</c>. Attribute is ignored if both the <see cref="Compact"/>
    /// and the <see cref="Outline"/> are <c>true</c>. Attribute is ignored if the field is not on
    /// the <see cref="XLPivotTable.RowAxis"/> or the <see cref="XLPivotTable.ColumnAxis"/>.
    /// </remarks>
    internal bool RepeatItemLabels { get; set; } = false;

    #endregion XML attributes

    internal bool Collapsed
    {
        get => !AllDrilled;
        set => AllDrilled = !value;
    }

    /// <summary>
    /// Add an item when it is used anywhere in the pivot table.
    /// </summary>
    /// <param name="item">Item to add.</param>
    /// <returns>Index of added item.</returns>
    internal uint AddItem(XLPivotFieldItem item)
    {
        var index = _items.Count;
        _items.Add(item);
        return (uint)index;
    }

    /// <summary>
    /// Position of <paramref name="item"/> in <see cref="Items"/>, or <c>-1</c> if the field doesn't have it.
    /// </summary>
    internal int IndexOf(XLPivotFieldItem item) => _items.IndexOf(item);

    internal void AddSubtotal(XLSubtotalFunction value)
    {
        if (!Subtotals.Add(value))
            return;

        // The automatic subtotal is ignored while a custom one is set, so it gives the field no default
        // item then. A custom subtotal takes the default item's place, as Excel writes such a field.
        if (value == XLSubtotalFunction.Automatic)
        {
            if (!HasCustomSubtotals)
                AddSubtotalItemIfMissing(XLPivotItemType.Default);

            return;
        }

        RemoveDefaultSubtotalItem();
        AddSubtotalItemIfMissing(GetItemTypeForSubtotal(value));
    }

    internal void RemoveSubtotal(XLSubtotalFunction value)
    {
        Subtotals.Remove(value);
        var subtotalItemType = GetItemTypeForSubtotal(value);
        var removedCount = _items.RemoveAll(item => item.ItemType == subtotalItemType);

        // Without its last custom subtotal, the field's automatic subtotal applies again, and the
        // default item takes the place of the removed one.
        if (removedCount > 0 && Subtotals.Contains(XLSubtotalFunction.Automatic) && !HasCustomSubtotals)
            AddSubtotalItemIfMissing(XLPivotItemType.Default);
    }

    /// <summary>
    /// Does the field have a subtotal function other than <see cref="XLSubtotalFunction.Automatic"/>?
    /// Then the automatic one is ignored, even if it is present (see <see cref="Subtotals"/>), and the
    /// field has no default item.
    /// </summary>
    private bool HasCustomSubtotals => Subtotals.Count > (Subtotals.Contains(XLSubtotalFunction.Automatic) ? 1 : 0);

    private void AddSubtotalItemIfMissing(XLPivotItemType itemType)
    {
        if (!_items.Exists(item => item.ItemType == itemType))
            _items.Add(new XLPivotFieldItem(this, null) { ItemType = itemType });
    }

    internal void SetLayout(XLPivotLayout value)
    {
        switch (value)
        {
            case XLPivotLayout.Compact:
                // Compact form is a subtype of outline form. In Excel GUI, it is a checkbox under
                // outline mode.
                Outline = true;
                Compact = true;
                break;
            case XLPivotLayout.Outline:
                Compact = false;
                Outline = true;
                break;
            case XLPivotLayout.Tabular:
                Compact = false;
                Outline = false;
                break;
            default:
                throw new UnreachableException();
        }
    }

    internal XLPivotFieldItem GetOrAddItem(XLCellValue value)
    {
        var index = _pivotTable.GetFieldIndex(this);
        var cache = _pivotTable.PivotCache;
        var cacheValues = cache.GetFieldValues(index);
        var sharedItemIndex = cacheValues.GetOrAddSharedItem(value);
        return GetOrAddItemByCacheIndex(sharedItemIndex);
    }

    /// <summary>
    /// Get the item that refers to the shared item at <paramref name="sharedItemIndex"/> in the pivot
    /// cache, and add one before the subtotal items at the end of <see cref="Items"/> if the field has none.
    /// </summary>
    internal XLPivotFieldItem GetOrAddItemByCacheIndex(int sharedItemIndex)
    {
        // Excel tries to repair workbook, when there are duplicates in pivotFields.Items
        // therefore add only if necessary
        var existingItem = _items.FirstOrDefault(x => x.ItemIndex == sharedItemIndex);
        if (existingItem is not null)
            return existingItem;

        var newItem = new XLPivotFieldItem(this, sharedItemIndex);
        _items.Insert(SubtotalItemsStart(), newItem);
        return newItem;
    }

    /// <summary>
    /// Give the field an item for each value of its pivot cache field that it has no item for. The
    /// items it has keep their positions, because a base item and the saved layout refer to an item
    /// by its position. The new items go in before the subtotal items at the end, which must stay last
    /// (see <see cref="Subtotals"/>).
    /// </summary>
    internal void AddMissingValueItems()
    {
        var fieldIndex = _pivotTable.GetFieldIndex(this);
        var sharedItemCount = _pivotTable.PivotCache.GetFieldSharedItems(fieldIndex).Count;
        var hasItem = new bool[sharedItemCount];
        foreach (var item in _items)
        {
            if (item.ItemIndex is { } index && index < sharedItemCount)
                hasItem[index] = true;
        }

        var missingItems = new List<XLPivotFieldItem>();
        for (var i = 0; i < sharedItemCount; ++i)
        {
            if (!hasItem[i])
                missingItems.Add(new XLPivotFieldItem(this, i));
        }

        _items.InsertRange(SubtotalItemsStart(), missingItems);
    }

    /// <summary>
    /// Position of the first of the subtotal items at the end of <see cref="Items"/>, which must stay
    /// last (see <see cref="Subtotals"/>), or the item count if there are none.
    /// </summary>
    private int SubtotalItemsStart()
    {
        var start = _items.Count;
        while (start > 0 && _items[start - 1].ItemIndex is null)
            start--;

        return start;
    }

    /// <summary>
    /// Give the field an item for each function in <see cref="Subtotals"/> that it has no item for.
    /// With custom subtotals the automatic one is ignored, so the field gets no default item, and loses
    /// one an older XLibur saved next to the custom items.
    /// </summary>
    internal void AddMissingSubtotalItems()
    {
        var hasCustomSubtotals = HasCustomSubtotals;
        if (hasCustomSubtotals)
            RemoveDefaultSubtotalItem();

        foreach (var subtotal in Subtotals)
        {
            if (subtotal == XLSubtotalFunction.Automatic && hasCustomSubtotals)
                continue;

            AddSubtotalItemIfMissing(GetItemTypeForSubtotal(subtotal));
        }
    }

    /// <summary>
    /// Take the default item off the subtotal items at the end of the field. A default item that a
    /// value item follows stays: a base item and the saved layout refer to an item by its position,
    /// so removing it would move that value item.
    /// </summary>
    private void RemoveDefaultSubtotalItem()
    {
        for (var i = _items.Count - 1; i >= 0; --i)
        {
            if (_items[i].ItemIndex is not null)
                return;

            if (_items[i].ItemType == XLPivotItemType.Default)
                _items.RemoveAt(i);
        }
    }

    /// <summary>
    /// <para>
    /// Filter all shared items of the field through a <paramref name="predicate"/> and return
    /// all <see cref="Items">items</see> that represent a value that satisfies the <paramref
    /// name="predicate"/>.
    /// </para>
    /// <para>
    /// The <see cref="Items"/> don't necessarily contain all indexes to shared items
    /// and if the value is missing in <see cref="Items"/> but is present in shared items,
    /// add it (that's why method has prefix <c>All</c>).
    /// </para>
    /// </summary>
    /// <param name="predicate">Condition to satisfy.</param>
    internal List<XLPivotFieldItem> GetAllItems(Predicate<XLCellValue> predicate)
    {
        var fieldIndex = _pivotTable.GetFieldIndex(this);
        var sharedItems = _pivotTable.PivotCache.GetFieldSharedItems(fieldIndex);

        var pivotFieldItems = Items
            .WhereNotNull(fieldItem => fieldItem.ItemIndex)
            .Select((itemItem, index) => (Index: index, ItemIndex: (uint)itemItem))
            .ToDictionary(x => x.ItemIndex, x => x.Index);
        var filteredItems = new List<XLPivotFieldItem>();
        for (uint sharedItemIndex = 0; sharedItemIndex < sharedItems.Count; ++sharedItemIndex)
        {
            var sharedItemValue = sharedItems[sharedItemIndex];
            if (!predicate(sharedItemValue))
                continue;

            // Generally speaking, Excel created workbooks seem to always have all items
            // for axis fields, but that is not true for workbooks created by other producers.
            if (pivotFieldItems.TryGetValue(sharedItemIndex, out var index))
            {
                filteredItems.Add(Items[index]);
            }
            else
            {
                var addedItem = new XLPivotFieldItem(this, (int)sharedItemIndex);
                AddItem(addedItem);
                filteredItems.Add(addedItem);
            }
        }

        return filteredItems;
    }

    private static XLPivotItemType GetItemTypeForSubtotal(XLSubtotalFunction value)
    {
        var subtotalItemType = value switch
        {
            XLSubtotalFunction.Automatic => XLPivotItemType.Default,
            XLSubtotalFunction.Sum => XLPivotItemType.Sum,
            XLSubtotalFunction.Count => XLPivotItemType.CountA,
            XLSubtotalFunction.Average => XLPivotItemType.Avg,
            XLSubtotalFunction.Minimum => XLPivotItemType.Min,
            XLSubtotalFunction.Maximum => XLPivotItemType.Max,
            XLSubtotalFunction.Product => XLPivotItemType.Product,
            XLSubtotalFunction.CountNumbers => XLPivotItemType.Count,
            XLSubtotalFunction.StandardDeviation => XLPivotItemType.StdDev,
            XLSubtotalFunction.PopulationStandardDeviation => XLPivotItemType.StdDevP,
            XLSubtotalFunction.Variance => XLPivotItemType.Var,
            XLSubtotalFunction.PopulationVariance => XLPivotItemType.VarP,
            _ => throw new UnreachableException()
        };
        return subtotalItemType;
    }
}
