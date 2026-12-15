using System;
using System.Collections.Generic;
using System.Linq;

namespace XLibur.Excel;

internal sealed class XLPivotValueStyleFormat : XLPivotStyleFormatBase, IXLPivotValueStyleFormat
{
    /// <summary>
    /// A list of references that specify which data cells will be styled.
    /// A data cell will be styled, if it lies on all referenced fields.
    /// The term "lie on" means that either column or a row of data cell
    /// intersects a label cell of referenced field.
    /// </summary>
    private readonly List<FieldReference> _fieldReferences = [];

    public XLPivotValueStyleFormat(XLPivotTable pivotTable, FieldIndex fieldIndex)
        : base(pivotTable)
    {
        _fieldReferences.Add(new FieldReference(fieldIndex));
    }

    #region IXLPivotValueStyleFormat members

    public IXLPivotValueStyleFormat AndWith(IXLPivotField field)
    {
        _fieldReferences.Add(new FieldReference((FieldIndex)field.Offset));
        return this;
    }

    public IXLPivotValueStyleFormat AndWith(IXLPivotField field, Predicate<XLCellValue>? predicate)
    {
        var fieldIndex = (FieldIndex)field.Offset;
        if (fieldIndex.IsDataField)
            throw new ArgumentException("Field is a 'data' field.", nameof(field));

        if (predicate is null)
            return AndWith(field);

        // A reference names an item by its position in the field's items, not by its shared item.
        var pivotField = PivotTable.PivotFields[fieldIndex];
        var filteredItems = pivotField.GetAllItems(predicate)
            .Select(fieldItem => checked((uint)pivotField.IndexOf(fieldItem)))
            .ToList();

        // A reference with no items means every item of the field to Excel, not none.
        if (filteredItems.Count == 0)
            throw new ArgumentException("The predicate matches no item of the field.", nameof(predicate));

        _fieldReferences.Add(new FieldReference((FieldIndex)field.Offset, filteredItems));
        return this;
    }

    public IXLPivotValueStyleFormat ForValueField(IXLPivotValue valueField)
    {
        var valuesIndex = PivotTable.DataFields.IndexOf(valueField);
        if (valuesIndex == -1)
            throw new ArgumentOutOfRangeException($"Field '{valueField.CustomName}' is not among value fields of the pivot table.");

        _fieldReferences.Add(new FieldReference(FieldIndex.DataField, [(uint)valuesIndex]));
        return this;
    }

    #endregion IXLPivotValueStyleFormat members

    internal override XLPivotArea GetCurrentArea()
    {
        var area = new XLPivotArea();
        foreach (var fieldReference in _fieldReferences)
        {
            var reference = new XLPivotReference
            {
                Field = unchecked((uint?)fieldReference.FieldIndex.Value)
            };
            if (fieldReference.Items is not null)
            {
                foreach (var item in fieldReference.Items)
                    reference.AddFieldItem(item);
            }

            area.AddReference(reference);
        }

        return area;
    }

    internal override bool Filter(XLPivotArea area)
    {
        var currentArea = GetCurrentArea();
        return XLPivotAreaComparer.Instance.Equals(area, currentArea);
    }

    private sealed record FieldReference(FieldIndex FieldIndex, IReadOnlyList<uint>? Items = null);
}
