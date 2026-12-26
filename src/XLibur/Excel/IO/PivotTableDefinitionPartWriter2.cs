using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Xml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using XLibur.Extensions;
using XLibur.Utils;
using static XLibur.Excel.IO.OpenXmlConst;
using static XLibur.Excel.XLWorkbook;
using Array = System.Array;

namespace XLibur.Excel.IO;

internal static class PivotTableDefinitionPartWriter2
{
    // Attribute names repeated across the pivot definition elements.
    private const string CountAttr = "count";
    private const string FieldAttr = "field";

    /// <summary>
    /// The OOXML attribute string for a strongly-typed OpenXml enum value, via the shared
    /// <see cref="EnumConverter"/> rather than a private string table of the writer's own.
    /// </summary>
    /// <remarks>
    /// Reads the string straight off the enum struct rather than wrapping it in an
    /// <c>EnumValue&lt;T&gt;</c> first. The wrapper allocates, and this runs once per axis item and
    /// once per pivot field item — tens of thousands of times on a large table's save.
    /// </remarks>
    private static string ToAttr<T>(T value) where T : struct, IEnumValue
        => value.Value;

    internal static void WriteContent(PivotTablePart pivotTablePart, XLPivotTable pt, SaveContext context)
    {
        using var xml = PartXmlWriter.Create(pivotTablePart);

        xml.WriteStartDocument();
        xml.WriteStartElement("pivotTableDefinition", Main2006SsNs);
        xml.WriteAttributeString("xmlns", Main2006SsNs);

        WritePivotTableAttributes(xml, pt, context);

        // Location
        xml.WriteStartElement("location", Main2006SsNs);
        xml.WriteAttribute("ref", pt.Area.ToString());
        xml.WriteAttribute("firstHeaderRow", pt.FirstHeaderRow);
        xml.WriteAttribute("firstDataRow", pt.FirstDataRow);
        xml.WriteAttribute("firstDataCol", pt.FirstDataCol);

        var filterArea = pt.Filters.GetSize();
        xml.WriteAttributeDefault("rowPageCount", filterArea.Height, 0);
        xml.WriteAttributeDefault("colPageCount", filterArea.Width, 0);
        xml.WriteEndElement(); // location

        WritePivotFields(xml, pt, context);

        WriteAxis(xml, pt.RowAxis, "rowFields", "rowItems");
        WriteAxis(xml, pt.ColumnAxis, "colFields", "colItems");

        WritePageFields(xml, pt);
        WriteDataFields(xml, pt, context);
        WriteFormats(xml, pt, context);
        WriteConditionalFormats(xml, pt);
        WriteChartFormats(xml, pt);
        WritePivotTableStyleInfo(xml, pt);
        WritePivotFilters(xml, pt);

        // Because extensions are pretty large, always write them.
        xml.WriteStartElement("extLst");

        // See [MS-XLSX] 2.2.4.5 Pivot Table
        xml.WriteStartElement("ext", Main2006SsNs);
        xml.WriteAttributeString("xmlns", "x14", null, X14Main2009SsNs);
        xml.WriteAttributeString("uri", "{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}");
        xml.WriteStartElement("pivotTableDefinition", X14Main2009SsNs);
        xml.WriteAttributeDefault("fillDownLabelsDefault", pt.FillDownLabelsDefault, false);
        xml.WriteAttributeOptional("altText", XmlEncoder.EncodeString(pt.Title));
        xml.WriteAttributeOptional("altTextSummary", XmlEncoder.EncodeString(pt.Description));
        xml.WriteAttribute("enableEdit", pt.EnableCellEditing);
        xml.WriteAttribute("hideValuesRow", !pt.ShowValuesRow);
        WriteExtensionConditionalFormats(xml, pt);
        xml.WriteEndElement(); // pivotTableDefinition
        xml.WriteEndElement(); // ext

        foreach (var extensionXml in pt.OtherExtensionsXml)
            new PivotTableDefinitionExtension(extensionXml).WriteTo(xml);

        xml.WriteEndElement(); // extList

        xml.WriteEndElement(); // pivotTableDefinition

        xml.Close();
    }

    private static void WritePivotTableAttributes(XmlWriter xml, XLPivotTable pt, SaveContext context)
    {
        xml.WriteAttribute("name", XmlEncoder.EncodeString(pt.Name));
        xml.WriteAttribute("cacheId", context.GetPivotCacheId(pt.PivotCache));

        // Not in PivotTableAttributes.All: derived from RowAxis/ColumnAxis rather than round-tripped
        // as stored state. See XLPivotTable.DataPosition.
        xml.WriteAttributeOptional("dataPosition", pt.DataPosition);

        foreach (var attribute in PivotTableAttributes.All)
            attribute.Write(xml, pt);
    }

    private static void WritePivotFields(XmlWriter xml, XLPivotTable pt, SaveContext context)
    {
        xml.WriteStartElement("pivotFields", Main2006SsNs);
        xml.WriteAttribute(CountAttr, pt.PivotFields.Count);

        foreach (var pf in pt.PivotFields)
        {
            xml.WriteStartElement("pivotField", Main2006SsNs);
            xml.WriteAttributeOptional("name", XmlEncoder.EncodeString(pf.Name));

            if (pf.Axis is not null)
                xml.WriteAttribute("axis", ToAttr(pf.Axis.Value.ToOpenXml()));

            xml.WriteAttributeDefault("dataField", pf.DataField, false);
            xml.WriteAttributeOptional("subtotalCaption", XmlEncoder.EncodeString(pf.SubtotalCaption));
            xml.WriteAttributeDefault("showDropDowns", pf.ShowDropDowns, true);
            xml.WriteAttributeDefault("hiddenLevel", pf.HiddenLevel, false);
            xml.WriteAttributeOptional("uniqueMemberProperty", XmlEncoder.EncodeString(pf.UniqueMemberProperty));
            xml.WriteAttributeDefault("compact", pf.Compact, true);
            xml.WriteAttributeDefault("allDrilled", pf.AllDrilled, false);
            xml.WriteAttributeOptional("numFmtId", context.GetNumberFormat(pf.NumberFormatValue));
            xml.WriteAttributeDefault("outline", pf.Outline, true);
            xml.WriteAttributeDefault("subtotalTop", pf.SubtotalTop, true);
            xml.WriteAttributeDefault("dragToRow", pf.DragToRow, true);
            xml.WriteAttributeDefault("dragToCol", pf.DragToColumn, true);
            xml.WriteAttributeDefault("multipleItemSelectionAllowed", pf.MultipleItemSelectionAllowed, false);
            xml.WriteAttributeDefault("dragToPage", pf.DragToPage, true);
            xml.WriteAttributeDefault("dragToData", pf.DragToData, true);
            xml.WriteAttributeDefault("dragOff", pf.DragOff, true);
            xml.WriteAttributeDefault("showAll", pf.ShowAll, true);
            xml.WriteAttributeDefault("insertBlankRow", pf.InsertBlankRow, false);
            xml.WriteAttributeDefault("serverField", pf.ServerField, false);
            xml.WriteAttributeDefault("insertPageBreak", pf.InsertPageBreak, false);
            xml.WriteAttributeDefault("autoShow", pf.AutoShow, false);
            xml.WriteAttributeDefault("topAutoShow", pf.TopAutoShow, true);
            xml.WriteAttributeDefault("hideNewItems", pf.HideNewItems, false);
            xml.WriteAttributeDefault("measureFilter", pf.MeasureFilter, false);
            xml.WriteAttributeDefault("includeNewItemsInFilter", pf.IncludeNewItemsInFilter, false);
            xml.WriteAttributeDefault("itemPageCount", pf.ItemPageCount, 10);
            if (pf.SortType != XLPivotSortType.Default)
                xml.WriteAttribute("sortType", ToAttr(pf.SortType.ToOpenXml()));

            xml.WriteAttributeOptional("dataSourceSort", pf.DataSourceSort);
            xml.WriteAttributeDefault("nonAutoSortDefault", pf.NonAutoSortDefault, false);
            xml.WriteAttributeOptional("rankBy", pf.RankBy);
            WriteSubtotalAttributes(xml, pf.Subtotals);
            xml.WriteAttributeDefault("showPropCell", pf.ShowPropCell, false);
            xml.WriteAttributeDefault("showPropTip", pf.ShowPropTip, false);
            xml.WriteAttributeDefault("showPropAsCaption", pf.ShowPropAsCaption, false);
            xml.WriteAttributeDefault("defaultAttributeDrillState", pf.DefaultAttributeDrillState, false);

            WritePivotFieldItems(xml, pf);

            if (pf.AutoSortScope is { } autoSortScope)
            {
                xml.WriteStartElement("autoSortScope", Main2006SsNs);
                WritePivotArea(xml, autoSortScope);
                xml.WriteEndElement(); // autoSortScope
            }

            WritePivotFieldExtensions(xml, pf);

            xml.WriteEndElement();
        }

        xml.WriteEndElement(); // pivotFields
    }

    private static void WriteSubtotalAttributes(XmlWriter xml, IReadOnlyCollection<XLSubtotalFunction> subtotals)
    {
        xml.WriteAttributeDefault("defaultSubtotal", subtotals.Contains(XLSubtotalFunction.Automatic), true);
        xml.WriteAttributeDefault("sumSubtotal", subtotals.Contains(XLSubtotalFunction.Sum), false);
        xml.WriteAttributeDefault("countASubtotal", subtotals.Contains(XLSubtotalFunction.Count), false);
        xml.WriteAttributeDefault("avgSubtotal", subtotals.Contains(XLSubtotalFunction.Average), false);
        xml.WriteAttributeDefault("maxSubtotal", subtotals.Contains(XLSubtotalFunction.Maximum), false);
        xml.WriteAttributeDefault("minSubtotal", subtotals.Contains(XLSubtotalFunction.Minimum), false);
        xml.WriteAttributeDefault("productSubtotal", subtotals.Contains(XLSubtotalFunction.Product), false);
        xml.WriteAttributeDefault("countSubtotal", subtotals.Contains(XLSubtotalFunction.CountNumbers), false);
        xml.WriteAttributeDefault("stdDevSubtotal", subtotals.Contains(XLSubtotalFunction.StandardDeviation), false);
        xml.WriteAttributeDefault("stdDevPSubtotal", subtotals.Contains(XLSubtotalFunction.PopulationStandardDeviation), false);
        xml.WriteAttributeDefault("varSubtotal", subtotals.Contains(XLSubtotalFunction.Variance), false);
        xml.WriteAttributeDefault("varPSubtotal", subtotals.Contains(XLSubtotalFunction.PopulationVariance), false);
    }

    private static void WritePivotFieldItems(XmlWriter xml, XLPivotTableField pf)
    {
        if (pf.Items.Count > 0)
        {
            xml.WriteStartElement("items", Main2006SsNs);
            xml.WriteAttribute(CountAttr, pf.Items.Count);
            foreach (var pfItem in pf.Items)
            {
                xml.WriteStartElement("item", Main2006SsNs);
                xml.WriteAttributeOptional("n", XmlEncoder.EncodeString(pfItem.ItemUserCaption));
                if (pfItem.ItemType != XLPivotItemType.Data)
                    xml.WriteAttribute("t", ToAttr(pfItem.ItemType.ToOpenXml()));

                xml.WriteAttributeDefault("h", pfItem.Hidden, false);
                xml.WriteAttributeDefault("s", pfItem.ValueIsString, false);
                xml.WriteAttributeDefault("sd", pfItem.ShowDetails, true);
                xml.WriteAttributeDefault("f", pfItem.CalculatedMember, false);
                xml.WriteAttributeDefault("m", pfItem.Missing, false);
                xml.WriteAttributeDefault("c", pfItem.ApproximatelyHasChildren, false);
                xml.WriteAttributeOptional("x", pfItem.ItemIndex);
                xml.WriteAttributeDefault("d", pfItem.Details, false);
                xml.WriteAttributeDefault("e", pfItem.DrillAcrossAttributes, true);
                xml.WriteEndElement(); // item
            }

            xml.WriteEndElement(); // items
        }
    }

    private static void WritePivotFieldExtensions(XmlWriter xml, XLPivotTableField pf)
    {
        if (pf.RepeatItemLabels)
        {
            xml.WriteStartElement("extLst");
            xml.WriteStartElement("ext");
            xml.WriteAttributeString("uri", "{2946ED86-A175-432a-8AC1-64E0C546D7DE}");
            xml.WriteStartElement("pivotField", X14Main2009SsNs);
            xml.WriteAttributeDefault("fillDownLabels", pf.RepeatItemLabels, false);
            xml.WriteEndElement(); // pivotField
            xml.WriteEndElement(); // ext
            xml.WriteEndElement(); // extLst
        }
    }

    private static void WritePageFields(XmlWriter xml, XLPivotTable pt)
    {
        var filterFields = pt.Filters.Fields;
        if (filterFields.Count > 0)
        {
            xml.WriteStartElement("pageFields", Main2006SsNs);
            xml.WriteAttribute(CountAttr, filterFields.Count);
            foreach (var filterField in filterFields)
            {
                xml.WriteStartElement("pageField", Main2006SsNs);
                xml.WriteAttribute("fld", filterField.Field);
                xml.WriteAttributeOptional("item", filterField.ItemIndex);
                xml.WriteAttributeOptional("hier", filterField.HierarchyIndex);
                xml.WriteAttributeOptional("name", XmlEncoder.EncodeString(filterField.HierarchyUniqueName));
                xml.WriteAttributeOptional("cap", XmlEncoder.EncodeString(filterField.HierarchyDisplayName));
                xml.WriteEndElement(); // pageField
            }

            xml.WriteEndElement(); // pageFields
        }
    }

    private static void WriteDataFields(XmlWriter xml, XLPivotTable pt, SaveContext context)
    {
        if (pt.DataFields.Count > 0)
        {
            xml.WriteStartElement("dataFields", Main2006SsNs);
            xml.WriteAttribute(CountAttr, pt.DataFields.Count);
            foreach (var dataField in pt.DataFields)
            {
                xml.WriteStartElement("dataField", Main2006SsNs);
                xml.WriteAttributeOptional("name", XmlEncoder.EncodeString(dataField.DataFieldName));
                xml.WriteAttribute("fld", dataField.Field);
                if (dataField.Subtotal != XLPivotSummary.Sum)
                    xml.WriteAttribute("subtotal", ToAttr(dataField.Subtotal.ToOpenXml()));

                if (dataField.ShowDataAsFormat != XLPivotCalculation.Normal)
                    xml.WriteAttribute("showDataAs", ToAttr(dataField.ShowDataAsFormat.ToOpenXml()));

                xml.WriteAttributeDefault("baseField", dataField.BaseField, -1);
                xml.WriteAttributeDefault("baseItem", dataField.BaseItem, 1048832);
                xml.WriteAttributeOptional("numFmtId", context.GetNumberFormat(dataField.NumberFormatValue));

                xml.WriteEndElement(); // dataField
            }

            xml.WriteEndElement(); // dataFields
        }
    }

    private static void WriteFormats(XmlWriter xml, XLPivotTable pt, SaveContext context)
    {
        if (pt.Formats.Count > 0)
        {
            xml.WriteStartElement("formats", Main2006SsNs);
            xml.WriteAttribute(CountAttr, pt.Formats.Count);
            foreach (var format in pt.Formats)
            {
                xml.WriteStartElement("format", Main2006SsNs);
                if (format.Action != XLPivotFormatAction.Formatting)
                    xml.WriteAttribute("action", ToAttr(format.Action.ToOpenXml()));

                // DxfId is optional.
                if (format.UnchangedLoadedDxfXml is { } loadedDxfXml)
                    xml.WriteAttribute("dxfId", context.LoadedDxfIds[loadedDxfXml]);
                else if (format.DxfStyleValue != XLStyleValue.Default)
                    xml.WriteAttribute("dxfId", context.DifferentialFormats[format.DxfStyleValue]);

                var pivotArea = format.PivotArea;
                WritePivotArea(xml, pivotArea);
                xml.WriteEndElement(); // format
            }
            xml.WriteEndElement(); // formats
        }
    }

    /// <summary>
    /// Write the <c>chartFormats</c> collection. Sits between <c>conditionalFormats</c> and
    /// <c>pivotTableStyleInfo</c>, which is where the schema sequence puts it.
    /// </summary>
    private static void WriteChartFormats(XmlWriter xml, XLPivotTable pt)
    {
        if (pt.ChartFormats.Count == 0)
            return;

        xml.WriteStartElement("chartFormats", Main2006SsNs);
        xml.WriteAttribute(CountAttr, pt.ChartFormats.Count);
        foreach (var chartFormat in pt.ChartFormats)
        {
            xml.WriteStartElement("chartFormat", Main2006SsNs);

            // chart and format are required, so they are written even at their default value.
            xml.WriteAttribute("chart", chartFormat.Chart);
            xml.WriteAttribute("format", chartFormat.Format);
            xml.WriteAttributeDefault("series", chartFormat.Series, false);

            WritePivotArea(xml, chartFormat.PivotArea);
            xml.WriteEndElement(); // chartFormat
        }

        xml.WriteEndElement(); // chartFormats
    }

    /// <summary>
    /// Write the <c>filters</c> collection. Sits after <c>pivotTableStyleInfo</c>, which is
    /// where the schema sequence puts it — not next to <c>formats</c>, despite the name.
    /// </summary>
    private static void WritePivotFilters(XmlWriter xml, XLPivotTable pt)
    {
        if (pt.PivotFilters.Count == 0)
            return;

        xml.WriteStartElement("filters", Main2006SsNs);
        xml.WriteAttribute(CountAttr, pt.PivotFilters.Count);
        foreach (var pivotFilter in pt.PivotFilters)
        {
            xml.WriteStartElement("filter", Main2006SsNs);

            // fld, id and type are required, so they are written even at their default value.
            xml.WriteAttribute("fld", pivotFilter.Field);
            xml.WriteAttributeOptional("mpFld", pivotFilter.MemberPropertyField);
            xml.WriteAttribute("type", pivotFilter.Type);
            xml.WriteAttributeDefault("evalOrder", pivotFilter.EvaluationOrder, 0);
            xml.WriteAttribute("id", pivotFilter.Id);
            xml.WriteAttributeOptional("iMeasureHier", pivotFilter.MeasureHierarchy);
            xml.WriteAttributeOptional("iMeasureFld", pivotFilter.MeasureField);
            xml.WriteAttributeOptional("name", XmlEncoder.EncodeString(pivotFilter.Name));
            xml.WriteAttributeOptional("description", XmlEncoder.EncodeString(pivotFilter.Description));
            xml.WriteAttributeOptional("stringValue1", XmlEncoder.EncodeString(pivotFilter.StringValue1));
            xml.WriteAttributeOptional("stringValue2", XmlEncoder.EncodeString(pivotFilter.StringValue2));

            WriteAutoFilter(xml, pivotFilter.AutoFilter);

            xml.WriteEndElement(); // filter
        }

        xml.WriteEndElement(); // filters
    }

    /// <summary>
    /// Write the <c>autoFilter</c> child of a pivot filter.
    /// </summary>
    /// <remarks>
    /// Built as a DOM element and streamed into the writer, rather than written attribute by
    /// attribute, so that the criteria have a single writer shared with worksheet autofilters
    /// instead of one per part. This part is streamed for the sake of the thousands of items a
    /// pivot table definition holds; a handful of filters is not where that matters.
    /// </remarks>
    private static void WriteAutoFilter(XmlWriter xml, XLPivotAutoFilter pivotAutoFilter)
    {
        var autoFilter = new AutoFilter();
        if (pivotAutoFilter.Reference is { } reference)
            autoFilter.Reference = reference;

        foreach (var column in pivotAutoFilter.Columns)
            autoFilter.Append(FilterColumnCriteriaWriter.Write(column));

        // Schema order puts both after the filterColumn children.
        if (pivotAutoFilter.SortStateXml is { } sortStateXml)
            autoFilter.Append(new SortState(sortStateXml));

        if (pivotAutoFilter.ExtensionListXml is { } extensionListXml)
            autoFilter.Append(new ExtensionList(extensionListXml));

        // The SDK writes a detached element with its own prefix, so this goes out as
        // `x:autoFilter` with a declaration of its own rather than picking up the default
        // namespace already in scope. Redundant, but the same namespace, and the same shape the
        // preserved sub-tree produced before it was modelled.
        autoFilter.WriteTo(xml);
    }

    private static void WriteConditionalFormats(XmlWriter xml, XLPivotTable pt)
    {
        // Pivot table CF only specifies what should be formatted in PT. The actual CF
        // specification is in sheet:conditionalFormatting that with a flag Pivot="1"
        // and matching priority.
        if (pt.ConditionalFormats.Count > 0)
        {
            xml.WriteStartElement("conditionalFormats", Main2006SsNs);
            xml.WriteAttribute(CountAttr, pt.ConditionalFormats.Count);
            foreach (var conditionalFormat in pt.ConditionalFormats)
                WriteConditionalFormat(xml, conditionalFormat);

            xml.WriteEndElement(); // conditionalFormats
        }
    }

    private static void WriteConditionalFormat(XmlWriter xml, XLPivotConditionalFormat conditionalFormat)
    {
        xml.WriteStartElement("conditionalFormat", Main2006SsNs);
        WriteConditionalFormatScopeAndType(xml, conditionalFormat.Scope, conditionalFormat.Type);
        xml.WriteAttribute("priority", conditionalFormat.Format.Priority);
        WriteConditionalFormatAreas(xml, Main2006SsNs, conditionalFormat.Areas);
        xml.WriteEndElement(); // conditionalFormat
    }

    /// <summary>
    /// Write the <c>x14:conditionalFormats</c> list of the pivot table's <c>x14</c> extension: its link,
    /// by rule id, to each rule the sheet keeps only in the sheet's <c>x14</c> extension, marked
    /// <c>pivot="1"</c>. The sheet writes such a rule back as it was loaded, id included, with the
    /// priority that numbers it among all the sheet's rules (#552), and it is written before its pivot
    /// tables. So each entry names the rule by its loaded id and the priority the sheet just wrote.
    /// </summary>
    private static void WriteExtensionConditionalFormats(XmlWriter xml, XLPivotTable pt)
    {
        if (pt.ExtensionConditionalFormats.Count == 0)
            return;

        var sheetFormats = ((XLWorksheet)pt.Worksheet).ConditionalFormats;
        xml.WriteStartElement("conditionalFormats", X14Main2009SsNs);
        xml.WriteAttribute(CountAttr, pt.ExtensionConditionalFormats.Count);
        foreach (var conditionalFormat in pt.ExtensionConditionalFormats)
        {
            xml.WriteStartElement("conditionalFormat", X14Main2009SsNs);
            WriteConditionalFormatScopeAndType(xml, conditionalFormat.Scope, conditionalFormat.Type);

            // A rule the sheet does not hold names no rule either way, so it keeps its loaded priority.
            if (sheetFormats.TryGetExtensionRulePriority(conditionalFormat.RuleId, out var priority))
                xml.WriteAttribute("priority", priority);
            else
                xml.WriteAttribute("priority", conditionalFormat.Priority);
            xml.WriteAttribute("id", conditionalFormat.RuleId);
            WriteConditionalFormatAreas(xml, X14Main2009SsNs, conditionalFormat.Areas);
            xml.WriteEndElement(); // conditionalFormat
        }

        xml.WriteEndElement(); // conditionalFormats
    }

    private static void WriteConditionalFormatScopeAndType(XmlWriter xml, XLPivotCfScope scope, XLPivotCfRuleType type)
    {
        if (scope != XLPivotCfScope.SelectedCells)
            xml.WriteAttribute("scope", ToAttr(scope.ToOpenXml()));

        if (type != XLPivotCfRuleType.None)
            xml.WriteAttribute("type", ToAttr(type.ToOpenXml()));
    }

    /// <summary>
    /// Write a conditional format's <c>pivotAreas</c>, in <paramref name="ns"/>. The <c>pivotArea</c>
    /// children are in the main namespace in both lists.
    /// </summary>
    private static void WriteConditionalFormatAreas(XmlWriter xml, string ns, IReadOnlyList<XLPivotArea> areas)
    {
        xml.WriteStartElement("pivotAreas", ns);
        xml.WriteAttribute(CountAttr, areas.Count);
        foreach (var pivotArea in areas)
            WritePivotArea(xml, pivotArea);

        xml.WriteEndElement(); // pivotAreas
    }

    private static void WritePivotTableStyleInfo(XmlWriter xml, XLPivotTable pt)
    {
        var hasDefaultTheme =
            pt is { Theme: XLPivotTableTheme.None, CustomThemeName: null, ShowRowHeaders: false, ShowColumnHeaders: false, ShowRowStripes: false, ShowColumnStripes: false, ShowLastColumn: false };
        if (!hasDefaultTheme)
        {
            xml.WriteStartElement("pivotTableStyleInfo", Main2006SsNs);
            if (pt.CustomThemeName is { } customThemeName)
                xml.WriteAttribute("name", XmlEncoder.EncodeString(customThemeName));
            else if (pt.Theme != XLPivotTableTheme.None)
                xml.WriteAttribute("name", pt.Theme.ToString());

            xml.WriteAttributeDefault("showRowHeaders", pt.ShowRowHeaders, false);
            xml.WriteAttributeDefault("showColHeaders", pt.ShowColumnHeaders, false);
            xml.WriteAttributeDefault("showRowStripes", pt.ShowRowStripes, false);
            xml.WriteAttributeDefault("showColStripes", pt.ShowColumnStripes, false);
            xml.WriteAttributeDefault("showLastColumn", pt.ShowLastColumn, false);
            xml.WriteEndElement(); // pivotTableStyleInfo
        }
    }

    private static void WriteAxis(XmlWriter xml, XLPivotTableAxis axis, string fieldsElement, string itemsElement)
    {
        if (axis.Fields.Count > 0)
        {
            xml.WriteStartElement(fieldsElement, Main2006SsNs);
            xml.WriteAttribute(CountAttr, axis.Fields.Count);
            foreach (var axisField in axis.Fields)
            {
                xml.WriteStartElement(FieldAttr, Main2006SsNs);
                xml.WriteAttribute("x", axisField.Value);
                xml.WriteEndElement();
            }

            xml.WriteEndElement(); // rowFields
        }

        if (axis.Items.Count > 0)
            WriteAxisItems(xml, axis, itemsElement);
    }

    private static void WriteAxisItems(XmlWriter xml, XLPivotTableAxis axis, string itemsElement)
    {
        xml.WriteStartElement(itemsElement, Main2006SsNs);
        xml.WriteAttribute(CountAttr, axis.Items.Count);

        IReadOnlyList<int> previous = Array.Empty<int>();
        foreach (var axisItem in axis.Items)
        {
            xml.WriteStartElement("i", Main2006SsNs);
            if (axisItem.ItemType != XLPivotItemType.Data)
                xml.WriteAttribute("t", ToAttr(axisItem.ItemType.ToOpenXml()));

            // 'r' attribute means repeat data from previous axis item.
            var r = RepeatedFieldItemCount(previous, axisItem.FieldItem);

            xml.WriteAttributeDefault("r", r, 0);
            xml.WriteAttributeDefault("i", axisItem.DataItem, 0); // Data field index

            foreach (var fieldItem in axisItem.FieldItem.Skip(r))
            {
                xml.WriteStartElement("x", Main2006SsNs);
                xml.WriteAttributeDefault("v", fieldItem, 0);
                xml.WriteEndElement(); // x
            }

            xml.WriteEndElement(); // i
            previous = axisItem.FieldItem;
        }

        xml.WriteEndElement();
    }

    /// <summary>
    /// The number of leading field items <paramref name="fieldItem"/> repeats from the previous axis item,
    /// always leaving at least one to write.
    /// </summary>
    private static int RepeatedFieldItemCount(IReadOnlyList<int> previous, List<int> fieldItem)
    {
        var r = 0;
        var maxPrefixLen = Math.Min(previous.Count, fieldItem.Count);
        while (r < maxPrefixLen && previous[r] == fieldItem[r])
            r++;

        // It seems that Excel always has at least one <x> element, not sure if necessary,
        // but it makes xml comparisons far easier. This is common for non-data type items.
        if (r > 0 && r == fieldItem.Count)
            r--;

        return r;
    }

    private static void WritePivotArea(XmlWriter xml, XLPivotArea pivotArea)
    {
        xml.WriteStartElement("pivotArea", Main2006SsNs);
        xml.WriteAttributeOptional(FieldAttr, pivotArea.Field?.Value);
        if (pivotArea.Type != XLPivotAreaType.Normal)
            xml.WriteAttribute("type", ToAttr(pivotArea.Type.ToOpenXml()));

        xml.WriteAttributeDefault("dataOnly", pivotArea.DataOnly, true);
        xml.WriteAttributeDefault("labelOnly", pivotArea.LabelOnly, false);
        xml.WriteAttributeDefault("grandRow", pivotArea.GrandRow, false);
        xml.WriteAttributeDefault("grandCol", pivotArea.GrandCol, false);
        xml.WriteAttributeDefault("cacheIndex", pivotArea.CacheIndex, false);
        xml.WriteAttributeDefault("outline", pivotArea.Outline, true);
        if (pivotArea.Offset is not null)
            xml.WriteAttribute("offset", pivotArea.Offset.ToString()!);

        xml.WriteAttributeDefault("collapsedLevelsAreSubtotals", pivotArea.CollapsedLevelsAreSubtotals, false);
        if (pivotArea.Axis is not null)
            xml.WriteAttribute("axis", ToAttr(pivotArea.Axis.Value.ToOpenXml()));

        xml.WriteAttributeOptional("fieldPosition", pivotArea.FieldPosition);

        if (pivotArea.References.Count > 0)
        {
            xml.WriteStartElement("references", Main2006SsNs);
            xml.WriteAttribute(CountAttr, pivotArea.References.Count);
            foreach (var reference in pivotArea.References)
            {
                xml.WriteStartElement("reference", Main2006SsNs);
                xml.WriteAttributeOptional(FieldAttr, reference.Field);
                xml.WriteAttribute(CountAttr, reference.FieldItems.Count);
                xml.WriteAttributeDefault("selected", reference.Selected, true);
                xml.WriteAttributeDefault("byPosition", reference.ByPosition, false);
                xml.WriteAttributeDefault("relative", reference.Relative, false);
                var subtotals = reference.Subtotals;
                xml.WriteAttributeDefault("defaultSubtotal", subtotals.Contains(XLSubtotalFunction.Automatic), false);
                xml.WriteAttributeDefault("sumSubtotal", subtotals.Contains(XLSubtotalFunction.Sum), false);
                xml.WriteAttributeDefault("countASubtotal", subtotals.Contains(XLSubtotalFunction.Count), false);
                xml.WriteAttributeDefault("avgSubtotal", subtotals.Contains(XLSubtotalFunction.Average), false);
                xml.WriteAttributeDefault("maxSubtotal", subtotals.Contains(XLSubtotalFunction.Maximum), false);
                xml.WriteAttributeDefault("minSubtotal", subtotals.Contains(XLSubtotalFunction.Minimum), false);
                xml.WriteAttributeDefault("productSubtotal", subtotals.Contains(XLSubtotalFunction.Product), false);
                xml.WriteAttributeDefault("countSubtotal", subtotals.Contains(XLSubtotalFunction.CountNumbers), false);
                xml.WriteAttributeDefault("stdDevSubtotal", subtotals.Contains(XLSubtotalFunction.StandardDeviation), false);
                xml.WriteAttributeDefault("stdDevPSubtotal", subtotals.Contains(XLSubtotalFunction.PopulationStandardDeviation), false);
                xml.WriteAttributeDefault("varSubtotal", subtotals.Contains(XLSubtotalFunction.Variance), false);
                xml.WriteAttributeDefault("varPSubtotal", subtotals.Contains(XLSubtotalFunction.PopulationVariance), false);

                foreach (var fieldItem in reference.FieldItems)
                {
                    xml.WriteStartElement("x", Main2006SsNs);
                    xml.WriteAttribute("v", fieldItem);
                    xml.WriteEndElement(); // x
                }

                xml.WriteEndElement(); // reference
            }

            xml.WriteEndElement(); // references
        }

        xml.WriteEndElement(); // pivotArea
    }

}
