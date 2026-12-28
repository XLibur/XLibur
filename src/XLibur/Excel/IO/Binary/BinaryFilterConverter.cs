using System.Globalization;

namespace XLibur.Excel.IO.Binary;

/// <summary>Writes the filters and the sort of a sheet or of a table, whose records are the same.</summary>
internal static class BinaryFilterConverter
{
    internal static readonly string[] IconSets =
    [
        "3Arrows", "3ArrowsGray", "3Flags", "3TrafficLights1", "3TrafficLights2", "3Signs", "3Symbols", "3Symbols2",
        "4Arrows", "4ArrowsGray", "4RedToBlack", "4Rating", "4TrafficLights", "5Arrows", "5ArrowsGray", "5Rating",
        "5Quarters", "3Stars", "3Triangles", "5Boxes",
    ];

    private static readonly string?[] Operators =
        [null, "lessThan", "equal", "lessThanOrEqual", "greaterThan", "notEqual", "greaterThanOrEqual"];

    private static readonly string[] DateGroups = ["year", "month", "day", "hour", "minute", "second"];

    private static readonly string[] SortKeys = ["value", "cellColor", "fontColor", "icon"];

    private const int FirstDynamicDate = 8;

    /// <summary>The dynamic filters from <see cref="FirstDynamicDate"/> on.</summary>
    private static readonly string[] DynamicDates =
    [
        "tomorrow", "today", "yesterday", "nextWeek", "thisWeek", "lastWeek", "nextMonth", "thisMonth", "lastMonth",
        "nextQuarter", "thisQuarter", "lastQuarter", "nextYear", "thisYear", "lastYear", "yearToDate", "Q1", "Q2", "Q3",
        "Q4", "M1", "M2", "M3", "M4", "M5", "M6", "M7", "M8", "M9", "M10", "M11", "M12",
    ];

    /// <summary>Writes the current record when it is one of a filter or a sort. Returns false for any other.</summary>
    internal static bool TryConvert(BinaryRecordReader reader, BinaryXmlWriter xml)
    {
        var record = reader.Record;
        switch (reader.Type)
        {
            case BinaryRecordType.BeginAFilter:
                xml.Open("autoFilter", BinaryRecordType.EndAFilter);
                xml.Attribute("ref", record.Range());
                return true;
            case BinaryRecordType.BeginFilterColumn:
                xml.Open("filterColumn", BinaryRecordType.EndFilterColumn);
                xml.Attribute("colId", record.UInt32());
                var button = record.UInt16();
                xml.Flag("hiddenButton", (button & 1) != 0);
                xml.Flag("showButton", (button & 2) == 0, defaultValue: true);
                return true;
            case BinaryRecordType.BeginFilters:
                xml.Open("filters", BinaryRecordType.EndFilters);
                xml.Flag("blank", record.Boolean32());
                return true;
            case BinaryRecordType.Filter:
                xml.Start("filter");
                xml.Attribute("val", record.Text());
                xml.End();
                return true;
            case BinaryRecordType.AFilterDateGroupItem:
                ConvertDateGroup(ref record, xml);
                return true;
            case BinaryRecordType.ColorFilter:
                xml.Start("colorFilter");
                xml.FormatIndex("dxfId", record.UInt32());
                xml.Flag("cellColor", record.Boolean32(), defaultValue: true);
                xml.End();
                return true;
            case BinaryRecordType.IconFilter:
                ConvertIconFilter(ref record, xml);
                return true;
            case BinaryRecordType.Top10Filter:
                ConvertTop10(ref record, xml);
                return true;
            case BinaryRecordType.DynamicFilter:
                ConvertDynamicFilter(ref record, xml);
                return true;
            case BinaryRecordType.BeginCustomFilters:
                xml.Open("customFilters", BinaryRecordType.EndCustomFilters);
                xml.Flag("and", record.Boolean32());
                return true;
            case BinaryRecordType.CustomFilter:
                ConvertCustomFilter(ref record, xml);
                return true;
            case BinaryRecordType.BeginSortState:
                xml.Open("sortState", BinaryRecordType.EndSortState);
                var sort = record.UInt16();
                xml.Flag("columnSort", (sort & 1) != 0);
                xml.Flag("caseSensitive", (sort & 2) != 0);
                if ((sort & 4) != 0)
                    xml.Attribute("sortMethod", "stroke");

                xml.Attribute("ref", record.Range());
                return true;
            case BinaryRecordType.BeginSortCond:
                ConvertSortCondition(ref record, xml);
                return true;
            case BinaryRecordType.EndAFilter or BinaryRecordType.EndFilterColumn or BinaryRecordType.EndFilters
                or BinaryRecordType.EndCustomFilters or BinaryRecordType.EndSortState:
                xml.Close(reader.Type);
                return true;
            default:
                return false;
        }
    }

    private static void ConvertDateGroup(ref BinaryRecord record, BinaryXmlWriter xml)
    {
        const int day = 2;
        var year = record.UInt16();
        var month = record.UInt16();
        var dayOfMonth = record.UInt32();
        var hour = record.UInt16();
        var minute = record.UInt16();
        var second = record.UInt16();
        _ = record.Bytes(6);
        var group = record.UInt32();
        if (BinaryXmlWriter.NameOf(DateGroups, group) is not { } name)
            throw record.Malformed("a filter groups dates by an unknown unit");

        xml.Start("dateGroupItem");
        xml.Attribute("year", year);
        if (group > 0)
            xml.Attribute("month", month);
        if (group >= day)
            xml.Attribute("day", dayOfMonth);
        if (group > day)
            xml.Attribute("hour", hour);
        if (group > day + 1)
            xml.Attribute("minute", minute);
        if (group > day + 2)
            xml.Attribute("second", second);

        xml.Attribute("dateTimeGrouping", name);
        xml.End();
    }

    private static void ConvertIconFilter(ref BinaryRecord record, BinaryXmlWriter xml)
    {
        var iconSet = record.UInt32();
        var icon = record.Int32();
        xml.Start("iconFilter");
        xml.Attribute("iconSet", BinaryXmlWriter.NameOf(IconSets, iconSet) ?? IconSets[0]);
        if (icon >= 0)
            xml.Attribute("iconId", icon);

        xml.End();
    }

    private static void ConvertTop10(ref BinaryRecord record, BinaryXmlWriter xml)
    {
        var flags = record.Byte();
        var value = record.Double();
        xml.Start("top10");
        xml.Flag("top", (flags & 1) != 0, defaultValue: true);
        xml.Flag("percent", (flags & 2) != 0);
        xml.Attribute("val", value);
        if ((flags & 4) != 0)
            xml.Attribute("filterVal", record.Double());

        xml.End();
    }

    private static void ConvertDynamicFilter(ref BinaryRecord record, BinaryXmlWriter xml)
    {
        const int firstWithoutValue = 0x18;
        var type = record.UInt32();
        var isApplied = (record.UInt32() & 1) != 0;
        var name = type switch
        {
            1 => "aboveAverage",
            2 => "belowAverage",
            >= FirstDynamicDate => BinaryXmlWriter.NameOf(DynamicDates, type - FirstDynamicDate),
            _ => null,
        };

        xml.Start("dynamicFilter");
        xml.Attribute("type", name ?? "null");
        if (isApplied && type < firstWithoutValue)
        {
            xml.Attribute("val", record.Double());
            if (type >= FirstDynamicDate)
                xml.Attribute("maxVal", record.Double());
        }

        xml.End();
    }

    private static void ConvertCustomFilter(ref BinaryRecord record, BinaryXmlWriter xml)
    {
        const int number = 4;
        const int text = 6;
        const int logical = 8;
        var type = record.Byte();
        var operation = record.Byte();
        string value;
        switch (type)
        {
            case number:
                value = record.Double().ToString("R", CultureInfo.InvariantCulture);
                break;
            case text:
                _ = record.Bytes(8);
                value = record.Text();
                break;
            case logical:
                value = record.Byte() != 0 ? "TRUE" : "FALSE";
                break;
            default:
                value = " ";
                break;
        }

        var name = operation < Operators.Length ? Operators[operation] : null;
        xml.Start("customFilter");
        if (name != "equal")
            xml.Attribute("operator", name);

        xml.Attribute("val", value);
        xml.End();
    }

    private static void ConvertSortCondition(ref BinaryRecord record, BinaryXmlWriter xml)
    {
        const int byValue = 0;
        const int byIcon = 3;
        var flags = record.UInt16();
        var range = record.Range();
        var first = record.UInt32();
        var second = record.UInt32();
        var customList = record.NullableText();
        var key = (flags >> 1) & 0xF;

        xml.Start("sortCondition");
        xml.Flag("descending", (flags & 1) != 0);
        if (key != byValue)
            xml.Attribute("sortBy", BinaryXmlWriter.NameOf(SortKeys, (uint)key));

        xml.Attribute("ref", range);
        if (!string.IsNullOrEmpty(customList))
            xml.Attribute("customList", customList);

        if (key == byIcon)
        {
            xml.Attribute("iconSet", BinaryXmlWriter.NameOf(IconSets, first));
            xml.Attribute("iconId", second);
        }
        else if (key != byValue)
        {
            xml.FormatIndex("dxfId", first);
        }

        xml.End();
    }
}
