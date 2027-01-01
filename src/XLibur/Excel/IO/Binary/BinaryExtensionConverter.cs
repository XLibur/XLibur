using System;
using System.Collections.Generic;
using System.Globalization;
using XLibur.Excel.Coordinates;

namespace XLibur.Excel.IO.Binary;

/// <summary>
/// Writes the extensions of a sheet that Excel 2010 brought: the conditional formats and the data
/// validations that need more than the original ones have, such as a reference to another sheet, and the
/// sparklines.
/// </summary>
/// <remarks>Each kind lies between a pair of records of its own, which ends the element of the kind.</remarks>
internal sealed class BinaryExtensionConverter(
    BinaryXmlWriter xml, BinaryFormulaReader formulas, BinaryRuleConverter rules, BinaryStyles styles)
{
    private const string ConditionalFormatExtension = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}";
    private const string DataValidationExtension = "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}";
    private const string SparklineExtension = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}";

    private static readonly string[] BarDirections = ["context", "leftToRight", "rightToLeft"];
    private static readonly string[] AxisPositions = ["automatic", "middle", "none"];
    private static readonly string[] SparklineTypes = ["line", "column", "stacked"];
    private static readonly string[] EmptyCells = ["zero", "gap", "span"];

    private bool _isStarted;

    /// <summary>The ranges of the conditional format being read, which its element ends with.</summary>
    private Area[] _ranges = [];

    /// <summary>The elements of the colours the data bar being read has, in the order of their records.</summary>
    private readonly Queue<string> _barColors = [];

    /// <summary>
    /// Converts the extension the current record begins, to its end. Returns false for a record that
    /// begins none.
    /// </summary>
    internal bool TryConvert(BinaryRecordReader reader)
    {
        switch (reader.Type)
        {
            case BinaryRecordType.BeginConditionalFormatting14:
                ConvertAll(reader, ConditionalFormatExtension, "conditionalFormattings", ConvertConditionalFormatRecord);
                return true;
            case BinaryRecordType.DVal14:
                ConvertAll(reader, DataValidationExtension, "dataValidations", ConvertValidationRecord);
                return true;
            case BinaryRecordType.BeginSparklineGroup:
                ConvertAll(reader, SparklineExtension, "sparklineGroups", ConvertSparklineRecord);
                return true;
            default:
                return false;
        }
    }

    /// <remarks>
    /// The extensions end the sheet, so the element that holds them all is left for the end of the
    /// document.
    /// </remarks>
    private void ConvertAll(BinaryRecordReader reader, string uri, string element, Action<BinaryRecordReader> convert)
    {
        if (!_isStarted)
            xml.Start("extLst");

        _isStarted = true;
        xml.Start("ext");
        xml.Attribute("uri", uri);
        xml.OpenX14(element, BinaryRecordType.FRTEnd);
        do
        {
            convert(reader);
        } while (reader.Read() && reader.Type != BinaryRecordType.FRTEnd);

        xml.Close(BinaryRecordType.FRTEnd);
        xml.End();
    }

    private void ConvertConditionalFormatRecord(BinaryRecordReader reader)
    {
        var record = reader.Record;
        switch (reader.Type)
        {
            case BinaryRecordType.BeginConditionalFormatting14:
                xml.OpenX14("conditionalFormatting", BinaryRecordType.EndConditionalFormatting14);
                _ranges = ReadHeader(ref record, new Point(1, 1)).Ranges;
                _ = record.UInt32();
                xml.Flag("pivot", record.Boolean32());
                break;
            case BinaryRecordType.EndConditionalFormatting14:
                xml.ElementXm("sqref", string.Join(' ', _ranges));
                xml.Close(reader.Type);
                break;
            case BinaryRecordType.BeginCFRule14:
                xml.OpenX14("cfRule", BinaryRecordType.EndCFRule14);
                WriteRule(ref record);
                break;
            case BinaryRecordType.BeginColorScale14:
                xml.OpenX14("colorScale", BinaryRecordType.EndColorScale14);
                _barColors.Clear();
                break;
            case BinaryRecordType.BeginDatabar14:
                xml.OpenX14("dataBar", BinaryRecordType.EndDatabar14);
                WriteDataBar(ref record);
                break;
            case BinaryRecordType.BeginIconSet14:
                xml.OpenX14("iconSet", BinaryRecordType.EndIconSet14);
                WriteIconSet(ref record);
                break;
            case BinaryRecordType.CFVO14:
                ConvertThreshold(ref record);
                break;
            case BinaryRecordType.Color14:
                SkipEmptyHeader(ref record);
                BinaryColor.Read(ref record).WriteX14(xml, _barColors.TryDequeue(out var element) ? element : "color");
                break;
            case BinaryRecordType.CFIcon:
                ConvertIcon(ref record);
                break;
            case BinaryRecordType.EndCFRule14 or BinaryRecordType.EndColorScale14 or BinaryRecordType.EndDatabar14
                or BinaryRecordType.EndIconSet14:
                xml.Close(reader.Type);
                break;
        }
    }

    /// <summary>Whether the rule being read only adds to one of the sheet, which then has its priority.</summary>
    private bool _isTwin;

    private void WriteRule(ref BinaryRecord record)
    {
        var (_, texts) = ReadHeader(ref record, BinaryRuleConverter.OriginOf(_ranges));
        var rule = BinaryRule.Read(ref record);
        _ = record.UInt32();
        var id = record.Guid();
        var hasId = record.Boolean32();
        _isTwin = rule.Priority <= 0;

        // Excel ends the record here when the rule has no text, where the specification has a null one.
        var searched = record.Remaining > 0 ? record.NullableText() : null;
        rule.WriteAttributes(ref record, xml, searched);
        if (hasId)
            xml.Attribute("id", id);

        foreach (var text in texts)
        {
            if (text is not null)
                xml.ElementXm("f", text);
        }

        if (_isTwin || rule.Format >= (uint)styles.ExtensionFormats.Count)
            return;

        var format = new BinaryRecord(styles.ExtensionFormats[(int)rule.Format], record.PartName);
        xml.StartX14("dxf");
        BinaryStylesConverter.WriteDifferentialFormat(ref format, xml);
        xml.End();
    }

    private void WriteDataBar(ref BinaryRecord record)
    {
        const int defaultShortest = 10;
        const int defaultLongest = 90;
        const int noAxis = 2;
        SkipEmptyHeader(ref record);
        var shortest = record.Byte();
        var longest = record.Byte();
        var showsValue = record.Byte() != 0;
        var direction = record.Byte();
        var axis = record.Byte();
        var flags = record.UInt16();
        var hasBorder = (flags & 1) != 0;
        var hasNegativeColor = (flags & 4) != 0;
        var hasNegativeBorderColor = (flags & 8) != 0;
        if (shortest != defaultShortest)
            xml.Attribute("minLength", shortest);
        if (longest != defaultLongest)
            xml.Attribute("maxLength", longest);

        xml.Flag("showValue", showsValue, defaultValue: true);
        xml.Flag("border", hasBorder);
        xml.Flag("gradient", (flags & 2) != 0, defaultValue: true);
        if (direction != 0)
            xml.Attribute("direction", BinaryXmlWriter.NameOf(BarDirections, direction));

        xml.Flag("negativeBarColorSameAsPositive", !hasNegativeColor);
        xml.Flag("negativeBarBorderColorSameAsPositive", !hasNegativeBorderColor, defaultValue: true);
        if (axis != 0)
            xml.Attribute("axisPosition", BinaryXmlWriter.NameOf(AxisPositions, axis));

        _barColors.Clear();
        if (!_isTwin)
            _barColors.Enqueue("fillColor");
        if (hasBorder)
            _barColors.Enqueue("borderColor");
        if (hasNegativeColor)
            _barColors.Enqueue("negativeFillColor");
        if (hasBorder && hasNegativeBorderColor)
            _barColors.Enqueue("negativeBorderColor");
        if (axis != noAxis)
            _barColors.Enqueue("axisColor");
    }

    private void WriteIconSet(ref BinaryRecord record)
    {
        SkipEmptyHeader(ref record);
        var set = record.UInt32();
        var flags = record.UInt16();
        xml.Attribute("iconSet", BinaryXmlWriter.NameOf(BinaryFilterConverter.IconSets, set));
        xml.Flag("showValue", (flags & 2) == 0, defaultValue: true);
        xml.Flag("reverse", (flags & 4) != 0);
        xml.Flag("custom", (flags & 1) != 0);
    }

    private void ConvertIcon(ref BinaryRecord record)
    {
        SkipEmptyHeader(ref record);
        var set = record.UInt32();
        var icon = record.Int32();
        xml.StartX14("cfIcon");
        xml.Attribute("iconSet", BinaryXmlWriter.NameOf(BinaryFilterConverter.IconSets, set) ?? "NoIcons");
        xml.Attribute("iconId", Math.Max(icon, 0));
        xml.End();
    }

    private void ConvertThreshold(ref BinaryRecord record)
    {
        var (_, texts) = ReadHeader(ref record, BinaryRuleConverter.OriginOf(_ranges));
        var type = record.UInt32();
        var value = record.Double();
        var statesEqual = record.Boolean32();
        var includesEqual = record.Boolean32();
        var (name, hasValue) = type switch
        {
            1 => ("num", true),
            2 => ("min", false),
            3 => ("max", false),
            4 => ("percent", true),
            5 => ("percentile", true),
            7 => ("formula", false),
            8 => ("autoMin", false),
            9 => ("autoMax", false),
            _ => throw record.Malformed("a conditional format has a threshold of an unknown type"),
        };

        xml.StartX14("cfvo");
        xml.Attribute("type", name);
        xml.Flag("gte", includesEqual || !statesEqual, defaultValue: true);
        if (texts is [{ } text, ..])
            xml.ElementXm("f", text);
        else if (hasValue)
            xml.ElementXm("f", value.ToString("R", CultureInfo.InvariantCulture));

        xml.End();
    }

    private void ConvertValidationRecord(BinaryRecordReader reader)
    {
        if (rules.TryConvert(reader) || reader.Type != BinaryRecordType.DVal14)
            return;

        const uint hasFirstFormula = 0x1000000;
        var record = reader.Record;
        var header = record;
        var ranges = ReadRanges(ref header);
        var (_, texts) = ReadHeader(ref record, BinaryRuleConverter.OriginOf(ranges));
        var flags = record.UInt32();
        var list = rules.TakeLongList();
        var isFirstMissing = list is not null || texts.Length == 1 && (flags & hasFirstFormula) == 0;

        xml.StartX14("dataValidation");
        rules.WriteValidation(ref record, flags);
        if (list is not null)
            WriteFormula("formula1", BinaryFormulaReader.Quoted(list));

        for (var i = 0; i < texts.Length; i++)
            WriteFormula(i == 0 && !isFirstMissing ? "formula1" : "formula2", texts[i]);

        xml.ElementXm("sqref", string.Join(' ', ranges));
        xml.End();

        void WriteFormula(string element, string? text)
        {
            if (text is null)
                return;

            xml.StartX14(element);
            xml.ElementXm("f", text);
            xml.End();
        }
    }

    private void ConvertSparklineRecord(BinaryRecordReader reader)
    {
        var record = reader.Record;
        switch (reader.Type)
        {
            case BinaryRecordType.BeginSparklineGroup:
                xml.OpenX14("sparklineGroup", BinaryRecordType.EndSparklineGroup);
                WriteSparklineGroup(ref record);
                break;
            case BinaryRecordType.BeginSparklines:
                xml.OpenX14("sparklines", BinaryRecordType.EndSparklines);
                break;
            case BinaryRecordType.Sparkline:
                var (ranges, texts) = ReadHeader(ref record, new Point(1, 1));
                xml.StartX14("sparkline");
                if (texts is [{ } data, ..])
                    xml.ElementXm("f", data);

                xml.ElementXm("sqref", string.Join(' ', ranges));
                xml.End();
                break;
            case BinaryRecordType.EndSparklineGroup or BinaryRecordType.EndSparklines:
                xml.Close(reader.Type);
                break;
        }
    }

    private void WriteSparklineGroup(ref BinaryRecord record)
    {
        const double defaultWeight = 0.75;
        const string individualAxis = "individual";
        const string customAxis = "custom";
        string[] colorElements =
        [
            "colorSeries", "colorNegative", "colorAxis", "colorMarkers", "colorFirst", "colorLast", "colorHigh",
            "colorLow",
        ];
        var (_, texts) = ReadHeader(ref record, new Point(1, 1));
        var flags = record.UInt16();
        var colors = new BinaryColor[colorElements.Length];
        for (var i = 0; i < colors.Length; i++)
            colors[i] = BinaryColor.Read(ref record);

        var max = record.Double();
        var min = record.Double();
        var weight = record.Double();
        var type = record.UInt32();
        var maxAxis = AxisType(Has(11), Has(13));
        var minAxis = AxisType(Has(12), Has(14));

        if (maxAxis == customAxis)
            xml.Attribute("manualMax", max);
        if (minAxis == customAxis)
            xml.Attribute("manualMin", min);
        if (Math.Abs(weight - defaultWeight) > double.Epsilon)
            xml.Attribute("lineWeight", weight);
        if (type != 0)
            xml.Attribute("type", BinaryXmlWriter.NameOf(SparklineTypes, type));

        xml.Flag("dateAxis", Has(0));
        xml.Attribute("displayEmptyCellsAs", BinaryXmlWriter.NameOf(EmptyCells, (uint)(flags >> 1) & 3));
        xml.Flag("markers", Has(3));
        xml.Flag("high", Has(4));
        xml.Flag("low", Has(5));
        xml.Flag("first", Has(6));
        xml.Flag("last", Has(7));
        xml.Flag("negative", Has(8));
        xml.Flag("displayXAxis", Has(9));
        xml.Flag("displayHidden", Has(10));
        if (minAxis != individualAxis)
            xml.Attribute("minAxisType", minAxis);
        if (maxAxis != individualAxis)
            xml.Attribute("maxAxisType", maxAxis);

        xml.Flag("rightToLeft", Has(15));
        for (var i = 0; i < colors.Length; i++)
            colors[i].WriteX14(xml, colorElements[i]);

        if (texts is [{ } dates, ..])
            xml.ElementXm("f", dates);

        bool Has(int bit) => (flags >> bit & 1) != 0;

        static string AxisType(bool isIndividual, bool isGroup) => (isIndividual, isGroup) switch
        {
            (true, _) => individualAxis,
            (_, true) => "group",
            _ => customAxis,
        };
    }

    /// <summary>
    /// Reads the header of a future record (MS-XLSB 2.5.61), which holds the ranges and the formulas of
    /// the record.
    /// </summary>
    /// <param name="record">The record, at its start.</param>
    /// <param name="origin">The cell the formulas are relative to.</param>
    private (Area[] Ranges, string?[] Formulas) ReadHeader(ref BinaryRecord record, Point origin)
    {
        const int hasFormulas = 4;
        const int shortestFormula = 12;
        var flags = record;
        var hasTexts = (flags.UInt32() & hasFormulas) != 0;
        var ranges = ReadRanges(ref record);
        string?[] texts = [];
        if (hasTexts)
        {
            texts = new string?[record.Count(shortestFormula)];
            for (var i = 0; i < texts.Length; i++)
            {
                _ = record.UInt32();
                texts[i] = formulas.ReadFuture(ref record, origin);
            }
        }

        return (ranges, texts);
    }

    /// <summary>Reads the flags of a header and its ranges, which come before its formulas.</summary>
    private static Area[] ReadRanges(ref BinaryRecord record)
    {
        const int hasReferences = 1;
        const int hasRanges = 2;
        const int hasRelationship = 8;
        var flags = record.UInt32();
        if ((flags & (hasReferences | hasRelationship)) != 0)
            throw record.Malformed("an extension of a sheet has a header of an unknown form");

        if ((flags & hasRanges) == 0)
            return [];

        const int shortestRanges = 8;
        var ranges = new List<Area>();
        var count = record.Count(shortestRanges);
        for (var i = 0; i < count; i++)
        {
            _ = record.UInt32();
            ranges.AddRange(record.Ranges());
        }

        return [.. ranges];
    }

    private static void SkipEmptyHeader(ref BinaryRecord record) => _ = record.UInt32();
}
