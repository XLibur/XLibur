using System.Globalization;
using System.Linq;
using XLibur.Excel.Coordinates;

namespace XLibur.Excel.IO.Binary;

/// <summary>Writes the conditional formats and the data validations of a sheet.</summary>
internal sealed class BinaryRuleConverter(BinaryXmlWriter xml, BinaryFormulaReader formulas)
{
    private static readonly string[] ValidationTypes =
        ["none", "whole", "decimal", "list", "date", "time", "textLength", "custom"];

    private static readonly string[] ErrorStyles = ["stop", "warning", "information"];

    private static readonly string[] ValidationOperators =
    [
        "between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual",
        "lessThanOrEqual",
    ];

    private static readonly string[] InputModes =
    [
        "noControl", "on", "off", "disabled", "hiragana", "fullKatakana", "halfKatakana", "fullAlpha", "halfAlpha",
        "fullHangul", "halfHangul",
    ];

    /// <summary>The cell the formulas of the conditional format being read are relative to.</summary>
    private Point _origin = new(1, 1);

    private bool _isInIconSet;

    /// <summary>A list of values too long for the record of the validation, which comes before it.</summary>
    private string? _longList;

    /// <summary>The list read before the validation that is read now, once.</summary>
    internal string? TakeLongList()
    {
        var list = _longList;
        _longList = null;
        return list;
    }

    /// <summary>Converts the current record when it is one of a rule. Returns false for any other.</summary>
    internal bool TryConvert(BinaryRecordReader reader)
    {
        var record = reader.Record;
        switch (reader.Type)
        {
            case BinaryRecordType.BeginConditionalFormatting:
                xml.Open("conditionalFormatting", BinaryRecordType.EndConditionalFormatting);
                _ = record.UInt32();
                xml.Flag("pivot", record.Boolean32());
                var ranges = record.Ranges();
                _origin = OriginOf(ranges);
                xml.Attribute("sqref", ranges);
                return true;
            case BinaryRecordType.BeginCFRule:
                xml.Open("cfRule", BinaryRecordType.EndCFRule);
                WriteRule(ref record);
                return true;
            case BinaryRecordType.BeginColorScale:
                xml.Open("colorScale", BinaryRecordType.EndColorScale);
                return true;
            case BinaryRecordType.BeginDatabar:
                xml.Open("dataBar", BinaryRecordType.EndDatabar);
                WriteDataBar(ref record);
                return true;
            case BinaryRecordType.BeginIconSet:
                _isInIconSet = true;
                xml.Open("iconSet", BinaryRecordType.EndIconSet);
                WriteIconSet(ref record);
                return true;
            case BinaryRecordType.CFVO:
                ConvertThreshold(ref record);
                return true;
            case BinaryRecordType.CFRuleExt:
                ConvertExtensionId(ref record);
                return true;
            case BinaryRecordType.Color:
                BinaryColor.Read(ref record).Write(xml, "color");
                return true;
            case BinaryRecordType.EndIconSet:
                _isInIconSet = false;
                xml.Close(reader.Type);
                return true;
            case BinaryRecordType.EndConditionalFormatting or BinaryRecordType.EndCFRule
                or BinaryRecordType.EndColorScale or BinaryRecordType.EndDatabar or BinaryRecordType.EndDVals:
                xml.Close(reader.Type);
                return true;
            case BinaryRecordType.BeginDVals:
                xml.Open("dataValidations", BinaryRecordType.EndDVals);
                xml.Flag("disablePrompts", (record.UInt16() & 1) != 0);
                _ = record.Bytes(12);
                xml.Attribute("count", record.UInt32());
                return true;
            case BinaryRecordType.DValList:
                _longList = record.Text();
                return true;
            case BinaryRecordType.DVal:
                ConvertValidation(ref record);
                return true;
            default:
                return false;
        }
    }

    /// <summary>The first cell of the smallest range that holds all of <paramref name="ranges"/>.</summary>
    internal static Point OriginOf(Area[] ranges) => ranges.Length == 0
        ? new Point(1, 1)
        : new Point(ranges.Min(range => range.TopRow), ranges.Min(range => range.LeftColumn));

    private void WriteRule(ref BinaryRecord record)
    {
        var rule = BinaryRule.Read(ref record);
        var text = record.NullableText();
        xml.FormatIndex("dxfId", rule.Format);
        rule.WriteAttributes(ref record, xml, text);
        for (var i = 0; i < rule.FormulaCount; i++)
        {
            if (formulas.Read(ref record, _origin, hasRelativeSheetReferences: true) is { } formula)
                xml.Element("formula", formula);
        }
    }

    private void WriteDataBar(ref BinaryRecord record)
    {
        const int defaultShortest = 10;
        const int defaultLongest = 90;
        var shortest = record.Byte();
        var longest = record.Byte();
        if (shortest != defaultShortest)
            xml.Attribute("minLength", shortest);
        if (longest != defaultLongest)
            xml.Attribute("maxLength", longest);

        xml.Flag("showValue", record.Byte() != 0, defaultValue: true);
    }

    private void WriteIconSet(ref BinaryRecord record)
    {
        var name = BinaryXmlWriter.NameOf(BinaryFilterConverter.IconSets, record.UInt32());
        var flags = record.UInt16();
        xml.Attribute("iconSet", name);
        xml.Flag("showValue", (flags & 2) == 0, defaultValue: true);
        xml.Flag("reverse", (flags & 4) != 0);
    }

    /// <summary>Writes the id that pairs the rule with the extension that says more about it.</summary>
    private void ConvertExtensionId(ref BinaryRecord record)
    {
        const string ruleIdExtension = "{B025F937-C7B1-47D3-B67F-A62EFF666E3E}";
        const int futureHeaderLength = 4;
        _ = record.Bytes(futureHeaderLength);
        xml.Start("extLst");
        xml.Start("ext");
        xml.Attribute("uri", ruleIdExtension);
        xml.StartX14("id");
        xml.Text(record.Guid());
        xml.End();
        xml.End();
        xml.End();
    }

    private void ConvertThreshold(ref BinaryRecord record)
    {
        const int formulaType = 7;
        var type = record.UInt32();
        var value = record.Double();
        _ = record.UInt32();
        var includesEqual = record.Boolean32();
        var hasFormula = record.UInt32() != 0;
        var name = type switch
        {
            1 => "num",
            2 => "min",
            3 => "max",
            4 => "percent",
            5 => "percentile",
            formulaType => "formula",
            _ => throw record.Malformed("a conditional format has a threshold of an unknown type"),
        };

        xml.Start("cfvo");
        xml.Attribute("type", name);
        if (hasFormula)
            xml.Attribute("val", formulas.Read(ref record, _origin, hasRelativeSheetReferences: true));
        else if (type is not (2 or 3))
            xml.Attribute("val", value.ToString("R", CultureInfo.InvariantCulture));

        if (_isInIconSet)
            xml.Flag("gte", includesEqual, defaultValue: true);

        xml.End();
    }

    private void ConvertValidation(ref BinaryRecord record)
    {
        var flags = record.UInt32();
        var ranges = record.Ranges();
        var origin = OriginOf(ranges);
        xml.Start("dataValidation");
        WriteValidation(ref record, flags);
        xml.Attribute("sqref", ranges);

        var first = formulas.Read(ref record, origin, hasRelativeSheetReferences: true);
        var second = formulas.Read(ref record, origin, hasRelativeSheetReferences: true);
        if (TakeLongList() is { } list)
            first = BinaryFormulaReader.Quoted(list);

        if (first is not null)
            xml.Element("formula1", first);
        if (second is not null)
            xml.Element("formula2", second);

        xml.End();
    }

    /// <summary>Writes the attributes a validation and one kept as an extension have in common.</summary>
    internal void WriteValidation(ref BinaryRecord record, uint flags)
    {
        var type = flags & 0xF;
        var errorStyle = (flags >> 4) & 7;
        var inputMode = (flags >> 10) & 0xFF;
        var comparison = (flags >> 20) & 0xF;
        var errorTitle = record.NullableText();
        var error = record.NullableText();
        var promptTitle = record.NullableText();
        var prompt = record.NullableText();

        if (type != 0)
            xml.Attribute("type", BinaryXmlWriter.NameOf(ValidationTypes, type));
        if (errorStyle != 0)
            xml.Attribute("errorStyle", BinaryXmlWriter.NameOf(ErrorStyles, errorStyle));
        if (inputMode != 0)
            xml.Attribute("imeMode", BinaryXmlWriter.NameOf(InputModes, inputMode));

        var hasComparison = type is not (0 or 3 or 7);
        if (hasComparison && comparison != 0)
            xml.Attribute("operator", BinaryXmlWriter.NameOf(ValidationOperators, comparison));

        xml.Flag("allowBlank", (flags & 0x100) != 0);
        xml.Flag("showDropDown", (flags & 0x200) != 0);
        xml.Flag("showInputMessage", (flags & 0x40000) != 0);
        xml.Flag("showErrorMessage", (flags & 0x80000) != 0);
        xml.Attribute("errorTitle", errorTitle);
        xml.Attribute("error", error);
        xml.Attribute("promptTitle", promptTitle);
        xml.Attribute("prompt", prompt);
    }
}
