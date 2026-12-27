namespace XLibur.Excel.IO.Binary;

/// <summary>The fields a rule of a conditional format and one kept as an extension have in common.</summary>
internal readonly record struct BinaryRule(
    uint Type, uint Template, uint Format, int Priority, uint Parameter, int Flags, int FormulaCount)
{
    private const uint TextTemplate = 0x08;
    private const uint FirstTimePeriod = 0x0F;

    private static readonly string?[] ComparisonOperators =
    [
        null, "between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual",
        "lessThanOrEqual",
    ];

    private static readonly (string Type, string Operator)[] TextRules =
    [
        ("containsText", "containsText"), ("notContainsText", "notContains"), ("beginsWith", "beginsWith"),
        ("endsWith", "endsWith"),
    ];

    private static readonly string[] TimePeriods =
    [
        "today", "tomorrow", "yesterday", "last7Days", "lastMonth", "nextMonth", "thisWeek", "nextWeek", "lastWeek",
        "thisMonth",
    ];

    internal static BinaryRule Read(ref BinaryRecord record)
    {
        var type = record.UInt32();
        var template = record.UInt32();
        var format = record.UInt32();
        var priority = record.Int32();
        var parameter = record.UInt32();
        _ = record.Bytes(8);
        var flags = record.UInt16();
        var formulaCount = 0;
        for (var i = 0; i < 3; i++)
        {
            if (record.UInt32() != 0)
                formulaCount++;
        }

        return new BinaryRule(type, template, format, priority, parameter, flags, formulaCount);
    }

    internal void WriteAttributes(ref BinaryRecord record, BinaryXmlWriter xml, string? text)
    {
        const int topOrBottom = 5;
        var name = Name() ?? throw record.Malformed("a conditional format is of an unknown type");
        xml.Attribute("type", name);
        if (Priority > 0)
            xml.Attribute("priority", Priority);

        xml.Flag("stopIfTrue", (Flags & 2) != 0);
        if (name == "aboveAverage")
        {
            const uint aboveOrEqual = 0x1D;
            const uint belowOrEqual = 0x1E;
            xml.Flag("aboveAverage", (Flags & 4) != 0, defaultValue: true);
            xml.Flag("equalAverage", Template is aboveOrEqual or belowOrEqual);
            if (Parameter != 0)
                xml.Attribute("stdDev", Parameter);
        }
        else if (Type == topOrBottom)
        {
            xml.Flag("percent", (Flags & 0x10) != 0);
            xml.Flag("bottom", (Flags & 8) != 0);
            xml.Attribute("rank", Parameter);
        }
        else if (name == "cellIs")
        {
            xml.Attribute("operator", Parameter < ComparisonOperators.Length ? ComparisonOperators[Parameter] : null);
        }
        else if (name == "timePeriod")
        {
            xml.Attribute("timePeriod", BinaryXmlWriter.NameOf(TimePeriods, Template - FirstTimePeriod));
        }
        else if (Template == TextTemplate && Parameter < TextRules.Length)
        {
            xml.Attribute("operator", TextRules[Parameter].Operator);
            xml.Attribute("text", text);
        }
    }

    private string? Name()
    {
        const int byFormula = 2;
        switch (Type)
        {
            case 1:
                return "cellIs";
            case 3:
                return "colorScale";
            case 4:
                return "dataBar";
            case 5:
                return "top10";
            case 6:
                return "iconSet";
            case not byFormula:
                return null;
        }

        return Template switch
        {
            0x07 => "uniqueValues",
            TextTemplate => Parameter < TextRules.Length ? TextRules[Parameter].Type : "expression",
            0x09 => "containsBlanks",
            0x0A => "notContainsBlanks",
            0x0B => "containsErrors",
            0x0C => "notContainsErrors",
            >= FirstTimePeriod and <= 0x18 => "timePeriod",
            0x19 or 0x1A or 0x1D or 0x1E => "aboveAverage",
            0x1B => "duplicateValues",
            _ => "expression",
        };
    }
}
