using System.Collections.Generic;
using System.Linq;
using DocumentFormat.OpenXml.Office2010.Excel;
using DocumentFormat.OpenXml.Spreadsheet;
using XLibur.Excel.ConditionalFormats;
using XLibur.Excel.IO;
using XLibur.Extensions;
using XLibur.Utils;
using ColorType = DocumentFormat.OpenXml.Office2010.Excel.ColorType;
using ConditionalFormattingRule = DocumentFormat.OpenXml.Office2010.Excel.ConditionalFormattingRule;
using DataBar = DocumentFormat.OpenXml.Office2010.Excel.DataBar;
using Formula = DocumentFormat.OpenXml.Office.Excel.Formula;

namespace XLibur.Excel;

internal sealed class XLCFDataBarConverterExtension : IXLCFConverterExtension
{
    private static readonly Dictionary<ConditionalFormatValueObjectValues, ConditionalFormattingValueObjectTypeValues> CFValueToTypeMap =
        new Dictionary<ConditionalFormatValueObjectValues, ConditionalFormattingValueObjectTypeValues>
        {
            { ConditionalFormatValueObjectValues.Max, ConditionalFormattingValueObjectTypeValues.AutoMax },
            { ConditionalFormatValueObjectValues.Min, ConditionalFormattingValueObjectTypeValues.AutoMin },
            { ConditionalFormatValueObjectValues.Number, ConditionalFormattingValueObjectTypeValues.Numeric },
            { ConditionalFormatValueObjectValues.Percent, ConditionalFormattingValueObjectTypeValues.Percent },
            { ConditionalFormatValueObjectValues.Percentile, ConditionalFormattingValueObjectTypeValues.Percentile },
            { ConditionalFormatValueObjectValues.Formula, ConditionalFormattingValueObjectTypeValues.Formula },
        };

    public ConditionalFormattingRule Convert(IXLConditionalFormat cf, XLWorkbook.SaveContext context)
    {
        ConditionalFormattingRule conditionalFormattingRule = new ConditionalFormattingRule
        {
            Type = ConditionalFormatValues.DataBar,
            Id = ((XLConditionalFormat)cf).Id.WrapInBraces()
        };

        var xlCf = (XLConditionalFormat)cf;
        var negativeSameAsPositive = xlCf.NegativeBarColorSameAsPositive && cf.Colors.Count < 2;
        DataBar dataBar = new DataBar
        {
            MinLength = xlCf.BarMinLength,
            MaxLength = xlCf.BarMaxLength,
            // A schema default is left out, as Excel leaves it out (#709).
            Gradient = SchemaDefault.Bool(null, cf.Gradient, true),
            ShowValue = SchemaDefault.Bool(null, !cf.ShowBarOnly, true),
            Border = SchemaDefault.Bool(null, xlCf.BarBorder, false),
            NegativeBarColorSameAsPositive = SchemaDefault.Bool(null, negativeSameAsPositive, false),
            NegativeBarBorderColorSameAsPositive =
                SchemaDefault.Bool(null, xlCf.NegativeBarBorderColorSameAsPositive, true),
        };

        if (cf.BarAxisPosition != XLDataBarAxisPosition.Automatic)
            dataBar.AxisPosition = cf.BarAxisPosition.ToOpenXml();

        var cfMinType = cf.ContentTypes.TryGetValue(1, out var contentType1)
            ? GetCFType(contentType1.ToOpenXml())
            : ConditionalFormattingValueObjectTypeValues.AutoMin;
        var cfMin = new ConditionalFormattingValueObject { Type = cfMinType };
        if (cf.Values.Count > 0 && cf.Values[1]?.Value != null)
        {
            cfMin.Type = ConditionalFormattingValueObjectTypeValues.Numeric;
            cfMin.Append(new Formula { Text = XmlEncoder.EncodeString(cf.Values[1].Value) });
        }

        var cfMaxType = cf.ContentTypes.TryGetValue(2, out var contentType2)
            ? GetCFType(contentType2.ToOpenXml())
            : ConditionalFormattingValueObjectTypeValues.AutoMax;
        var cfMax = new ConditionalFormattingValueObject { Type = cfMaxType };
        if (cf.Values.Count >= 2 && cf.Values[2]?.Value != null)
        {
            cfMax.Type = ConditionalFormattingValueObjectTypeValues.Numeric;
            cfMax.Append(new Formula { Text = XmlEncoder.EncodeString(cf.Values[2].Value) });
        }

        var barAxisColor = new BarAxisColor();
        SetColorTypeProperties(barAxisColor, cf.BarAxisColor);

        dataBar.Append(cfMin);
        dataBar.Append(cfMax);

        // Schema order: borderColor, negativeFillColor, negativeBorderColor, axisColor.
        if (xlCf.BarBorderColor is { } borderColor)
        {
            var border = new BorderColor();
            SetColorTypeProperties(border, borderColor);
            dataBar.Append(border);
        }

        // Excel leaves the negative fill out when the negative bar has the positive bar's colour.
        // A second colour in Colors (set through the public dictionary, say) is an explicit negative
        // colour, which the flag must not hide.
        if (!negativeSameAsPositive)
        {
            var negativeColor = cf.Colors.Count == 2 ? cf.Colors[2] : cf.Colors[1];
            var negativeFillColor = new NegativeFillColor();
            SetColorTypeProperties(negativeFillColor, negativeColor);
            dataBar.Append(negativeFillColor);
        }

        if (xlCf.NegativeBarBorderColor is { } negativeBorderColor)
        {
            var negativeBorder = new NegativeBorderColor();
            SetColorTypeProperties(negativeBorder, negativeBorderColor);
            dataBar.Append(negativeBorder);
        }

        dataBar.Append(barAxisColor);

        conditionalFormattingRule.Append(dataBar);

        return conditionalFormattingRule;
    }

    private static ConditionalFormattingValueObjectTypeValues GetCFType(ConditionalFormatValueObjectValues value)
    {
        return CFValueToTypeMap[value];
    }

    private static void SetColorTypeProperties(ColorType target, XLColor color)
    {
        switch (color.ColorType)
        {
            case XLColorType.Automatic:
                target.Auto = true;
                break;

            case XLColorType.Color:
                target.Rgb = color.Color.ToHex();
                break;
            case XLColorType.Theme:
                target.Theme = System.Convert.ToUInt32(color.ThemeColor);
                if (color.ThemeTint != 0)
                    target.Tint = color.ThemeTint;
                break;
            case XLColorType.Indexed:
                target.Indexed = System.Convert.ToUInt32(color.Indexed);
                break;
        }
    }
}
