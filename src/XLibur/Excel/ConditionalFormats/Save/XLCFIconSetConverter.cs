using DocumentFormat.OpenXml.Spreadsheet;
using XLibur.Excel.IO;
using XLibur.Utils;

namespace XLibur.Excel;

internal sealed class XLCFIconSetConverter : IXLCFConverter
{
    public ConditionalFormattingRule Convert(IXLConditionalFormat cf, int priority, XLWorkbook.SaveContext context)
    {
        var conditionalFormattingRule = XLCFBaseConverter.Convert(cf, priority);

        // A schema default is left out, as Excel leaves it out (#709).
        var iconSet = new IconSet
        {
            ShowValue = SchemaDefault.Bool(null, !cf.ShowIconOnly, true),
            Reverse = SchemaDefault.Bool(null, cf.ReverseIconOrder, false),
            IconSetValue = cf.IconSetStyle.ToOpenXml()
        };
        // Counted by the content types, which every threshold has: a threshold without a value is
        // absent from Values after a copy, so Values.Count would drop the last threshold.
        var count = cf.ContentTypes.Count;
        for (var i = 1; i <= count; i++)
        {
            // A value object may omit its value (cfvo val is optional), as the colour scale's converter
            // allows: it is then written without one rather than dereferenced.
            var val = cf.Values.TryGetValue(i, out var formula) ? formula?.Value : null;
            var conditionalFormatValueObject = new ConditionalFormatValueObject
            {
                Type = cf.ContentTypes[i].ToOpenXml(),
                GreaterThanOrEqual = SchemaDefault.Bool(null,
                    cf.IconSetOperators[i] == XLCFIconSetOperator.EqualOrGreaterThan, true)
            };
            if (val != null)
                conditionalFormatValueObject.Val = XmlEncoder.EncodeString(val);
            iconSet.Append(conditionalFormatValueObject);
        }
        conditionalFormattingRule.Append(iconSet);
        return conditionalFormattingRule;
    }
}
