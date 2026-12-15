using System.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace XLibur.Excel;

public partial class XLWorkbook
{
    internal static NonVisualDrawingProperties? GetPropertiesFromAnchor(OpenXmlElement anchor)
    {
        if (!IsAllowedAnchor(anchor))
            return null;

        // Maybe we should not restrict here and just search for all NonVisualDrawingProperties in an anchor?
        var shape = anchor.Descendants<Picture>().Cast<OpenXmlCompositeElement>().FirstOrDefault()
                    ?? anchor.Descendants<ConnectionShape>().Cast<OpenXmlCompositeElement>().FirstOrDefault();

        if (shape == null) return null;

        return shape
            .Descendants<NonVisualDrawingProperties>()
            .FirstOrDefault();
    }

    internal static string? GetImageRelIdFromAnchor(OpenXmlElement anchor)
    {
        if (!IsAllowedAnchor(anchor))
            return null;

        var blipFill = anchor.Descendants<BlipFill>().FirstOrDefault();
        return blipFill?.Blip?.Embed?.Value;
    }

    private static bool IsAllowedAnchor(OpenXmlElement anchor)
    {
        var allowedAnchorTypes = new[] { typeof(AbsoluteAnchor), typeof(OneCellAnchor), typeof(TwoCellAnchor) };
        return (allowedAnchorTypes.Any(t => t == anchor.GetType()));
    }
}
