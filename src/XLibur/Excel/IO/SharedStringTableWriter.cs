using System;
using System.IO;
using DocumentFormat.OpenXml.Packaging;
using static XLibur.Excel.XLWorkbook;
using static XLibur.Excel.IO.OpenXmlConst;

namespace XLibur.Excel.IO;

internal static class SharedStringTableWriter
{
    private const string Prefix = "";

    internal static void GenerateSharedStringTablePartContent(XLWorkbook workbook, SharedStringTablePart sharedStringTablePart,
        SaveContext context)
    {
        var output = sharedStringTablePart.GetStream(FileMode.Create);
        using var xml = PartXmlWriter.Create(output, closeOutput: true);

        xml.WriteStartDocument();

        // Due to streaming and XLWorkbook structure, we don't know count before strings are written.
        // Attributes count and uniqueCount are optional thus are omitted.
        xml.WriteStartElement(Prefix, "sst", Main2006SsNs);

        var sst = workbook.SharedStringTable;
        var map = sst.GetConsecutiveMap();
        context.SstMap = map;

        // The map does not follow id order (texts loaded from a file come first, in the file's
        // order), so the items are written in the order of the ids they are mapped to.
        var idsInWriteOrder = new int[sst.Count];
        var written = 0;
        for (var sharedStringId = 0; sharedStringId < map.Length; ++sharedStringId)
        {
            var continuousId = map[sharedStringId];
            if (continuousId < 0)
                continue;

            idsInWriteOrder[continuousId] = sharedStringId;
            written++;
        }

        if (written == 0)
        {
            xml.WriteEndElement();
        }
        else
        {
            using var items = new SharedStringItemWriter(xml, output);
            foreach (var sharedStringId in idsInWriteOrder.AsSpan(0, written))
            {
                var richText = sst.GetRichText(sharedStringId);
                if (richText is not null)
                    items.RichText(richText, context);
                else
                    items.Text(sst[sharedStringId]);
            }

            items.End();
        }

        xml.Close();
    }
}
