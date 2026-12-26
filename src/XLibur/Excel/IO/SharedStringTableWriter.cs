using System;
using System.IO;
using DocumentFormat.OpenXml.Packaging;
using XLibur.Excel.RichText;
using static XLibur.Excel.XLWorkbook;
using static XLibur.Excel.IO.OpenXmlConst;

namespace XLibur.Excel.IO;

internal static class SharedStringTableWriter
{
    private const string Prefix = "";

    /// <summary>With fewer texts, the saving thread writes them sooner than it could hand them over.</summary>
    internal const int FewestTextsInBackground = 2000;

    /// <summary>
    /// Maps each text to the index it is written at, and writes the part, or starts writing it.
    /// </summary>
    /// <returns>The writing, when it goes on in the background, or null when the part is written.</returns>
    /// <remarks>
    /// The background gets the texts themselves, not the table: calculating a formula while the sheets
    /// are written can put a text in the table. Rich text, which reads the save's fonts, and an edited
    /// package stay on the saving thread, so the two threads share as little as they can.
    /// </remarks>
    internal static BackgroundWork? GenerateSharedStringTablePartContent(XLWorkbook workbook, SharedStringTablePart sharedStringTablePart,
        SaveContext context)
    {
        var output = sharedStringTablePart.GetStream(FileMode.Create);

        var sst = workbook.SharedStringTable;
        var map = sst.GetConsecutiveMap();
        context.SstMap = map;

        // The map does not follow id order (texts loaded from a file come first, in the file's
        // order), so the items are written in the order of the ids they are mapped to.
        var texts = new object[sst.Count];
        var written = 0;
        var hasRichText = false;
        for (var sharedStringId = 0; sharedStringId < map.Length; ++sharedStringId)
        {
            var continuousId = map[sharedStringId];
            if (continuousId < 0)
                continue;

            var richText = sst.GetRichText(sharedStringId);
            hasRichText |= richText is not null;
            texts[continuousId] = richText ?? (object)sst[sharedStringId];
            written++;
        }

        if (context.NewPartChecksums is not null && !hasRichText && written >= FewestTextsInBackground)
            return BackgroundWork.Start(() => Write(output, texts, written, context));

        Write(output, texts, written, context);
        return null;
    }

    private static void Write(Stream output, object[] texts, int count, SaveContext context)
    {
        using var xml = PartXmlWriter.Create(output, closeOutput: true);

        xml.WriteStartDocument();

        // Due to streaming and XLWorkbook structure, we don't know count before strings are written.
        // Attributes count and uniqueCount are optional thus are omitted.
        xml.WriteStartElement(Prefix, "sst", Main2006SsNs);

        if (count == 0)
        {
            xml.WriteEndElement();
        }
        else
        {
            using var items = new SharedStringItemWriter(xml, output);
            foreach (var text in texts.AsSpan(0, count))
            {
                if (text is XLImmutableRichText richText)
                    items.RichText(richText, context);
                else
                    items.Text((string)text);
            }

            items.End();
        }

        xml.Close();
    }
}
