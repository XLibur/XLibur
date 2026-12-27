using System.Collections.Generic;

namespace XLibur.Excel.IO.Binary;

/// <summary>Writes a <c>RichStr</c>: a text with the runs that format it and its phonetic text.</summary>
internal static class BinaryRichText
{
    private const int HasRuns = 0x1;
    private const int HasPhonetic = 0x2;

    private static readonly string[] PhoneticTypes =
        ["halfwidthKatakana", "fullwidthKatakana", "Hiragana", "noConversion"];

    private static readonly string[] PhoneticAlignments = ["noControl", "left", "center", "distributed"];

    /// <summary>Writes the text at the current field of <paramref name="record"/> as the children of an <c>si</c>.</summary>
    internal static void Write(ref BinaryRecord record, BinaryXmlWriter xml, IReadOnlyList<BinaryFont> fonts)
    {
        var flags = record.Byte();
        var text = record.Text();
        if ((flags & HasRuns) != 0)
            WriteRuns(ref record, xml, text, fonts);
        else
            xml.Element("t", text);

        if ((flags & HasPhonetic) != 0)
            WritePhonetic(ref record, xml, text);
    }

    private static void WriteRuns(ref BinaryRecord record, BinaryXmlWriter xml, string text,
        IReadOnlyList<BinaryFont> fonts)
    {
        var count = record.Count(itemLength: 4);
        var start = 0;
        BinaryFont? font = null;
        for (var i = 0; i < count; i++)
        {
            var next = record.UInt16();
            var fontIndex = record.UInt16();
            if (next < start || next > text.Length)
                throw record.Malformed("a run of rich text starts outside the text");

            WriteRun(xml, text[start..next], font);
            start = next;
            font = fontIndex < fonts.Count ? fonts[fontIndex] : null;
        }

        WriteRun(xml, text[start..], font);
        if (count == 0 && text.Length == 0)
            xml.Element("t", "");
    }

    private static void WriteRun(BinaryXmlWriter xml, string text, BinaryFont? font)
    {
        if (text.Length == 0)
            return;

        xml.Start("r");
        font?.WriteRun(xml);
        xml.Element("t", text);
        xml.End();
    }

    private static void WritePhonetic(ref BinaryRecord record, BinaryXmlWriter xml, string text)
    {
        const int runLength = 6;
        var phonetic = record.Text();
        var count = record.Count(runLength);
        if (count == 0)
            return;

        var runs = new (int Start, int BaseStart, int BaseLength)[count];
        for (var i = 0; i < count; i++)
            runs[i] = (record.UInt16(), record.UInt16(), record.UInt16());

        var font = record.UInt16();
        var options = record.UInt16();

        for (var i = 0; i < count; i++)
        {
            var (start, baseStart, baseLength) = runs[i];
            var end = i + 1 < count ? runs[i + 1].Start : phonetic.Length;
            if (start > end || end > phonetic.Length || baseStart + baseLength > text.Length)
                throw record.Malformed("a run of phonetic text is outside the text");

            xml.Start("rPh");
            xml.Attribute("sb", baseStart);
            xml.Attribute("eb", baseStart + baseLength);
            xml.Element("t", phonetic[start..end]);
            xml.End();
        }

        WritePhoneticProperties(xml, font, (uint)options & 3, (uint)(options >> 2) & 3);
    }

    internal static void WritePhoneticProperties(BinaryXmlWriter xml, int font, uint type, uint alignment)
    {
        xml.Start("phoneticPr");
        xml.Attribute("fontId", font);
        xml.Attribute("type", BinaryXmlWriter.NameOf(PhoneticTypes, type));
        xml.Attribute("alignment", BinaryXmlWriter.NameOf(PhoneticAlignments, alignment));
        xml.End();
    }
}
