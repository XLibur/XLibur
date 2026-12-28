using System.Globalization;

namespace XLibur.Excel.IO.Binary;

/// <summary>A <c>BrtColor</c>: automatic, or an index, an RGB value or a theme colour, with a tint.</summary>
internal readonly record struct BinaryColor(int Kind, int Index, short Tint, uint Argb)
{
    private const int Automatic = 0;
    private const int Indexed = 1;
    private const int Rgb = 2;
    private const int Theme = 3;

    internal bool IsAutomatic => Kind == Automatic;

    internal static BinaryColor Read(ref BinaryRecord record)
    {
        var kind = record.Byte() >> 1;
        var index = record.Byte();
        var tint = record.Int16();
        var red = record.Byte();
        var green = record.Byte();
        var blue = record.Byte();
        var alpha = record.Byte();
        return new BinaryColor(kind, index, tint, (uint)(alpha << 24 | red << 16 | green << 8 | blue));
    }

    internal void Write(BinaryXmlWriter xml, string element)
    {
        xml.Start(element);
        WriteContent(xml);
    }

    internal void WriteX14(BinaryXmlWriter xml, string element)
    {
        xml.StartX14(element);
        WriteContent(xml);
    }

    private void WriteContent(BinaryXmlWriter xml)
    {
        switch (Kind)
        {
            case Indexed:
                xml.Attribute("indexed", Index);
                break;
            case Rgb:
                xml.Attribute("rgb", Argb.ToString("X8", CultureInfo.InvariantCulture));
                break;
            case Theme:
                xml.Attribute("theme", Index);
                break;
            default:
                xml.Attribute("auto", 1);
                break;
        }

        if (Tint != 0)
            xml.Attribute("tint", Tint / (double)short.MaxValue);

        xml.End();
    }
}
