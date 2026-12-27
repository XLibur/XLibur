namespace XLibur.Excel.IO.Binary;

/// <summary>A <c>BrtFont</c>, which the styles list and a run of rich text names by its place in the list.</summary>
internal sealed record BinaryFont(
    string Name, double Size, int Flags, bool IsBold, int Script, int Underline, int Family, int Charset, int Scheme,
    BinaryColor Color)
{
    private const int Italic = 0x02;
    private const int Strike = 0x08;
    private const int Outline = 0x10;
    private const int Shadow = 0x20;
    private const int Condense = 0x40;
    private const int Extend = 0x80;
    private const int BoldWeight = 0x2BC;

    internal static BinaryFont Read(ref BinaryRecord record)
    {
        const double twipsPerPoint = 20;
        var size = record.UInt16() / twipsPerPoint;
        var flags = record.UInt16();
        var isBold = record.UInt16() >= BoldWeight;
        var script = record.UInt16();
        var underline = record.Byte();
        var family = record.Byte();
        var charset = record.Byte();
        _ = record.Byte();
        var color = BinaryColor.Read(ref record);
        var scheme = record.Byte();
        return new BinaryFont(record.Text(), size, flags, isBold, script, underline, family, charset, scheme, color);
    }

    internal static string? UnderlineName(int underline) => underline switch
    {
        0x01 => "single",
        0x02 => "double",
        0x21 => "singleAccounting",
        0x22 => "doubleAccounting",
        _ => null,
    };

    internal static string? ScriptName(int script) => script switch
    {
        1 => "superscript",
        2 => "subscript",
        _ => null,
    };

    internal static string? SchemeName(int scheme) => scheme switch
    {
        1 => "major",
        2 => "minor",
        _ => null,
    };

    /// <summary>Writes the properties of the font, in the order the element of the styles has them.</summary>
    internal void WriteStyle(BinaryXmlWriter xml)
    {
        xml.Start("font");
        WriteEffects(xml);
        WriteValue(xml, "u", UnderlineName(Underline));
        WriteValue(xml, "vertAlign", ScriptName(Script));
        WriteSize(xml);
        WriteColor(xml);
        WriteValue(xml, "name", Name);
        WriteFamily(xml);
        WriteCharset(xml);
        WriteValue(xml, "scheme", SchemeName(Scheme));
        xml.End();
    }

    /// <summary>Writes the properties of the font as those of a run of rich text.</summary>
    internal void WriteRun(BinaryXmlWriter xml)
    {
        xml.Start("rPr");
        WriteEffects(xml);
        WriteValue(xml, "u", UnderlineName(Underline));
        WriteValue(xml, "vertAlign", ScriptName(Script));
        WriteSize(xml);
        WriteColor(xml);
        WriteValue(xml, "rFont", Name);
        WriteFamily(xml);
        WriteCharset(xml);
        WriteValue(xml, "scheme", SchemeName(Scheme));
        xml.End();
    }

    internal static void WriteValue(BinaryXmlWriter xml, string element, string? value)
    {
        if (value is null)
            return;

        xml.Start(element);
        xml.Attribute("val", value);
        xml.End();
    }

    private void WriteEffects(BinaryXmlWriter xml)
    {
        WriteEffect(xml, "b", IsBold);
        WriteEffect(xml, "i", (Flags & Italic) != 0);
        WriteEffect(xml, "strike", (Flags & Strike) != 0);
        WriteEffect(xml, "condense", (Flags & Condense) != 0);
        WriteEffect(xml, "extend", (Flags & Extend) != 0);
        WriteEffect(xml, "outline", (Flags & Outline) != 0);
        WriteEffect(xml, "shadow", (Flags & Shadow) != 0);
    }

    private static void WriteEffect(BinaryXmlWriter xml, string element, bool isOn)
    {
        if (isOn)
            xml.Empty(element);
    }

    private void WriteSize(BinaryXmlWriter xml)
    {
        xml.Start("sz");
        xml.Attribute("val", Size);
        xml.End();
    }

    /// <remarks>Excel leaves an automatic colour out here, and a reader takes that as the default.</remarks>
    private void WriteColor(BinaryXmlWriter xml)
    {
        if (!Color.IsAutomatic)
            Color.Write(xml, "color");
    }

    private void WriteFamily(BinaryXmlWriter xml)
    {
        if (Family == 0)
            return;

        xml.Start("family");
        xml.Attribute("val", Family);
        xml.End();
    }

    private void WriteCharset(BinaryXmlWriter xml)
    {
        if (Charset == 0)
            return;

        xml.Start("charset");
        xml.Attribute("val", Charset);
        xml.End();
    }
}
