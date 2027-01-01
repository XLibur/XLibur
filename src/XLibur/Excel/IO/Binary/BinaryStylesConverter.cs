using System;
using System.Collections.Generic;
using System.Globalization;

namespace XLibur.Excel.IO.Binary;

/// <summary>Writes the styles part of an .xlsx from the one of an .xlsb.</summary>
internal static class BinaryStylesConverter
{
    private const int NoFormat = 0xFFFF;

    private static readonly string[] HorizontalAlignments =
        ["general", "left", "center", "right", "fill", "justify", "centerContinuous", "distributed"];

    private static readonly string[] VerticalAlignments = ["top", "center", "bottom", "justify", "distributed"];

    private static readonly string[] BorderStyles =
    [
        "none", "thin", "medium", "dashed", "dotted", "thick", "double", "hair", "mediumDashed", "dashDot",
        "mediumDashDot", "dashDotDot", "mediumDashDotDot", "slantDashDot",
    ];

    private static readonly string[] Patterns =
    [
        "none", "solid", "mediumGray", "darkGray", "lightGray", "darkHorizontal", "darkVertical", "darkDown", "darkUp",
        "darkGrid", "darkTrellis", "lightHorizontal", "lightVertical", "lightDown", "lightUp", "lightGrid",
        "lightTrellis", "gray125", "gray0625",
    ];

    private static readonly string[] TableStyleElements =
    [
        "wholeTable", "headerRow", "totalRow", "firstColumn", "lastColumn", "firstRowStripe", "secondRowStripe",
        "firstColumnStripe", "secondColumnStripe", "firstHeaderCell", "lastHeaderCell", "firstTotalCell",
        "lastTotalCell", "firstSubtotalColumn", "secondSubtotalColumn", "thirdSubtotalColumn", "firstSubtotalRow",
        "secondSubtotalRow", "thirdSubtotalRow", "blankRow", "firstColumnSubheading", "secondColumnSubheading",
        "thirdColumnSubheading", "firstRowSubheading", "secondRowSubheading", "thirdRowSubheading", "pageFieldLabels",
        "pageFieldValues",
    ];

    /// <summary>Reads what the other parts take from the styles.</summary>
    internal static BinaryStyles ReadStyles(BinaryRecordReader reader)
    {
        const int futureHeaderLength = 4;
        var styles = new BinaryStyles([], [], []);
        while (reader.Read())
        {
            var record = reader.Record;
            if (reader.Type == BinaryRecordType.Font)
            {
                styles.Fonts.Add(BinaryFont.Read(ref record));
            }
            else if (reader.Type == BinaryRecordType.DXF)
            {
                styles.Formats.Add(record.Bytes((uint)record.Remaining).ToArray());
            }
            else if (reader.Type == BinaryRecordType.DXF14)
            {
                _ = record.Bytes(futureHeaderLength);
                styles.FutureFormats.Add(record.Bytes((uint)record.Remaining).ToArray());
            }
        }

        return styles;
    }

    internal static void Convert(BinaryRecordReader reader, BinaryXmlWriter xml)
    {
        var content = Collect(reader);

        xml.StartRoot("styleSheet");
        WriteList(xml, "numFmts", content.NumberFormats, reader.PartName, WriteNumberFormat);
        WriteList(xml, "fonts", content.Fonts, reader.PartName, static (ref BinaryRecord record, BinaryXmlWriter target) =>
            BinaryFont.Read(ref record).WriteStyle(target));
        WriteList(xml, "fills", content.Fills, reader.PartName, WriteFill);
        WriteList(xml, "borders", content.Borders, reader.PartName, WriteBorder);
        WriteList(xml, "cellStyleXfs", content.StyleFormats, reader.PartName, WriteFormat);
        WriteList(xml, "cellXfs", content.CellFormats, reader.PartName, WriteFormat);
        WriteList(xml, "cellStyles", content.Styles, reader.PartName, WriteStyle);
        WriteList(xml, "dxfs", content.DifferentialFormats, reader.PartName, static (ref BinaryRecord record, BinaryXmlWriter target) =>
        {
            target.Start("dxf");
            WriteDifferentialFormat(ref record, target);
            target.End();
        });
        WriteTableStyles(xml, content, reader.PartName);
        WriteColors(xml, content, reader.PartName);
        xml.EndDocument();
    }

    private static Content Collect(BinaryRecordReader reader)
    {
        var content = new Content();
        var formats = content.CellFormats;
        while (reader.Read())
        {
            switch (reader.Type)
            {
                case BinaryRecordType.BeginCellStyleXFs:
                    formats = content.StyleFormats;
                    break;
                case BinaryRecordType.BeginCellXFs:
                    formats = content.CellFormats;
                    break;
                case BinaryRecordType.XF:
                    Keep(formats);
                    break;
                case BinaryRecordType.Fmt:
                    Keep(content.NumberFormats);
                    break;
                case BinaryRecordType.Font:
                    Keep(content.Fonts);
                    break;
                case BinaryRecordType.Fill:
                    Keep(content.Fills);
                    break;
                case BinaryRecordType.Border:
                    Keep(content.Borders);
                    break;
                case BinaryRecordType.Style:
                    Keep(content.Styles);
                    break;
                case BinaryRecordType.DXF:
                    Keep(content.DifferentialFormats);
                    break;
                case BinaryRecordType.BeginTableStyles:
                    content.TableStyleDefaults = reader.Record.Bytes((uint)reader.Record.Remaining).ToArray();
                    break;
                case BinaryRecordType.BeginTableStyle:
                    content.TableStyles.Add((reader.Record.Bytes((uint)reader.Record.Remaining).ToArray(), []));
                    break;
                case BinaryRecordType.TableStyleElement when content.TableStyles.Count > 0:
                    Keep(content.TableStyles[^1].Elements);
                    break;
                case BinaryRecordType.IndexedColor:
                    Keep(content.IndexedColors);
                    break;
                case BinaryRecordType.MRUColor:
                    Keep(content.RecentColors);
                    break;
            }
        }

        return content;

        void Keep(List<byte[]> list) => list.Add(reader.Record.Bytes((uint)reader.Record.Remaining).ToArray());
    }

    private static void WriteList(BinaryXmlWriter xml, string element, List<byte[]> records, string partName,
        RecordWriter write)
    {
        if (records.Count == 0)
            return;

        xml.Start(element);
        xml.Attribute("count", records.Count);
        foreach (var data in records)
        {
            var record = new BinaryRecord(data, partName);
            write(ref record, xml);
        }

        xml.End();
    }

    private static void WriteNumberFormat(ref BinaryRecord record, BinaryXmlWriter xml)
    {
        xml.Start("numFmt");
        xml.Attribute("numFmtId", record.UInt16());
        xml.Attribute("formatCode", record.Text());
        xml.End();
    }

    private static void WriteFill(ref BinaryRecord record, BinaryXmlWriter xml)
    {
        const uint gradient = 0x28;
        var pattern = record.UInt32();
        var foreground = BinaryColor.Read(ref record);
        var background = BinaryColor.Read(ref record);

        xml.Start("fill");
        if (pattern == gradient)
        {
            StartGradient(ref record, xml);
            const int stopLength = 16;
            var count = record.Count(stopLength);
            for (var i = 0; i < count; i++)
            {
                var color = BinaryColor.Read(ref record);
                WriteStop(xml, record.Double(), color);
            }

            xml.End();
        }
        else
        {
            xml.Start("patternFill");
            xml.Attribute("patternType", BinaryXmlWriter.NameOf(Patterns, pattern));
            var hasDefaultBackground = IsDefault(background, 65);
            var isPlain = pattern is 0 or 17 && IsDefault(foreground, 64) && hasDefaultBackground;
            if (!isPlain)
                foreground.Write(xml, "fgColor");
            if (!hasDefaultBackground)
                background.Write(xml, "bgColor");

            xml.End();
        }

        xml.End();

        static bool IsDefault(BinaryColor color, int index) => color.IsAutomatic || color.Index == index;
    }

    private static void StartGradient(ref BinaryRecord record, BinaryXmlWriter xml)
    {
        var isPath = record.UInt32() != 0;
        var degree = record.Double();
        var left = record.Double();
        var right = record.Double();
        var top = record.Double();
        var bottom = record.Double();
        xml.Start("gradientFill");
        if (isPath)
        {
            xml.Attribute("type", "path");
            xml.Attribute("left", left);
            xml.Attribute("right", right);
            xml.Attribute("top", top);
            xml.Attribute("bottom", bottom);
        }
        else
        {
            xml.Attribute("degree", degree);
        }
    }

    private static void WriteStop(BinaryXmlWriter xml, double position, BinaryColor color)
    {
        xml.Start("stop");
        xml.Attribute("position", position);
        color.Write(xml, "color");
        xml.End();
    }

    private static void WriteBorder(ref BinaryRecord record, BinaryXmlWriter xml)
    {
        var flags = record.Byte();
        var top = ReadLine(ref record);
        var bottom = ReadLine(ref record);
        var left = ReadLine(ref record);
        var right = ReadLine(ref record);
        var diagonal = ReadLine(ref record);

        xml.Start("border");
        xml.Flag("diagonalUp", (flags & 2) != 0);
        xml.Flag("diagonalDown", (flags & 1) != 0);
        WriteLine(xml, "left", left);
        WriteLine(xml, "right", right);
        WriteLine(xml, "top", top);
        WriteLine(xml, "bottom", bottom);
        WriteLine(xml, "diagonal", diagonal);
        xml.End();

        static (int Style, BinaryColor Color) ReadLine(ref BinaryRecord record)
        {
            var style = record.UInt16() & 0xFF;
            return (style, BinaryColor.Read(ref record));
        }
    }

    private static void WriteLine(BinaryXmlWriter xml, string element, (int Style, BinaryColor Color) line)
    {
        xml.Start(element);
        if (line.Style != 0)
        {
            xml.Attribute("style", BinaryXmlWriter.NameOf(BorderStyles, (uint)line.Style));
            line.Color.Write(xml, "color");
        }

        xml.End();
    }

    private static void WriteFormat(ref BinaryRecord record, BinaryXmlWriter xml)
    {
        var parent = record.UInt16();
        var numberFormat = record.UInt16();
        var font = record.UInt16();
        var fill = record.UInt16();
        var border = record.UInt16();
        var alignment = new Alignment(record.Byte(), record.Byte(), record.UInt16());
        var attributes = record.UInt16();
        var isStyle = parent == NoFormat;

        xml.Start("xf");
        xml.Attribute("numFmtId", numberFormat);
        xml.Attribute("fontId", font);
        xml.Attribute("fillId", fill);
        xml.Attribute("borderId", border);
        if (!isStyle)
            xml.Attribute("xfId", parent);

        xml.Flag("quotePrefix", (alignment.Flags & 0x8000) != 0);
        xml.Flag("pivotButton", (alignment.Flags & 0x4000) != 0);

        // The bits of a cell's format say which of its parts are its own, those of a style which of its
        // parts it leaves alone.
        WriteApplies("applyNumberFormat", 0x01);
        WriteApplies("applyFont", 0x02);
        WriteApplies("applyFill", 0x10);
        WriteApplies("applyBorder", 0x08);
        WriteApplies("applyAlignment", 0x04);
        WriteApplies("applyProtection", 0x20);

        alignment.Write(xml);
        const int locked = 0x1000;
        const int hidden = 0x2000;
        if ((alignment.Flags & (locked | hidden)) != locked)
        {
            xml.Start("protection");
            xml.Flag("locked", (alignment.Flags & locked) != 0, defaultValue: true);
            xml.Flag("hidden", (alignment.Flags & hidden) != 0);
            xml.End();
        }

        xml.End();

        void WriteApplies(string name, int bit)
        {
            if ((attributes & bit) != 0)
                xml.Attribute(name, isStyle ? 0 : 1);
        }
    }

    private static void WriteStyle(ref BinaryRecord record, BinaryXmlWriter xml)
    {
        const int noLevel = 0xFF;
        var format = record.UInt32();
        var flags = record.UInt16();
        var builtin = record.Byte();
        var level = record.Byte();
        xml.Start("cellStyle");
        xml.Attribute("name", record.Text());
        xml.Attribute("xfId", format);
        if ((flags & 1) != 0)
        {
            xml.Attribute("builtinId", builtin);
            const int rowLevel = 1;
            const int columnLevel = 2;
            if (builtin is rowLevel or columnLevel && level != noLevel)
                xml.Attribute("iLevel", level);
        }

        xml.Flag("hidden", (flags & 2) != 0);
        xml.Flag("customBuiltin", (flags & 4) != 0);
        xml.End();
    }

    /// <summary>Writes what a <c>dxf</c> element holds.</summary>
    /// <remarks>
    /// A differential format is a list of properties. The element groups them, so they are put in a set
    /// first and each group is written from it.
    /// </remarks>
    internal static void WriteDifferentialFormat(ref BinaryRecord record, BinaryXmlWriter xml)
    {
        _ = record.Bytes(4);
        var count = record.UInt16();
        var properties = new Dictionary<int, byte[]>();
        var stops = new List<byte[]>();
        for (var i = 0; i < count; i++)
        {
            const int headerLength = 4;
            var type = record.UInt16();
            var length = record.UInt16();
            if (length < headerLength)
                throw record.Malformed("a property of a format is shorter than its fields");

            var data = record.Bytes((uint)(length - headerLength)).ToArray();
            if (type == DifferentialProperty.GradientStop)
                stops.Add(data);
            else
                properties[type] = data;
        }

        new DifferentialFormat(properties, stops, record.PartName).Write(xml);
    }

    private static void WriteTableStyles(BinaryXmlWriter xml, Content content, string partName)
    {
        if (content.TableStyleDefaults is not { } defaults)
            return;

        var record = new BinaryRecord(defaults, partName);
        _ = record.UInt32();
        xml.Start("tableStyles");
        xml.Attribute("count", content.TableStyles.Count);
        xml.Attribute("defaultTableStyle", record.NullableText());
        xml.Attribute("defaultPivotStyle", record.NullableText());
        foreach (var (data, elements) in content.TableStyles)
        {
            record = new BinaryRecord(data, partName);
            var flags = record.UInt16();
            _ = record.UInt32();
            xml.Start("tableStyle");
            xml.Attribute("name", record.Text());
            xml.Flag("pivot", (flags & 2) != 0, defaultValue: true);
            xml.Flag("table", (flags & 4) != 0, defaultValue: true);
            xml.Attribute("count", elements.Count);
            foreach (var element in elements)
                WriteTableStyleElement(xml, new BinaryRecord(element, partName));

            xml.End();
        }

        xml.End();
    }

    private static void WriteTableStyleElement(BinaryXmlWriter xml, BinaryRecord record)
    {
        const int firstStripe = 5;
        const int lastStripe = 8;
        var type = record.UInt32();
        var size = record.UInt32();
        if (BinaryXmlWriter.NameOf(TableStyleElements, type) is not { } name)
            return;

        xml.Start("tableStyleElement");
        xml.Attribute("type", name);
        if (type is >= firstStripe and <= lastStripe && size != 1)
            xml.Attribute("size", size);

        xml.FormatIndex("dxfId", record.UInt32());
        xml.End();
    }

    private static void WriteColors(BinaryXmlWriter xml, Content content, string partName)
    {
        if (content.IndexedColors.Count == 0 && content.RecentColors.Count == 0)
            return;

        xml.Start("colors");
        if (content.IndexedColors.Count > 0)
        {
            xml.Start("indexedColors");
            foreach (var data in content.IndexedColors)
            {
                var record = new BinaryRecord(data, partName);
                const uint opaque = 0xFF000000;
                var rgb = opaque | (uint)(record.Byte() << 16 | record.Byte() << 8 | record.Byte());
                xml.Start("rgbColor");
                xml.Attribute("rgb", rgb.ToString("X8", CultureInfo.InvariantCulture));
                xml.End();
            }

            xml.End();
        }

        if (content.RecentColors.Count > 0)
        {
            xml.Start("mruColors");
            foreach (var data in content.RecentColors)
            {
                var record = new BinaryRecord(data, partName);
                BinaryColor.Read(ref record).Write(xml, "color");
            }

            xml.End();
        }

        xml.End();
    }

    private delegate void RecordWriter(ref BinaryRecord record, BinaryXmlWriter xml);

    /// <summary>The records of the part by the list each is in, because a list states its count first.</summary>
    private sealed class Content
    {
        internal List<byte[]> NumberFormats { get; } = [];
        internal List<byte[]> Fonts { get; } = [];
        internal List<byte[]> Fills { get; } = [];
        internal List<byte[]> Borders { get; } = [];
        internal List<byte[]> StyleFormats { get; } = [];
        internal List<byte[]> CellFormats { get; } = [];
        internal List<byte[]> Styles { get; } = [];
        internal List<byte[]> DifferentialFormats { get; } = [];
        internal byte[]? TableStyleDefaults { get; set; }
        internal List<(byte[] Data, List<byte[]> Elements)> TableStyles { get; } = [];
        internal List<byte[]> IndexedColors { get; } = [];
        internal List<byte[]> RecentColors { get; } = [];
    }

    private readonly record struct Alignment(int Rotation, int Indent, int Flags)
    {
        internal void Write(BinaryXmlWriter xml)
        {
            const int bottom = 2;
            const int general = 0;
            var horizontal = Flags & 7;
            var vertical = (Flags >> 3) & 7;
            var wraps = (Flags & 0x40) != 0;
            var justifiesLastLine = (Flags & 0x80) != 0;
            var shrinks = (Flags & 0x100) != 0;
            var readingOrder = (Flags >> 10) & 3;
            if (horizontal == general && vertical == bottom && Rotation == 0 && Indent == 0 && !wraps &&
                !justifiesLastLine && !shrinks && readingOrder == 0)
            {
                return;
            }

            xml.Start("alignment");
            if (horizontal != general)
                xml.Attribute("horizontal", HorizontalAlignments[horizontal]);
            if (vertical != bottom)
                xml.Attribute("vertical", BinaryXmlWriter.NameOf(VerticalAlignments, (uint)vertical));
            if (Rotation != 0)
                xml.Attribute("textRotation", Rotation);

            xml.Flag("wrapText", wraps);
            if (Indent != 0)
                xml.Attribute("indent", Indent);

            xml.Flag("justifyLastLine", justifiesLastLine);
            xml.Flag("shrinkToFit", shrinks);
            if (readingOrder != 0)
                xml.Attribute("readingOrder", readingOrder);

            xml.End();
        }
    }

    /// <summary>The types of the properties of a differential format (MS-XLSB 2.5.159, XFProp).</summary>
    private static class DifferentialProperty
    {
        internal const int Pattern = 0x00;
        internal const int Foreground = 0x01;
        internal const int Background = 0x02;
        internal const int Gradient = 0x03;
        internal const int GradientStop = 0x04;
        internal const int TextColor = 0x05;
        internal const int TopBorder = 0x06;
        internal const int BottomBorder = 0x07;
        internal const int LeftBorder = 0x08;
        internal const int RightBorder = 0x09;
        internal const int DiagonalBorder = 0x0A;
        internal const int VerticalBorder = 0x0B;
        internal const int HorizontalBorder = 0x0C;
        internal const int DiagonalUp = 0x0D;
        internal const int DiagonalDown = 0x0E;
        internal const int HorizontalAlignment = 0x0F;
        internal const int VerticalAlignment = 0x10;
        internal const int Rotation = 0x11;
        internal const int Indent = 0x12;
        internal const int ReadingOrder = 0x13;
        internal const int Wrap = 0x14;
        internal const int JustifyLastLine = 0x15;
        internal const int Shrink = 0x16;
        internal const int FontName = 0x18;
        internal const int Bold = 0x19;
        internal const int Underline = 0x1A;
        internal const int Script = 0x1B;
        internal const int Italic = 0x1C;
        internal const int Strike = 0x1D;
        internal const int Outline = 0x1E;
        internal const int Shadow = 0x1F;
        internal const int Condense = 0x20;
        internal const int Extend = 0x21;
        internal const int Charset = 0x22;
        internal const int Family = 0x23;
        internal const int Size = 0x24;
        internal const int Scheme = 0x25;
        internal const int NumberFormatCode = 0x26;
        internal const int NumberFormatId = 0x29;
        internal const int RelativeIndent = 0x2A;
        internal const int Locked = 0x2B;
        internal const int Hidden = 0x2C;
    }

    private sealed class DifferentialFormat(Dictionary<int, byte[]> properties, List<byte[]> stops, string partName)
    {
        internal void Write(BinaryXmlWriter xml)
        {
            WriteFontChange(xml);
            WriteNumberFormatChange(xml);
            WriteFillChange(xml);
            WriteAlignmentChange(xml);
            WriteBorderChange(xml);
            WriteProtectionChange(xml);
        }

        private bool Has(int first, int last)
        {
            for (var type = first; type <= last; type++)
            {
                if (properties.ContainsKey(type))
                    return true;
            }

            return false;
        }

        private bool TryGet(int type, out BinaryRecord record)
        {
            var isFound = properties.TryGetValue(type, out var data);
            record = new BinaryRecord(data, partName);
            return isFound;
        }

        private void WriteFontChange(BinaryXmlWriter xml)
        {
            if (!properties.ContainsKey(DifferentialProperty.TextColor)
                && !Has(DifferentialProperty.FontName, DifferentialProperty.Scheme))
            {
                return;
            }

            const int boldWeight = 0x2BC;
            const double twipsPerPoint = 20;
            xml.Start("font");
            if (TryGet(DifferentialProperty.Bold, out var bold))
                WriteSwitch("b", bold.UInt16() >= boldWeight);

            WriteEffect(DifferentialProperty.Italic, "i");
            WriteEffect(DifferentialProperty.Strike, "strike");
            WriteEffect(DifferentialProperty.Condense, "condense");
            WriteEffect(DifferentialProperty.Extend, "extend");
            WriteEffect(DifferentialProperty.Outline, "outline");
            WriteEffect(DifferentialProperty.Shadow, "shadow");
            if (TryGet(DifferentialProperty.Underline, out var underline))
                BinaryFont.WriteValue(xml, "u", BinaryFont.UnderlineName(underline.UInt16()) ?? "none");
            if (TryGet(DifferentialProperty.Script, out var script))
                BinaryFont.WriteValue(xml, "vertAlign", BinaryFont.ScriptName(script.UInt16()) ?? "baseline");
            if (TryGet(DifferentialProperty.Size, out var size))
            {
                xml.Start("sz");
                xml.Attribute("val", size.UInt32() / twipsPerPoint);
                xml.End();
            }

            WriteColor(xml, DifferentialProperty.TextColor, "color");
            if (TryGet(DifferentialProperty.FontName, out var name))
                BinaryFont.WriteValue(xml, "name", name.ShortText());

            WriteNumber(DifferentialProperty.Family, "family");
            WriteNumber(DifferentialProperty.Charset, "charset");
            if (TryGet(DifferentialProperty.Scheme, out var scheme))
                BinaryFont.WriteValue(xml, "scheme", BinaryFont.SchemeName(scheme.Byte()) ?? "none");

            xml.End();

            void WriteEffect(int type, string element)
            {
                if (TryGet(type, out var effect))
                    WriteSwitch(element, effect.Byte() != 0);
            }

            void WriteSwitch(string element, bool isOn)
            {
                xml.Start(element);
                xml.Flag("val", isOn, defaultValue: true);
                xml.End();
            }

            void WriteNumber(int type, string element)
            {
                if (!TryGet(type, out var number))
                    return;

                xml.Start(element);
                xml.Attribute("val", number.Byte());
                xml.End();
            }
        }

        private void WriteNumberFormatChange(BinaryXmlWriter xml)
        {
            if (!TryGet(DifferentialProperty.NumberFormatId, out var id))
                return;

            xml.Start("numFmt");
            xml.Attribute("numFmtId", id.UInt16());
            xml.Attribute("formatCode", TryGet(DifferentialProperty.NumberFormatCode, out var code) ? code.ShortText() : "General");
            xml.End();
        }

        private void WriteFillChange(BinaryXmlWriter xml)
        {
            if (TryGet(DifferentialProperty.Gradient, out var gradient))
            {
                xml.Start("fill");
                StartGradient(ref gradient, xml);
                foreach (var data in stops)
                {
                    var stop = new BinaryRecord(data, partName);
                    _ = stop.UInt16();
                    var position = stop.Double();
                    WriteStop(xml, position, BinaryColor.Read(ref stop));
                }

                xml.End();
                xml.End();
                return;
            }

            if (!Has(DifferentialProperty.Pattern, DifferentialProperty.Background))
                return;

            xml.Start("fill");
            xml.Start("patternFill");
            if (TryGet(DifferentialProperty.Pattern, out var pattern))
                xml.Attribute("patternType", BinaryXmlWriter.NameOf(Patterns, pattern.Byte()));

            WriteColor(xml, DifferentialProperty.Foreground, "fgColor");
            WriteColor(xml, DifferentialProperty.Background, "bgColor");
            xml.End();
            xml.End();
        }

        private void WriteColor(BinaryXmlWriter xml, int type, string element)
        {
            if (TryGet(type, out var color))
                BinaryColor.Read(ref color).Write(xml, element);
        }

        private void WriteAlignmentChange(BinaryXmlWriter xml)
        {
            if (!Has(DifferentialProperty.HorizontalAlignment, DifferentialProperty.Shrink)
                && !properties.ContainsKey(DifferentialProperty.RelativeIndent))
            {
                return;
            }

            xml.Start("alignment");
            if (TryGet(DifferentialProperty.HorizontalAlignment, out var horizontal))
                xml.Attribute("horizontal", BinaryXmlWriter.NameOf(HorizontalAlignments, horizontal.Byte()));
            if (TryGet(DifferentialProperty.VerticalAlignment, out var vertical))
                xml.Attribute("vertical", BinaryXmlWriter.NameOf(VerticalAlignments, vertical.Byte()));
            if (TryGet(DifferentialProperty.Rotation, out var rotation))
                xml.Attribute("textRotation", rotation.Byte());

            WriteFlag(DifferentialProperty.Wrap, "wrapText");
            if (TryGet(DifferentialProperty.Indent, out var indent))
                xml.Attribute("indent", indent.UInt16());

            const int noRelativeIndent = 255;
            if (TryGet(DifferentialProperty.RelativeIndent, out var relative) && relative.Int16() is var value and not noRelativeIndent)
                xml.Attribute("relativeIndent", value);

            WriteFlag(DifferentialProperty.JustifyLastLine, "justifyLastLine");
            WriteFlag(DifferentialProperty.Shrink, "shrinkToFit");
            if (TryGet(DifferentialProperty.ReadingOrder, out var readingOrder))
                xml.Attribute("readingOrder", readingOrder.Byte());

            xml.End();

            void WriteFlag(int type, string name)
            {
                if (TryGet(type, out var flag))
                    xml.Attribute(name, flag.Byte() != 0 ? 1 : 0);
            }
        }

        private void WriteBorderChange(BinaryXmlWriter xml)
        {
            if (!Has(DifferentialProperty.TopBorder, DifferentialProperty.DiagonalDown))
                return;

            xml.Start("border");
            if (TryGet(DifferentialProperty.DiagonalUp, out var up))
                xml.Flag("diagonalUp", up.Byte() != 0);
            if (TryGet(DifferentialProperty.DiagonalDown, out var down))
                xml.Flag("diagonalDown", down.Byte() != 0);

            WriteSide(DifferentialProperty.LeftBorder, "left");
            WriteSide(DifferentialProperty.RightBorder, "right");
            WriteSide(DifferentialProperty.TopBorder, "top");
            WriteSide(DifferentialProperty.BottomBorder, "bottom");
            WriteSide(DifferentialProperty.DiagonalBorder, "diagonal");
            WriteSide(DifferentialProperty.VerticalBorder, "vertical");
            WriteSide(DifferentialProperty.HorizontalBorder, "horizontal");
            xml.End();

            void WriteSide(int type, string element)
            {
                if (!TryGet(type, out var side))
                    return;

                var color = BinaryColor.Read(ref side);
                WriteLine(xml, element, (side.UInt16(), color));
            }
        }

        private void WriteProtectionChange(BinaryXmlWriter xml)
        {
            if (!Has(DifferentialProperty.Locked, DifferentialProperty.Hidden))
                return;

            xml.Start("protection");
            if (TryGet(DifferentialProperty.Locked, out var locked))
                xml.Attribute("locked", locked.Byte() != 0 ? 1 : 0);
            if (TryGet(DifferentialProperty.Hidden, out var hidden))
                xml.Attribute("hidden", hidden.Byte() != 0 ? 1 : 0);

            xml.End();
        }
    }
}
