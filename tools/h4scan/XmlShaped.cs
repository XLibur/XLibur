using System;
using System.IO;
using System.Xml;

namespace H4Scan;

/// <summary>The tokenizer half of WorksheetSheetDataReader: the same XmlReader calls, no model setters.</summary>
public static class XmlShaped
{
    const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    const string Strict = "http://purl.oclc.org/ooxml/spreadsheetml/main";
    const string X14ac = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac";

    public static XmlReader Create(Stream s) => XmlReader.Create(s, new XmlReaderSettings
    {
        DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, IgnoreWhitespace = true,
        IgnoreComments = true, IgnoreProcessingInstructions = true, CloseInput = false,
    });

    public static long Bare(byte[] xml, int length)
    {
        using var r = Create(new MemoryStream(xml, 0, length, false));
        long n = 0;
        while (r.Read()) n++;
        return n;
    }

    public static void Run<TSink>(byte[] xml, int length, ref TSink sink) where TSink : ISink
    {
        using var r = Create(new MemoryStream(xml, 0, length, false));
        Run(r, ref sink);
    }

    public static void Run<TSink>(XmlReader r, ref TSink sink) where TSink : ISink
    {
        while (r.Read())
        {
            if (r.NodeType == XmlNodeType.Element && r.LocalName == "sheetData" && IsMain(r.NamespaceURI))
                break;
        }
        if (r.EOF || r.IsEmptyElement) return;
        r.Read();
        var buf = new char[64];
        var lastRow = 0;
        while (MoveToChild(r))
        {
            if (IsMainEl(r, "row")) LoadRow(r, buf, ref lastRow, ref sink);
            else r.Skip();
        }
    }

    static bool IsMain(string ns) => ReferenceEquals(ns, Main) || ns == Main || ns == Strict;
    static bool IsMainEl(XmlReader r, string ln) => r.NodeType == XmlNodeType.Element && r.LocalName == ln && IsMain(r.NamespaceURI);

    static bool MoveToChild(XmlReader r)
    {
        while (r.NodeType is not (XmlNodeType.Element or XmlNodeType.EndElement)) { if (!r.Read()) break; }
        return r.NodeType == XmlNodeType.Element;
    }

    static void LoadRow<TSink>(XmlReader r, char[] buf, ref int lastRow, ref TSink sink) where TSink : ISink
    {
        var empty = r.IsEmptyElement;
        int rr = 0, style = -1; double dy = double.NaN, ht = double.NaN;
        if (r.HasAttributes)
        {
            while (r.MoveToNextAttribute())
            {
                var ns = r.NamespaceURI; var ln = r.LocalName;
                if (ns.Length == 0)
                {
                    if (ln is not ("r" or "ht" or "customHeight" or "hidden" or "collapsed" or "outlineLevel" or "ph" or "customFormat" or "s")) continue;
                    var v = ReadValueSpan(r, buf);
                    switch (ln)
                    {
                        case "r": _ = Num.TryParseNonNegInt(v, out rr); break;
                        case "ht": ht = double.Parse(v, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture); break;
                        case "s": style = int.Parse(v); break;
                    }
                }
                else if (ln == "dyDescent" && ns == X14ac)
                {
                    var v = ReadValueSpan(r, buf);
                    dy = double.Parse(v, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture);
                }
            }
            r.MoveToElement();
        }
        var rowIndex = rr == 0 ? lastRow + 1 : rr;
        lastRow = rowIndex;
        sink.Row(rowIndex, rr, dy, ht, style);
        r.Read();
        if (empty) return;
        while (MoveToChild(r))
        {
            if (IsMainEl(r, "c")) LoadCell(r, buf, rowIndex, ref sink);
            else r.Skip();
        }
        r.Read();
    }

    static void LoadCell<TSink>(XmlReader r, char[] buf, int rowIndex, ref TSink sink) where TSink : ISink
    {
        var c = new CellTok { Row = rowIndex, Si = -1, Cm = -1, Vm = -1 };
        var empty = r.IsEmptyElement;
        if (r.HasAttributes)
        {
            while (r.MoveToNextAttribute())
            {
                if (r.NamespaceURI.Length != 0) continue;
                var ln = r.LocalName;
                if (ln is not ("r" or "s" or "t" or "ph" or "cm" or "vm")) continue;
                var v = ReadValueSpan(r, buf);
                switch (ln)
                {
                    case "r": if (!Num.TryParseRef(v, out var rw, out c.Col)) throw new FormatException("ref"); c.Row = rw; break;
                    case "s": _ = Num.TryParseNonNegInt(v, out c.Style); break;
                    case "t": c.Type = ParseType(v); break;
                    case "ph": c.Ph = v.SequenceEqual("1") || v.Equals("true", StringComparison.OrdinalIgnoreCase); break;
                    case "cm": c.Cm = uint.Parse(v); break;
                    case "vm": c.Vm = uint.Parse(v); break;
                }
            }
            r.MoveToElement();
        }
        if (empty) { sink.Cell(in c); r.Read(); return; }
        r.Read();
        MoveToChild(r);
        if (IsMainEl(r, "f"))
        {
            c.HasF = true;
            if (r.HasAttributes)
            {
                while (r.MoveToNextAttribute())
                {
                    if (r.NamespaceURI.Length != 0) continue;
                    switch (r.LocalName)
                    {
                        case "ref": c.FRef = r.Value; break;
                        case "t": var t = ReadValueSpan(r, buf); c.FType = t.SequenceEqual("shared") ? (byte)1 : t.SequenceEqual("array") ? (byte)2 : t.SequenceEqual("dataTable") ? (byte)3 : (byte)0; break;
                        case "si": c.Si = (int)uint.Parse(ReadValueSpan(r, buf)); break;
                    }
                }
                r.MoveToElement();
            }
            c.F = r.ReadElementContentAsString();
            MoveToChild(r);
        }
        if (IsMainEl(r, "v"))
        {
            c.HasV = true;
            var len = ReadElementContentIntoBuffer(r, buf, out var overflow);
            c.V = len >= 0 ? buf.AsSpan(0, len) : overflow.AsSpan();
            MoveToChild(r);
        }
        if (IsMainEl(r, "is"))
        {
            c.HasIs = true;
            c.IsXml = r.ReadOuterXml();
        }
        sink.Cell(in c);
        while (MoveToChild(r)) r.Skip();
        r.Read();
    }

    static byte ParseType(ReadOnlySpan<char> t) => t switch
    {
        "s" => 1, "n" => 0, "b" => 2, "e" => 3, "str" => 4, "inlineStr" => 5, "d" => 6,
        _ => throw new FormatException("Unknown cell type."),
    };

    static ReadOnlySpan<char> ReadValueSpan(XmlReader r, char[] buf)
    {
        var length = 0; int read;
        while ((read = r.ReadValueChunk(buf, length, buf.Length - length)) > 0)
        {
            length += read;
            if (length < buf.Length) continue;
            var sb = new System.Text.StringBuilder().Append(buf, 0, length);
            while ((read = r.ReadValueChunk(buf, 0, buf.Length)) > 0) sb.Append(buf, 0, read);
            return sb.ToString();
        }
        return buf.AsSpan(0, length);
    }

    static int ReadElementContentIntoBuffer(XmlReader r, char[] buf, out string? overflow)
    {
        overflow = null;
        if (r.IsEmptyElement) { r.Read(); return 0; }
        r.Read();
        var length = 0; System.Text.StringBuilder? sb = null;
        while (r.NodeType is XmlNodeType.Text or XmlNodeType.CDATA or XmlNodeType.SignificantWhitespace or XmlNodeType.Whitespace)
        {
            int read;
            while ((read = r.ReadValueChunk(buf, length, buf.Length - length)) > 0)
            {
                length += read;
                if (length < buf.Length) continue;
                sb ??= new System.Text.StringBuilder();
                sb.Append(buf, 0, length); length = 0;
            }
            r.Read();
        }
        r.Read();
        if (sb is null) return length;
        if (length > 0) sb.Append(buf, 0, length);
        overflow = sb.ToString();
        return -1;
    }
}
