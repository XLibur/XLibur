using System;
using System.Buffers;
using System.Text;
#pragma warning disable S3776, S1067, S907, S1541, S138, S2368, S1854, S1481, S108, S3218, S4136, CA1502

namespace XLibur.Excel.IO.H4;

/// <summary>THROWAWAY H4 prototype. One cell as the scanner hands it over; spans valid during the callback.</summary>
internal ref struct CellTok
{
    public int Row;
    public int Col;
    public int Style;
    public byte Type;
    public bool HasV;
    public ReadOnlySpan<char> V;
    public bool HasF;
    public string? F;
    public byte FType;
    public int Si;
    public string? FRef;
    public bool HasIs;
    public string? IsXml;
    public long Cm;
    public long Vm;
    public bool Ph;
}

internal struct RowAttrs
{
    public int R;
    public double Ht;
    public double Dy;
    public int Style;
    public bool CustomHeight, Hidden, Collapsed, Ph, CustomFormat;
    public int OutlineLevel;
}

internal interface ISink
{
    void Row(int rowIndex, in RowAttrs attrs);
    void Cell(in CellTok cell);
}

internal enum ScanStatus { Done, NeedMore, Refused }

/// <summary>Namespace facts the scanner needs, read from the part ahead of the cells.</summary>
internal sealed class ScanContext
{
    public byte[] Prefix = Array.Empty<byte>();      // "" or "x:" — the prefix sheetData was written with
    public byte[]? X14acPrefix;                       // e.g. "x14ac:" — the prefix bound to the x14ac namespace
    public int LastRow;
    public string? RefuseReason;
    public int RefusedAt;
    public int Fallbacks;                             // values that took the decode slow path
}

/// <summary>
/// A UTF-8 byte scanner for the content of sheetData. Reads complete rows only, so a caller streaming the
/// part can stop at a row boundary and ask again with more bytes. Refuses (and says why) anything it cannot
/// read exactly as the XmlReader path would; it never emits a row it has not finished reading.
/// </summary>
internal static class Utf8SheetScanner
{
    static readonly UTF8Encoding StrictUtf8 = new(false, true);

    /// <summary>Scans rows from buf[0..]. consumed = bytes fully processed (a row boundary or the end of sheetData).</summary>
    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveOptimization)]
    public static ScanStatus Scan<TSink>(ReadOnlySpan<byte> buf, bool isFinal, ScanContext ctx, ref TSink sink, out int consumed)
        where TSink : ISink
    {
        Span<char> chars = stackalloc char[64];
        var p = ctx.Prefix;
        consumed = 0;
        var pos = 0;
        Span<byte> rowEnd = stackalloc byte[p.Length + 6];
        "</"u8.CopyTo(rowEnd); p.CopyTo(rowEnd[2..]); "row>"u8.CopyTo(rowEnd[(2 + p.Length)..]);

        while (true)
        {
            // Between rows: anything up to the next '<' is skipped, as XmlReader's caller skips it.
            var lt = buf[pos..].IndexOf((byte)'<');
            if (lt < 0) { if (isFinal) return Refuse(ctx, pos, "eof in sheetData"); return NeedMore(out consumed, pos); }
            if (lt > 0 && buf.Slice(pos, lt).Contains((byte)'&')) return Refuse(ctx, pos, "entity between rows");
            pos += lt;
            var tag = buf[(pos + 1)..];
            if (tag.Length < p.Length + 12 && !isFinal) return NeedMore(out consumed, pos);

            if (tag.Length > 0 && tag[0] == (byte)'/')
            {
                // Must be </{p}sheetData>
                var t2 = tag[1..];
                if (t2.StartsWith(p) && t2[p.Length..].StartsWith("sheetData"u8)) { consumed = pos; return ScanStatus.Done; }
                return Refuse(ctx, pos, "unexpected end tag in sheetData");
            }
            if (!IsName(tag, p, "row"u8)) return Refuse(ctx, pos, tag.Length > 0 && tag[0] is (byte)'!' or (byte)'?' ? "comment/cdata/pi" : "non-row child of sheetData");

            // Bound the row. A '<' cannot appear in text or attribute values, and comments/CDATA are refused inside,
            // so the first end tag of the row's name ends it.
            var startTagEnd = FindTagEnd(buf, pos + 1 + p.Length + 3);
            if (startTagEnd < 0) { if (isFinal || startTagEnd == -1) return Refuse(ctx, pos, "bad row tag"); return NeedMore(out consumed, pos); }
            var selfClosed = buf[startTagEnd - 1] == (byte)'/';
            var rowTag = buf[..(startTagEnd + 1)];
            int rowLimit = buf.Length;
            if (!selfClosed && !isFinal)
            {
                // Streaming: emit nothing until the whole row is in the buffer.
                var e = buf[(startTagEnd + 1)..].IndexOf(rowEnd);
                if (e < 0) return NeedMore(out consumed, pos);
                rowLimit = startTagEnd + 1 + e + rowEnd.Length;
            }

            // Row attributes.
            var attrs = new AttrReader(rowTag, pos + 1 + p.Length + 3);
            int rr = 0, style = -1, seen = 0, ol = 0; double dy = double.NaN, ht = double.NaN;
            bool customHeight = false, hidden = false, collapsed = false, rph = false, customFormat = false;
            while (attrs.Next(out var name, out var value))
            {
                if (name.Length == 1 && name[0] == (byte)'r') { if (!Dup(ref seen, 1) || !TryUInt(value, out rr)) return Refuse(ctx, pos, "row r"); }
                else if (name.SequenceEqual("s"u8)) { if (!Dup(ref seen, 2) || !TryUInt(value, out style)) return Refuse(ctx, pos, "row s"); }
                else if (name.SequenceEqual("ht"u8)) { if (!Dup(ref seen, 4) || !TryDouble(value, chars, out ht)) return Refuse(ctx, pos, "row ht"); }
                else if (ctx.X14acPrefix is { } xp && name.Length == xp.Length + 9 && name.StartsWith(xp) && name[xp.Length..].SequenceEqual("dyDescent"u8))
                { if (!Dup(ref seen, 8) || !TryDouble(value, chars, out dy)) return Refuse(ctx, pos, "row dy"); }
                else if (name.SequenceEqual("spans"u8) || name.SequenceEqual("thickTop"u8) || name.SequenceEqual("thickBot"u8)) { }
                else if (name.SequenceEqual("customHeight"u8)) { if (!TryBool(value, out customHeight)) return Refuse(ctx, pos, "bool"); }
                else if (name.SequenceEqual("customFormat"u8)) { if (!TryBool(value, out customFormat)) return Refuse(ctx, pos, "bool"); }
                else if (name.SequenceEqual("hidden"u8)) { if (!TryBool(value, out hidden)) return Refuse(ctx, pos, "bool"); }
                else if (name.SequenceEqual("collapsed"u8)) { if (!TryBool(value, out collapsed)) return Refuse(ctx, pos, "bool"); }
                else if (name.SequenceEqual("ph"u8)) { if (!TryBool(value, out rph)) return Refuse(ctx, pos, "bool"); }
                else if (name.SequenceEqual("outlineLevel"u8)) { if (!TryUInt(value, out ol)) return Refuse(ctx, pos, "outlineLevel"); }
                else if (name.IndexOf((byte)':') < 0) return Refuse(ctx, pos, "unknown row attribute");
            }
            if (attrs.Failed) return Refuse(ctx, pos, attrs.Reason!);

            var rowIndex = rr == 0 ? ctx.LastRow + 1 : rr;
            ctx.LastRow = rowIndex;
            var ra = new RowAttrs { R = rr, Ht = ht, Dy = dy, Style = style, CustomHeight = customHeight, Hidden = hidden, Collapsed = collapsed, Ph = rph, CustomFormat = customFormat, OutlineLevel = ol };
            sink.Row(rowIndex, in ra);

            var next = startTagEnd + 1;
            if (!selfClosed)
            {
                var status = ScanCells(buf[(startTagEnd + 1)..rowLimit], rowIndex, ctx, chars, ref sink, startTagEnd + 1, out var rowEndAt);
                if (status != ScanStatus.Done) return status;   // refused mid-row: already-emitted cells make this whole-part
                next = startTagEnd + 1 + rowEndAt;
            }
            pos = next;
            consumed = pos;
        }
    }

    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveOptimization)]
    static ScanStatus ScanCells<TSink>(ReadOnlySpan<byte> row, int rowIndex, ScanContext ctx, Span<char> chars, ref TSink sink, int baseOffset, out int rowEndAt)
        where TSink : ISink
    {
        var p = ctx.Prefix;
        var pos = 0;
        rowEndAt = 0;
        while (true)
        {
            var lt = row[pos..].IndexOf((byte)'<');
            if (lt < 0) return Refuse(ctx, baseOffset + pos, "no </row>");
            if (lt > 0 && row.Slice(pos, lt).Contains((byte)'&')) return Refuse(ctx, baseOffset + pos, "entity between cells");
            pos += lt;
            var tag = row[(pos + 1)..];
            if (tag.Length > 0 && tag[0] == (byte)'/')
            {
                if (!IsName(tag[1..], p, "row"u8)) return Refuse(ctx, baseOffset + pos, "bad </row>");
                var gt = SkipWs(row, pos + 2 + p.Length + 3);
                if (gt >= row.Length || row[gt] != (byte)'>') return Refuse(ctx, baseOffset + pos, "bad </row>");
                rowEndAt = gt + 1;
                return ScanStatus.Done;
            }
            if (TryCanonicalCell(row, ref pos, p, rowIndex, chars, ref sink)) continue;
            if (!IsName(tag, p, "c"u8)) return Refuse(ctx, baseOffset + pos, tag.Length > 0 && tag[0] is (byte)'!' or (byte)'?' ? "comment/cdata/pi" : "non-cell child of row");
            var nameEnd = pos + 1 + p.Length + 1;
            var c = new CellTok { Row = rowIndex, Si = -1, Cm = -1, Vm = -1 };
            var attrs = new AttrReader(row, nameEnd);
            var seen = 0;
            while (attrs.Next(out var name, out var value))
            {
                if (name.Length == 1)
                {
                    switch (name[0])
                    {
                        case (byte)'r':
                            if (!Dup(ref seen, 1) || !TryRef(value, out var rw, out c.Col)) return Refuse(ctx, baseOffset + pos, "c r");
                            c.Row = rw; continue;
                        case (byte)'s':
                            if (!Dup(ref seen, 2) || !TryUInt(value, out c.Style)) return Refuse(ctx, baseOffset + pos, "c s"); continue;
                        case (byte)'t':
                            if (!Dup(ref seen, 4)) return Refuse(ctx, baseOffset + pos, "dup t");
                            var ty = ParseType(value);
                            if (ty < 0) return Refuse(ctx, baseOffset + pos, "c t");
                            c.Type = (byte)ty; continue;
                    }
                }
                else if (name.SequenceEqual("cm"u8)) { if (!Dup(ref seen, 8) || !TryUInt(value, out var cm)) return Refuse(ctx, baseOffset + pos, "cm"); c.Cm = cm; }
                else if (name.SequenceEqual("vm"u8)) { if (!Dup(ref seen, 16) || !TryUInt(value, out var vm)) return Refuse(ctx, baseOffset + pos, "vm"); c.Vm = vm; }
                else if (name.SequenceEqual("ph"u8)) { if (!TryBool(value, out c.Ph)) return Refuse(ctx, baseOffset + pos, "ph"); }
                else if (name.IndexOf((byte)':') < 0) { /* unknown unqualified attribute: XmlReader path ignores it */ }
            }
            if (attrs.Failed) return Refuse(ctx, baseOffset + pos, attrs.Reason!);
            var te = attrs.End;
            var selfClosed = attrs.SelfClosed;

            pos = te + 1;
            if (!selfClosed)
            {
                // Children in schema order: f? v? is? then </c>.
                var stage = 0;
                while (true)
                {
                    lt = row[pos..].IndexOf((byte)'<');
                    if (lt < 0) return Refuse(ctx, baseOffset + pos, "no </c>");
                    if (lt > 0 && !IsWhitespace(row.Slice(pos, lt))) return Refuse(ctx, baseOffset + pos, "text in c");
                    pos += lt;
                    tag = row[(pos + 1)..];
                    if (tag.Length > 0 && tag[0] == (byte)'/')
                    {
                        if (!IsName(tag[1..], p, "c"u8)) return Refuse(ctx, baseOffset + pos, "bad </c>");
                        var gt = SkipWs(row, pos + 2 + p.Length + 1);
                        if (gt >= row.Length || row[gt] != (byte)'>') return Refuse(ctx, baseOffset + pos, "bad </c>");
                        pos = gt + 1;
                        break;
                    }
                    if (stage < 1 && IsName(tag, p, "f"u8))
                    {
                        stage = 1;
                        c.HasF = true;
                        var fne = pos + 1 + p.Length + 1;
                        var fa = new AttrReader(row, fne);
                        while (fa.Next(out var name, out var value))
                        {
                            if (name.SequenceEqual("t"u8))
                                c.FType = value.SequenceEqual("shared"u8) ? (byte)1 : value.SequenceEqual("array"u8) ? (byte)2 : value.SequenceEqual("dataTable"u8) ? (byte)3 : value.SequenceEqual("normal"u8) ? (byte)0 : (byte)255;
                            else if (name.SequenceEqual("si"u8)) { if (!TryUInt(value, out c.Si)) return Refuse(ctx, baseOffset + pos, "f si"); }
                            else if (name.SequenceEqual("ref"u8)) c.FRef = Encoding.UTF8.GetString(value);
                        }
                        if (fa.Failed) return Refuse(ctx, baseOffset + pos, fa.Reason!);
                        var fte = fa.End; var fself = fa.SelfClosed;
                        if (c.FType == 255) return Refuse(ctx, baseOffset + pos, "f t");
                        pos = fte + 1;
                        if (fself) { c.F = string.Empty; continue; }
                        if (!ReadText(row, ref pos, p, "f"u8, out var ftext, ctx)) return Refuse(ctx, baseOffset + pos, ctx.RefuseReason ?? "f text");
                        c.F = DecodeToString(ftext, ctx, out var ok);
                        if (!ok) return Refuse(ctx, baseOffset + pos, "f decode");
                        continue;
                    }
                    if (stage < 2 && IsName(tag, p, "v"u8))
                    {
                        stage = 2;
                        c.HasV = true;
                        var vne = pos + 1 + p.Length + 1;
                        var vte = FindTagEnd(row, vne);
                        if (vte < 0) return Refuse(ctx, baseOffset + pos, "bad v tag");
                        if (vte != vne && !IsWhitespace(row[vne..(row[vte - 1] == (byte)'/' ? vte - 1 : vte)])) return Refuse(ctx, baseOffset + pos, "v attributes");
                        pos = vte + 1;
                        if (row[vte - 1] == (byte)'/') { c.V = default; continue; }
                        if (!ReadText(row, ref pos, p, "v"u8, out var vtext, ctx)) return Refuse(ctx, baseOffset + pos, ctx.RefuseReason ?? "v text");
                        if (vtext.Length <= chars.Length && IsPlainAscii(vtext))
                        {
                            for (var i = 0; i < vtext.Length; i++) chars[i] = (char)vtext[i];
                            c.V = IsXmlWhitespaceOnly(vtext) ? default : chars[..vtext.Length];
                        }
                        else
                        {
                            var s = DecodeToString(vtext, ctx, out var ok);
                            if (!ok) return Refuse(ctx, baseOffset + pos, "v decode");
                            c.V = s;
                        }
                        continue;
                    }
                    if (stage < 3 && IsName(tag, p, "is"u8))
                    {
                        stage = 3;
                        c.HasIs = true;
                        Span<byte> isEnd = stackalloc byte[p.Length + 5];
                        "</"u8.CopyTo(isEnd); p.CopyTo(isEnd[2..]); "is>"u8.CopyTo(isEnd[(2 + p.Length)..]);
                        var e = row[pos..].IndexOf(isEnd);
                        if (e < 0) return Refuse(ctx, baseOffset + pos, "no </is>");
                        var outer = row.Slice(pos, e + isEnd.Length);
                        if (outer.IndexOf("<!"u8) >= 0 || outer.IndexOf("<?"u8) >= 0) return Refuse(ctx, baseOffset + pos, "cdata in is");
                        c.IsXml = Encoding.UTF8.GetString(outer);   // handed to the slow path
                        pos += outer.Length;
                        continue;
                    }
                    return Refuse(ctx, baseOffset + pos, "unexpected child of c (extLst, out of order)");
                }
            }
            sink.Cell(in c);
        }
    }

    /// <summary>
    /// The shape Excel and XLibur write: <c r=".." s=".." t=".."> with single spaces and double quotes, then
    /// <f>text</f>? <v>text</v>? </c>, no whitespace, plain ASCII text. Anything else returns false having
    /// emitted nothing and moved nothing, and the general parser reads the cell.
    /// </summary>
    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveInlining)]
    static bool TryCanonicalCell<TSink>(ReadOnlySpan<byte> s, ref int at, byte[] p, int rowIndex, Span<char> chars, ref TSink sink) where TSink : ISink
    {
        var i = at + 1 + p.Length;               // at '<'; skip '<' and the prefix
        if (p.Length != 0 && !s[(at + 1)..].StartsWith(p)) return false;
        if ((uint)(i + 1) >= (uint)s.Length || s[i] != (byte)'c') return false;
        i++;
        var c = new CellTok { Row = rowIndex, Si = -1, Cm = -1, Vm = -1 };
        var seen = 0;
        while (true)
        {
            if ((uint)i >= (uint)s.Length) return false;
            var b = s[i];
            if (b == (byte)'>') { i++; break; }
            if (b == (byte)'/') { if ((uint)(i + 1) < (uint)s.Length && s[i + 1] == (byte)'>') { i += 2; sink.Cell(in c); at = i; return true; } return false; }
            if (b != (byte)' ' || (uint)(i + 4) >= (uint)s.Length || s[i + 2] != (byte)'=' || s[i + 3] != (byte)'"') return false;
            var name = s[i + 1];
            i += 4;
            switch (name)
            {
                case (byte)'r':
                {
                    if ((seen & 1) != 0) return false; seen |= 1;
                    int col = 0, row = 0, letters = 0, digits = 0;
                    while ((uint)i < (uint)s.Length && (uint)(s[i] - 'A') <= 25) { col = col * 26 + (s[i] - 'A' + 1); i++; letters++; }
                    while ((uint)i < (uint)s.Length && (uint)(s[i] - '0') <= 9) { row = row * 10 + (s[i] - '0'); i++; digits++; }
                    if (letters is 0 or > 3 || digits is 0 or > 7 || row is 0 or > 1_048_576 || col > 16_384) return false;
                    c.Row = row; c.Col = col;
                    break;
                }
                case (byte)'s':
                {
                    if ((seen & 2) != 0) return false; seen |= 2;
                    int v = 0, digits = 0;
                    while ((uint)i < (uint)s.Length && (uint)(s[i] - '0') <= 9) { v = v * 10 + (s[i] - '0'); i++; digits++; }
                    if (digits is 0 or > 9) return false;
                    c.Style = v;
                    break;
                }
                case (byte)'t':
                {
                    if ((seen & 4) != 0) return false; seen |= 4;
                    if ((uint)(i + 1) >= (uint)s.Length) return false;
                    if (s[i + 1] == (byte)'"') { var t = s[i]; c.Type = t switch { (byte)'s' => 1, (byte)'n' => 0, (byte)'b' => 2, (byte)'e' => 3, (byte)'d' => 6, _ => 255 }; if (c.Type == 255) return false; i++; }
                    else if (s[i..].StartsWith("str\""u8)) { c.Type = 4; i += 3; }
                    else return false;
                    break;
                }
                default: return false;
            }
            if ((uint)i >= (uint)s.Length || s[i] != (byte)'"') return false;
            i++;
        }
        // children
        if (MatchOpen(s, i, p, (byte)'f', out var fi))
        {
            var start = fi;
            while ((uint)fi < (uint)s.Length) { var b = s[fi]; if (b == (byte)'<') break; if (b < 0x20 || b > 0x7E || b == (byte)'&') return false; fi++; }
            if (!MatchClose(s, fi, p, (byte)'f', out var after)) return false;
            c.HasF = true;
            c.F = fi == start ? string.Empty : System.Text.Encoding.ASCII.GetString(s[start..fi]);
            if (IsXmlWhitespaceOnly(s[start..fi])) c.F = string.Empty;
            i = after;
        }
        if (MatchOpen(s, i, p, (byte)'v', out var vi))
        {
            var start = vi; var n = 0;
            while ((uint)vi < (uint)s.Length)
            {
                var b = s[vi];
                if (b == (byte)'<') break;
                if (b <= 0x20 || b > 0x7E || b == (byte)'&' || n == chars.Length) return false;   // spaces too: whitespace-only rule lives in the general path
                chars[n++] = (char)b; vi++;
            }
            if (!MatchClose(s, vi, p, (byte)'v', out var after)) return false;
            c.HasV = true;
            c.V = chars[..n];
            i = after;
        }
        if (!MatchClose(s, i, p, (byte)'c', out var end)) return false;
        sink.Cell(in c);
        at = end;
        return true;
    }

    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveInlining)]
    static bool MatchOpen(ReadOnlySpan<byte> s, int i, byte[] p, byte name, out int after)
    {
        after = 0;
        if ((uint)(i + p.Length + 2) >= (uint)s.Length || s[i] != (byte)'<') return false;
        if (p.Length != 0 && !s[(i + 1)..].StartsWith(p)) return false;
        var j = i + 1 + p.Length;
        if (s[j] != name || s[j + 1] != (byte)'>') return false;
        after = j + 2;
        return true;
    }

    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveInlining)]
    static bool MatchClose(ReadOnlySpan<byte> s, int i, byte[] p, byte name, out int after)
    {
        after = 0;
        if ((uint)(i + p.Length + 3) >= (uint)s.Length || s[i] != (byte)'<' || s[i + 1] != (byte)'/') return false;
        if (p.Length != 0 && !s[(i + 2)..].StartsWith(p)) return false;
        var j = i + 2 + p.Length;
        if (s[j] != name || s[j + 1] != (byte)'>') return false;
        after = j + 2;
        return true;
    }

    // Text content of <name> up to its end tag; pos is just past the start tag's '>' and ends past the end tag.
    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveInlining)]
    static bool ReadText(ReadOnlySpan<byte> row, ref int pos, byte[] p, ReadOnlySpan<byte> name, out ReadOnlySpan<byte> text, ScanContext ctx)
    {
        text = default;
        var lt = row[pos..].IndexOf((byte)'<');
        if (lt < 0) { ctx.RefuseReason = "no end tag"; return false; }
        text = row.Slice(pos, lt);
        var tag = row[(pos + lt + 1)..];
        if (tag.Length == 0 || tag[0] != (byte)'/' || !IsName(tag[1..], p, name)) { ctx.RefuseReason = "markup inside text (cdata/comment/child)"; return false; }
        var gt = SkipWs(row, pos + lt + 2 + p.Length + name.Length);
        if (gt >= row.Length || row[gt] != (byte)'>') { ctx.RefuseReason = "bad end tag"; return false; }
        pos = gt + 1;
        return true;
    }

    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveInlining)]
    static bool IsPlainAscii(ReadOnlySpan<byte> s)
    {
        foreach (var b in s) if (b < 0x20 || b > 0x7E || b == (byte)'&') return false;
        return true;
    }

    /// <summary>The slow path: strict UTF-8, line-end normalisation, entity and character references, char validity.</summary>
    static string DecodeToString(ReadOnlySpan<byte> text, ScanContext ctx, out bool ok)
    {
        ok = true;
        if (IsXmlWhitespaceOnly(text)) return string.Empty;
        if (IsPlainAscii(text)) return Encoding.ASCII.GetString(text);
        ctx.Fallbacks++;
        string s;
        try { s = StrictUtf8.GetString(text); } catch (DecoderFallbackException) { ok = false; return ""; }
        var sb = new StringBuilder(s.Length);
        for (var i = 0; i < s.Length; i++)
        {
            var ch = s[i];
            if (ch == '\r') { sb.Append('\n'); if (i + 1 < s.Length && s[i + 1] == '\n') i++; continue; }
            if (ch == '&')
            {
                var semi = s.IndexOf(';', i);
                if (semi < 0) { ok = false; return ""; }
                var ent = s.AsSpan(i + 1, semi - i - 1);
                if (ent.SequenceEqual("amp")) sb.Append('&');
                else if (ent.SequenceEqual("lt")) sb.Append('<');
                else if (ent.SequenceEqual("gt")) sb.Append('>');
                else if (ent.SequenceEqual("quot")) sb.Append('"');
                else if (ent.SequenceEqual("apos")) sb.Append('\'');
                else if (ent.Length > 1 && ent[0] == '#')
                {
                    var hex = ent[1] == 'x';
                    if (!int.TryParse(ent[(hex ? 2 : 1)..], hex ? System.Globalization.NumberStyles.AllowHexSpecifier : System.Globalization.NumberStyles.None, null, out var cp)
                        || !IsXmlChar(cp)) { ok = false; return ""; }
                    sb.Append(char.ConvertFromUtf32(cp));
                }
                else { ok = false; return ""; }
                i = semi;
                continue;
            }
            if (ch < 0x20 && ch is not ('\t' or '\n')) { ok = false; return ""; }
            if (ch is '￾' or '￿') { ok = false; return ""; }
            sb.Append(ch);
        }
        return sb.ToString();
    }

    static bool IsXmlChar(int cp) => cp is 0x9 or 0xA or 0xD or (>= 0x20 and <= 0xD7FF) or (>= 0xE000 and <= 0xFFFD) or (>= 0x10000 and <= 0x10FFFF);

    static bool IsXmlWhitespaceOnly(ReadOnlySpan<byte> s) => s.IndexOfAnyExcept(" \t\r\n"u8) < 0;
    static bool IsWhitespace(ReadOnlySpan<byte> s) => s.IndexOfAnyExcept(" \t\r\n"u8) < 0;

    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveInlining)]
    static int SkipWs(ReadOnlySpan<byte> s, int i) { while (i < s.Length && s[i] is (byte)' ' or (byte)'\t' or (byte)'\r' or (byte)'\n') i++; return i; }

    // tag = bytes after '<'. True when it is {prefix}{local} followed by whitespace, '>' or '/'.
    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveInlining)]
    static bool IsName(ReadOnlySpan<byte> tag, byte[] p, ReadOnlySpan<byte> local)
    {
        var n = p.Length + local.Length;
        if (tag.Length <= n || !tag.StartsWith(p) || !tag[p.Length..].StartsWith(local)) return false;
        return tag[n] is (byte)' ' or (byte)'\t' or (byte)'\r' or (byte)'\n' or (byte)'>' or (byte)'/';
    }

    // Index of the '>' closing the tag, skipping quoted values; -1 malformed, -2 need more.
    static int FindTagEnd(ReadOnlySpan<byte> s, int from)
    {
        byte q = 0;
        for (var i = from; i < s.Length; i++)
        {
            var b = s[i];
            if (q != 0) { if (b == q) q = 0; }
            else if (b is (byte)'"' or (byte)'\'') q = b;
            else if (b == (byte)'>') return i;
            else if (b == (byte)'<') return -1;
        }
        return -2;
    }

    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveInlining)]
    // Matches ParseXmlBool: "1" or "true" in any case is true; anything else is false. "0"/"false" only, else refuse.
    static bool TryBool(ReadOnlySpan<byte> v, out bool b)
    {
        b = v.SequenceEqual("1"u8) || Ascii.EqualsIgnoreCase(v, "true"u8);
        return b || v.SequenceEqual("0"u8) || Ascii.EqualsIgnoreCase(v, "false"u8);
    }

    static bool Dup(ref int seen, int bit) { if ((seen & bit) != 0) return false; seen |= bit; return true; }

    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveInlining)]
    static bool TryUInt(ReadOnlySpan<byte> v, out int result)
    {
        result = 0;
        if (v.Length is 0 or > 9) return false;
        foreach (var b in v) { var d = (uint)(b - '0'); if (d > 9) return false; result = result * 10 + (int)d; }
        return true;
    }

    static bool TryDouble(ReadOnlySpan<byte> v, Span<char> chars, out double d)
    {
        d = 0;
        if (v.Length > chars.Length) return false;
        for (var i = 0; i < v.Length; i++) chars[i] = (char)v[i];
        return double.TryParse(chars[..v.Length], System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out d);
    }

    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveInlining)]
    static bool TryRef(ReadOnlySpan<byte> s, out int row, out int col)
    {
        row = col = 0; var i = 0;
        while (i < s.Length && (uint)((s[i] | 0x20) - 'a') <= 25) { col = col * 26 + ((s[i] | 0x20) - 'a' + 1); i++; }
        if (i == 0 || i > 3 || i == s.Length) return false;
        var ds = i;
        while (i < s.Length && (uint)(s[i] - '0') <= 9) { row = row * 10 + (s[i] - '0'); i++; }
        return i == s.Length && i - ds <= 7 && row is > 0 and <= 1_048_576 && col <= 16_384;
    }

    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveInlining)]
    static int ParseType(ReadOnlySpan<byte> t)
    {
        if (t.Length == 1) return t[0] switch { (byte)'s' => 1, (byte)'n' => 0, (byte)'b' => 2, (byte)'e' => 3, (byte)'d' => 6, _ => -1 };
        if (t.SequenceEqual("str"u8)) return 4;
        if (t.SequenceEqual("inlineStr"u8)) return 5;
        return -1;
    }

    static ScanStatus Refuse(ScanContext ctx, int at, string reason) { ctx.RefuseReason = reason; ctx.RefusedAt = at; return ScanStatus.Refused; }
    static ScanStatus NeedMore(out int consumed, int pos) { consumed = pos; return ScanStatus.NeedMore; }

    /// <summary>Attributes of a start tag, read from just after the element name up to '>' or '/>'.
    /// After Next returns false (and Failed is false), End is the index of '>' and SelfClosed says whether it was '/>'.</summary>
    ref struct AttrReader(ReadOnlySpan<byte> s, int from)
    {
        readonly ReadOnlySpan<byte> _s = s;
        int _i = from;
        public bool Failed;
        public string? Reason;
        public int End;
        public bool SelfClosed;

        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveInlining)]
    public bool Next(out ReadOnlySpan<byte> name, out ReadOnlySpan<byte> value)
        {
            name = value = default;
            var start = _i;
            _i = SkipWs(_s, _i);
            if (_i >= _s.Length) return Fail("tag runs past the row");
            var b = _s[_i];
            if (b == (byte)'>') { End = _i; return false; }
            if (b == (byte)'/') { if (_i + 1 < _s.Length && _s[_i + 1] == (byte)'>') { End = _i + 1; SelfClosed = true; return false; } return Fail("bad /"); }
            if (_i == start) return Fail("no whitespace before attribute");
            var ns = _i;
            while (_i < _s.Length && _s[_i] is not ((byte)'=' or (byte)' ' or (byte)'\t' or (byte)'\r' or (byte)'\n')) _i++;
            name = _s[ns.._i];
            _i = SkipWs(_s, _i);
            if (_i >= _s.Length || _s[_i] != (byte)'=') return Fail("attribute without =");
            _i = SkipWs(_s, _i + 1);
            if (_i >= _s.Length || _s[_i] is not ((byte)'"' or (byte)'\'')) return Fail("unquoted attribute");
            var q = _s[_i++];
            var vs = _i;
            while (true)
            {
                if (_i >= _s.Length) return Fail("unterminated attribute");
                var c = _s[_i];
                if (c == q) break;
                if (c < 0x20 || c == (byte)'&' || c == (byte)'<') return Fail("attribute value needs normalisation or entity decoding");
                _i++;
            }
            value = _s[vs.._i];
            _i++;
            if (name.Length >= 5 && name[0] == (byte)'x' && name[1] == (byte)'m' && name[2] == (byte)'l')
            {
                if (name.StartsWith("xmlns"u8) && (name.Length == 5 || name[5] == (byte)':')) return Fail("namespace declaration inside sheetData");
                if (name.SequenceEqual("xml:space"u8)) return Fail("xml:space inside sheetData");
            }
            return true;
        }

        bool Fail(string r) { Failed = true; Reason = r; return false; }
    }
}
