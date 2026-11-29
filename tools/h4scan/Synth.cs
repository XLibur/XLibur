using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using H4Scan;

/// <summary>Hand-written sheets for every construct the fallback list names; each runs through both tokenizers.</summary>
static class Synth
{
    const string Root = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" xmlns:x14ac=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac\" xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"><dimension ref=\"A1\"/><sheetData>";
    const string End = "</sheetData></worksheet>";

    static readonly (string Name, string Body)[] Cases =
    {
        ("plain", "<row r=\"1\" spans=\"1:3\" x14ac:dyDescent=\"0.25\"><c r=\"A1\" t=\"s\"><v>0</v></c><c r=\"B1\"><v>1.5</v></c><c r=\"C1\"><f>A1+1</f><v>2</v></c></row>"),
        ("no r on row or cell", "<row><c><v>1</v></c><c><v>2</v></c></row><row><c t=\"b\"><v>1</v></c></row>"),
        ("whitespace between elements", "\r\n  <row r=\"1\">\r\n    <c r=\"A1\">\r\n      <v>1</v>\r\n    </c>\r\n  </row>\r\n"),
        ("whitespace run > 4096", "<row r=\"1\">" + new string(' ', 5000) + "<c r=\"A1\"><v>1</v></c></row>"),
        ("whitespace-only v", "<row r=\"1\"><c r=\"A1\" t=\"str\"><v>   </v></c></row>"),
        ("padded number v", "<row r=\"1\"><c r=\"A1\"><v> 12 </v></c></row>"),
        ("entity in str v", "<row r=\"1\"><c r=\"A1\" t=\"str\"><v>a &amp; b &lt;c&gt; &#65;&#x42;</v></c></row>"),
        ("entity in formula", "<row r=\"1\"><c r=\"A1\"><f>IF(B1&lt;&gt;\"\",1,2)</f><v>1</v></c></row>"),
        ("CRLF in formula", "<row r=\"1\"><c r=\"A1\"><f>1+\r\n2</f></c></row>"),
        ("lone CR in str", "<row r=\"1\"><c r=\"A1\" t=\"str\"><v>a\rb</v></c></row>"),
        ("non-ASCII str", "<row r=\"1\"><c r=\"A1\" t=\"str\"><v>Žluťoučký kůň 日本</v></c></row>"),
        ("_x000D_ escape", "<row r=\"1\"><c r=\"A1\" t=\"str\"><v>a_x000D_b</v></c></row>"),
        ("long value > 64 chars", "<row r=\"1\"><c r=\"A1\" t=\"str\"><v>" + new string('x', 200) + "</v></c></row>"),
        ("single-quoted attributes", "<row r='1'><c r='A1' s='0' t='s'><v>0</v></c></row>"),
        ("spaces around =", "<row r = \"1\"><c r = \"A1\"><v>1</v></c></row>"),
        ("attribute order", "<row r=\"1\"><c t=\"s\" s=\"0\" r=\"A1\"><v>0</v></c></row>"),
        ("unknown attributes", "<row r=\"1\" foo=\"bar\"><c r=\"A1\" zz=\"1\" mc:Ignorable=\"x\"><v>1</v></c></row>"),
        ("shared formula", "<row r=\"1\"><c r=\"A1\"><f t=\"shared\" ref=\"A1:A2\" si=\"0\">B1</f><v>1</v></c></row><row r=\"2\"><c r=\"A2\"><f t=\"shared\" si=\"0\"/><v>1</v></c></row>"),
        ("array formula", "<row r=\"1\"><c r=\"A1\"><f t=\"array\" ref=\"A1:A2\">B1:B2</f><v>1</v></c></row>"),
        ("empty elements", "<row r=\"1\"/><row r=\"2\"><c r=\"A2\"/><c r=\"B2\" t=\"s\"/><c r=\"C2\"><v/></c><c r=\"D2\"><f/></c></row>"),
        ("inline string", "<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>hello &amp; bye</t></is></c></row>"),
        ("rich inline string", "<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><r><rPr><b/></rPr><t>bold</t></r><r><t xml:space=\"preserve\"> x</t></r></is></c></row>"),
        ("cm and vm", "<row r=\"1\"><c r=\"A1\" cm=\"1\"><f t=\"array\" ref=\"A1\">SEQUENCE(1)</f><v>1</v></c><c r=\"B1\" t=\"e\" vm=\"1\"><v>#VALUE!</v></c></row>"),
        ("comment between rows", "<row r=\"1\"><c r=\"A1\"><v>1</v></c></row><!-- hi --><row r=\"2\"><c r=\"A2\"><v>2</v></c></row>"),
        ("comment inside cell", "<row r=\"1\"><c r=\"A1\"><!-- hi --><v>1</v></c></row>"),
        ("PI inside row", "<row r=\"1\"><?pi x?><c r=\"A1\"><v>1</v></c></row>"),
        ("CDATA in v", "<row r=\"1\"><c r=\"A1\" t=\"str\"><v><![CDATA[a<b]]></v></c></row>"),
        ("xml:space on c", "<row r=\"1\"><c r=\"A1\" t=\"str\" xml:space=\"preserve\"><v>  </v></c></row>"),
        ("xmlns redeclared on c", "<row r=\"1\"><c xmlns=\"urn:other\" r=\"A1\"><v>1</v></c></row>"),
        ("extLst in row", "<row r=\"1\"><c r=\"A1\"><v>1</v></c><extLst><ext uri=\"x\"/></extLst></row>"),
        ("extLst in cell", "<row r=\"1\"><c r=\"A1\"><v>1</v><extLst/></c></row>"),
        ("AlternateContent in row", "<row r=\"1\"><mc:AlternateContent><mc:Choice Requires=\"x14ac\"><c r=\"A1\"><v>1</v></c></mc:Choice></mc:AlternateContent></row>"),
        ("v before f (out of order)", "<row r=\"1\"><c r=\"A1\"><v>1</v><f>B1</f></c></row>"),
        ("duplicate attribute", "<row r=\"1\"><c r=\"A1\" r=\"B1\"><v>1</v></c></row>"),
        ("tab in attribute", "<row r=\"1\"><c r=\"A1\" t=\"s\ttt\"><v>0</v></c></row>"),
        ("control char in v", "<row r=\"1\"><c r=\"A1\" t=\"str\"><v>a\u0001b</v></c></row>"),
        ("U+FFFE in v", "<row r=\"1\"><c r=\"A1\" t=\"str\"><v>a￾b</v></c></row>"),
        ("]]> in text", "<row r=\"1\"><c r=\"A1\" t=\"str\"><v>a]]>b</v></c></row>"),
        ("unknown entity", "<row r=\"1\"><c r=\"A1\" t=\"str\"><v>&nbsp;</v></c></row>"),
        ("text between cells", "<row r=\"1\">junk<c r=\"A1\"><v>1</v></c></row>"),
        ("leading-zero ref", "<row r=\"1\"><c r=\"A01\"><v>1</v></c></row>"),
        ("ref over sheet limit", "<row r=\"1\"><c r=\"XFE1\"><v>1</v></c></row>"),
        ("closing tag with whitespace", "<row r=\"1\"><c r=\"A1\"><v>1</v></c></row ><row r=\"2\"><c r=\"A2\"><v>2</v></c></row\r\n>"),
        ("lowercase ref", "<row r=\"1\"><c r=\"a1\"><v>1</v></c></row>"),
        ("bad t", "<row r=\"1\"><c r=\"A1\" t=\"zz\"><v>1</v></c></row>"),
        ("mismatched end tag", "<row r=\"1\"><c r=\"A1\"><v>1</v></cc></row>"),
        ("number forms", "<row r=\"1\"><c r=\"A1\"><v>1E+20</v></c><c r=\"B1\"><v>-0</v></c><c r=\"C1\"><v>9420.1999999999989</v></c><c r=\"D1\"><v>.5</v></c></row>"),
    };

    static readonly (string Name, string Doc)[] Whole =
    {
        ("x: prefix", "<?xml version=\"1.0\"?><x:worksheet xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><x:sheetData><x:row r=\"1\"><x:c r=\"A1\" t=\"s\"><x:v>0</x:v></x:c><x:c r=\"B1\"><x:f>A1</x:f><x:v>1</x:v></x:c></x:row></x:sheetData></x:worksheet>"),
        ("Strict namespace", "<worksheet xmlns=\"http://purl.oclc.org/ooxml/spreadsheetml/main\"><sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c></row></sheetData></worksheet>"),
        ("unprefixed c inside x:sheetData", "<x:worksheet xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><x:sheetData><x:row r=\"1\"><c r=\"A1\"><v>1</v></c></x:row></x:sheetData></x:worksheet>"),
        ("BOM", "﻿<?xml version=\"1.0\" encoding=\"UTF-8\"?><worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c></row></sheetData></worksheet>"),
        ("single-quoted x14ac decl", "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:q='http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac'><sheetData><row r=\"1\" q:dyDescent=\"0.25\"><c r=\"A1\"><v>1</v></c></row></sheetData></worksheet>"),
        ("other x14ac prefix", "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:q=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac\"><sheetData><row r=\"1\" q:dyDescent=\"0.3\" x14ac:dyDescent=\"9\"><c r=\"A1\"><v>1</v></c></row></sheetData></worksheet>"),
        ("comment before sheetData", "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><!-- c --><sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c></row></sheetData></worksheet>"),
    };

    sealed class FirstRowSink(Func<long> pos) : ISink
    {
        public long AtFirstRow = -1;
        public void Row(int rowIndex, int explicitR, double dyDescent, double ht, int style) { if (AtFirstRow < 0) AtFirstRow = pos(); }
        public void Cell(in CellTok cell) { }
    }

    /// <summary>Rows that close as "</row >" must still stream: the first row is emitted long before EOF.</summary>
    static void StreamsWithSpacedClose()
    {
        var sb = new StringBuilder(Root);
        for (var r = 1; r <= 4000; r++) sb.Append($"<row r=\"{r}\"><c r=\"A{r}\"><v>{r}</v></c></row >");
        var bytes = Encoding.UTF8.GetBytes(sb.Append(End).ToString());
        var ms = new System.IO.MemoryStream(bytes);
        var sink = new FirstRowSink(() => ms.Position);
        var st = Part.ScanStream(ms, 256, new ScanContext(), ref sink);
        var ok = st == ScanStatus.Done && sink.AtFirstRow > 0 && sink.AtFirstRow < bytes.Length / 10;
        Console.WriteLine($"{"streams '</row >' rows",-34} {(ok ? "OK" : "FAIL")}: {st}, first row after {sink.AtFirstRow} of {bytes.Length} bytes");
    }

    public static void Run()
    {
        StreamsWithSpacedClose();
        var all = Cases.Select(c => (c.Name, Doc: Root + c.Body + End)).Concat(Whole).ToList();
        all.Add(("invalid UTF-8", null!));
        foreach (var (name, doc) in all)
        {
            byte[] bytes = doc is null
                ? Encoding.UTF8.GetBytes(Root + "<row r=\"1\"><c r=\"A1\" t=\"str\"><v>a").Concat(new byte[] { 0xC3, 0x28 }).Concat(Encoding.UTF8.GetBytes("</v></c></row>" + End)).ToArray()
                : Encoding.UTF8.GetBytes(doc);
            var xr = new RecordSink(); string? xrErr = null;
            try { XmlShaped.Run(bytes, bytes.Length, ref xr); } catch (Exception e) { xrErr = e.GetType().Name; }
            var sc = new RecordSink(); var ctx = new ScanContext(); ScanStatus st;
            try { st = Part.ScanInMemory(bytes, ctx, ref sc); } catch (Exception e) { st = ScanStatus.Refused; ctx.RefuseReason = "THREW " + e.GetType().Name + " " + e.Message; }
            var sc2 = new RecordSink(); var ctx2 = new ScanContext();
            var st2 = Part.ScanStream(new System.IO.MemoryStream(bytes), 64, ctx2, ref sc2);
            string verdict;
            if (st == ScanStatus.Refused) verdict = $"refused: {ctx.RefuseReason}" + (xrErr is null ? "" : $"   (xr throws {xrErr})");
            else if (xrErr is not null) verdict = $"LENIENT: scanner accepts, xr throws {xrErr}";
            else if (xr.Lines.SequenceEqual(sc.Lines)) verdict = "accepted, identical";
            else
            {
                var i = 0; while (i < Math.Min(xr.Lines.Count, sc.Lines.Count) && xr.Lines[i] == sc.Lines[i]) i++;
                verdict = $"MISMATCH at {i}: xr {(i < xr.Lines.Count ? xr.Lines[i] : "<end>")} | sc {(i < sc.Lines.Count ? sc.Lines[i] : "<end>")}";
            }
            if (st != st2 || (st == ScanStatus.Done && !sc.Lines.SequenceEqual(sc2.Lines))) verdict += $"  STREAM-DIFFERS ({st2} {ctx2.RefuseReason})";
            Console.WriteLine($"{name,-34} {verdict}");
        }
    }
}
