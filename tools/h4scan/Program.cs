using System;
using System.Buffers;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using H4Scan;
using XLibur.Excel;

var mode = args.Length > 0 ? args[0] : "bench";
var outDir = mode == "build" && args.Length > 2 ? args[2] : Path.Combine(AppContext.BaseDirectory, "fixtures");
Directory.CreateDirectory(outDir);

switch (mode)
{
    case "build":
        XLibur.Fonts.PinataLabs.PinataLabsFontBootstrap.Register();
        File.WriteAllBytes(Path.Combine(outDir, "uncached.xlsx"), Fixture.Build(false));
        File.WriteAllBytes(Path.Combine(outDir, "cached.xlsx"), Fixture.Build(true));
        Console.WriteLine("built in " + outDir);
        break;
    case "bench":
        Bench.Run(int.Parse(args.Length > 1 ? args[1] : "7"), args.Length > 2 ? args[2] : Path.Combine(outDir, "uncached.xlsx"), args.Skip(3).ToArray());
        break;
    case "diff":
        foreach (var d in args.Skip(1)) Diff.Run(d);
        break;
    case "head":
        {
            var x = File.ReadAllBytes(args[1]);
            using var z = new ZipArchive(new MemoryStream(x));
            using var s = z.GetEntry(Part.FirstSheet(z)!)!.Open();
            var b = new byte[3000]; var n = s.ReadAtLeast(b, b.Length, false);
            Console.WriteLine(Encoding.UTF8.GetString(b, 0, n));
        }
        break;
    case "synth":
        Synth.Run();
        break;
}

static class Fixture
{
    public static byte[] Build(bool cached)
    {
        using var workbook = new XLWorkbook();
        var ws = workbook.AddWorksheet("Data");
        var random = new Random(42);
        var baseDate = new DateTime(2020, 1, 1, 0, 0, 0, DateTimeKind.Unspecified);
        string[] regions = { "North", "South", "East", "West", "Central" };
        string[] statuses = { "Active", "Pending", "Closed", "Review", "Draft" };
        for (var i = 0; i < 50_000; i++)
        {
            var row = i + 1; var seed = random.Next(10000);
            ws.Cell(row, 1).Value = $"Item {i}-{seed}";
            ws.Cell(row, 2).Value = $"Cat-{i % 12}";
            ws.Cell(row, 3).Value = regions[i % regions.Length];
            ws.Cell(row, 4).Value = Math.Round(random.NextDouble() * 10000, 2);
            ws.Cell(row, 5).Value = random.Next(1, 5000);
            ws.Cell(row, 6).Value = Math.Round(random.NextDouble(), 4);
            ws.Cell(row, 7).Value = Math.Round(random.NextDouble() * 1000, 2);
            ws.Cell(row, 8).Value = random.Next(0, 100);
            ws.Cell(row, 9).Value = baseDate.AddDays(random.Next(0, 2000));
            ws.Cell(row, 10).Value = baseDate.AddDays(random.Next(0, 2000));
            ws.Cell(row, 11).Value = baseDate.AddDays(random.Next(0, 2000));
            ws.Cell(row, 12).Value = statuses[i % statuses.Length];
            ws.Cell(row, 13).Value = $"Note for row {row} with seed {seed}";
            ws.Cell(row, 14).Value = $"CODE-{seed:D5}";
            ws.Cell(row, 15).FormulaA1 = $"SUM(D{row}:H{row})";
        }
        using var ms = new MemoryStream();
        workbook.SaveAs(ms, new SaveOptions { EvaluateFormulasBeforeSaving = cached });
        return ms.ToArray();
    }
}

static class Part
{
    public static string? FirstSheet(ZipArchive zip) =>
        zip.Entries.Select(e => e.FullName).Where(n => n.StartsWith("xl/worksheets/") && n.EndsWith(".xml") && !n.Contains("_rels")).OrderBy(n => n.Length).ThenBy(n => n).FirstOrDefault();

    public static byte[] Inflate(byte[] xlsx, string entry, out int length)
    {
        using var zip = new ZipArchive(new MemoryStream(xlsx), ZipArchiveMode.Read);
        var e = zip.GetEntry(entry)!;
        var buf = ArrayPool<byte>.Shared.Rent((int)e.Length + 1);
        using var s = e.Open();
        length = s.ReadAtLeast(buf, buf.Length, throwOnEndOfStream: false);
        return buf;
    }

    static readonly byte[] X14ac = Encoding.ASCII.GetBytes("http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac");

    /// <summary>Index of the x14ac namespace URI used as a whole attribute value in either quote style, or -1.</summary>
    static int FindX14acValue(ReadOnlySpan<byte> pre)
    {
        var from = 0;
        while (true)
        {
            var at = pre[from..].IndexOf(X14ac);
            if (at < 0) return -1;
            at += from;
            var end = at + X14ac.Length;
            if (at > 0 && pre[at - 1] is (byte)'"' or (byte)'\'' && end < pre.Length && pre[end] == pre[at - 1]) return at - 1;
            from = at + 1;
        }
    }

    /// <summary>Finds the sheetData start tag in the preamble; content starts after it. -1 not found, -2 need more, -3 refused.</summary>
    public static int LocateContent(ReadOnlySpan<byte> xml, ScanContext ctx, out bool emptySheetData)
    {
        emptySheetData = false;
        var from = 0;
        while (true)
        {
            var at = xml[from..].IndexOf("sheetData"u8);
            if (at < 0) return -2;
            at += from;
            from = at + 1;
            var i = at - 1;
            if (i < 0) continue;
            int lt;
            if (xml[i] == (byte)'<') lt = i;
            else if (xml[i] == (byte)':') { var j = i - 1; while (j >= 0 && (char.IsAsciiLetterOrDigit((char)xml[j]) || xml[j] is (byte)'_' or (byte)'-' or (byte)'.')) j--; if (j < 0 || xml[j] != (byte)'<' || j == i - 1) continue; lt = j; }
            else continue;
            var pre = xml[..lt];
            if (pre.IndexOf("<!"u8) >= 0 || pre[2..].IndexOf("<?"u8) >= 0) return -3;
            ctx.Prefix = xml[(lt + 1)..at].ToArray();
            var gt = xml[at..].IndexOf((byte)'>');
            if (gt < 0) return -2;
            gt += at;
            emptySheetData = xml[gt - 1] == (byte)'/';
            // x14ac prefix from the declarations ahead of the cells
            var x = FindX14acValue(pre);
            if (x > 0)
            {
                var eq = x - 1; var k = eq - 1;
                while (k >= 0 && xml[k] != (byte)':' && xml[k] != (byte)' ') k--;
                if (k >= 0 && xml[k] == (byte)':') { var name = xml[(k + 1)..eq]; ctx.X14acPrefix = [.. name, (byte)':']; }
            }
            return gt + 1;
        }
    }

    public static ScanStatus ScanInMemory<TSink>(ReadOnlySpan<byte> xml, ScanContext ctx, ref TSink sink) where TSink : ISink
    {
        var start = LocateContent(xml, ctx, out var empty);
        if (start < 0) { ctx.RefuseReason = "locate " + start; return ScanStatus.Refused; }
        if (empty) return ScanStatus.Done;
        return Utf8SheetScanner.Scan(xml[start..], true, ctx, ref sink, out _);
    }

    /// <summary>Inflate and scan in one pass, a chunk at a time, carrying any partial row.</summary>
    public static ScanStatus ScanStream<TSink>(Stream s, int chunk, ScanContext ctx, ref TSink sink) where TSink : ISink
    {
        var buf = ArrayPool<byte>.Shared.Rent(chunk);
        try
        {
            int len = 0, contentStart = -1;
            var eof = false;
            while (true)
            {
                if (len == buf.Length)
                {
                    var bigger = ArrayPool<byte>.Shared.Rent(buf.Length * 2);
                    buf.AsSpan(0, len).CopyTo(bigger);
                    ArrayPool<byte>.Shared.Return(buf);
                    buf = bigger;
                }
                if (!eof)
                {
                    var n = s.ReadAtLeast(buf.AsSpan(len), Math.Min(buf.Length - len, chunk / 2), throwOnEndOfStream: false);
                    if (n == 0) eof = true;
                    len += n;
                }
                var data = buf.AsSpan(0, len);
                var pos = 0;
                if (contentStart < 0)
                {
                    var c = LocateContent(data, ctx, out var empty);
                    if (c == -2 && !eof) continue;
                    if (c < 0) { ctx.RefuseReason = "locate " + c; return ScanStatus.Refused; }
                    if (empty) return ScanStatus.Done;
                    contentStart = c;
                    pos = c;
                }
                var st = Utf8SheetScanner.Scan(data[pos..], eof, ctx, ref sink, out var consumed);
                if (st != ScanStatus.NeedMore) return st;
                if (eof) { ctx.RefuseReason = "eof"; return ScanStatus.Refused; }
                var keep = len - (pos + consumed);
                data.Slice(pos + consumed, keep).CopyTo(buf);
                len = keep;
            }
        }
        finally { ArrayPool<byte>.Shared.Return(buf); }
    }
}

static class Bench
{
    public static void Run(int iterations, string path, string[] only)
    {
        XLibur.Fonts.PinataLabs.PinataLabsFontBootstrap.Register();
        var xlsx = File.ReadAllBytes(path);
        string entry;
        using (var z = new ZipArchive(new MemoryStream(xlsx))) entry = Part.FirstSheet(z)!;
        var xml = Part.Inflate(xlsx, entry, out var length);
        Console.WriteLine($"{Path.GetFileName(path)}: {entry} {length:N0} bytes inflated, {xlsx.Length:N0} zipped");

        var modes = new (string Name, Func<long> Run)[]
        {
            ("inflate", () => { var b = Part.Inflate(xlsx, entry, out var l); ArrayPool<byte>.Shared.Return(b); return l; }),
            ("xr-bare-mem", () => XmlShaped.Bare(xml, length)),
            ("xr-shaped-mem", () => { var k = new ChecksumSink(); XmlShaped.Run(xml, length, ref k); return k.Sum ^ k.Cells; }),
            ("scan-mem", () => { var k = new ChecksumSink(); var ctx = new ScanContext(); if (Part.ScanInMemory(xml.AsSpan(0, length), ctx, ref k) != ScanStatus.Done) throw new Exception(ctx.RefuseReason); return k.Sum ^ k.Cells; }),
            ("scan-null-mem", () => { var k = new NullSink(); var ctx = new ScanContext(); if (Part.ScanInMemory(xml.AsSpan(0, length), ctx, ref k) != ScanStatus.Done) throw new Exception(ctx.RefuseReason); return k.Cells; }),
            ("xr-null-mem", () => { var k = new NullSink(); XmlShaped.Run(xml, length, ref k); return k.Cells; }),
            ("floor-count-lt", () => xml.AsSpan(0, length).Count((byte)'<')),
            ("floor-indexof-lt", () => { var s = xml.AsSpan(0, length); long n = 0; var p = 0; while (true) { var i = s[p..].IndexOf((byte)'<'); if (i < 0) break; p += i + 1; n++; } return n; }),
            ("utf8-isvalid-mem", () => System.Text.Unicode.Utf8.IsValid(xml.AsSpan(0, length)) ? 1 : 0),
            ("xr-shaped-stream", () => { using var z = new ZipArchive(new MemoryStream(xlsx)); using var s = z.GetEntry(entry)!.Open(); using var r = XmlShaped.Create(s); var k = new ChecksumSink(); XmlShaped.Run(r, ref k); return k.Sum ^ k.Cells; }),
            ("scan-stream", () => { using var z = new ZipArchive(new MemoryStream(xlsx)); using var s = z.GetEntry(entry)!.Open(); var k = new ChecksumSink(); var ctx = new ScanContext(); if (Part.ScanStream(s, 1 << 20, ctx, ref k) != ScanStatus.Done) throw new Exception(ctx.RefuseReason); return k.Sum ^ k.Cells; }),
            ("xlibur-load", () => { using var wb = new XLWorkbook(new MemoryStream(xlsx)); return wb.Worksheets.First().Position; }),
        };
        if (only.Length > 0) modes = modes.Where(m => only.Contains(m.Name)).ToArray();

        var samples = modes.ToDictionary(m => m.Name, _ => new List<(double Ms, double Mb, double Pause, long Sum)>());
        for (var i = 0; i <= iterations; i++)
        {
            foreach (var m in modes)
            {
                GC.Collect(); GC.WaitForPendingFinalizers(); GC.Collect();
                var a0 = GC.GetAllocatedBytesForCurrentThread();
                var p0 = GC.GetTotalPauseDuration();
                var sw = Stopwatch.StartNew();
                var sum = m.Run();
                var ms = sw.Elapsed.TotalMilliseconds;
                var mb = (GC.GetAllocatedBytesForCurrentThread() - a0) / 1048576.0;
                var pause = (GC.GetTotalPauseDuration() - p0).TotalMilliseconds;
                if (i > 0) samples[m.Name].Add((ms, mb, pause, sum));
            }
        }
        Console.WriteLine($"{iterations} runs per mode after one warm-up, interleaved; median [min-max]");
        foreach (var m in modes)
        {
            var s = samples[m.Name];
            string Med(Func<(double Ms, double Mb, double Pause, long Sum), double> f, string fmt) { var v = s.Select(f).Order().ToArray(); return $"{v[v.Length / 2].ToString(fmt)} [{v[0].ToString(fmt)}-{v[^1].ToString(fmt)}]"; }
            Console.WriteLine($"  {m.Name,-18} {Med(x => x.Ms, "F1"),-22} ms | alloc {Med(x => x.Mb, "F2"),-22} MB | gc pause {Med(x => x.Pause, "F1")} ms | sum {string.Join(",", s.Select(x => x.Sum).Distinct())}");
        }
    }
}

static class Diff
{
    static readonly Regex IsRx = new(@"is=\[(.*?)\] cm=", RegexOptions.Compiled | RegexOptions.Singleline);
    static readonly Regex Tags = new(@"<[^>]*>", RegexOptions.Compiled);

    static List<string> Normalize(List<string> lines) =>
        lines.Select(l => IsRx.Replace(l, m => "is=[" + System.Net.WebUtility.HtmlDecode(Tags.Replace(m.Groups[1].Value, "")) + "] cm=")).ToList();

    public static void Run(string root)
    {
        var files = Directory.EnumerateFiles(root, "*.*", SearchOption.AllDirectories)
            .Where(f => f.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase) || f.EndsWith(".xlsm", StringComparison.OrdinalIgnoreCase)).ToList();
        var outcome = new Dictionary<string, int>();
        var reasons = new Dictionary<string, int>();
        var examples = new List<string>();
        int parts = 0;
        void Count(Dictionary<string, int> d, string k) => d[k] = d.TryGetValue(k, out var v) ? v + 1 : 1;

        foreach (var f in files)
        {
            byte[] bytes;
            List<string> entries;
            try
            {
                bytes = File.ReadAllBytes(f);
                using var z = new ZipArchive(new MemoryStream(bytes));
                entries = z.Entries.Select(e => e.FullName).Where(n => n.StartsWith("xl/worksheets/", StringComparison.OrdinalIgnoreCase) && n.EndsWith(".xml") && !n.Contains("_rels")).ToList();
            }
            catch { Count(outcome, "not-a-zip"); continue; }

            foreach (var entry in entries)
            {
                parts++;
                byte[] xml; int len;
                try { xml = Part.Inflate(bytes, entry, out len); } catch { Count(outcome, "inflate-fails"); continue; }
                var name = Path.GetRelativePath(root, f) + "!" + entry;

                var xr = new RecordSink(); string? xrErr = null;
                try { XmlShaped.Run(xml, len, ref xr); } catch (Exception e) { xrErr = e.GetType().Name + ": " + e.Message; }

                var sc = new RecordSink(); var ctx = new ScanContext(); ScanStatus st; string? scErr = null;
                try { st = Part.ScanInMemory(xml.AsSpan(0, len), ctx, ref sc); } catch (Exception e) { st = ScanStatus.Refused; scErr = e.ToString(); }

                // Chunked streaming must give the same tokens as in-memory.
                var sc2 = new RecordSink(); var ctx2 = new ScanContext(); ScanStatus st2;
                try { st2 = Part.ScanStream(new MemoryStream(xml, 0, len), 4096, ctx2, ref sc2); } catch { st2 = ScanStatus.Refused; }

                if (scErr is not null) { Count(outcome, "scanner-threw"); examples.Add($"THROW {name}: {scErr[..Math.Min(400, scErr.Length)]}"); continue; }
                if (st != st2 || (st == ScanStatus.Done && !sc.Lines.SequenceEqual(sc2.Lines))) { Count(outcome, "stream-differs"); examples.Add($"STREAM {name}: {st}/{st2} {ctx2.RefuseReason}"); }

                if (st == ScanStatus.Refused)
                {
                    Count(outcome, xrErr is null ? "refused (xr reads)" : "refused (xr throws too)");
                    Count(reasons, ctx.RefuseReason ?? "?");
                    continue;
                }
                if (xrErr is not null)
                {
                    Count(outcome, "LENIENT: scanner accepts, xr throws");
                    examples.Add($"LENIENT {name}: {xrErr[..Math.Min(200, xrErr.Length)]}");
                    continue;
                }
                var a = Normalize(xr.Lines); var b = Normalize(sc.Lines);
                if (a.SequenceEqual(b)) { Count(outcome, "accepted, identical"); continue; }
                Count(outcome, "MISMATCH");
                var i = 0; while (i < Math.Min(a.Count, b.Count) && a[i] == b[i]) i++;
                examples.Add($"MISMATCH {name} at token {i}/{a.Count}/{b.Count}:\n   xr: {(i < a.Count ? a[i] : "<end>")}\n   sc: {(i < b.Count ? b[i] : "<end>")}");
            }
        }
        Console.WriteLine($"{files.Count} files, {parts} worksheet parts");
        foreach (var kv in outcome.OrderByDescending(k => k.Value)) Console.WriteLine($"  {kv.Value,6}  {kv.Key}");
        Console.WriteLine("refusal reasons:");
        foreach (var kv in reasons.OrderByDescending(k => k.Value)) Console.WriteLine($"  {kv.Value,6}  {kv.Key}");
        foreach (var e in examples.Take(60)) Console.WriteLine(e);
    }
}
