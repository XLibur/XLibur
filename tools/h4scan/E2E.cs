using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using XLibur.Excel;

/// <summary>LoadOnly / OpenAndReadAll through the real XLibur load, with the throwaway H4 switches.</summary>
static class E2E
{
    static readonly (string Name, string? MaxMb, string? Scan)[] Configs =
    {
        ("A base (stream, 2x inflate)", null, null),
        ("B buffered, XmlReader", "64", null),
        ("C buffered, scanner", "64", "direct"),
        ("D buffered, validate+scan", "64", "validated"),
    };

    static void Apply((string Name, string? MaxMb, string? Scan) c)
    {
        AppContext.SetData("XLibur.H4.MaxBufferedMB", c.MaxMb);
        AppContext.SetData("XLibur.H4.Scan", c.Scan ?? "off");
    }

    public static void Run(int iterations, string path)
    {
        XLibur.Fonts.PinataLabs.PinataLabsFontBootstrap.Register();
        var bytes = File.ReadAllBytes(path);
        Console.WriteLine(Path.GetFileName(path));

        // Correctness first: every cell's address, type, text, formula and style must agree with A.
        string? baseHash = null;
        foreach (var c in Configs)
        {
            Apply(c);
            using var wb = new XLWorkbook(new MemoryStream(bytes));
            var h = Hash(wb);
            long sum = 0;
            foreach (var cell in wb.Worksheets.First().CellsUsed()) sum += cell.GetString().Length;
            baseHash ??= h;
            Console.WriteLine($"  {c.Name,-28} content hash {h} {(h == baseHash ? "same" : "DIFFERS")}, OpenAndReadAll checksum {sum}");
        }

        var samples = Configs.ToDictionary(c => c.Name, _ => new List<(double Ms, double Mb, double Pause)>());
        for (var i = 0; i <= iterations; i++)
        {
            foreach (var c in Configs)
            {
                Apply(c);
                GC.Collect(); GC.WaitForPendingFinalizers(); GC.Collect();
                var a0 = GC.GetAllocatedBytesForCurrentThread();
                var p0 = GC.GetTotalPauseDuration();
                var sw = Stopwatch.StartNew();
                using (var wb = new XLWorkbook(new MemoryStream(bytes)))
                    _ = wb.Worksheets.First().Position;
                var ms = sw.Elapsed.TotalMilliseconds;
                if (i > 0) samples[c.Name].Add((ms, (GC.GetAllocatedBytesForCurrentThread() - a0) / 1048576.0, (GC.GetTotalPauseDuration() - p0).TotalMilliseconds));
            }
        }
        Console.WriteLine($"LoadOnly, {iterations} runs per config after one warm-up, interleaved; median [min-max]");
        foreach (var c in Configs)
        {
            var s = samples[c.Name];
            string Med(Func<(double Ms, double Mb, double Pause), double> f, string fmt) { var v = s.Select(f).Order().ToArray(); return $"{v[v.Length / 2].ToString(fmt)} [{v[0].ToString(fmt)}-{v[^1].ToString(fmt)}]"; }
            Console.WriteLine($"  {c.Name,-28} {Med(x => x.Ms, "F1"),-24} ms | alloc {Med(x => x.Mb, "F2"),-22} MB | gc pause {Med(x => x.Pause, "F1")} ms");
        }
        Apply(Configs[0]);
    }

    static string Hash(XLWorkbook wb)
    {
        var h = new System.IO.Hashing.XxHash64();
        foreach (var ws in wb.Worksheets)
        foreach (var cell in ws.CellsUsed(XLCellsUsedOptions.All))
        {
            var line = $"{ws.Name}|{cell.Address}|{cell.DataType}|{(cell.HasFormula ? cell.FormulaA1 : cell.Value.ToString(System.Globalization.CultureInfo.InvariantCulture))}|{cell.Style.NumberFormat.Format}|{cell.Style.Font.Bold}\n";
            h.Append(System.Text.Encoding.UTF8.GetBytes(line));
        }
        return Convert.ToHexString(h.GetCurrentHash());
    }
}
