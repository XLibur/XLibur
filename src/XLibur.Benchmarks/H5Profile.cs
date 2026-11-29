using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using XLibur.Excel;
using XLibur.Excel.IO;

namespace XLibur.Benchmarks;

/// <summary>
/// THROWAWAY H5 spike: <c>profile h5 [iterations] [configs] [fixtures]</c>. Runs the readall rungs for the eager
/// configurations (stream, H4 scanner + H1/H2/H3) and the lazy read-only sheet, interleaved in one process.
/// </summary>
internal static class H5Profile
{
    private sealed record Config(string Name, string? MaxMb, string? Scan, bool H1, string? Lazy);

    private static readonly Config[] AllConfigs =
    {
        new("S stream+XmlReader (H2,H3)", null, null, false, null),
        new("E eager H4+H1+H2+H3", "64", "direct", true, null),
        new("L lazy copy", "64", "direct", true, "copy"),
        new("P lazy pooled", "64", "direct", true, "pooled"),
        new("V lazy copy, validated", "64", "validated", true, "copy"),
        new("Z lazy zip (package bytes)", "64", "direct", true, "zip"),
    };

    private enum Rung { LoadOnly, LoadAndEnumerate, LoadEnumerateGetString, OpenAndReadAll, LoadTouchOneCell, StructReadAll }

    private static void Apply(Config c)
    {
        AppContext.SetData("XLibur.H4.MaxBufferedMB", c.MaxMb);
        AppContext.SetData("XLibur.H4.Scan", c.Scan ?? "off");
        AppContext.SetData("XLibur.H5.Lazy", c.Lazy ?? "off");
        FormulaRuns.Enabled = c.H1;
    }

    public static void Run(string[] args)
    {
        if (args.Length > 3 && args[2] == "dump")
        {
            File.WriteAllBytes(Path.Combine(args[3], "uncached.xlsx"), ReadAllBenchmarks.BuildFixture(ReadAllBenchmarks.FormulaValues.Uncached));
            File.WriteAllBytes(Path.Combine(args[3], "cached.xlsx"), ReadAllBenchmarks.BuildFixture(ReadAllBenchmarks.FormulaValues.Cached));
            return;
        }

        var iterations = args.Length > 2 && int.TryParse(args[2], out var n) ? n : 5;
        var configs = args.Length > 3 && args[3] != "all" ? AllConfigs.Where(c => args[3].Contains(c.Name[0])).ToArray() : AllConfigs;
        var fixtures = new List<(string Name, byte[] Bytes)>();
        var which = args.Length > 4 ? args[4] : "UC";
        if (which.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase)) fixtures.Add((Path.GetFileName(which), File.ReadAllBytes(which)));
        if (which.Contains('U') && !which.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase)) fixtures.Add(("Uncached", ReadAllBenchmarks.BuildFixture(ReadAllBenchmarks.FormulaValues.Uncached)));
        if (which.Contains('C') && !which.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase)) fixtures.Add(("Cached", ReadAllBenchmarks.BuildFixture(ReadAllBenchmarks.FormulaValues.Cached)));
        var rungs = Enum.GetValues<Rung>();

        foreach (var (name, bytes) in fixtures)
        {
            // Equivalence: every config must give the same address|type|GetString stream as the stream config.
            string? baseHash = null;
            foreach (var c in configs)
            {
                Apply(c);
                var m0 = WorksheetSheetDataReader.LazySheet.Materialisations;
                using var wb = new XLWorkbook(new MemoryStream(bytes));
                var h = Hash(wb, out var count);
                baseHash ??= h;
                Console.WriteLine($"{name} {c.Name,-28} hash {h} {(h == baseHash ? "same" : "DIFFERS")} cells {count} materialised {WorksheetSheetDataReader.LazySheet.Materialisations - m0}");
            }

            var samples = new Dictionary<(Config, Rung), List<Sample>>();
            for (var i = 0; i <= iterations; i++)
                foreach (var rung in rungs)
                    foreach (var c in configs)
                    {
                        Apply(c);
                        var s = Measure(bytes, rung);
                        if (i > 0)
                        {
                            if (!samples.TryGetValue((c, rung), out var list)) samples[(c, rung)] = list = new();
                            list.Add(s);
                        }
                    }

            Console.WriteLine($"{name} ({bytes.Length:N0} bytes), {iterations} runs per cell after one warm-up, interleaved, median [min-max]");
            foreach (var rung in rungs)
                foreach (var c in configs)
                {
                    var s = samples[(c, rung)];
                    Console.WriteLine($"  {rung,-23} {c.Name,-28} {Span(s, x => x.Ms, "F0"),-20} ms | alloc {Span(s, x => x.AllocMb, "F1"),-20} MB"
                        + $" | retained {Span(s, x => x.RetainedMb, "F1"),-18} MB | gc {Span(s, x => x.PauseMs, "F0"),-14} ms | gen0/1/2 {s[s.Count / 2].Gens}"
                        + $" | mat {string.Join(",", s.Select(x => x.Materialised).Distinct())} | checksum {string.Join(",", s.Select(x => x.Checksum).Distinct())}");
                }
        }
        Apply(AllConfigs[0]);
    }

    private static string Hash(XLWorkbook wb, out int count)
    {
        using var h = System.Security.Cryptography.IncrementalHash.CreateHash(System.Security.Cryptography.HashAlgorithmName.SHA256);
        count = 0;
        foreach (var cell in wb.Worksheets.First().CellsUsed())
        {
            count++;
            h.AppendData(Encoding.UTF8.GetBytes($"{cell.Address}|{cell.Value.Type}|{cell.GetString()}\n"));
        }
        return Convert.ToHexString(h.GetHashAndReset())[..16];
    }

    private static long Read(XLWorkbook wb, Rung rung)
    {
        var ws = wb.Worksheets.First();
        long checksum = 0;
        switch (rung)
        {
            case Rung.LoadOnly:
                return ws.Position;
            case Rung.LoadTouchOneCell:
                return ws.Cell(1, 1).GetString().Length;
            case Rung.StructReadAll:
                // The floor without a per-cell object: the struct API on the model, or the lazy scan's records.
                if (((XLWorksheet)ws).Internals.PendingCells is { } lazy)
                {
                    var scanner = lazy.Scan();
                    try
                    {
                        while (scanner.Next())
                            for (var i = 0; i < scanner.Count; i++)
                            {
                                ref var r = ref scanner.Recs[i];
                                checksum += r.NeedsModel ? ws.Cell(r.Row, r.Col).GetString().Length : r.Value.ToString(CultureInfo.CurrentCulture).Length;
                            }
                    }
                    finally { scanner.Close(); }
                    return checksum;
                }
                foreach (var c in ws.EnumerateUsedCells())
                    checksum += c.Value.ToString(CultureInfo.CurrentCulture).Length;
                return checksum;
            case Rung.LoadAndEnumerate:
                foreach (var _ in ws.CellsUsed()) checksum++;
                return checksum;
            case Rung.LoadEnumerateGetString:
                foreach (var cell in ws.CellsUsed())
                    if (cell.Address.ColumnNumber != 15)
                        checksum += cell.GetString().Length;
                return checksum;
            default:
                foreach (var cell in ws.CellsUsed())
                    checksum += cell.GetString().Length;
                return checksum;
        }
    }

    private static Sample Measure(byte[] bytes, Rung rung)
    {
        GC.Collect();
        GC.WaitForPendingFinalizers();
        GC.Collect();
        var heap0 = GC.GetTotalMemory(forceFullCollection: true);
        var alloc0 = GC.GetAllocatedBytesForCurrentThread();
        var pause0 = GC.GetTotalPauseDuration();
        var g0 = (GC.CollectionCount(0), GC.CollectionCount(1), GC.CollectionCount(2));
        var m0 = WorksheetSheetDataReader.LazySheet.Materialisations;
        var sw = Stopwatch.StartNew();

        using var wb = new XLWorkbook(new MemoryStream(bytes));
        var checksum = Read(wb, rung);

        var ms = sw.Elapsed.TotalMilliseconds;
        var pauseMs = (GC.GetTotalPauseDuration() - pause0).TotalMilliseconds;
        var allocMb = (GC.GetAllocatedBytesForCurrentThread() - alloc0) / 1048576.0;
        var gens = $"{GC.CollectionCount(0) - g0.Item1}/{GC.CollectionCount(1) - g0.Item2}/{GC.CollectionCount(2) - g0.Item3}";
        var mat = WorksheetSheetDataReader.LazySheet.Materialisations - m0;
        var retainedMb = (GC.GetTotalMemory(forceFullCollection: true) - heap0) / 1048576.0;
        GC.KeepAlive(wb);
        return new Sample(ms, allocMb, retainedMb, pauseMs, checksum, gens, mat);
    }

    private static string Span(List<Sample> samples, Func<Sample, double> pick, string format)
    {
        var sorted = samples.Select(pick).Order().ToArray();
        return $"{sorted[sorted.Length / 2].ToString(format, CultureInfo.InvariantCulture)} [{sorted[0].ToString(format, CultureInfo.InvariantCulture)}-{sorted[^1].ToString(format, CultureInfo.InvariantCulture)}]";
    }

    private readonly record struct Sample(double Ms, double AllocMb, double RetainedMb, double PauseMs, long Checksum, string Gens, long Materialised);
}
