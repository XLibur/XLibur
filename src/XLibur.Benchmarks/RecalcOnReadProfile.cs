using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using XLibur.Excel;
using XLibur.Excel.Coordinates;
using XLibur.Fonts.PinataLabs;
using Sample = (double Ms, double AllocB, double RetainedB);

namespace XLibur.Benchmarks;

/// <summary>
/// Where the cost of reading the 50,000 uncached SUM formulas of the read-all fixture goes: parsing each
/// formula's text, evaluating the tree, and formatting the result (brief H8).
///
/// Run with: <c>dotnet run -c Release --framework net10.0 --project src/XLibur.Benchmarks -- profile recalcread [iterations]</c>
/// </summary>
/// <remarks>
/// Each run loads the uncached fixture of <see cref="ReadAllBenchmarks"/> and then, on the formula column only,
/// takes three passes: <c>parse</c> builds each formula's tree, <c>evaluate</c> reads <c>Value</c> (the trees are
/// already kept, so this is evaluation alone), <c>format</c> calls <c>GetString()</c> on the now clean cells.
/// A fourth pass, <c>value cold</c>, reads <c>Value</c> on a second fresh load without the parse pass, to check the
/// split adds up. Time is per pass; allocation is exact, on this thread; retained is the growth of the heap after
/// a forced gen2 across the pass.
/// </remarks>
public static class RecalcOnReadProfile
{
    private const int Rows = 50_000;
    private const int FormulaColumn = 15;

    public static void Run(string[] args)
    {
        PinataLabsFontBootstrap.Register();
        if (TryRunSubcommand(args))
            return;

        var iterations = args.Length > 2 && int.TryParse(args[2], out var n) ? n : 7;
        var bytes = args.Length > 3 ? File.ReadAllBytes(args[3]) : ReadAllBenchmarks.BuildFixture(ReadAllBenchmarks.FormulaValues.Uncached);

        var passes = new[] { "parse", "evaluate", "format", "value cold" };
        var samples = passes.ToDictionary(p => p, _ => new List<Sample>());
        double checksum = 0;
        for (var i = 0; i <= iterations; i++)
        {
            var (parse, evaluate, format, splitChecksum) = SplitPasses(bytes);
            var (cold, coldChecksum) = ColdPass(bytes);
            checksum += splitChecksum + coldChecksum;
            if (i > 0)
            {
                samples["parse"].Add(parse);
                samples["evaluate"].Add(evaluate);
                samples["format"].Add(format);
                samples["value cold"].Add(cold);
            }
        }

        Console.WriteLine($"Formula column of the read-all fixture, {Rows:N0} uncached SUM formulas, {iterations} runs after one warm-up, median [min-max]");
        foreach (var pass in passes)
        {
            var s = samples[pass];
            Console.WriteLine($"  {pass,-11} {Span(s.Select(x => x.Ms), "F1")} ms | {Span(s.Select(x => x.AllocB / Rows), "F1")} B alloc/formula"
                + $" | {Span(s.Select(x => x.RetainedB / Rows), "F1")} B retained/formula");
        }

        GC.KeepAlive(checksum);
    }

    /// <summary>Runs the <c>save</c>, <c>evalloop</c> or <c>parseloop</c> profile when the arguments name one.</summary>
    private static bool TryRunSubcommand(string[] args)
    {
        if (args.Length <= 2)
            return false;

        int Count(int fallback) => args.Length > 3 ? int.Parse(args[3], CultureInfo.InvariantCulture) : fallback;
        switch (args[2])
        {
            case "save":
                SaveCost(Count(5));
                return true;
            case "evalloop":
                EvalLoop(Count(20));
                return true;
            case "parseloop":
                ParseLoop(Count(20));
                return true;
            default:
                return false;
        }
    }

    /// <summary>The parse, evaluate and format passes on one fresh load of the fixture.</summary>
    private static (Sample Parse, Sample Evaluate, Sample Format, double Checksum) SplitPasses(byte[] bytes)
    {
        double checksum = 0;
        using var wb = new XLWorkbook(new MemoryStream(bytes));
        var ws = (XLWorksheet)wb.Worksheet(1);
        var formulas = ws.Internals.CellsCollection.FormulaSlice;
        var engine = wb.CalcEngine;
        var parse = Pass(() =>
        {
            for (var row = 1; row <= Rows; row++)
            {
                var point = new Point(row, FormulaColumn);
                formulas.Get(point)!.GetAst(engine, point);
            }
        });
        var evaluate = Pass(() =>
        {
            for (var row = 1; row <= Rows; row++)
                checksum += ws.Cell(row, FormulaColumn).Value.GetNumber();
        });
        var format = Pass(() =>
        {
            for (var row = 1; row <= Rows; row++)
                checksum += ws.Cell(row, FormulaColumn).GetString().Length;
        });
        return (parse, evaluate, format, checksum);
    }

    /// <summary>Reads <c>Value</c> on a fresh load of the fixture without parsing first.</summary>
    private static (Sample Cold, double Checksum) ColdPass(byte[] bytes)
    {
        double checksum = 0;
        using var wb = new XLWorkbook(new MemoryStream(bytes));
        var ws = wb.Worksheet(1);
        var cold = Pass(() =>
        {
            for (var row = 1; row <= Rows; row++)
                checksum += ws.Cell(row, FormulaColumn).Value.GetNumber();
        });
        return (cold, checksum);
    }

    /// <summary>
    /// <c>profile recalcread parseloop [rounds]</c>: parses the fixture's 50,000 formula texts with the engine's
    /// parser, round after round, and prints each round's time and allocation. A steady loop for a sampling profiler.
    /// </summary>
    private static void ParseLoop(int rounds)
    {
        var texts = Enumerable.Range(1, Rows).Select(row => $"SUM(D{row}:H{row})").ToArray();
        using var wb = new XLWorkbook();
        var engine = wb.CalcEngine;
        for (var round = 0; round < rounds; round++)
        {
            var alloc0 = GC.GetAllocatedBytesForCurrentThread();
            var pause0 = GC.GetTotalPauseDuration();
            var sw = Stopwatch.StartNew();
            foreach (var text in texts)
                GC.KeepAlive(engine.Parse(text));
            Console.WriteLine($"  round {round}: {sw.Elapsed.TotalMilliseconds:F1} ms, gc pause {(GC.GetTotalPauseDuration() - pause0).TotalMilliseconds:F1} ms, "
                + $"{(GC.GetAllocatedBytesForCurrentThread() - alloc0) / (double)Rows:F1} B/formula");

            // The parser's own A1 to R1C1 conversion of the same texts: the floor of any scheme that
            // finds formulas of one shape by their R1C1 text.
            alloc0 = GC.GetAllocatedBytesForCurrentThread();
            sw.Restart();
            for (var i = 0; i < texts.Length; i++)
                GC.KeepAlive(XLibur.Parser.FormulaConverter.ToR1C1(texts[i], i + 1, FormulaColumn));
            Console.WriteLine($"  r1c1 {round}: {sw.Elapsed.TotalMilliseconds:F1} ms, "
                + $"{(GC.GetAllocatedBytesForCurrentThread() - alloc0) / (double)Rows:F1} B/formula");
        }
    }

    /// <summary>
    /// <c>profile recalcread evalloop [rounds]</c>: loads the uncached fixture, reads the formula column once so
    /// every tree is parsed, then each round marks the 50,000 formulas dirty and evaluates them on demand, as a
    /// read does, without the cell wrapper. Evaluation alone, for a sampling profiler.
    /// </summary>
    private static void EvalLoop(int rounds)
    {
        var bytes = ReadAllBenchmarks.BuildFixture(ReadAllBenchmarks.FormulaValues.Uncached);
        using var wb = new XLWorkbook(new MemoryStream(bytes));
        var ws = (XLWorksheet)wb.Worksheet(1);
        var formulas = ws.Internals.CellsCollection.FormulaSlice;
        var points = Enumerable.Range(1, Rows).Select(row => new Point(row, FormulaColumn)).ToArray();
        var cells = points.Select(p => formulas.Get(p)!).ToArray();

        // Read the column once, outside the timed rounds, so parsing and first-use allocations are not in round 0.
        foreach (var point in points)
            ws.EvaluateIfDirty(point);
        for (var round = 0; round < rounds; round++)
        {
            foreach (var formula in cells)
                formula.MarkExplicitlyDirty();
            var alloc0 = GC.GetAllocatedBytesForCurrentThread();
            var sw = Stopwatch.StartNew();
            foreach (var point in points)
                ws.EvaluateIfDirty(point);
            Console.WriteLine($"  round {round}: {sw.Elapsed.TotalMilliseconds:F1} ms, "
                + $"{(GC.GetAllocatedBytesForCurrentThread() - alloc0) / (double)Rows:F1} B/formula");
        }
    }

    /// <summary>
    /// <c>profile recalcread save [runs]</c>: what <see cref="SaveOptions.EvaluateFormulasBeforeSaving"/> adds to a
    /// save of the fixture. Each run loads the uncached fixture and saves it with the option off and on, in turn,
    /// with <see cref="SaveOptions.RewriteUnchangedSheets"/> so the cells are written rather than copied.
    /// </summary>
    private static void SaveCost(int runs)
    {
        var bytes = ReadAllBenchmarks.BuildFixture(ReadAllBenchmarks.FormulaValues.Uncached);
        var samples = new Dictionary<bool, List<(double Ms, double AllocMb, long Bytes)>> { [false] = [], [true] = [] };
        for (var i = 0; i <= runs; i++)
        {
            foreach (var evaluate in new[] { false, true })
            {
                using var wb = new XLWorkbook(new MemoryStream(bytes));
                GC.Collect();
                var alloc0 = GC.GetAllocatedBytesForCurrentThread();
                var sw = Stopwatch.StartNew();
                using var output = new MemoryStream();
                wb.SaveAs(output, new SaveOptions { EvaluateFormulasBeforeSaving = evaluate, RewriteUnchangedSheets = true });
                var sample = (sw.Elapsed.TotalMilliseconds, (GC.GetAllocatedBytesForCurrentThread() - alloc0) / 1048576.0, output.Length);
                if (i > 0)
                    samples[evaluate].Add(sample);
            }
        }

        Console.WriteLine($"SaveAs of the uncached fixture, {runs} runs each after one warm-up, median [min-max]");
        foreach (var (evaluate, s) in samples)
            Console.WriteLine($"  EvaluateFormulasBeforeSaving={evaluate,-5} {Span(s.Select(x => x.Ms), "F1")} ms | alloc {Span(s.Select(x => x.AllocMb), "F1")} MB | {s[0].Bytes:N0} bytes");
    }

    private static Sample Pass(Action pass)
    {
        var heap0 = GC.GetTotalMemory(forceFullCollection: true);
        var alloc0 = GC.GetAllocatedBytesForCurrentThread();
        var sw = Stopwatch.StartNew();
        pass();
        var ms = sw.Elapsed.TotalMilliseconds;
        var alloc = GC.GetAllocatedBytesForCurrentThread() - alloc0;
        var retained = GC.GetTotalMemory(forceFullCollection: true) - heap0;
        return (ms, alloc, retained);
    }

    private static string Span(IEnumerable<double> values, string format)
    {
        var sorted = values.Order().ToArray();
        return $"{sorted[sorted.Length / 2].ToString(format)} [{sorted[0].ToString(format)}-{sorted[^1].ToString(format)}]";
    }
}
