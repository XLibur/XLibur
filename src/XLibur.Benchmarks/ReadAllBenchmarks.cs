using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using BenchmarkDotNet.Attributes;
using XLibur.Excel;
using XLibur.Excel.Streaming;
using XLibur.Fonts.PinataLabs;

namespace XLibur.Benchmarks;

/// <summary>
/// The XLBench "open + read all cells" scenario, frozen as the baseline every read-path change cites.
/// A ladder of four rungs, each adding one layer to the rung beneath it, so a change shows which layer it moved.
/// </summary>
/// <remarks>
/// <para>
/// The fixture is XLBench's read workbook: 50,000 rows by 15 columns, generated with XLBench's own code
/// (<c>XLBench/Data/TestData.cs</c>, seed 42). Columns A-C and L-N are text, D-H numbers, I-K dates, and
/// O holds <c>SUM(Dn:Hn)</c>. XLBench writes it with ClosedXML 0.105.1; this one is written by XLibur.
/// </para>
/// <para>
/// <see cref="Formulas"/> picks the formula column's cached values. <c>Uncached</c> is XLBench's file:
/// no <c>&lt;v&gt;</c> under the formulas, so the first read recalculates all 50,000 of them.
/// <c>Cached</c> is saved with <see cref="SaveOptions.EvaluateFormulasBeforeSaving"/>, as Excel would save it,
/// so reading the formula column only formats the stored values.
/// </para>
/// <list type="table">
/// <listheader><term>Rung</term><description>Adds</description></listheader>
/// <item><term><see cref="LoadOnly"/></term><description><c>new XLWorkbook(stream)</c></description></item>
/// <item><term><see cref="LoadAndEnumerate"/></term><description>walking <c>CellsUsed()</c></description></item>
/// <item><term><see cref="LoadEnumerateGetString"/></term><description><c>GetString()</c> on the 700,000 value cells</description></item>
/// <item><term><see cref="OpenAndReadAll"/></term><description><c>GetString()</c> on the 50,000 formula cells; XLBench's exact benchmark</description></item>
/// </list>
/// <para>
/// <see cref="StreamingReadAll"/> stands beside the ladder, not on it: it reads the same cells through
/// <see cref="XLStreamingReader"/>, which builds no workbook. It checks its own checksum, 8,737,707 on
/// <c>Cached</c> and 8,135,795 on <c>Uncached</c>, where the formula cells hold no value and read blank.
/// Of its allocation on <c>Cached</c>, 11.4 MB is the reader (mostly the shared strings) and the rest is the
/// checksum's <c>ToString</c> of each value.
/// </para>
/// <para>
/// Run the timed ladder with:
/// dotnet run -c Release --framework net10.0 --project src/XLibur.Benchmarks -- --filter '*ReadAllBenchmarks*'
/// </para>
/// <para>
/// Or run the faster probe, which prints exact allocation, retained bytes after a forced gen2, GC pause and
/// the checksum per rung, and takes any .xlsx (such as XLBench's own ClosedXML-written file) as an
/// optional path:
/// dotnet run -c Release --framework net10.0 --project src/XLibur.Benchmarks -- profile readall [iterations] [path]
/// </para>
/// <para>
/// The checksums are 750,000 for <see cref="LoadAndEnumerate"/>, 8,135,795 for
/// <see cref="LoadEnumerateGetString"/> and 8,737,707 for <see cref="OpenAndReadAll"/>, on both fixtures.
/// A change that moves one has changed what is read.
/// </para>
/// <para>
/// Baseline at ab1024a4 (v0.900.0), net10.0, Intel i7-7820X at 3.6 GHz, on a machine shared with other work.
/// Mean of two BenchmarkDotNet runs (--job short --iterationCount 10 --warmupCount 2), each run's mean given;
/// retained is from the probe, 7 runs, every run within 0.1 MB. Allocation repeats to 0.01 MB; trust it over time.
/// </para>
/// <code>
/// Rung                    Formulas  Mean, run 1 / run 2   Allocated  Retained
/// LoadOnly                Uncached    802 /   812 ms       68.7 MB   51.4 MB
/// LoadAndEnumerate        Uncached    888 /   899 ms      103.1 MB   51.5 MB
/// LoadEnumerateGetString  Uncached    986 / 1,028 ms      121.6 MB   51.5 MB
/// OpenAndReadAll          Uncached  1,254 / 1,226 ms      136.5 MB   64.0 MB
/// LoadOnly                Cached      801 /   814 ms       68.7 MB   51.4 MB
/// LoadAndEnumerate        Cached      925 /   929 ms      103.1 MB   51.5 MB
/// LoadEnumerateGetString  Cached    1,014 / 1,053 ms      121.6 MB   51.5 MB
/// OpenAndReadAll          Cached    1,024 / 1,075 ms      123.9 MB   51.5 MB
/// </code>
/// </remarks>
[MemoryDiagnoser]
[BenchmarkCategory("CI")]
public class ReadAllBenchmarks
{
    private const int Rows = 50_000;
    private const int FormulaColumn = 15;

    private byte[] _bytes = null!;

    [Params(FormulaValues.Uncached, FormulaValues.Cached)]
    public FormulaValues Formulas { get; set; }

    [GlobalSetup]
    public void Setup()
    {
        PinataLabsFontBootstrap.Register();
        _bytes = BuildFixture(Formulas);
    }

    [Benchmark]
    public long LoadOnly()
    {
        using var wb = new XLWorkbook(new MemoryStream(_bytes));
        return Read(wb, Rung.LoadOnly);
    }

    [Benchmark]
    public long LoadAndEnumerate()
    {
        using var wb = new XLWorkbook(new MemoryStream(_bytes));
        return Read(wb, Rung.LoadAndEnumerate);
    }

    [Benchmark]
    public long LoadEnumerateGetString()
    {
        using var wb = new XLWorkbook(new MemoryStream(_bytes));
        return Read(wb, Rung.LoadEnumerateGetString);
    }

    /// <summary>XLBench's <c>XLiburReadBenchmarks.OpenAndReadAll</c>, line for line.</summary>
    [Benchmark(Baseline = true)]
    public long OpenAndReadAll()
    {
        using var wb = new XLWorkbook(new MemoryStream(_bytes));
        var ws = wb.Worksheets.First();

        long checksum = 0;
        foreach (var cell in ws.CellsUsed())
            checksum += cell.GetString().Length;
        return checksum;
    }

    /// <summary>
    /// <see cref="OpenAndReadAll"/> through <see cref="XLStreamingReader"/>, which builds no cell model. It reads the
    /// values the file holds, so on <c>Uncached</c> the formula cells are blank.
    /// </summary>
    [Benchmark]
    public long StreamingReadAll()
    {
        using var reader = XLStreamingReader.Open(new MemoryStream(_bytes, writable: false));
        var checksum = ReadStreaming(reader);
        var expected = StreamingChecksum(Formulas);
        if (checksum != expected)
            throw new InvalidOperationException($"The streaming reader read checksum {checksum:N0}, not {expected:N0}.");

        return checksum;
    }

    /// <summary>
    /// The checksum <see cref="StreamingReadAll"/> must give: <see cref="OpenAndReadAll"/>'s on <c>Cached</c>, and
    /// <see cref="LoadEnumerateGetString"/>'s on <c>Uncached</c>, whose formula cells hold no value.
    /// </summary>
    internal static long StreamingChecksum(FormulaValues formulas) =>
        formulas == FormulaValues.Cached ? 8_737_707 : 8_135_795;

    internal static long ReadStreaming(XLStreamingReader reader)
    {
        using var sheet = reader.OpenWorksheet(1);
        long checksum = 0;
        while (sheet.ReadRow())
        {
            foreach (var cell in sheet.Cells)
                checksum += cell.Value.ToString(CultureInfo.CurrentCulture).Length;
        }

        return checksum;
    }

    public enum FormulaValues
    {
        Uncached,
        Cached,
    }

    internal enum Rung
    {
        LoadOnly,
        LoadAndEnumerate,
        LoadEnumerateGetString,
        OpenAndReadAll,
        StreamingReadAll,
    }

    internal static long Read(XLWorkbook wb, Rung rung)
    {
        var ws = wb.Worksheets.First();
        long checksum = 0;
        switch (rung)
        {
            case Rung.LoadOnly:
                return ws.Position;
            case Rung.LoadAndEnumerate:
                foreach (var _ in ws.CellsUsed())
                    checksum++;
                return checksum;
            case Rung.LoadEnumerateGetString:
                // The column test rather than HasFormula, so this rung adds nothing but GetString.
                foreach (var cell in ws.CellsUsed())
                {
                    if (cell.Address.ColumnNumber != FormulaColumn)
                        checksum += cell.GetString().Length;
                }

                return checksum;
            default:
                foreach (var cell in ws.CellsUsed())
                    checksum += cell.GetString().Length;
                return checksum;
        }
    }

    /// <summary>XLBench's <c>TestData.BuildReadXlsx</c>, written by XLibur.</summary>
    internal static byte[] BuildFixture(FormulaValues formulas)
    {
        using var workbook = new XLWorkbook();
        var ws = workbook.AddWorksheet("Data");

#pragma warning disable S2245 // Deterministic seed for reproducible benchmarks
        var random = new Random(42);
#pragma warning restore S2245
        var baseDate = new DateTime(2020, 1, 1, 0, 0, 0, DateTimeKind.Unspecified);
        string[] regions = { "North", "South", "East", "West", "Central" };
        string[] statuses = { "Active", "Pending", "Closed", "Review", "Draft" };

        for (var i = 0; i < Rows; i++)
        {
            var row = i + 1;
            var seed = random.Next(10000);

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

            ws.Cell(row, FormulaColumn).FormulaA1 = $"SUM(D{row}:H{row})";
        }

        using var ms = new MemoryStream();
        workbook.SaveAs(ms, new SaveOptions { EvaluateFormulasBeforeSaving = formulas == FormulaValues.Cached });
        return ms.ToArray();
    }

    /// <summary>
    /// <c>profile readall [iterations] [path]</c>: runs the rungs interleaved, one warm-up round first, and prints
    /// each rung's median and range of time, exact allocation on this thread, bytes retained after a forced gen2
    /// while the workbook is still open, GC pause and checksum.
    /// </summary>
    public static void Profile(string[] args)
    {
        var iterations = args.Length > 2 && int.TryParse(args[2], out var n) ? n : 7;
        var fixtures = args.Length > 3
            ? new[] { (Name: Path.GetFileName(args[3]), Bytes: File.ReadAllBytes(args[3])) }
            : new[]
            {
                (Name: nameof(FormulaValues.Uncached), Bytes: BuildFixture(FormulaValues.Uncached)),
                (Name: nameof(FormulaValues.Cached), Bytes: BuildFixture(FormulaValues.Cached)),
            };
        var rungs = Enum.GetValues<Rung>();

        foreach (var (name, bytes) in fixtures)
        {
            var samples = rungs.ToDictionary(r => r, _ => new List<Sample>());
            for (var i = 0; i <= iterations; i++)
            {
                foreach (var rung in rungs)
                {
                    var sample = Measure(bytes, rung);
                    if (i > 0)
                        samples[rung].Add(sample);
                }
            }

            Console.WriteLine($"{name} ({bytes.Length:N0} bytes), {iterations} runs per rung after one warm-up, median [min-max]");
            foreach (var rung in rungs)
            {
                var s = samples[rung];
                Console.WriteLine($"  {rung,-24} {Span(s, x => x.Ms, "F1")} ms | alloc {Span(s, x => x.AllocMb, "F1")} MB"
                    + $" | retained {Span(s, x => x.RetainedMb, "F1")} MB | gc pause {Span(s, x => x.PauseMs, "F1")} ms"
                    + $" | checksum {string.Join(",", s.Select(x => x.Checksum).Distinct())}");
            }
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
        var sw = Stopwatch.StartNew();

        using IDisposable source = rung == Rung.StreamingReadAll
            ? XLStreamingReader.Open(new MemoryStream(bytes, writable: false))
            : new XLWorkbook(new MemoryStream(bytes));
        var checksum = source is XLStreamingReader reader ? ReadStreaming(reader) : Read((XLWorkbook)source, rung);

        var ms = sw.Elapsed.TotalMilliseconds;
        var pauseMs = (GC.GetTotalPauseDuration() - pause0).TotalMilliseconds;
        var allocMb = (GC.GetAllocatedBytesForCurrentThread() - alloc0) / 1048576.0;
        var retainedMb = (GC.GetTotalMemory(forceFullCollection: true) - heap0) / 1048576.0;
        GC.KeepAlive(source);
        return new Sample(ms, allocMb, retainedMb, pauseMs, checksum);
    }

    private static string Span(List<Sample> samples, Func<Sample, double> pick, string format)
    {
        var sorted = samples.Select(pick).Order().ToArray();
        return $"{sorted[sorted.Length / 2].ToString(format)} [{sorted[0].ToString(format)}-{sorted[^1].ToString(format)}]";
    }

    private readonly record struct Sample(double Ms, double AllocMb, double RetainedMb, double PauseMs, long Checksum);
}
