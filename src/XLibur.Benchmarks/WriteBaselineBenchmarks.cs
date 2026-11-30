using System;
using System.IO;
using System.IO.Compression;
using BenchmarkDotNet.Attributes;
using XLibur.Excel;
using XLibur.Fonts.PinataLabs;

namespace XLibur.Benchmarks;

/// <summary>
/// The frozen baseline for the write path: XLBench's "Write · create + save" scenario
/// (<c>XLiburWriteBenchmarks.CreateAndSave</c>) and the rungs that split it, so a change to one part of
/// the save can be read against the same numbers.
/// </summary>
/// <remarks>
/// <para>
/// Run with: <c>dotnet run -c Release -f net10.0 --project src/XLibur.Benchmarks -- --filter "*WriteBaseline*"</c>
/// </para>
/// <para>
/// <see cref="CreateAndSave"/> is XLBench's benchmark line for line: 50,000 rows of a string, a double and
/// a date from <see cref="BenchmarkData"/> (seed 42, the same generator as XLBench's <c>TestData</c>), one
/// <c>SUM</c> formula, and <c>SaveAs(MemoryStream)</c> with the default <see cref="SaveOptions"/>. The other
/// rungs isolate one cost each. <see cref="PopulateOnly"/> is the model fill. <see cref="SaveOnly"/> is the
/// save of a workbook filled in <c>[IterationSetup]</c>. <see cref="SaveFastest"/> and
/// <see cref="SaveNoCompression"/> repeat that save at the two cheaper compression levels, so the cost of
/// deflate is the gap to <see cref="SaveOnly"/>. The allocation column counts every thread, which matters
/// once deflate moves off the calling thread.
/// </para>
/// <para>
/// The class is in the CI category: one operation is about 200 ms, so the short job that
/// <c>performance.yml</c> runs adds seconds, and a release record of allocated bytes is the tight signal
/// the write work needs.
/// </para>
/// <para>
/// To run one rung, name it: <c>--filter "*WriteBaselineBenchmarks.SaveFastest"</c>. BenchmarkDotNet gives the
/// three <c>[IterationSetup]</c> rungs their own job (one invocation per iteration), so it prints no ratio
/// against <see cref="CreateAndSave"/>. <see cref="PopulateOnly"/> plus <see cref="SaveOnly"/> adds up to
/// <see cref="CreateAndSave"/> in allocation (22.78 + 35.15 = 57.93 MB against 57.92 MB).
/// </para>
/// <para>
/// Baseline of 2026-12-01 at main f3688af4, Release, net10.0 (.NET 10.0.15), default job, in process, on a
/// Ryzen 9 5950X with 16 physical and 32 logical cores, Windows 11. Two full runs, one after the other. Mean
/// with the BenchmarkDotNet error (99.9% interval half-width), run 1 then run 2:
/// </para>
/// <code>
/// | Method            | Mean (ms)        | Error (ms)    | Allocated | Gen0 / Gen1 / Gen2 per 1000 ops |
/// |------------------ |-----------------:|--------------:|----------:|---------------------------------|
/// | CreateAndSave     | 179.9  /  174.2  | 3.5  /  1.1   | 57.92 MB  | 2000 / 1500 / 1500, 1000 / 1000 / 1000 |
/// | PopulateOnly      |  30.6  /   30.4  | 0.6  /  0.6   | 22.78 MB  | 1437.5 / 1343.8 / 500 |
/// | SaveOnly          | 151.3  /  158.1  | 1.5  /  3.1   | 35.15 MB  | 1000 / 1000 / 1000 |
/// | SaveFastest       |  80.9  /   79.1  | 1.5  /  1.4   | 35.23 MB  | 1000 / 1000 / 1000 |
/// | SaveNoCompression |  65.5  /   68.0  | 0.8  /  1.4   | 65.88 MB  | 1000 / 1000 / 1000 |
/// </code>
/// <para>
/// Spread between the two runs: 3.2% on <see cref="CreateAndSave"/>, 4.4% on <see cref="SaveOnly"/>, 3.7% on
/// <see cref="SaveNoCompression"/>, 2.3% on <see cref="SaveFastest"/>, 0.8% on <see cref="PopulateOnly"/>.
/// A change smaller than about 5% on time is inside that. Allocation is identical in both runs to the
/// 0.01 MB the table shows, so it is the tight signal. The Gen2 count of <see cref="CreateAndSave"/> moved between runs (1500 and
/// 1000 per 1000 operations), so read GC counts as indicative only.
/// </para>
/// </remarks>
[MemoryDiagnoser]
[BenchmarkCategory("CI")]
public class WriteBaselineBenchmarks
{
    private const int RowCount = 50_000;

    private string[] _strings = null!;
    private double[] _numbers = null!;
    private DateTime[] _dates = null!;
    private XLWorkbook? _prepared;

    [GlobalSetup]
    public void Setup()
    {
        PinataLabsFontBootstrap.Register();
        var data = BenchmarkData.Create(RowCount);
        _strings = data.Strings;
        _numbers = data.Numbers;
        _dates = data.Dates;

        using var workbook = Populate();
        using var stream = new MemoryStream();
        workbook.SaveAs(stream);
        if (stream.Length < 1_000_000)
            throw new InvalidOperationException($"The saved workbook is {stream.Length:N0} bytes, so the save did not write the data.");
    }

    [IterationSetup(Targets = [nameof(SaveOnly), nameof(SaveFastest), nameof(SaveNoCompression)])]
    public void PrepareWorkbook() => _prepared = Populate();

    [IterationCleanup(Targets = [nameof(SaveOnly), nameof(SaveFastest), nameof(SaveNoCompression)])]
    public void DisposeWorkbook()
    {
        _prepared?.Dispose();
        _prepared = null;
    }

    [Benchmark(Baseline = true)]
    public void CreateAndSave()
    {
        using var workbook = Populate();
        using var stream = new MemoryStream();
        workbook.SaveAs(stream);
    }

    [Benchmark]
    public void PopulateOnly()
    {
        using var workbook = Populate();
    }

    [Benchmark]
    public void SaveOnly() => Save(new SaveOptions());

    [Benchmark]
    public void SaveFastest() => Save(new SaveOptions { CompressionLevel = CompressionLevel.Fastest });

    [Benchmark]
    public void SaveNoCompression() => Save(new SaveOptions { CompressionLevel = CompressionLevel.NoCompression });

    private void Save(SaveOptions options)
    {
        using var stream = new MemoryStream();
        _prepared!.SaveAs(stream, options);
    }

    private XLWorkbook Populate()
    {
        var workbook = new XLWorkbook();
        var worksheet = workbook.AddWorksheet("Data");

        worksheet.Cell(1, 1).Value = "Name";
        worksheet.Cell(1, 2).Value = "Amount";
        worksheet.Cell(1, 3).Value = "Date";

        for (var i = 0; i < RowCount; i++)
        {
            var row = i + 2;
            worksheet.Cell(row, 1).Value = _strings[i];
            worksheet.Cell(row, 2).Value = _numbers[i];
            worksheet.Cell(row, 3).Value = _dates[i];
        }

        var sumRow = RowCount + 2;
        worksheet.Cell(sumRow, 1).Value = "Total";
        worksheet.Cell(sumRow, 2).FormulaA1 = $"SUM(B2:B{RowCount + 1})";
        return workbook;
    }
}
