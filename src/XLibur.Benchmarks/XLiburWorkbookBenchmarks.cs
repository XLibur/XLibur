using System;
using System.IO;
using System.IO.Compression;
using BenchmarkDotNet.Attributes;
using BenchmarkDotNet.Diagnostics.dotTrace;
using XLibur.Excel;
using XLibur.Fonts.PinataLabs;

namespace XLibur.Benchmarks;

[MemoryDiagnoser]
//[DotMemoryDiagnoser]
[DotTraceDiagnoser]
[Config(typeof(JoinSummaryConfig))]
public class XLiburWorkbookBenchmarks
{
    private const int RowCount = 50_000;

    private BenchmarkData _data = null!;
    private string[] _strings = null!;

    [GlobalSetup]
    public void Setup()
    {
        PinataLabsFontBootstrap.Register();
        _data = BenchmarkData.Create(RowCount);
        _strings = _data.Strings;
    }

    [Benchmark]
    public void CreateAndSave()
    {
        using var workbook = XLBenchWorkbook.Populate(_data);
        using var stream = new MemoryStream();
        workbook.SaveAs(stream);
    }

    /// <summary>
    /// <see cref="CreateAndSave"/> with the zip traded for speed over size. The gap between the
    /// two is what deflate costs the ordinary save path.
    /// </summary>
    /// <remarks>
    /// <c>StreamingWriteBenchmarks</c> already shows the compression level moving the forward-only
    /// writer by ~40% on this same 50K x 3 workload, but that writer owns its zip and the ordinary
    /// path goes through <c>System.IO.Packaging</c>, so the share does not transfer. Nothing here
    /// measured <see cref="SaveOptions.CompressionLevel"/> until this benchmark.
    /// </remarks>
    [Benchmark]
    public void CreateAndSaveFastestCompression()
    {
        using var workbook = XLBenchWorkbook.Populate(_data);
        using var stream = new MemoryStream();
        workbook.SaveAs(stream, new SaveOptions { CompressionLevel = CompressionLevel.Fastest });
    }

    [Benchmark]
    public void CreateFormattedAndSave()
    {
        using var workbook = new XLWorkbook();
        var ws = workbook.AddWorksheet("Formatted");

        FormattedSheetBuilder.WriteHeaders(ws);

        for (var i = 0; i < RowCount; i++)
        {
            var row = i + 2;
            var idx = i % _strings.Length;

            FormattedSheetBuilder.WriteRowData(ws, _data, row, i, idx);

            if (i % 2 == 0)
                FormattedSheetBuilder.ApplyRowFormatting(ws, row, i);
        }

        using var stream = new MemoryStream();
        workbook.SaveAs(stream);
    }
}
