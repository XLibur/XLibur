using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using BenchmarkDotNet.Attributes;
using XLibur.Excel;
using XLibur.Fonts.PinataLabs;

namespace XLibur.Benchmarks;

/// <summary>
/// Splits the <c>GetString()</c> rung of <see cref="ReadAllBenchmarks"/> by cell kind (H9). The cells are
/// enumerated in setup, so each benchmark measures only the read. <see cref="GetString"/> is the public call,
/// <see cref="ValueOnly"/> the slice lookups beneath it, and <see cref="FormatOnly"/> the string conversion on
/// values read in setup.
/// </summary>
[MemoryDiagnoser]
public class GetStringSplitBenchmarks
{
    private XLWorkbook _workbook = null!;
    private IXLCell[] _cells = null!;
    private XLCellValue[] _values = null!;

    [Params(Kind.Text, Kind.Number, Kind.Date, Kind.Formula)]
    public Kind Cells { get; set; }

    [GlobalSetup]
    public void Setup()
    {
        PinataLabsFontBootstrap.Register();
        var bytes = ReadAllBenchmarks.BuildFixture(ReadAllBenchmarks.FormulaValues.Cached);
        _workbook = new XLWorkbook(new MemoryStream(bytes));
        int[] columns = Cells switch
        {
            Kind.Text => [1, 2, 3, 12, 13, 14],
            Kind.Number => [4, 5, 6, 7, 8],
            Kind.Date => [9, 10, 11],
            _ => [15],
        };
        _cells = _workbook.Worksheets.First().CellsUsed().Where(c => columns.Contains(c.Address.ColumnNumber)).ToArray();
        _values = _cells.Select(c => c.Value).ToArray();
    }

    [GlobalCleanup]
    public void Cleanup() => _workbook.Dispose();

    [Benchmark(Baseline = true)]
    public long GetString()
    {
        long sum = 0;
        foreach (var cell in _cells)
            sum += cell.GetString().Length;
        return sum;
    }

    [Benchmark]
    public long ValueOnly()
    {
        long sum = 0;
        foreach (var cell in _cells)
            sum += (int)cell.Value.Type;
        return sum;
    }

    [Benchmark]
    public long FormatOnly()
    {
        var culture = CultureInfo.CurrentCulture;
        long sum = 0;
        foreach (var value in _values)
            sum += value.ToString(culture).Length;
        return sum;
    }

    public enum Kind
    {
        Text,
        Number,
        Date,
        Formula,
    }
}
