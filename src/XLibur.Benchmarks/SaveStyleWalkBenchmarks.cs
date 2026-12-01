using BenchmarkDotNet.Attributes;
using DocumentFormat.OpenXml.Spreadsheet;
using XLibur.Excel;
using XLibur.Excel.IO;
using XLibur.Fonts.PinataLabs;

namespace XLibur.Benchmarks;

[MemoryDiagnoser]
public class SaveStyleWalkBenchmarks
{
    private XLWorkbook _workbook = null!;
    private XLWorksheet _worksheet = null!;
    private XLWorkbook.SaveContext _context = null!;

    [GlobalSetup]
    public void Setup()
    {
        PinataLabsFontBootstrap.Register();
        _workbook = XLBenchWorkbook.Populate(BenchmarkData.Create(50_000));
        _worksheet = (XLWorksheet)_workbook.Worksheet(1);
        _context = StylesPartContext();
    }

    [GlobalCleanup]
    public void Cleanup() => _workbook.Dispose();

    [Benchmark]
    public int StylesPart() => StylesPartContext().SharedStyles.Count;

    [Benchmark]
    public int ThickBorders()
    {
        var count = 0;
        foreach (var _ in RowThickBorders.Of(_worksheet, _context).RowsWithFlags())
            count++;

        return count;
    }

    private XLWorkbook.SaveContext StylesPartContext()
    {
        var context = new XLWorkbook.SaveContext();
        WorkbookStylesPartWriter.GenerateContent(new Stylesheet(), _workbook, context);
        return context;
    }
}
