using BenchmarkDotNet.Attributes;
using DocumentFormat.OpenXml.Spreadsheet;
using XLibur.Excel;
using XLibur.Excel.IO;
using XLibur.Fonts.PinataLabs;

namespace XLibur.Benchmarks;

/// <summary>
/// The two save-time passes over a sheet's style records, each on its own, on the XLBench workbook of
/// <see cref="WriteBaselineBenchmarks"/>: the styles part (<c>WorkbookStylesPartWriter.GenerateContent</c>,
/// which collects every style in use) and the row thick-border flags (<c>RowThickBorders.Of</c>).
/// </summary>
/// <remarks>
/// Each costs about 2 to 3 ms of a 46 ms save, inside the save benchmark's run-to-run spread, so a change
/// to either is read here. Run with:
/// <c>dotnet run -c Release -f net10.0 --project src/XLibur.Benchmarks -- --inProcess --filter "*SaveStyleWalkBenchmarks*"</c>
/// </remarks>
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
        foreach (var _ in RowThickBorders.Of(_worksheet, _context.SharedStyles.Keys).RowsWithFlags())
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
