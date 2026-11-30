using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using BenchmarkDotNet.Attributes;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using XLibur.Excel;
using XLibur.Excel.Streaming;
using XLibur.Fonts.PinataLabs;

namespace XLibur.Benchmarks;

/// <summary>
/// PROTOTYPE. Shared against inline string storage for the model save, on three data shapes.
/// The storage side comes from the <c>XL_STORAGE</c> environment variable (Shared or Inline), so
/// separate processes can alternate the sides.
/// </summary>
[MemoryDiagnoser]
public class InlineStringBenchmarks
{
    public enum Shape
    {
        /// <summary>XLBench and W0: 50k rows of a unique string, a double and a date.</summary>
        Unique,

        /// <summary>50k rows of three text columns drawn from 20 distinct strings.</summary>
        Repeated20,

        /// <summary>50k rows of a unique string, a category of 20, and a double.</summary>
        Mixed,
    }

    public const int RowCount = 50_000;

    [Params(Shape.Unique, Shape.Repeated20, Shape.Mixed)]
    public Shape Data { get; set; }

    [Params(CompressionLevel.Optimal, CompressionLevel.Fastest)]
    public CompressionLevel Level { get; set; }

    [ParamsSource(nameof(StorageFromEnvironment))]
    public XLStreamingStringStorage Storage { get; set; }

    public static IEnumerable<XLStreamingStringStorage> StorageFromEnvironment()
    {
        var value = Environment.GetEnvironmentVariable("XL_STORAGE");
        if (string.IsNullOrEmpty(value))
            return [XLStreamingStringStorage.SharedStrings, XLStreamingStringStorage.Inline];

        return [value.Equals("Inline", StringComparison.OrdinalIgnoreCase)
            ? XLStreamingStringStorage.Inline
            : XLStreamingStringStorage.SharedStrings];
    }

    private BenchmarkData _data = null!;
    private XLWorkbook? _prepared;
    private byte[] _saved = null!;

    [GlobalSetup]
    public void Setup()
    {
        PinataLabsFontBootstrap.Register();
        _data = BenchmarkData.Create(RowCount);
        using var workbook = Populate(Data, _data);
        using var stream = new MemoryStream();
        workbook.SaveAs(stream, Options());
        _saved = stream.ToArray();
        if (_saved.Length < 100_000)
            throw new InvalidOperationException($"The saved workbook is {_saved.Length:N0} bytes.");
    }

    [IterationSetup(Targets = [nameof(SaveOnly)])]
    public void PrepareWorkbook() => _prepared = Populate(Data, _data);

    [IterationCleanup(Targets = [nameof(SaveOnly)])]
    public void DisposeWorkbook()
    {
        _prepared?.Dispose();
        _prepared = null;
    }

    [Benchmark]
    public long CreateAndSave()
    {
        using var workbook = Populate(Data, _data);
        using var stream = new MemoryStream();
        workbook.SaveAs(stream, Options());
        return stream.Length;
    }

    [Benchmark]
    public long SaveOnly()
    {
        using var stream = new MemoryStream();
        _prepared!.SaveAs(stream, Options());
        return stream.Length;
    }

    /// <summary>XLBench's open and read all, on the file this side wrote.</summary>
    [Benchmark]
    public long ReadBack() => ReadAll(_saved);

    private SaveOptions Options() => new() { CompressionLevel = Level, StringStorage = Storage };

    internal static long ReadAll(byte[] bytes)
    {
        using var wb = new XLWorkbook(new MemoryStream(bytes));
        var ws = wb.Worksheets.First();
        long checksum = 0;
        foreach (var cell in ws.CellsUsed())
            checksum += cell.GetString().Length;
        return checksum;
    }

    private static readonly string[] Categories = Enumerable.Range(0, 20).Select(i => $"Category {i:D2} text").ToArray();

    internal static XLWorkbook Populate(Shape shape, BenchmarkData data)
    {
        if (shape == Shape.Unique)
            return XLBenchWorkbook.Populate(data);

        var workbook = new XLWorkbook();
        var ws = workbook.AddWorksheet("Data");
        ws.Cell(1, 1).Value = "A";
        ws.Cell(1, 2).Value = "B";
        ws.Cell(1, 3).Value = "C";
        for (var i = 0; i < data.Strings.Length; i++)
        {
            var row = i + 2;
            if (shape == Shape.Repeated20)
            {
                ws.Cell(row, 1).Value = Categories[i % 20];
                ws.Cell(row, 2).Value = Categories[(i * 7 + 3) % 20];
                ws.Cell(row, 3).Value = Categories[(i * 13 + 5) % 20];
            }
            else
            {
                ws.Cell(row, 1).Value = data.Strings[i];
                ws.Cell(row, 2).Value = Categories[i % 20];
                ws.Cell(row, 3).Value = data.Numbers[i];
            }
        }

        return workbook;
    }

    /// <summary>
    /// Writes every shape at both storages and levels, reports sizes, validates each file with the
    /// OpenXML SDK, opens it with ZipArchive, reloads it with XLibur and compares every value.
    /// <c>profile inline [outDir]</c>.
    /// </summary>
    public static void Profile(string[] args)
    {
        var outDir = args.Length > 2 ? args[2] : Path.Combine(Path.GetTempPath(), "xl-inline");
        Directory.CreateDirectory(outDir);
        var data = BenchmarkData.Create(RowCount);
        Console.WriteLine("shape\tstorage\tlevel\tbytes\tsheet1.xml\tsharedStrings.xml\tvalidator_errors\tvalues_equal\tfile");
        foreach (var shape in Enum.GetValues<Shape>())
        {
            List<string> expected;
            using (var first = Populate(shape, data))
                expected = Snapshot(first);
            foreach (var storage in new[] { XLStreamingStringStorage.SharedStrings, XLStreamingStringStorage.Inline })
            foreach (var level in new[] { CompressionLevel.Optimal, CompressionLevel.Fastest })
            {
                using var source = Populate(shape, data);
                using var ms = new MemoryStream();
                source.SaveAs(ms, new SaveOptions { CompressionLevel = level, StringStorage = storage });
                var bytes = ms.ToArray();
                var file = Path.Combine(outDir, $"{shape}-{storage}-{level}.xlsx");
                File.WriteAllBytes(file, bytes);

                long sheet = -1, sst = -1;
                using (var zip = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read))
                {
                    foreach (var e in zip.Entries)
                    {
                        using var s = e.Open();
                        var n = 0L;
                        var buf = new byte[81920];
                        int r;
                        while ((r = s.Read(buf, 0, buf.Length)) > 0) n += r;
                        if (e.FullName == "xl/worksheets/sheet1.xml") sheet = n;
                        if (e.FullName == "xl/sharedStrings.xml") sst = n;
                    }
                }

                int errors;
                using (var doc = SpreadsheetDocument.Open(new MemoryStream(bytes), false))
                {
                    var found = new OpenXmlValidator().Validate(doc).ToList();
                    errors = found.Count;
                    foreach (var err in found.Take(3))
                        Console.Error.WriteLine($"  {shape}/{storage}/{level}: {err.Description} at {err.Path?.XPath}");
                }

                using var reloaded = new XLWorkbook(new MemoryStream(bytes));
                var actual = Snapshot(reloaded);
                var equal = expected.SequenceEqual(actual);
                Console.WriteLine($"{shape}\t{storage}\t{level}\t{bytes.Length}\t{sheet}\t{sst}\t{errors}\t{equal}\t{file}");
            }
        }

        RichTextCheck(outDir);
        ResaveCheck(data);
    }

    /// <summary>Shared save, then an inline save of the same workbook: the old part must go.</summary>
    private static void ResaveCheck(BenchmarkData data)
    {
        using var wb = Populate(Shape.Mixed, data);
        var first = new MemoryStream();
        wb.SaveAs(first);
        var second = new MemoryStream();
        wb.SaveAs(second, new SaveOptions { StringStorage = XLStreamingStringStorage.Inline });
        var bytes = second.ToArray();
        using var doc = SpreadsheetDocument.Open(new MemoryStream(bytes), false);
        var errors = new OpenXmlValidator().Validate(doc).Count();
        var hasSst = doc.WorkbookPart!.SharedStringTablePart is not null;
        using var zip = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        var sstEntry = zip.GetEntry("xl/sharedStrings.xml") is not null;
        using var back = new XLWorkbook(new MemoryStream(bytes));
        var equal = Snapshot(wb).SequenceEqual(Snapshot(back));
        Console.WriteLine($"resave shared->inline	validator={errors}	sstPart={hasSst}	sstZipEntry={sstEntry}	values_equal={equal}	bytes={bytes.Length}");
    }

    private static List<string> Snapshot(XLWorkbook wb)
    {
        var list = new List<string>();
        foreach (var cell in wb.Worksheets.First().CellsUsed())
        {
            var v = cell.Value;
            list.Add($"{cell.Address}|{v.Type}|{(cell.HasFormula ? cell.FormulaA1 : v.ToString(System.Globalization.CultureInfo.InvariantCulture))}");
        }

        return list;
    }

    /// <summary>Rich text, phonetics and odd characters under inline storage.</summary>
    private static void RichTextCheck(string outDir)
    {
        foreach (var storage in new[] { XLStreamingStringStorage.SharedStrings, XLStreamingStringStorage.Inline })
            RichTextCheck(outDir, storage);
    }

    private static void RichTextCheck(string outDir, XLStreamingStringStorage storage)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Rich");
        var rich = ws.Cell(1, 1).CreateRichText();
        rich.AddText("Bold ").SetBold();
        rich.AddText("red").SetFontColor(XLColor.Red);
        var ph = ws.Cell(2, 1).CreateRichText();
        ph.AddText("漢字");
        ph.Phonetics.SetFontSize(8).Add("かんじ", 0, 2);
        ws.Cell(3, 1).Value = "  leading and trailing  ";
        ws.Cell(4, 1).Value = "ctrl\u0001char _x0041_ <&>";
        ws.Cell(5, 1).Value = "Repeated";
        ws.Cell(6, 1).Value = "Repeated";
        ws.Cell(7, 1).Value = "";
        ws.Cell(8, 1).FormulaA1 = "A5&\"x\"";

        {
            using var ms = new MemoryStream();
            wb.SaveAs(ms, new SaveOptions { StringStorage = storage, EvaluateFormulasBeforeSaving = true });
            var bytes = ms.ToArray();
            File.WriteAllBytes(Path.Combine(outDir, $"Rich-{storage}.xlsx"), bytes);
            using var doc = SpreadsheetDocument.Open(new MemoryStream(bytes), false);
            var errors = new OpenXmlValidator().Validate(doc).ToList();
            var hasSst = doc.WorkbookPart!.SharedStringTablePart is not null;

            using var back = new XLWorkbook(new MemoryStream(bytes));
            var bws = back.Worksheet(1);
            var r1 = bws.Cell(1, 1).GetRichText();
            var richOk = r1.Count == 2 && r1.ElementAt(0).Bold && r1.ElementAt(1).FontColor == XLColor.Red;
            var r2 = bws.Cell(2, 1).GetRichText();
            var phOk = r2.HasPhonetics && r2.Phonetics.Count == 1 && r2.Phonetics.First().Text == "かんじ";
            var textOk = bws.Cell(3, 1).GetString() == "  leading and trailing  "
                         && bws.Cell(4, 1).GetString() == "ctrl\u0001char _x0041_ <&>"
                         && bws.Cell(6, 1).GetString() == "Repeated";

            // A second save of the reloaded workbook at the default storage.
            using var ms2 = new MemoryStream();
            back.SaveAs(ms2);
            using var doc2 = SpreadsheetDocument.Open(new MemoryStream(ms2.ToArray()), false);
            var errors2 = new OpenXmlValidator().Validate(doc2).Count();
            var resaveSst = doc2.WorkbookPart!.SharedStringTablePart is not null;

            Console.WriteLine($"rich\t{storage}\tvalidator={errors.Count}\tsstPart={hasSst}\trich={richOk}\tphonetic={phOk}\ttext={textOk}\tresaveValidator={errors2}\tresaveSstPart={resaveSst}");
            foreach (var err in errors.Take(5))
                Console.Error.WriteLine($"  rich/{storage}: {err.Description} at {err.Path?.XPath}");
        }
    }
}
