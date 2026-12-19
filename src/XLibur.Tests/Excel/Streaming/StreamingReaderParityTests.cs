using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using XLibur.Excel;
using XLibur.Excel.Streaming;

namespace XLibur.Tests.Excel.Streaming;

/// <summary>
/// The parity lever of <see cref="XLStreamingReader"/>: on every workbook of the test resources that
/// <see cref="XLWorkbook"/> opens, each worksheet's cells read by the reader must equal the cells the model loads,
/// by row, column, value type and value (<see cref="IXLCell.CachedValue"/>), and by formula text.
/// </summary>
public class StreamingReaderParityTests
{
    /// <summary>The ways the reader may differ from the model on purpose. Each is documented on the public type.</summary>
    internal enum Category
    {
        /// <summary>
        /// A cell of an array formula other than its first has no <c>&lt;f&gt;</c>: the reader gives it no formula,
        /// where the model gives each cell of the range the array's formula (see <see cref="XLStreamingCell.HasFormula"/>).
        /// </summary>
        ArrayFormulaMember,

        /// <summary>
        /// A cell whose <c>vm</c> points at an error rich value: the model takes the error from the rich value
        /// (#CALC!, #SPILL!), where the reader gives the error of the cell's <c>&lt;v&gt;</c>, which Excel writes as
        /// #VALUE! for older readers. The rich value is in the workbook's metadata and rich data parts.
        /// </summary>
        RichValueError,
    }

    /// <summary>A file of the corpus where the reader differs from the model in a known way, and why.</summary>
    internal readonly record struct KnownDifference(string File, Category Category, string Reason);

    private static readonly KnownDifference[] KnownDifferences =
    [
        new("Examples.Misc.Formulas.xlsx", Category.ArrayFormulaMember, "D6 is the second cell of {=TRANSPOSE(A2:A3)} in C6:D6"),
        new("Examples.Misc.FormulasWithEvaluation.xlsx", Category.ArrayFormulaMember, "D6 is the second cell of {=TRANSPOSE(A2:A3)} in C6:D6"),
        new("Other.Formulas.ArrayFormula.xlsx", Category.ArrayFormulaMember, "B1, A2 and B2 are cells of {=1+2} in A1:B2 with no cached value"),
        new("TryToLoad.LO.xlsx.matrix-multiplication.xlsx", Category.ArrayFormulaMember, "G6 is the second cell of {=MMULT(A1:C2,E1:E3)}"),
        new("Other.ExcelAuthored.FunctionValueErrorTests.xlsx", Category.RichValueError, "four #CALC! results that Excel wrote as #VALUE! with a vm"),
        new("Other.ExcelAuthored.LambdaFormulas.xlsx", Category.RichValueError, "four #CALC! results that Excel wrote as #VALUE! with a vm"),
        new("Other.ExcelAuthored.LambdaHelperFormulas.xlsx", Category.RichValueError, "five #CALC! results that Excel wrote as #VALUE! with a vm"),
        new("Other.ExcelAuthored.LetFormulas.xlsx", Category.RichValueError, "a #SPILL! result that Excel wrote as #VALUE! with a vm"),
    ];

    internal readonly record struct ParityCell(string Sheet, int Row, int Column, string Value, string? Formula, bool ArrayMember);

    internal enum MismatchKind
    {
        Missing,
        Extra,
        Value,
        Formula,
        Sheets,
        ReaderFailed,
    }

    internal readonly record struct Mismatch(MismatchKind Kind, string Sheet, int Row, int Column, string? Model, string? Reader,
        bool ArrayMember)
    {
        public override string ToString() =>
            $"{Kind} '{Sheet}'!R{Row}C{Column}: model {Model ?? "(none)"}, reader {Reader ?? "(none)"}";
    }

    public static IEnumerable<string> Workbooks() =>
        TestHelper.ListResourceFiles(name =>
            name.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase)
            || name.EndsWith(".xlsm", StringComparison.OrdinalIgnoreCase));

    [Test]
    public async Task Every_workbook_the_model_opens_gives_the_same_cells_through_the_streaming_reader()
    {
        int files = 0, skipped = 0, sheets = 0, cells = 0, formulas = 0;
        var unexplained = new List<string>();
        var knownHits = new HashSet<KnownDifference>();
        foreach (var file in Workbooks())
        {
            var bytes = ReadResource(file);
            List<ParityCell>? reader = null;
            List<(string Name, int Position, XLWorksheetVisibility Visibility)>? readerSheets = null;
            Exception? readerFailure = null;
            try
            {
                (reader, readerSheets) = ReadStreaming(bytes);
            }
            catch (Exception e)
            {
                readerFailure = e;
            }

            List<ParityCell> model;
            List<(string Name, int Position, XLWorksheetVisibility Visibility)> modelSheets;
            try
            {
                (model, modelSheets) = ReadModel(bytes, reader);
            }
            catch (Exception)
            {
                skipped++;
                continue;
            }

            files++;
            sheets += modelSheets.Count;
            cells += model.Count;
            formulas += model.Count(c => c.Formula is not null);

            List<Mismatch> mismatches;
            if (readerFailure is not null)
            {
                mismatches = [new Mismatch(MismatchKind.ReaderFailed, "", 0, 0, null, readerFailure.ToString(), false)];
            }
            else
            {
                mismatches = Compare(model, reader!);
                if (!modelSheets.SequenceEqual(readerSheets!))
                {
                    mismatches.Add(new Mismatch(MismatchKind.Sheets, "", 0, 0, string.Join(", ", modelSheets),
                        string.Join(", ", readerSheets!), false));
                }
            }

            foreach (var mismatch in mismatches)
            {
                var known = Classify(mismatch) is { } category
                    ? KnownDifferences.FirstOrDefault(k => k.File == file && k.Category == category)
                    : default;
                if (known.File is null)
                    unexplained.Add($"{file}: {mismatch}");
                else
                    knownHits.Add(known);
            }
        }

        var summary = $"Compared {files} workbooks ({skipped} the model does not open), {sheets} worksheets, {cells} cells, "
                      + $"{formulas} formulas.";
        Console.WriteLine(summary);
        foreach (var known in KnownDifferences)
            Console.WriteLine($"Known difference: {known.File}: {known.Category}: {known.Reason}");

        await Assert.That(files).IsGreaterThan(300);
        await Assert.That(cells).IsGreaterThan(100_000);
        if (unexplained.Count > 0)
            Assert.Fail($"{summary}\n{unexplained.Count} unexplained:\n{string.Join("\n", unexplained.Take(200))}");

        await Assert.That(KnownDifferences.Where(k => !knownHits.Contains(k))).IsEmpty();
    }

    [Test]
    public async Task A_changed_number_fails_the_comparison()
    {
        var original = SeedWorkbook();
        var doctored = Rewrite(original, "xl/worksheets/sheet1.xml", xml => xml.Replace("<v>42.5</v>", "<v>42.25</v>"));

        var mismatches = Compare(ReadModel(original).Cells, ReadStreaming(doctored).Cells);

        await Assert.That(mismatches.Select(m => (m.Kind, m.Row, m.Column)))
            .IsEquivalentTo(new[] { (MismatchKind.Value, 1, 1) });
    }

    [Test]
    public async Task A_swapped_shared_string_index_fails_the_comparison()
    {
        var original = SeedWorkbook();
        var doctored = Rewrite(original, "xl/worksheets/sheet1.xml", xml => xml
            .Replace("<v>0</v>", "<v>tmp</v>").Replace("<v>1</v>", "<v>0</v>").Replace("<v>tmp</v>", "<v>1</v>"));

        var mismatches = Compare(ReadModel(original).Cells, ReadStreaming(doctored).Cells);

        await Assert.That(mismatches.Select(m => (m.Kind, m.Row, m.Column)))
            .IsEquivalentTo(new[] { (MismatchKind.Value, 1, 2), (MismatchKind.Value, 1, 3) });
    }

    [Test]
    public async Task A_dropped_1904_flag_fails_the_comparison()
    {
        var original = SeedWorkbook();
        var doctored = Rewrite(original, "xl/workbook.xml", xml => xml.Replace("date1904=\"1\"", ""));

        var mismatches = Compare(ReadModel(original).Cells, ReadStreaming(doctored).Cells);

        await Assert.That(mismatches.Select(m => (m.Kind, m.Row, m.Column)))
            .IsEquivalentTo(new[] { (MismatchKind.Value, 1, 4) });
    }

    [Test]
    public async Task The_seed_workbook_reads_the_same_both_ways()
    {
        var original = SeedWorkbook();

        var mismatches = Compare(ReadModel(original).Cells, ReadStreaming(original).Cells);

        await Assert.That(mismatches).IsEmpty();
    }

    /// <summary>A number, two shared strings and a date in a 1904 workbook, in A1:D1.</summary>
    private static byte[] SeedWorkbook()
    {
        using var wb = new XLWorkbook();
        wb.Use1904DateSystem = true;
        var ws = wb.AddWorksheet("Seed");
        ws.Cell("A1").Value = 42.5;
        ws.Cell("B1").Value = "first";
        ws.Cell("C1").Value = "second";
        ws.Cell("D1").Value = new DateTime(2020, 5, 17, 0, 0, 0, DateTimeKind.Unspecified);
        using var ms = new MemoryStream();
        wb.SaveAs(ms);
        return ms.ToArray();
    }

    private static byte[] Rewrite(byte[] package, string entryName, Func<string, string> change)
    {
        using var ms = new MemoryStream();
        ms.Write(package);
        using (var archive = new ZipArchive(ms, ZipArchiveMode.Update, leaveOpen: true))
        {
            var entry = archive.GetEntry(entryName)!;
            string xml;
            using (var reader = new StreamReader(entry.Open()))
                xml = reader.ReadToEnd();

            entry.Delete();
            using var writer = new StreamWriter(archive.CreateEntry(entryName).Open(), new UTF8Encoding(false));
            writer.Write(change(xml));
        }

        return ms.ToArray();
    }

    private static byte[] ReadResource(string file)
    {
        using var stream = TestHelper.GetStreamFromResource(file);
        using var ms = new MemoryStream();
        stream.CopyTo(ms);
        return ms.ToArray();
    }

    /// <summary>The model's cells that have a value or a formula: those it reports used, and those at <paramref name="alsoAt"/>.</summary>
    internal static (List<ParityCell> Cells, List<(string Name, int Position, XLWorksheetVisibility Visibility)> Sheets)
        ReadModel(byte[] bytes, IReadOnlyCollection<ParityCell>? alsoAt = null)
    {
        using var wb = new XLWorkbook(new MemoryStream(bytes, writable: false));
        var cells = new List<ParityCell>();
        var sheets = new List<(string, int, XLWorksheetVisibility)>();
        foreach (var ws in wb.Worksheets)
        {
            sheets.Add((ws.Name, ws.Position, ws.Visibility));

            // CellsUsed passes over a cell of empty text, so each cell the reader has is looked up as well.
            var used = ws.CellsUsed(XLCellsUsedOptions.Contents).ToList();
            var addresses = new HashSet<(int, int)>(used.Select(c => (c.Address.RowNumber, c.Address.ColumnNumber)));
            foreach (var other in alsoAt?.Where(c => c.Sheet == ws.Name) ?? [])
            {
                if (addresses.Add((other.Row, other.Column)))
                    used.Add(ws.Cell(other.Row, other.Column));
            }

            foreach (var cell in used)
            {
                var value = cell.CachedValue;
                if (value.IsBlank && !cell.HasFormula)
                    continue;

                var arrayMember = cell.HasArrayFormula && cell.FormulaReference is { } range
                                  && (range.FirstAddress.RowNumber, range.FirstAddress.ColumnNumber)
                                  != (cell.Address.RowNumber, cell.Address.ColumnNumber);
                cells.Add(new ParityCell(ws.Name, cell.Address.RowNumber, cell.Address.ColumnNumber, Describe(value),
                    cell.HasFormula ? cell.FormulaA1 : null, arrayMember));
            }
        }

        return (cells, sheets);
    }

    /// <summary>
    /// The reader's cells, read twice: once without formulas, for the values, and once with them, for the text,
    /// so each pass is what a caller gets with that option.
    /// </summary>
    internal static (List<ParityCell> Cells, List<(string Name, int Position, XLWorksheetVisibility Visibility)> Sheets)
        ReadStreaming(byte[] bytes)
    {
        var values = ReadStreamingPass(bytes, readFormulas: false, out var sheets);
        var withFormulas = ReadStreamingPass(bytes, readFormulas: true, out _);
        var formulaOf = withFormulas
            .Where(c => c.Formula is not null)
            .GroupBy(c => (c.Sheet, c.Row, c.Column))
            .ToDictionary(g => g.Key, g => g.Last().Formula);

        var cells = values
            .Select(c => c with { Formula = formulaOf.GetValueOrDefault((c.Sheet, c.Row, c.Column)) })
            .ToList();
        return (cells, sheets);
    }

    private static List<ParityCell> ReadStreamingPass(byte[] bytes, bool readFormulas,
        out List<(string Name, int Position, XLWorksheetVisibility Visibility)> sheets)
    {
        var options = new XLStreamingReaderOptions { ReadFormulas = readFormulas };
        using var reader = XLStreamingReader.Open(new MemoryStream(bytes, writable: false), options);
        var cells = new List<ParityCell>();
        sheets = [];
        foreach (var info in reader.Worksheets)
        {
            sheets.Add((info.Name, info.Position, info.Visibility));
            using var sheet = reader.OpenWorksheet(info);
            while (sheet.ReadRow())
            {
                foreach (var cell in sheet.Cells)
                {
                    if (cell.Value.IsBlank && !cell.HasFormula)
                        continue;

                    cells.Add(new ParityCell(info.Name, sheet.RowNumber, cell.ColumnNumber, Describe(cell.Value),
                        cell.FormulaA1, false));
                }
            }
        }

        return cells;
    }

    /// <summary>The cells of one side that the other lacks or holds differently. The last cell at an address wins.</summary>
    internal static List<Mismatch> Compare(List<ParityCell> model, List<ParityCell> reader)
    {
        var modelCells = new Dictionary<(string, int, int), ParityCell>();
        foreach (var cell in model)
            modelCells[(cell.Sheet, cell.Row, cell.Column)] = cell;

        var readerCells = new Dictionary<(string, int, int), ParityCell>();
        foreach (var cell in reader)
        {
            // A blank cell the reader keeps only for its <f> is not a cell of the model's when that <f> is no formula.
            if (cell.Value == Describe(Blank.Value) && cell.Formula is null)
                continue;

            readerCells[(cell.Sheet, cell.Row, cell.Column)] = cell;
        }

        var mismatches = new List<Mismatch>();
        foreach (var (key, m) in modelCells)
        {
            if (!readerCells.TryGetValue(key, out var r))
            {
                mismatches.Add(new Mismatch(MismatchKind.Missing, m.Sheet, m.Row, m.Column, Show(m), null, m.ArrayMember));
                continue;
            }

            if (m.Value != r.Value)
                mismatches.Add(new Mismatch(MismatchKind.Value, m.Sheet, m.Row, m.Column, m.Value, r.Value, m.ArrayMember));
            else if (m.Formula != r.Formula)
                mismatches.Add(new Mismatch(MismatchKind.Formula, m.Sheet, m.Row, m.Column, m.Formula, r.Formula, m.ArrayMember));
        }

        foreach (var (key, r) in readerCells)
        {
            if (!modelCells.ContainsKey(key))
                mismatches.Add(new Mismatch(MismatchKind.Extra, r.Sheet, r.Row, r.Column, null, Show(r), false));
        }

        return mismatches;
    }

    /// <summary>The known category a mismatch falls in, or null when it falls in none.</summary>
    private static Category? Classify(Mismatch mismatch)
    {
        if (mismatch.ArrayMember
            && (mismatch is { Kind: MismatchKind.Formula, Reader: null }
                || mismatch is { Kind: MismatchKind.Missing } && mismatch.Model!.StartsWith("Blank", StringComparison.Ordinal)))
        {
            return Category.ArrayFormulaMember;
        }

        if (mismatch is { Kind: MismatchKind.Value, Reader: "Error:IncompatibleValue" }
            && mismatch.Model!.StartsWith("Error:", StringComparison.Ordinal))
        {
            return Category.RichValueError;
        }

        return null;
    }

    private static string Show(ParityCell cell) => cell.Formula is null ? cell.Value : $"{cell.Value} ={cell.Formula}";

    /// <summary>A value, exact to the bit: a number as its bits, a date or time as its serial's bits.</summary>
    private static string Describe(XLCellValue value) => value.Type switch
    {
        XLDataType.Blank => "Blank",
        XLDataType.Boolean => $"Boolean:{value.GetBoolean()}",
        XLDataType.Text => $"Text:\"{value.GetText()}\"",
        XLDataType.Error => $"Error:{value.GetError()}",
        _ => $"{value.Type}:{value.GetUnifiedNumber().ToString("R", CultureInfo.InvariantCulture)}"
             + $"/{BitConverter.DoubleToInt64Bits(value.GetUnifiedNumber()):X}",
    };
}
