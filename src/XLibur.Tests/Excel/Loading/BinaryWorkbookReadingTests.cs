using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Threading.Tasks;
using XLibur.Excel;
using XLibur.Excel.IO;
using XLibur.Excel.IO.Binary;
using XLibur.Excel.IO.Encryption;
using XLibur.Excel.Streaming;
using XLibur.Tests.Utils;

namespace XLibur.Tests.Excel.Loading;

/// <summary>
/// Reads the .xlsb files of <c>Resource/Other/BinaryWorkbooks</c>. Excel saved each workbook in both
/// formats, so the .xlsx beside a file says what the file holds.
/// </summary>
public class BinaryWorkbookReadingTests
{
    private const string Folder = "Other.BinaryWorkbooks.";

    /// <summary>
    /// The extension of the .xlsx beside a file. It keeps the .xlsx out of the tests that read every
    /// .xlsx, which hold XLibur to more than these tests are about.
    /// </summary>
    private const string Twin = ".xlsx.twin";

    private const long NoLimit = long.MaxValue;

    public static IEnumerable<string> Workbooks() =>
        ["ValuesAndFormulas", "StylesAndLayout", "TablesAndRules", "DateSystem1904", "ExtensionsAndFunctions", "Functions"];

    [Test]
    [MethodDataSource(nameof(Workbooks))]
    public async Task An_xlsb_loads_as_the_xlsx_of_the_same_workbook_does(string name)
    {
        using var binary = Load(name, ".xlsb");
        using var xml = Load(name, Twin);

        await AssertSameLines(Describe(binary), Describe(xml));
    }

    [Test]
    [MethodDataSource(nameof(Workbooks))]
    public async Task An_xlsb_saved_as_an_xlsx_holds_what_the_saved_xlsx_holds(string name)
    {
        using var binary = Load(name, ".xlsb");
        using var xml = Load(name, Twin);

        using var savedBinary = TestHelper.SaveAndReload(binary);
        using var savedXml = TestHelper.SaveAndReload(xml);

        await AssertSameLines(Describe(savedBinary), Describe(savedXml));
    }

    [Test]
    [MethodDataSource(nameof(Workbooks))]
    public async Task The_streaming_reader_gives_the_same_cells_for_an_xlsb_as_for_the_xlsx(string name)
    {
        using var binary = TestHelper.OpenResource(Folder + name + ".xlsb");
        using var xml = TestHelper.OpenResource(Folder + name + Twin);

        await AssertSameLines(ReadStreaming(binary), ReadStreaming(xml));
    }

    [Test]
    public async Task An_xlsb_opens_from_a_file_and_as_a_template()
    {
        using var file = WriteFile("ValuesAndFormulas");
        using var xml = Load("ValuesAndFormulas", Twin);
        var expected = Describe(xml);

        using var fromFile = new XLWorkbook(file.Path);
        using var fromTemplate = XLWorkbook.OpenFromTemplate(file.Path);

        await AssertSameLines(Describe(fromFile), expected);
        await AssertSameLines(Describe(fromTemplate), expected);
    }

    /// <remarks>SheetJS wrote the files. Excel writes no cell without its column, but reads one.</remarks>
    [Test]
    [Arguments("ShortCells")]
    [Arguments("ShortCellsInline")]
    public async Task A_cell_without_a_column_is_in_the_one_after_the_cell_before_it(string name)
    {
        using var workbook = Load(name, ".xlsb");

        var cells = workbook.Worksheets.Single().CellsUsed().Select(cell => $"{cell.Address}={cell.CachedValue}");

        await Assert.That(string.Join(" ", cells)).IsEqualTo(
            "A1=a B1=b C1=c D1=1 E1=2.5 F1=TRUE G1=1E+300 H1=d A2=1 C2=3 D2=x E2=#N/A F2=y A3=5 B3=z");
    }

    [Test]
    public async Task A_formula_that_asks_for_the_file_name_gets_that_of_the_xlsb()
    {
        using var file = WriteFile("DateSystem1904");
        using var workbook = new XLWorkbook(file.Path);
        var sheet = workbook.Worksheets.First();
        sheet.Cell("Z1").FormulaA1 = "CELL(\"filename\",A1)";

        await Assert.That(sheet.Cell("Z1").Value.ToString()).Contains($"[{Path.GetFileName(file.Path)}]");
    }

    [Test]
    public async Task An_encrypted_xlsb_opens_with_its_password()
    {
        const string password = "secret";
        using var package = TestHelper.OpenResource(Folder + "DateSystem1904.xlsb");
        using var encrypted = new MemoryStream();
        WorkbookEncryption.Encrypt(encrypted, package.ToArray(), password);
        encrypted.Position = 0;

        using var workbook = new XLWorkbook(encrypted, new LoadOptions { Password = password });

        using var xml = Load("DateSystem1904", Twin);
        await AssertSameLines(Describe(workbook), Describe(xml));
    }

    [Test]
    public async Task Save_refuses_to_write_an_xlsx_over_an_xlsb_and_leaves_the_file_as_it_was()
    {
        using var file = WriteFile("DateSystem1904");
        var before = File.ReadAllBytes(file.Path);
        using var workbook = new XLWorkbook(file.Path);
        workbook.Worksheets.First().Cell("A1").Value = "changed";

        await Assert.That(() => workbook.Save()).ThrowsExactly<NotSupportedException>();

        await Assert.That(File.ReadAllBytes(file.Path).SequenceEqual(before)).IsTrue();
    }

    [Test]
    public async Task Save_works_once_the_workbook_has_been_saved_as_an_xlsx()
    {
        using var source = WriteFile("DateSystem1904");
        using var target = new TemporaryFile(TemporaryPath(".xlsx"));
        using (var workbook = new XLWorkbook(source.Path))
        {
            workbook.SaveAs(target.Path);
            workbook.Worksheets.First().Cell("A1").Value = "changed";
            workbook.Save();
        }

        using var reopened = new XLWorkbook(target.Path);
        await Assert.That(reopened.Worksheets.First().Cell("A1").GetText()).IsEqualTo("changed");
    }

    [Test]
    public async Task The_size_limit_covers_the_xlsx_an_xlsb_becomes()
    {
        using var source = TestHelper.OpenResource(Folder + "TablesAndRules.xlsb");
        var binarySize = UncompressedSize(source);
        using var converted = BinaryWorkbookConverter.ToXlsx(source, NoLimit);
        var xmlSize = UncompressedSize(converted);
        await Assert.That(xmlSize).IsGreaterThan(binarySize);

        var options = new LoadOptions { MaxUncompressedSize = xmlSize - 1 };

        await Assert.That(() => _ = new XLWorkbook(source, options)).ThrowsExactly<PartStructureException>();
    }

    [Test]
    [MethodDataSource(nameof(Workbooks))]
    public async Task A_damaged_part_is_refused_as_malformed_or_read(string name)
    {
        const int damagesPerPart = 60;
        using var package = TestHelper.OpenResource(Folder + name + ".xlsb");
        var parts = ReadParts(package);
        var random = new Random(20261228);
        var refused = 0;
        var unexpected = new List<string>();
        foreach (var (partName, content) in parts.Where(part => part.Key.EndsWith(".bin", StringComparison.Ordinal)))
        {
            for (var i = 0; i < damagesPerPart; i++)
            {
                var damaged = Damage(content, random);
                using var source = WriteParts(parts, partName, damaged);
                try
                {
                    BinaryWorkbookConverter.ToXlsx(source, NoLimit).Dispose();
                }
                catch (PartStructureException)
                {
                    refused++;
                }
                catch (Exception e)
                {
                    unexpected.Add($"{partName} {i}: {e}");
                }
            }
        }

        await Assert.That(string.Join(Environment.NewLine, unexpected.Take(3))).IsEmpty();
        await Assert.That(refused).IsGreaterThan(0);
    }

    private static byte[] Damage(byte[] content, Random random)
    {
        if (random.Next(4) == 0)
            return content[..random.Next(content.Length)];

        var damaged = content.ToArray();
        for (var i = random.Next(1, 4); i > 0; i--)
            damaged[random.Next(damaged.Length)] = (byte)random.Next(256);

        return damaged;
    }

    private static Dictionary<string, byte[]> ReadParts(Stream package)
    {
        var parts = new Dictionary<string, byte[]>();
        using var archive = new ZipArchive(package, ZipArchiveMode.Read, leaveOpen: true);
        foreach (var entry in archive.Entries)
        {
            using var stream = entry.Open();
            using var content = new MemoryStream();
            stream.CopyTo(content);
            parts.Add(entry.FullName, content.ToArray());
        }

        return parts;
    }

    private static MemoryStream WriteParts(Dictionary<string, byte[]> parts, string replacedName, byte[] replacement)
    {
        var package = new MemoryStream();
        using (var archive = new ZipArchive(package, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var (name, content) in parts)
            {
                using var stream = archive.CreateEntry(name, CompressionLevel.NoCompression).Open();
                stream.Write(name == replacedName ? replacement : content);
            }
        }

        return package;
    }

    private static long UncompressedSize(Stream package)
    {
        package.Position = 0;
        using var archive = new ZipArchive(package, ZipArchiveMode.Read, leaveOpen: true);
        return archive.Entries.Sum(entry => entry.Length);
    }

    private static XLWorkbook Load(string name, string extension) =>
        new(TestHelper.OpenResource(Folder + name + extension));

    private static TemporaryFile WriteFile(string name)
    {
        var file = new TemporaryFile(TemporaryPath(".xlsb"));
        using var package = TestHelper.OpenResource(Folder + name + ".xlsb");
        File.WriteAllBytes(file.Path, package.ToArray());
        return file;
    }

    private static string TemporaryPath(string extension) =>
        Path.ChangeExtension(Path.Combine(Path.GetTempPath(), Path.GetRandomFileName()), extension);

    /// <summary>Compares line by line, so a failure names the cell or the rule that differs.</summary>
    private static async Task AssertSameLines(List<string> actual, List<string> expected)
    {
        await Assert.That(expected).IsNotEmpty();
        await Assert.That(string.Join(Environment.NewLine, actual.Except(expected).Take(5))).IsEmpty();
        await Assert.That(string.Join(Environment.NewLine, expected.Except(actual).Take(5))).IsEmpty();
        await Assert.That(actual.Count).IsEqualTo(expected.Count);
    }

    private static List<string> ReadStreaming(Stream package)
    {
        var lines = new List<string>();
        using var reader = XLStreamingReader.Open(package, new XLStreamingReaderOptions { ReadFormulas = true });
        foreach (var info in reader.Worksheets)
        {
            lines.Add($"{info.Position} {info.Name} {info.Visibility}");
            using var sheet = reader.OpenWorksheet(info);
            while (sheet.ReadRow())
            {
                foreach (var cell in sheet.Cells)
                {
                    var format = reader.GetNumberFormat(cell.StyleIndex);
                    lines.Add($"{info.Name} R{sheet.RowNumber}C{cell.ColumnNumber} {cell.Value.Type} {cell.Value} "
                              + $"{Unquoted(cell.FormulaA1)} {format.Format}");
                }
            }
        }

        return lines;
    }

    private static List<string> Describe(XLWorkbook workbook)
    {
        var lines = new List<string> { $"1904 {workbook.Use1904DateSystem}" };
        lines.AddRange(workbook.DefinedNames.Select(name => $"name {name.Name} {name.RefersTo} {name.Visible}"));
        foreach (var sheet in workbook.Worksheets)
            lines.AddRange(DescribeSheet(sheet).Select(line => $"{sheet.Name}: {line}"));

        return lines;
    }

    private static IEnumerable<string> DescribeSheet(IXLWorksheet sheet)
    {
        yield return $"{sheet.Position} {sheet.Visibility} {sheet.TabColor} {sheet.Protection.IsProtected} "
                     + $"{sheet.SheetView.SplitRow} {sheet.SheetView.SplitColumn} {sheet.SheetView.ZoomScale} {sheet.ShowGridLines}";
        yield return $"page {sheet.PageSetup.PageOrientation} {sheet.PageSetup.PaperSize} {sheet.PageSetup.Margins.Left} "
                     + $"{sheet.PageSetup.Header.Left.GetText(XLHFOccurrence.OddPages)} {sheet.PageSetup.PagesWide} "
                     + string.Join(",", sheet.PageSetup.PrintAreas) + string.Join(",", sheet.PageSetup.RowBreaks);
        foreach (var name in sheet.DefinedNames)
            yield return $"name {name.Name} {name.RefersTo}";
        foreach (var column in sheet.ColumnsUsed(XLCellsUsedOptions.All))
            yield return $"column {column.ColumnNumber()} {column.Width:0.###} {column.IsHidden} {column.OutlineLevel}";
        foreach (var row in sheet.RowsUsed(XLCellsUsedOptions.All))
            yield return $"row {row.RowNumber()} {row.Height:0.###} {row.IsHidden} {row.OutlineLevel}";

        foreach (var cell in sheet.CellsUsed(XLCellsUsedOptions.All))
        {
            var comment = cell.HasComment ? $"{cell.GetComment().Author}|{cell.GetComment().Text}" : null;
            var link = cell.HasHyperlink ? $"{cell.GetHyperlink().Tooltip}|{cell.GetHyperlink().IsExternal}" : null;
            yield return $"{cell.Address} {cell.CachedValue.Type} {cell.CachedValue} ={Unquoted(cell.FormulaA1)} {comment} {link}";
            yield return $"{cell.Address} style {cell.Style}";
            if (cell.HasRichText)
                yield return $"{cell.Address} runs {string.Join("|", cell.GetRichText().Select(run => $"{run.Text} {run.Bold} {run.FontSize} {run.FontColor}"))}";
        }

        foreach (var range in sheet.MergedRanges)
            yield return $"merged {range.RangeAddress}";
        foreach (var table in sheet.Tables)
        {
            yield return $"table {table.Name} {table.RangeAddress} {table.Theme} {table.ShowTotalsRow} "
                         + string.Join(",", table.Fields.Select(field => field.Name + field.TotalsRowFunction));
        }

        foreach (var format in sheet.ConditionalFormats)
        {
            yield return $"format {format.ConditionalFormatType} {string.Join(",", format.Ranges)} {format.Operator} {format.StopIfTrue} "
                         + $"{string.Join(",", format.Values.Select(value => value.Key + value.Value?.Value))} "
                         + $"{string.Join(",", format.Colors.Select(color => color.Value))} {format.Style}";
        }

        foreach (var validation in sheet.DataValidations)
        {
            yield return $"validation {string.Join(",", validation.Ranges)} {validation.AllowedValues} {validation.Operator} "
                         + $"{validation.MinValue} {validation.MaxValue} {validation.ErrorMessage} {validation.InputTitle}";
        }

        foreach (var group in sheet.SparklineGroups)
        {
            yield return $"sparklines {group.Type} {group.LineWeight} {group.ShowMarkers} {group.Style.SeriesColor} "
                         + string.Join(",", group.Select(line => $"{line.Location.Address} {line.SourceData}"));
        }

        yield return $"filter {sheet.AutoFilter.IsEnabled} {sheet.AutoFilter.Range?.RangeAddress}";
        yield return $"pictures {sheet.Pictures.Count} charts {sheet.Charts.Count()}";
    }

    /// <summary>
    /// The formula without the quotes of a sheet name. An .xlsx keeps the quotes as someone typed them,
    /// also where they are not needed, and an .xlsb keeps the number of the sheet.
    /// </summary>
    private static string? Unquoted(string? formula) => formula?.Replace("'Data'!", "Data!");
}
