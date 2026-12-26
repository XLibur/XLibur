using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.Saving;

/// <summary>
/// A workbook made in code has no loaded part to keep. Each save keeps the markup around the cells, so
/// the next does not read the sheet back (#719), but the cells are always written from the model.
/// </summary>
public class KeepNewWorkbookPartTests
{
    [Test]
    [Arguments(1)]
    [Arguments(2)]
    public async Task A_save_keeps_the_markup_but_not_the_cells(int saves)
    {
        using var wb = NewWorkbook();
        for (var i = 0; i < saves; i++)
            wb.SaveAs(new MemoryStream());

        var sheet = (XLWorksheet)wb.Worksheet("Data");
        await Assert.That(sheet.HasRecordedCells).IsFalse();
        await Assert.That(sheet.TakePartWithoutSheetData()).IsNotNull();
    }

    /// <summary>Save 2 checks the checksum the new package computed, save 3 the one the edit took.</summary>
    [Test]
    [Arguments(1)]
    [Arguments(2)]
    public async Task A_later_save_does_not_read_the_sheet_back(int savesBefore)
    {
        var (withoutMarkup, sheetLength) = ReadByNextSave(savesBefore, dropMarkup: true);
        var (withMarkup, _) = ReadByNextSave(savesBefore, dropMarkup: false);
        await Assert.That(withoutMarkup - withMarkup).IsGreaterThanOrEqualTo(sheetLength);

        static (long Read, long SheetLength) ReadByNextSave(int savesBefore, bool dropMarkup)
        {
            using var wb = new XLWorkbook();
            var sheet = (XLWorksheet)wb.AddWorksheet("Data");
            for (var row = 1; row <= 20_000; row++)
                sheet.SetCellValue(row, 1, row + 0.5);

            var saved = new MemoryStream();
            for (var i = 0; i < savesBefore; i++)
                wb.SaveAs(saved = new MemoryStream());

            using var zip = new ZipArchive(new MemoryStream(saved.ToArray()), ZipArchiveMode.Read);
            var sheetLength = zip.GetEntry("xl/worksheets/sheet1.xml")!.CompressedLength;

            if (dropMarkup)
                sheet.TakePartWithoutSheetData();

            var destination = new ReadCountingStream();
            wb.SaveAs(destination);
            return (destination.BytesRead, sheetLength);
        }
    }

    /// <summary>A save edits the copy of the last package that it makes in its destination.</summary>
    private sealed class ReadCountingStream : MemoryStream
    {
        internal long BytesRead { get; private set; }

        public override int Read(byte[] buffer, int offset, int count) => Count(base.Read(buffer, offset, count));

        public override int Read(Span<byte> buffer) => Count(base.Read(buffer));

        private int Count(int read)
        {
            BytesRead += read;
            return read;
        }
    }

    [Test]
    public async Task Every_save_replaces_the_cells_another_workbook_wrote_to_the_same_stream()
    {
        using var shared = new MemoryStream();
        using var one = NewWorkbook();
        using var two = NewWorkbook();
        two.Worksheet("Data").Cell("B2").Value = 22;

        foreach (var wb in new[] { one, two, one, two, one })
            wb.SaveAs(shared);

        using var reloaded = new XLWorkbook(shared);
        await Assert.That(reloaded.Worksheet("Data").Cell("B2").GetDouble()).IsEqualTo(2);
    }

    [Test]
    [Arguments(true)]
    [Arguments(false)]
    public async Task A_picture_keeps_its_part_after_another_workbook_wrote_the_same_stream(bool otherHasPicture)
    {
        // Same sheet and same relationship id, but the file's drawings are the other workbook's.
        using var shared = new MemoryStream();
        using var one = NewWorkbook();
        using var two = NewWorkbook();
        AddPicture(one, "Data");
        if (otherHasPicture)
            AddPicture(two, "Data");
        two.Worksheet("Data").Range("E1:F3").CreateTable();
        two.Worksheet("Data").Cell("B2").GetComment().AddText("note");

        foreach (var wb in new[] { one, two, one })
            wb.SaveAs(shared);

        await AssertDataSheetHasDrawing(shared);
        using var reloaded = new XLWorkbook(shared);
        await Assert.That(reloaded.Worksheet("Data").Pictures.Count).IsGreaterThanOrEqualTo(1);
    }

    [Test]
    public async Task A_picture_another_program_added_between_saves_is_kept()
    {
        using var file = new MemoryStream();
        using var wb = NewWorkbook();
        wb.SaveAs(file);
        using (var other = new XLWorkbook(file))
        {
            AddPicture(other, "Data");
            other.Save();
        }

        wb.Save();

        await AssertDataSheetHasDrawing(file);
        using var reloaded = new XLWorkbook(file);
        await Assert.That(reloaded.Worksheet("Data").Pictures.Count).IsEqualTo(1);
    }

    [Test]
    public async Task A_save_that_read_the_sheet_back_forgets_the_loaded_cells()
    {
        using var source = new MemoryStream();
        using (var created = NewWorkbook())
            created.SaveAs(source);

        using var wb = new XLWorkbook(source);
        var sheet = (XLWorksheet)wb.Worksheet("Data");
        await Assert.That(sheet.HasRecordedCells).IsTrue();
        sheet.TakePartWithoutSheetData();
        wb.SaveAs(new MemoryStream());

        await Assert.That(sheet.HasRecordedCells).IsFalse();
    }

    private static void AddPicture(XLWorkbook wb, string sheet)
    {
        using var image = new MemoryStream(Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=="));
        wb.Worksheet(sheet).AddPicture(image).MoveTo(wb.Worksheet(sheet).Cell("H2"));
    }

    private static async Task AssertDataSheetHasDrawing(Stream package)
    {
        package.Position = 0;
        using var document = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(package, false);
        var part = document.WorkbookPart!.WorksheetParts.Single(p => p.Uri.OriginalString == "/xl/worksheets/sheet1.xml");
        var drawing = part.Worksheet!.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.Drawing>();
        await Assert.That(drawing).IsNotNull();
        await Assert.That(part.TryGetPartById(drawing!.Id!.Value!, out _)).IsTrue();
    }

    [Test]
    public async Task A_formula_saved_without_its_value_gets_it_once_calculated()
    {
        using var wb = NewWorkbook();
        var data = wb.Worksheet("Data");
        _ = data.Cell("C2").Value;
        data.Cell("B2").Value = 2;
        wb.SaveAs(new MemoryStream());
        wb.SaveAs(new MemoryStream());

        using var last = new MemoryStream();
        wb.SaveAs(last, new SaveOptions { EvaluateFormulasBeforeSaving = true });

        using var reloaded = new XLWorkbook(last);
        await Assert.That(reloaded.Worksheet("Data").Cell("C2").CachedValue.GetNumber()).IsEqualTo(4);
    }

    [Test]
    public async Task A_row_height_changed_and_changed_back_around_a_save_that_read_nothing_back_is_written()
    {
        // A sheet that moves to another part has no markup to compare with, but still has the cells
        // the load recorded. Those must not be compared with the part this save writes.
        using var source = new MemoryStream();
        using (var created = NewWorkbook())
            created.SaveAs(source);

        using var wb = new XLWorkbook(source);
        var sheet = (XLWorksheet)wb.Worksheet("Data");
        sheet.TakePartWithoutSheetData();

        using var tall = new MemoryStream();
        using var restored = new MemoryStream();
        sheet.Row(3).Height = 60;
        wb.SaveAs(tall);
        sheet.Row(3).Height = 25;
        wb.SaveAs(restored);

        using var reloaded = new XLWorkbook(restored);
        await Assert.That(reloaded.Worksheet("Data").Row(3).Height).IsEqualTo(25);
    }

    /// <summary>
    /// Whatever changes between the saves, the last one writes what it writes when it is told to keep
    /// nothing.
    /// </summary>
    [Test]
    [MatrixDataSource]
    public async Task An_edit_between_saves_of_a_new_workbook_is_written(
        [MatrixMethod<KeepNewWorkbookPartTests>(nameof(EditNames))] string edit, [Matrix(1, 2)] int savesBefore)
    {
        using var keeping = NewWorkbook();
        using var rewriting = NewWorkbook();

        var kept = SaveEditSave(keeping, Edits[edit], savesBefore);
        var rewritten = SaveEditSave(rewriting, Edits[edit], savesBefore, rewrite: true);

        await Assert.That(SheetParts(kept)).IsEquivalentTo(SheetParts(rewritten));
    }

    public static IEnumerable<string> EditNames() => Edits.Keys;

    private static readonly Dictionary<string, Action<XLWorkbook>> Edits = new()
    {
        ["nothing"] = _ => { },
        ["number"] = wb => wb.Worksheet("Data").Cell("B2").Value = 99,
        ["new text"] = wb => wb.Worksheet("Data").Cell("A2").Value = "never seen",
        ["text removed"] = wb => wb.Worksheet("Data").Cell("A1").Clear(),
        ["text removed on the other sheet"] = wb => wb.Worksheet("Other").Cell("A1").Clear(),
        ["formula"] = wb => wb.Worksheet("Data").Cell("C2").FormulaA1 = "B2*3",
        ["precedent on the other sheet"] = wb => wb.Worksheet("Other").Cell("B1").Value = 1000,
        ["cell style"] = wb => wb.Worksheet("Data").Cell("B2").Style.Font.Bold = true,
        ["style on the other sheet"] = wb => wb.Worksheet("Other").Cell("B1").Style.Fill.BackgroundColor = XLColor.Red,
        ["row style"] = wb => wb.Worksheet("Data").Row(2).Style.Font.Italic = true,
        ["column style"] = wb => wb.Worksheet("Data").Column(2).Style.Font.Italic = true,
        ["sheet style"] = wb => wb.Worksheet("Data").Style.Font.FontSize = 20,
        ["row height"] = wb => wb.Worksheet("Data").Row(2).Height = 40,
        ["row hidden"] = wb => wb.Worksheet("Data").Row(3).Hide(),
        ["row outline"] = wb => wb.Worksheet("Data").Row(3).Group(),
        ["column width"] = wb => wb.Worksheet("Data").Column(1).Width = 33,
        ["row inserted"] = wb => wb.Worksheet("Data").Row(2).InsertRowsAbove(1),
        ["row deleted"] = wb => wb.Worksheet("Data").Row(2).Delete(),
        ["merge"] = wb => wb.Worksheet("Data").Range("D1:E2").Merge(),
        ["sheet renamed"] = wb => wb.Worksheet("Other").Name = "Renamed",
        ["sheet deleted"] = wb => wb.Worksheet("Other").Delete(),
        ["sheet added"] = wb => wb.AddWorksheet("Third").Cell("A1").Value = "third",
        ["sheet moved"] = wb => wb.Worksheet("Other").Position = 1,
        ["date system"] = wb => wb.Use1904DateSystem = true,
        ["comment"] = wb => wb.Worksheet("Data").Cell("B2").GetComment().AddText("note"),
        ["table"] = wb => wb.Worksheet("Other").Range("D1:E3").CreateTable(),
        ["hyperlink"] = wb => wb.Worksheet("Data").Cell("A1").SetHyperlink(new XLHyperlink("https://example.com")),
        ["conditional format"] = wb => wb.Worksheet("Data").Range("B1:B3").AddConditionalFormat()
            .WhenGreaterThan(1).Fill.SetBackgroundColor(XLColor.Red),
    };

    private static XLWorkbook NewWorkbook()
    {
        var wb = new XLWorkbook();
        var data = wb.AddWorksheet("Data");
        data.Cell("A1").Value = "Header";
        data.Cell("A2").Value = "Shared";
        data.Cell("A3").Value = new DateTime(2020, 1, 2);
        data.Cell("B2").Value = 2;
        data.Cell("B3").Value = 1.5;
        data.Cell("C2").FormulaA1 = "B2*2";
        data.Cell("C3").FormulaA1 = "Other!B1+1";
        data.Row(3).Height = 25;

        var other = wb.AddWorksheet("Other");
        other.Cell("A1").Value = "Only here";
        other.Cell("A2").Value = "Shared";
        other.Cell("B1").Value = 7;
        return wb;
    }

    private static MemoryStream SaveEditSave(XLWorkbook wb, Action<XLWorkbook> edit, int savesBefore = 2,
        bool rewrite = false)
    {
        for (var i = 0; i < savesBefore; i++)
            Save();

        edit(wb);
        return Save();

        MemoryStream Save()
        {
            var stream = new MemoryStream();
            wb.SaveAs(stream, new SaveOptions { RewriteUnchangedSheets = rewrite });
            return stream;
        }
    }

    /// <summary>
    /// The parts that hold what a cell shows: the sheets, and the texts, styles and calculation chain
    /// their cells index into.
    /// </summary>
    private static List<string> SheetParts(MemoryStream package)
    {
        using var zip = new ZipArchive(package, ZipArchiveMode.Read, leaveOpen: true);
        return zip.Entries
            .Where(e => e.FullName.StartsWith("xl/worksheets/sheet", StringComparison.Ordinal)
                        || e.FullName is "xl/sharedStrings.xml" or "xl/styles.xml" or "xl/calcChain.xml")
            .OrderBy(e => e.FullName, StringComparer.Ordinal)
            .Select(e =>
            {
                using var reader = new StreamReader(e.Open());
                return e.FullName + "\n" + reader.ReadToEnd();
            })
            .ToList();
    }
}
