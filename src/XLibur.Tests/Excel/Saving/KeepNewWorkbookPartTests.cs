using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.Saving;

/// <summary>
/// A workbook made in code has no loaded part to keep. Its first save keeps the markup around the
/// cells, so the second does not read the sheet back, and from the third save on a sheet that has not
/// changed is kept, as it is for a loaded workbook (#719).
/// </summary>
public class KeepNewWorkbookPartTests
{
    private const string Data = "xl/worksheets/sheet1.xml";
    private const string Other = "xl/worksheets/sheet2.xml";

    [Test]
    public async Task The_first_save_keeps_the_markup_but_not_the_cells()
    {
        using var wb = NewWorkbook();
        using var saved = new MemoryStream();
        wb.SaveAs(saved);

        var sheet = (XLWorksheet)wb.Worksheet("Data");
        await Assert.That(sheet.CellsChangedSinceLoad()).IsTrue();
        await Assert.That(sheet.TakePartWithoutSheetData()).IsNotNull();
    }

    [Test]
    public async Task A_third_save_writes_only_the_edited_sheet()
    {
        using var wb = NewWorkbook();
        var last = SaveEditSave(wb, w => w.Worksheet("Data").Cell("B2").Value = 99);

        await Assert.That(IsStored(last, Data)).IsFalse();
        await Assert.That(IsStored(last, Other)).IsTrue();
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

    /// <summary>
    /// Saves without compression, edits, and saves with it. A part the last save keeps stays
    /// uncompressed.
    /// </summary>
    private static MemoryStream SaveEditSave(XLWorkbook wb, Action<XLWorkbook> edit, int savesBefore = 2,
        bool rewrite = false)
    {
        for (var i = 0; i < savesBefore; i++)
            Save(CompressionLevel.NoCompression);

        edit(wb);
        return Save(CompressionLevel.Optimal);

        MemoryStream Save(CompressionLevel level)
        {
            var stream = new MemoryStream();
            wb.SaveAs(stream, new SaveOptions { CompressionLevel = level, RewriteUnchangedSheets = rewrite });
            return stream;
        }
    }

    private static bool IsStored(MemoryStream package, string part)
    {
        using var zip = new ZipArchive(package, ZipArchiveMode.Read, leaveOpen: true);
        var entry = zip.GetEntry(part)!;
        return entry.CompressedLength >= entry.Length;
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
