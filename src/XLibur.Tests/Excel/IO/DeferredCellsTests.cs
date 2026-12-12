using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using XLibur.Excel;
using XLibur.Excel.IO;
using LoadOptions = XLibur.Excel.LoadOptions;

namespace XLibur.Tests.Excel.IO;

/// <summary>
/// A load leaves the <c>&lt;sheetData&gt;</c> of a plain sheet in the file's bytes and reads it when
/// a cell or a row of the sheet is first read or written. The model that read builds, and the file
/// a save writes from it, are those of a load that read the cells at once.
/// </summary>
public class DeferredCellsTests
{
    // The suite is serial, and sets every switch before each test, so a switch set here reaches
    // no other test.
    [Before(HookType.Test)]
    public void DeferCells() => LoadBehaviour.DefersCells = true;

    [Test]
    public async Task Every_fixture_loads_to_the_same_model_and_saves_to_the_same_file_whenever_its_cells_are_read()
    {
        var differences = new StringBuilder();
        var deferred = 0;
        foreach (var fixture in TestHelper.ListResourceFiles(name =>
                     name.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase)
                     || name.EndsWith(".xlsm", StringComparison.OrdinalIgnoreCase)))
        {
            var package = TestHelper.OpenResource(fixture).ToArray();
            var found = Differences(package, out var pending);
            deferred += pending;
            if (found.Length > 0)
                differences.AppendLine(fixture).Append(found);
        }

        await Assert.That(differences.ToString()).IsEmpty();
        await Assert.That(deferred).IsGreaterThan(100).Because("the fixtures have to cover sheets whose cells wait");
    }

    [Test]
    public async Task A_plain_sheet_waits_and_reads_its_cells_when_one_is_read()
    {
        using var wb = Load(PlainWorkbook());
        var cells = Sheet(wb, "Data").Internals.CellsCollection;

        await Assert.That(cells.IsPending).IsTrue();
        await Assert.That(wb.Worksheet("Data").Cell("B3").GetValue<double>()).IsEqualTo(2.5);
        await Assert.That(cells.IsPending).IsFalse();
    }

    [Test]
    public async Task A_handle_on_a_cell_or_the_sheet_reads_no_cells()
    {
        using var wb = Load(PlainWorkbook());
        var ws = wb.Worksheet("Data");

        _ = ws.Cell("A1");
        _ = ws.Name;
        _ = ws.RowHeight;

        await Assert.That(Sheet(wb, "Data").Internals.CellsCollection.IsPending).IsTrue();
    }

    [Test]
    public async Task The_cells_are_read_from_bytes_the_workbook_keeps_not_from_the_stream_it_was_opened_on()
    {
        var source = new MemoryStream(PlainWorkbook());
        using var wb = new XLWorkbook(source);
        source.Dispose();

        await Assert.That(Sheet(wb, "Data").Internals.CellsCollection.IsPending).IsTrue();
        await Assert.That(wb.Worksheet("Data").Cell("A2").GetText()).IsEqualTo("two");
    }

    [Test]
    public async Task Sheets_the_load_has_to_read_do_not_wait()
    {
        using var source = new XLWorkbook();
        source.AddWorksheet("Plain").Cell("A1").Value = 1;
        source.AddWorksheet("Formula").Cell("A1").FormulaA1 = "1+1";
        source.AddWorksheet("Note").Cell("A1").CreateComment().AddText("a note");
        source.AddWorksheet("Table").Cell("A1").InsertTable(new[] { new { Name = "a" } });
        source.AddWorksheet("Empty");
        var package = Save(source);

        using var wb = Load(package);

        await Assert.That(Sheets(wb).Where(ws => ws.Internals.CellsCollection.IsPending).Select(ws => ws.Name))
            .IsEquivalentTo(new[] { "Plain" });
    }

    [Test]
    public async Task No_sheet_waits_in_a_workbook_with_a_rich_text()
    {
        using var source = new XLWorkbook();
        source.AddWorksheet("Plain").Cell("A1").Value = 1;
        var rich = source.AddWorksheet("Rich").Cell("A1").CreateRichText();
        rich.AddText("bold").SetBold();
        rich.AddText(" plain");
        var package = Save(source);

        using var wb = Load(package);

        await Assert.That(Sheets(wb).Exists(ws => ws.Internals.CellsCollection.IsPending)).IsFalse();
    }

    [Test]
    public async Task No_sheet_waits_when_the_load_recalculates_or_deferral_is_off()
    {
        var package = PlainWorkbook();

        using (var recalculated = new XLWorkbook(new MemoryStream(package), new LoadOptions { RecalculateAllFormulas = true }))
            await Assert.That(Sheet(recalculated, "Data").Internals.CellsCollection.IsPending).IsFalse();

        LoadBehaviour.DefersCells = false;
        using var eager = Load(package);
        await Assert.That(Sheet(eager, "Data").Internals.CellsCollection.IsPending).IsFalse();
    }

    [Test]
    public async Task A_save_that_keeps_the_loaded_package_leaves_the_cells_unread()
    {
        // A save keeps the package of a workbook nothing has read, which only a load that waits leaves.
        LoadBehaviour.DefersGraph = true;
        LoadBehaviour.KeepsUntouchedPackages = true;
        using var wb = Load(PlainWorkbook());

        wb.Properties.Title = "A new title";
        using var saved = new MemoryStream();
        wb.SaveAs(saved);

        await Assert.That(wb.UntouchedSaves).IsEqualTo(1);
        await Assert.That(wb.IsGraphLoaded).IsFalse();
        await Assert.That(Sheets(wb).TrueForAll(ws => ws.Internals.CellsCollection.IsPending)).IsTrue();

        await Assert.That(wb.Worksheet("Data").Cell("A2").GetText()).IsEqualTo("two");
        using var reloaded = new XLWorkbook(saved);
        await Assert.That(reloaded.Properties.Title).IsEqualTo("A new title");
        await Assert.That(reloaded.Worksheet("Data").Cell("B3").GetValue<double>()).IsEqualTo(2.5);
    }

    [Test]
    public async Task Cells_read_after_the_load_and_not_changed_are_kept_by_a_save_as_the_file_has_them()
    {
        using var wb = Load(PlainWorkbook());
        var ws = Sheet(wb, "Data");

        _ = wb.Worksheet("Data").Cell("A2").Value;

        await Assert.That(ws.CellsChangedSinceLoad()).IsFalse();
    }

    [Test]
    [MethodDataSource(nameof(EditsBeforeTheFirstRead))]
    public async Task An_edit_made_before_the_cells_are_read_gives_the_model_and_the_file_of_a_load_that_read_them(
        string name, Action<XLWorkbook> edit, bool changesTheCells)
    {
        var package = StyledWorkbook();

        var differences = Differences(package, out var pending, edit);

        await Assert.That(pending).IsEqualTo(2).Because(name);
        await Assert.That(differences).IsEmpty();

        using var wb = Load(package);
        edit(wb);
        await Assert.That(Sheets(wb).Exists(ws => ws.Name != "Other" && ws.CellsChangedSinceLoad()))
            .IsEqualTo(changesTheCells);
    }

    public static IEnumerable<Func<(string, Action<XLWorkbook>, bool)>> EditsBeforeTheFirstRead()
    {
        yield return () => ("nothing", _ => { }, false);
        yield return () => ("a column style, passed on", wb => wb.Worksheet("Data").Column(2).Style.Font.Italic = true, true);
        yield return () => ("a column style, not passed on",
            wb => ((XLColumn)wb.Worksheet("Data").Column(2)).InnerStyle = Italic20(), true);
        yield return () => ("a style for a column the file does not state",
            wb => wb.Worksheet("Data").Column(4).Style.Font.Italic = true, true);
        yield return () => ("the sheet style, passed on", wb => wb.Worksheet("Data").Style.Font.FontSize = 20, true);
        yield return () => ("the sheet style, not passed on", wb => ((XLWorksheet)wb.Worksheet("Data")).InnerStyle = Italic20(), true);
        yield return () => ("the default row height", wb => wb.Worksheet("Data").RowHeight += 25, false);
        yield return () => ("the date system", wb => wb.Use1904DateSystem = !wb.Use1904DateSystem, true);
        yield return () => ("the sheet's name", wb => wb.Worksheet("Data").Name = "Renamed", false);
        yield return () => ("another sheet's name", wb => wb.Worksheet("Other").Name = "Renamed", false);
        yield return () => ("another sheet deleted", wb => wb.Worksheet("Other").Delete(), false);
        yield return () => ("a cell value", wb => wb.Worksheet("Data").Cell("C7").Value = "added", true);
        yield return () => ("a row height", wb => wb.Worksheet("Data").Row(2).Height = 40, true);
        yield return () => ("a text another sheet's file has", wb => wb.Worksheet("Other").Cell("A9").Value = "the sheet's", false);
    }

    [Test]
    public async Task A_row_formatted_without_a_style_meets_the_columns_the_file_has_not_the_ones_styled_since()
    {
        using var source = new XLWorkbook();
        var ws = source.AddWorksheet("Data");
        ws.Column(2).Style.Font.Bold = true;
        ws.Cell("A1").Value = 1;
        ws.Cell("A3").Value = 3;
        var package = WithSheetXml(Save(source), xml =>
            xml.Replace("<x:row r=\"3\"", "<x:row r=\"3\" customFormat=\"1\"", StringComparison.Ordinal));

        var restyles = new Action<XLWorkbook>[]
        {
            _ => { },
            wb => ((XLColumn)wb.Worksheet("Data").Column(2)).InnerStyle = Italic20(),
            wb => ((XLWorksheet)wb.Worksheet("Data")).InnerStyle = Italic20(),
        };
        foreach (var restyle in restyles)
        {
            await Assert.That(Differences(package, out var pending, restyle)).IsEmpty();
            await Assert.That(pending).IsEqualTo(1);
        }

        using var loaded = Load(package);
        ((XLColumn)loaded.Worksheet("Data").Column(2)).InnerStyle = Italic20();
        var meeting = loaded.Worksheet("Data").Cell("B3").Style.Font;
        await Assert.That(meeting.Bold || meeting.Italic).IsFalse().Because("the row passed the sheet's style on to the cell where it met the bold column");
    }

    [Test]
    public async Task A_sheet_deleted_before_its_cells_are_read_is_dropped_without_reading_them()
    {
        var package = StyledWorkbook();

        using var wb = Load(package);
        var deleted = Sheet(wb, "Data");
        wb.Worksheet("Data").Delete();

        await Assert.That(deleted.Internals.CellsCollection.IsPending).IsFalse();
        await Assert.That(deleted.Internals.CellsCollection.IsEmpty).IsTrue();

        await Assert.That(Differences(package, out _, w => w.Worksheet("Data").Delete())).IsEmpty();
    }

    [Test]
    public async Task A_disposed_workbook_drops_the_cells_it_never_read()
    {
        var wb = Load(PlainWorkbook());
        var cells = Sheet(wb, "Data").Internals.CellsCollection;

        wb.Dispose();

        await Assert.That(cells.IsPending).IsFalse();
    }

    [Test]
    public async Task Two_threads_that_read_a_sheet_first_at_the_same_time_both_find_all_its_cells()
    {
        for (var round = 0; round < 20; round++)
        {
            using var wb = Load(LargeWorkbook());
            var ws = wb.Worksheet("Data");
            using var start = new Barrier(2);

            double Sum()
            {
                start.SignalAndWait();
                var cells = ((XLWorksheet)ws).Internals.CellsCollection;
                var sum = 0d;
                for (var row = 1; row <= LargeRows; row++)
                    sum += cells.ValueSlice.GetCellValue(new XLibur.Excel.Coordinates.Point(row, 1)).GetNumber();

                return sum;
            }

            var first = Task.Run(Sum);
            var second = Task.Run(Sum);
            var sums = await Task.WhenAll(first, second);

            await Assert.That(sums[0]).IsEqualTo(LargeRows * (LargeRows + 1) / 2d);
            await Assert.That(sums[1]).IsEqualTo(sums[0]);
        }
    }

    [Test]
    [Arguments("<x:c r=\"A2\" t=\"zz\"><x:v>1</x:v></x:c>", typeof(FormatException))]
    [Arguments("<x:c r=\"A2\"><x:v>1</x:c>", typeof(System.Xml.XmlException))]
    public async Task Cells_that_cannot_be_read_fail_the_first_read_and_every_read_after_it_with_the_same_exception(
        string badCell, Type exceptionType)
    {
        var package = WithSheetXml(PlainWorkbook(), xml => xml.Replace("</x:row>", badCell + "</x:row>", StringComparison.Ordinal));

        LoadBehaviour.DefersCells = false;
        var atLoad = Catch(() => _ = new XLWorkbook(new MemoryStream(package)).Worksheets.Count);
        await Assert.That(atLoad?.GetType()).IsEqualTo(exceptionType);

        LoadBehaviour.DefersCells = true;
        using var wb = new XLWorkbook(new MemoryStream(package));
        var ws = wb.Worksheet("Data");
        var cells = Sheet(wb, "Data").Internals.CellsCollection;

        var first = Catch(() => _ = ws.Cell("A1").Value);
        var second = Catch(() => _ = ws.LastRowUsed());
        var third = Catch(() => ws.Cell("C9").Value = 1);

        await Assert.That(first?.GetType()).IsEqualTo(exceptionType);
        await Assert.That(first?.Message).IsEqualTo(atLoad!.Message);
        await Assert.That(second).IsSameReferenceAs(first);
        await Assert.That(third).IsSameReferenceAs(first);
        await Assert.That(cells.IsPending).IsTrue();
        await Assert.That(cells.RawSlices.ValueSlice.IsEmpty).IsTrue().Because("a sheet read part way is not offered");
        await Assert.That(Catch(() => wb.SaveAs(new MemoryStream()))).IsSameReferenceAs(first);
        await Assert.That(Catch(wb.Dispose)).IsNull();
    }

    [Test]
    public async Task A_pooled_part_buffer_kept_by_a_waiting_sheet_is_not_reused_while_the_sheet_waits()
    {
        var packageA = MarkedWorkbook(1);
        var packageB = MarkedWorkbook(2);

        using var first = Load(packageA);
        using var second = Load(packageB);
        Load(MarkedWorkbook(3)).Dispose();
        Load(MarkedWorkbook(4)).Dispose();

        await Assert.That(Sheet(first, "Data").Internals.CellsCollection.IsPending).IsTrue();
        await Assert.That(Sheet(second, "Data").Internals.CellsCollection.IsPending).IsTrue();
        await Assert.That(first.Worksheet("Data").Cell("B3").GetValue<double>()).IsEqualTo(1.5);
        await Assert.That(second.Worksheet("Data").Cell("B3").GetValue<double>()).IsEqualTo(2.5);
        await Assert.That(first.Worksheet("Data").Cell("A2").GetText()).IsEqualTo("mark 1");
        await Assert.That(second.Worksheet("Data").Cell("A2").GetText()).IsEqualTo("mark 2");
    }

    [Test]
    public async Task The_same_bytes_loaded_twice_keep_separate_pending_sheets()
    {
        var package = MarkedWorkbook(7);

        using var first = Load(package);
        using var second = Load(package);
        Load(MarkedWorkbook(8)).Dispose();

        await Assert.That(second.Worksheet("Data").Cell("A2").GetText()).IsEqualTo("mark 7");
        await Assert.That(first.Worksheet("Data").Cell("A2").GetText()).IsEqualTo("mark 7");
        await Assert.That(first.Worksheet("Data").Cell("B3").GetValue<double>()).IsEqualTo(7.5);
        await Assert.That(second.Worksheet("Data").Cell("B3").GetValue<double>()).IsEqualTo(7.5);
    }

    [Test]
    public async Task A_workbook_disposed_unread_does_not_hand_its_buffer_to_a_pending_sheet_of_another()
    {
        var kept = Load(MarkedWorkbook(5));
        Load(MarkedWorkbook(6)).Dispose();
        kept.Dispose();
        Load(MarkedWorkbook(9)).Dispose();

        using var later = Load(MarkedWorkbook(10));
        Load(MarkedWorkbook(11)).Dispose();

        await Assert.That(later.Worksheet("Data").Cell("A2").GetText()).IsEqualTo("mark 10");
        await Assert.That(later.Worksheet("Data").Cell("B3").GetValue<double>()).IsEqualTo(10.5);
    }

    [Test]
    public async Task A_sheet_with_elements_after_its_cells_still_reads_its_own_bytes()
    {
        using var source = new XLWorkbook();
        var ws = source.AddWorksheet("Data");
        ws.Cell("A1").Value = "head";
        ws.Cell("B2").Value = 42;
        ws.Range("D1:E2").Merge();
        ws.Cell("G1").Value = "link";
        ws.Cell("G1").SetHyperlink(new XLHyperlink("https://example.com/"));
        ws.Range("A1:B2").SetAutoFilter();
        ws.Range("B2:B9").AddConditionalFormat().WhenGreaterThan(1).Fill.SetBackgroundColor(XLColor.Red);
        ws.Range("B2:B9").CreateDataValidation().WholeNumber.Between(0, 100);
        ws.Row(5).Height = 30;
        var package = Save(source);

        using var wb = Load(package);
        Load(MarkedWorkbook(3)).Dispose();
        await Assert.That(Sheet(wb, "Data").Internals.CellsCollection.IsPending).IsTrue().Because("the elements after the cells read none of them");

        await Assert.That(wb.Worksheet("Data").Cell("A1").GetText()).IsEqualTo("head");
        await Assert.That(wb.Worksheet("Data").Cell("B2").GetValue<double>()).IsEqualTo(42);
        await Assert.That(wb.Worksheet("Data").Cell("G1").GetText()).IsEqualTo("link");
    }

    [Test]
    public async Task A_part_over_the_large_object_size_is_still_deferred_and_reads_correctly()
    {
        var package = LargeWorkbook();
        await Assert.That(SheetPartLength(package)).IsGreaterThan(85_000);

        using var wb = Load(package);
        Load(LargeWorkbook()).Dispose();

        await Assert.That(Sheet(wb, "Data").Internals.CellsCollection.IsPending).IsTrue();
        await Assert.That(wb.Worksheet("Data").Cell(LargeRows, 1).GetValue<double>()).IsEqualTo(LargeRows);
        await Assert.That(wb.Worksheet("Data").Cell(1, 1).GetValue<double>()).IsEqualTo(1);
    }

    [Test]
    public async Task A_pooled_part_stays_readable_until_its_last_holder_lets_go()
    {
        var array = System.Buffers.ArrayPool<byte>.Shared.Rent(1000);
        "<a/>"u8.CopyTo(array);
        var owner = new PooledPartBytes(array, 4);
        var lease = owner.Share(4);

        owner.Release();
        using (var stream = lease.OpenRead())
            await Assert.That(new StreamReader(stream).ReadToEnd()).IsEqualTo("<a/>");

        lease.Release();
        await Assert.That(owner.Capacity).IsEqualTo(0);
        await Assert.That(() => owner.Share(4)).Throws<ObjectDisposedException>();
    }

    [Test]
    public async Task A_drop_on_the_reading_thread_releases_the_bytes_once_after_the_read()
    {
        using var wb = Load(PlainWorkbook());
        var cells = Sheet(wb, "Data").Internals.CellsCollection;
        var pending = (PendingSheetData)typeof(XLCellsCollection)
            .GetField("_pending", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(cells)!;
        var partField = typeof(PendingSheetData).GetField("_part", BindingFlags.Instance | BindingFlags.NonPublic)!;
        var part = new DroppingPart((IKeptPart)partField.GetValue(pending)!, pending);
        partField.SetValue(pending, part);

        await Assert.That(wb.Worksheet("Data").Cell("B3").GetValue<double>()).IsEqualTo(2.5);

        await Assert.That(part.Releases).IsEqualTo(1);
        await Assert.That(part.ReleasedDuringRead).IsFalse();
    }

    private sealed class DroppingPart(IKeptPart inner, PendingSheetData pending) : IKeptPart
    {
        internal int Releases { get; private set; }
        internal bool ReleasedDuringRead { get; private set; }
        private bool _reading;

        public int HeldBytes => inner.HeldBytes;

        public Stream OpenRead()
        {
            _reading = true;
            return new DroppingStream(inner.OpenRead(), pending, () => _reading = false);
        }

        public void Release()
        {
            Releases++;
            ReleasedDuringRead |= _reading;
            inner.Release();
        }
    }

    private sealed class DroppingStream(Stream inner, PendingSheetData pending, Action closed) : Stream
    {
        private bool _dropped;

        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();

        public override long Position
        {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }

        public override int Read(byte[] buffer, int offset, int count)
        {
            DropOnce();
            return inner.Read(buffer, offset, count);
        }

        public override int Read(Span<byte> buffer)
        {
            DropOnce();
            return inner.Read(buffer);
        }

        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                inner.Dispose();
                closed();
            }

            base.Dispose(disposing);
        }

        private void DropOnce()
        {
            if (_dropped)
                return;

            _dropped = true;
            pending.Drop();
        }
    }

    private const int LargeRows = 4000;

    private static byte[] MarkedWorkbook(int mark)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Data");
        ws.Cell("A1").Value = "one";
        ws.Cell("A2").Value = $"mark {mark}";
        ws.Cell("B3").Value = mark + 0.5;
        return Save(wb);
    }

    private static long SheetPartLength(byte[] package)
    {
        using var zip = new ZipArchive(new MemoryStream(package));
        return zip.Entries.Single(entry => entry.FullName == "xl/worksheets/sheet1.xml").Length;
    }

    private static Exception? Catch(Action action)
    {
        try
        {
            action();
            return null;
        }
        catch (Exception e)
        {
            return e;
        }
    }

    private static XLWorkbook Load(byte[] package) => new(new MemoryStream(package));

    private static XLWorksheet Sheet(XLWorkbook wb, string name) => Sheets(wb).Single(ws => ws.Name == name);

    private static List<XLWorksheet> Sheets(XLWorkbook wb)
    {
        var sheets = new List<XLWorksheet>();
        foreach (var ws in wb.WorksheetsInternal)
            sheets.Add(ws);

        return sheets;
    }

    private static byte[] Save(XLWorkbook wb)
    {
        using var stream = new MemoryStream();
        wb.SaveAs(stream);
        return stream.ToArray();
    }

    private static byte[] PlainWorkbook()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Data");
        ws.Cell("A1").Value = "one";
        ws.Cell("A2").Value = "two";
        ws.Cell("B3").Value = 2.5;
        ws.Cell("B4").Value = new DateTime(2020, 2, 3);
        return Save(wb);
    }

    private static byte[] LargeWorkbook()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Data");
        for (var row = 1; row <= LargeRows; row++)
        {
            ws.Cell(row, 1).Value = row;
            ws.Cell(row, 2).Value = "text " + row % 50;
        }

        return Save(wb);
    }

    /// <summary>
    /// Two sheets that wait. On "Data", column B is bold and row 4 is filled; B1 and A4 have the
    /// style they inherit, B2 and C1 one of their own; row 6 is hidden and row 8 is in an outline
    /// group; B5 is a date; B1:C1 of row 10 are merged and A11 has a hyperlink. Both sheets hold the
    /// text "the sheet's".
    /// </summary>
    private static byte[] StyledWorkbook()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Data");
        ws.Column(2).Style.Font.Bold = true;
        ws.Cell("A1").Value = "the sheet's";
        ws.Cell("D1").Value = "the sheet's";
        ws.Cell("B1").Value = "the column's";
        ws.Cell("B2").Value = "own";
        ws.Cell("B2").Style.Font.Bold = false;
        ws.Cell("B2").Style.Font.Underline = XLFontUnderlineValues.Single;
        ws.Cell("C1").Value = "own";
        ws.Cell("C1").Style.Font.Strikethrough = true;
        ws.Row(4).Style.Fill.BackgroundColor = XLColor.Yellow;
        ws.Cell("A4").Value = "the row's";
        ws.Cell("B5").Value = new DateTime(2021, 3, 4, 5, 6, 7);
        ws.Row(6).Hide();
        ws.Row(8).Group();
        ws.Cell("A8").Value = 8;
        ws.Range("B10:C10").Merge().Value = true;
        ws.Cell("A11").SetHyperlink(new XLHyperlink("http://example.com/"));
        ws.Cell("A11").Value = XLError.NoValueAvailable;

        var other = wb.AddWorksheet("Other");
        other.Cell("A1").Value = "the sheet's";
        other.Cell("A2").Value = "only here";
        other.Cell("B2").Value = 3;
        return Save(wb);
    }

    private static IXLStyle Italic20()
    {
        var style = new XLWorkbook().AddWorksheet("Palette").Cell("A1").Style;
        style.Font.Italic = true;
        style.Font.FontSize = 20;
        return style;
    }

    /// <summary>The package with the XML of its first worksheet replaced.</summary>
    private static byte[] WithSheetXml(byte[] package, Func<string, string> change)
    {
        using var stream = new MemoryStream();
        stream.Write(package);
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true))
        {
            var entry = zip.Entries.Single(e => e.FullName.StartsWith("xl/worksheets/", StringComparison.Ordinal));
            string xml;
            using (var reader = new StreamReader(entry.Open()))
                xml = reader.ReadToEnd();

            var name = entry.FullName;
            entry.Delete();
            using var writer = new StreamWriter(zip.CreateEntry(name).Open());
            writer.Write(change(xml));
        }

        return stream.ToArray();
    }

    /// <summary>
    /// How a load that reads a sheet's cells on first use differs from one that reads them at load,
    /// in what a caller sees of <paramref name="package"/> after <paramref name="edit"/>: the model,
    /// and the file a save writes when nothing read the model first. Empty when nothing differs.
    /// </summary>
    /// <remarks>
    /// A save does not write every part the same way twice: a relationship id can be new each
    /// time. So the package is saved twice from cells read at load, and a part is compared only
    /// when those two saves agree on it.
    /// </remarks>
    private static string Differences(byte[] package, out int pending, Action<XLWorkbook>? edit = null)
    {
        var differences = new StringBuilder();
        var atLoad = Model(package, defer: false, out _, edit);
        var onFirstRead = Model(package, defer: true, out pending, edit);
        if (atLoad != onFirstRead)
            differences.AppendLine($"  model{Environment.NewLine}{FirstDifference(atLoad, onFirstRead)}");

        var saved = SavedParts(package, defer: false, edit);
        var savedAgain = SavedParts(package, defer: false, edit);
        var savedOnFirstRead = SavedParts(package, defer: true, edit);
        foreach (var part in saved.Keys.Union(savedOnFirstRead.Keys).Order(StringComparer.Ordinal))
        {
            var expected = saved.GetValueOrDefault(part, "<no such part>");
            var actual = savedOnFirstRead.GetValueOrDefault(part, "<no such part>");
            if (expected == savedAgain.GetValueOrDefault(part) && expected != actual)
                differences.AppendLine($"  saved {part}{Environment.NewLine}{FirstDifference(expected, actual)}");
        }

        return differences.ToString();
    }

    /// <summary>The model after <paramref name="edit"/>, or the exception the load or the read threw.</summary>
    private static string Model(byte[] package, bool defer, out int pending, Action<XLWorkbook>? edit)
    {
        pending = 0;
        LoadBehaviour.DefersCells = defer;
        try
        {
            using var wb = Load(package);
            pending = Sheets(wb).Count(ws => ws.Internals.CellsCollection.IsPending);
            edit?.Invoke(wb);
            return Describe(wb);
        }
        catch (Exception e)
        {
            return $"{e.GetType().FullName}: {e.Message}";
        }
    }

    /// <summary>
    /// Every part of the package a save writes after <paramref name="edit"/>, but the core
    /// properties, which state the time of the save. An exception in place of the parts when the
    /// load or the save throws.
    /// </summary>
    private static Dictionary<string, string> SavedParts(byte[] package, bool defer, Action<XLWorkbook>? edit)
    {
        LoadBehaviour.DefersCells = defer;
        try
        {
            using var wb = Load(package);
            edit?.Invoke(wb);
            return PartsOf(Save(wb));
        }
        catch (Exception e)
        {
            return new Dictionary<string, string> { ["<exception>"] = $"{e.GetType().FullName}: {e.Message}" };
        }
    }

    /// <summary>
    /// Every part of a saved package but the core properties, which state the time of the save: the
    /// text of an XML part, and a hash of any other.
    /// </summary>
    internal static Dictionary<string, string> PartsOf(byte[] saved)
    {
        var parts = new Dictionary<string, string>();
        using var zip = new ZipArchive(new MemoryStream(saved), ZipArchiveMode.Read);
        foreach (var entry in zip.Entries)
        {
            if (entry.FullName == "docProps/core.xml" || entry.FullName.EndsWith(".psmdcp", StringComparison.Ordinal))
                continue;

            using var content = new MemoryStream();
            using (var stream = entry.Open())
                stream.CopyTo(content);

            parts[entry.FullName] = entry.FullName.EndsWith(".xml", StringComparison.Ordinal)
                                    || entry.FullName.EndsWith(".rels", StringComparison.Ordinal)
                ? Encoding.UTF8.GetString(content.ToArray())
                : Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(content.ToArray()));
        }

        return parts;
    }

    private static readonly Dictionary<XLStyleKey, int> StyleNumbers = new();

    /// <summary>A name for the style, the same for an equal style of any workbook.</summary>
    private static string StyleOf(XLStyleValue style)
    {
        if (!StyleNumbers.TryGetValue(style.Key, out var number))
            StyleNumbers.Add(style.Key, number = StyleNumbers.Count);

        return "s" + number;
    }

    internal static string Describe(XLWorkbook wb)
    {
        var description = new StringBuilder();
        foreach (var ws in Sheets(wb).OrderBy(s => s.Position))
        {
            var cells = ws.Internals.CellsCollection;
            description.AppendLine(Invariant(
                $"# {ws.Name} style={StyleOf(ws.StyleValue)} rowHeight={ws.RowHeight} rowOutline={ws.GetMaxRowOutline()} columnOutline={ws.GetMaxColumnOutline()} used={ws.RangeUsed(XLCellsUsedOptions.All)?.RangeAddress} contents={ws.RangeUsed()?.RangeAddress} empty={cells.IsEmpty}"));

            var columns = new List<(int Number, XLColumn Column)>();
            foreach (var (number, column) in ws.Internals.ColumnsCollection)
                columns.Add((number, column));

            foreach (var (number, column) in columns.OrderBy(c => c.Number))
                description.AppendLine(Invariant($"column {number} style={StyleOf(column.StyleValue)} width={column.Width} hidden={column.IsHidden} outline={column.OutlineLevel}"));

            var rows = new List<(int Number, XLibur.Excel.Rows.XLRow Row)>();
            foreach (var (number, row) in ws.Internals.RowsCollection)
                rows.Add((number, row));

            foreach (var (number, row) in rows.OrderBy(r => r.Number))
            {
                description.AppendLine(Invariant(
                    $"row {number} style={StyleOf(row.StyleValue)} height={row.Height} changed={row.HeightChanged} auto={row.HeightIsAuto} hidden={row.IsHidden} collapsed={row.Collapsed} outline={row.OutlineLevel} phonetic={row.ShowPhonetic} dyDescent={row.DyDescent} formatted={row.IsFormatted}"));
            }

            foreach (var cell in cells.GetCells())
            {
                // As the cell holds it. Asking the cell would calculate a formula, and RAND differs each time.
                var value = cells.ValueSlice.GetCellValue(cell.SheetPoint);
                var text = value.Type switch
                {
                    XLDataType.Number => value.GetNumber().ToString("R", CultureInfo.InvariantCulture),
                    XLDataType.DateTime or XLDataType.TimeSpan => value.GetUnifiedNumber().ToString("R", CultureInfo.InvariantCulture),
                    _ => value.ToString(CultureInfo.InvariantCulture),
                };
                description.AppendLine(Invariant(
                    $"{cell.Address} {value.Type} [{text}] formula=[{cell.FormulaA1}] style={StyleOf(cell.StyleValue)} own={cells.StyleSlice.IsUsed(cell.SheetPoint)} rich={cell.HasRichText} shared={cell.ShareString} phonetic={cell.ShowPhonetic} note={cell.HasComment} link={(cell.HasHyperlink ? cell.GetHyperlink().ExternalAddress?.ToString() ?? cell.GetHyperlink().InternalAddress : null)}"));
            }

            foreach (var merged in ws.MergedRanges.Select(r => r.RangeAddress.ToString()).Order(StringComparer.Ordinal))
                description.AppendLine($"merged {merged}");
        }

        return description.ToString();
    }

    private static string Invariant(FormattableString text) => text.ToString(CultureInfo.InvariantCulture);

    internal static string FirstDifference(string expected, string actual)
    {
        var expectedLines = expected.Split('\n');
        var actualLines = actual.Split('\n');
        for (var i = 0; i < Math.Max(expectedLines.Length, actualLines.Length); i++)
        {
            var e = i < expectedLines.Length ? expectedLines[i] : "<end>";
            var a = i < actualLines.Length ? actualLines[i] : "<end>";
            if (e != a)
                return $"  line {i + 1}{Environment.NewLine}  cells read at load: {Shorten(e)}{Environment.NewLine}  read on first use:   {Shorten(a)}";
        }

        return "  no line differs";
    }

    private static string Shorten(string line) => line.Length <= 400 ? line.TrimEnd() : line[..400] + "...";
}
