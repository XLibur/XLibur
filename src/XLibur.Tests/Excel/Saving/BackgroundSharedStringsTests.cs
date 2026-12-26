using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Threading;
using System.Threading.Tasks;
using System.Xml.Linq;
using XLibur.Excel;
using XLibur.Excel.IO;
using SaveOptions = XLibur.Excel.SaveOptions;

namespace XLibur.Tests.Excel.Saving;

public class BackgroundSharedStringsTests
{
    private const int Rows = SharedStringTableWriter.FewestTextsInBackground + 500;

    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task A_new_workbook_with_many_texts_writes_them_all_in_order(bool evaluateFormulas)
    {
        using var wb = new XLWorkbook();
        var ws = Fill(wb);
        for (var row = 1; row <= Rows; row++)
            ws.Cell(row, 2).FormulaA1 = $"A{row}&\" made by the save\"";

        using var saved = new MemoryStream();
        wb.SaveAs(saved, new SaveOptions { EvaluateFormulasBeforeSaving = evaluateFormulas });

        await Assert.That(SharedStrings(saved).SequenceEqual(Enumerable.Range(1, Rows).Select(TextOf))).IsTrue();
        using var loaded = new XLWorkbook(saved);
        await Assert.That(loaded.Worksheet(1).Cell(Rows, 1).GetString()).IsEqualTo(TextOf(Rows));
    }

    [Test]
    public async Task Formatted_text_among_many_texts_is_written_too()
    {
        using var wb = new XLWorkbook();
        Fill(wb).Cell("C1").CreateRichText().AddText("bold").SetBold();

        using var saved = new MemoryStream();
        wb.SaveAs(saved);

        await Assert.That(SharedStrings(saved).Length).IsEqualTo(Rows + 1);
        using var loaded = new XLWorkbook(saved);
        await Assert.That(loaded.Worksheet(1).Cell("C1").GetRichText().First().Bold).IsTrue();
    }

    [Test]
    public async Task A_save_whose_sheet_cannot_be_written_throws_and_the_next_one_works()
    {
        using var wb = new XLWorkbook();
        var ws = Fill(wb);
        var validation = ws.Cell("D1").CreateDataValidation();
        validation.WholeNumber.Between(1, 2);
        validation.ErrorStyle = (XLErrorStyle)99;

        await Assert.That(() => wb.SaveAs(new MemoryStream())).Throws<ArgumentException>();

        validation.ErrorStyle = XLErrorStyle.Stop;
        using var saved = new MemoryStream();
        wb.SaveAs(saved);
        await Assert.That(SharedStrings(saved).Length).IsEqualTo(Rows);
    }

    [Test]
    public async Task Work_beside_the_background_that_throws_still_finishes_the_background()
    {
        var done = false;
        var background = BackgroundWork.Start(() => done = true, static _ => { });

        await Assert.That(() => BackgroundWork.FinishAfter(background, () => throw new InvalidDataException("sheet")))
            .Throws<InvalidDataException>().WithMessage("sheet");

        await Assert.That(done).IsTrue();
    }

    [Test]
    public async Task Finish_does_the_work_when_no_other_thread_started_it()
    {
        var thread = 0;
        BackgroundWork? queued = null;
        var work = BackgroundWork.Start(() => thread = Environment.CurrentManagedThreadId, w => queued = w);

        work.Finish();
        var caller = Environment.CurrentManagedThreadId;
        var ranOn = thread;
        thread = 0;
        queued!.RunOnce();

        await Assert.That(ranOn).IsEqualTo(caller);
        await Assert.That(thread).IsEqualTo(0);
    }

    [Test]
    public async Task Finished_work_still_queued_keeps_nothing_in_memory()
    {
        BackgroundWork? queued = null;
        var held = StartAndFinish(w => queued = w);

        GC.Collect();
        GC.WaitForPendingFinalizers();
        GC.Collect();

        await Assert.That(held.IsAlive).IsFalse();
        GC.KeepAlive(queued);
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private static WeakReference StartAndFinish(Action<BackgroundWork> offer)
    {
        var texts = new object();
        BackgroundWork.Start(() => GC.KeepAlive(texts), offer).Finish();
        return new WeakReference(texts);
    }

    [Test]
    public async Task Finish_throws_what_the_work_threw()
    {
        var work = BackgroundWork.Start(() => throw new InvalidDataException("from the work"));

        await Assert.That(work.Finish).Throws<InvalidDataException>().WithMessage("from the work");
    }

    [Test]
    public async Task Finish_returns_only_once_the_work_is_done_and_it_runs_once()
    {
        var runs = 0;
        using var started = new ManualResetEventSlim();
        var work = BackgroundWork.Start(() =>
        {
            started.Set();
            Thread.Sleep(50);
            Interlocked.Increment(ref runs);
        });
        started.Wait();

        work.Finish();
        work.Finish();

        await Assert.That(runs).IsEqualTo(1);
    }

    private static string TextOf(int row) => $"Text {row} <&> \u4E2D";

    private static IXLWorksheet Fill(XLWorkbook wb)
    {
        var ws = wb.AddWorksheet();
        for (var row = 1; row <= Rows; row++)
            ws.Cell(row, 1).Value = TextOf(row);

        return ws;
    }

    private static string[] SharedStrings(MemoryStream saved)
    {
        using var zip = new ZipArchive(saved, ZipArchiveMode.Read, leaveOpen: true);
        using var part = zip.GetEntry("xl/sharedStrings.xml")!.Open();
        return XDocument.Load(part).Root!.Elements().Select(item => item.Value).ToArray();
    }
}
