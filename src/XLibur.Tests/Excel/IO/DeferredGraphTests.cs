using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using XLibur.Excel;
using XLibur.Tests.Utils;
using LoadOptions = XLibur.Excel.LoadOptions;
using SaveOptions = XLibur.Excel.SaveOptions;

namespace XLibur.Tests.Excel.IO;

/// <summary>
/// A load reads the document properties and leaves the rest of the workbook in a copy of the
/// package, to be read when something first asks for it. The model that read builds, and the file a
/// save writes from it, are those of a load that read the workbook in the constructor. A workbook
/// nothing asked for is saved as the package it was loaded from.
/// </summary>
public class DeferredGraphTests
{
    private const string StrictWorkbook = @"TryToLoad\LO\xlsx\universal-content-strict.xlsx";

    private const string EncryptedWorkbook = @"Encrypted\Encrypted_XL365.xlsx";

    private bool _suiteDefersGraphLoad;
    private long _maxDeferredPackageBytes;

    // The suite is serial, so a switch set here cannot reach a test running beside these.
    [Before(HookType.Test)]
    public void DeferTheGraph()
    {
        _suiteDefersGraphLoad = XLWorkbook.DefersGraphLoad;
        _maxDeferredPackageBytes = XLWorkbook.MaxDeferredPackageBytes;
        XLWorkbook.DefersGraphLoad = true;
    }

    [After(HookType.Test)]
    public void RestoreSwitches()
    {
        XLWorkbook.DefersGraphLoad = _suiteDefersGraphLoad;
        XLWorkbook.MaxDeferredPackageBytes = _maxDeferredPackageBytes;
        XLWorkbook.KeepsUntouchedPackages = false;
    }

    [Test]
    public async Task Every_fixture_loads_to_the_same_model_and_saves_to_the_same_file_whenever_the_workbook_is_read()
    {
        var differences = new StringBuilder();
        var deferred = 0;
        foreach (var fixture in Fixtures())
        {
            var package = TestHelper.OpenResource(fixture).ToArray();
            var found = Differences(package, out var wasDeferred);
            if (wasDeferred)
                deferred++;

            if (found.Length > 0)
                differences.AppendLine(fixture).Append(found);
        }

        await Assert.That(differences.ToString()).IsEmpty();
        await Assert.That(deferred).IsGreaterThan(100).Because("the fixtures have to cover workbooks that wait");
    }

    /// <summary>
    /// The load decides without the SDK what the SDK decides at a save: whether the package is
    /// Strict, which a save converts, and which document type it is, which a save may change.
    /// </summary>
    [Test]
    public async Task A_workbook_that_waits_is_not_strict_and_has_the_document_type_the_sdk_reads()
    {
        XLWorkbook.KeepsUntouchedPackages = true;
        var wrong = new List<string>();
        foreach (var fixture in Fixtures())
        {
            var package = TestHelper.OpenResource(fixture).ToArray();
            using var wb = TryLoad(package);
            if (wb is null || wb.IsGraphLoaded)
                continue;

            using var document = SpreadsheetDocument.Open(new MemoryStream(package), false);
            var extension = document.DocumentType switch
            {
                SpreadsheetDocumentType.Workbook => "xlsx",
                SpreadsheetDocumentType.Template => "xltx",
                SpreadsheetDocumentType.MacroEnabledWorkbook => "xlsm",
                SpreadsheetDocumentType.MacroEnabledTemplate => "xltm",
                _ => null,
            };
            if (document.StrictRelationshipFound)
                wrong.Add($"{fixture}: Strict");

            if (extension is null)
                continue;

            using var file = new TemporaryFile(Path.ChangeExtension(Path.Combine(Path.GetTempPath(), Path.GetRandomFileName()), extension));
            wb.SaveAs(file.Path);
            if (wb.UntouchedSaves != 1)
                wrong.Add($"{fixture}: not {document.DocumentType}");
        }

        await Assert.That(wrong).IsEmpty();
    }

    [Test]
    public async Task A_load_reads_the_properties_and_leaves_the_workbook_until_something_asks_for_it()
    {
        using var wb = Load(PlainWorkbook());

        await Assert.That(wb.Properties.Title).IsEqualTo("The title");
        await Assert.That(wb.Properties.Company).IsEqualTo("The company");
        await Assert.That(wb.Properties.Manager).IsEqualTo("The manager");
        await Assert.That(wb.Properties.Created.ToUniversalTime()).IsEqualTo(new DateTime(2020, 1, 2, 3, 4, 5, DateTimeKind.Utc));
        await Assert.That(wb.IsGraphLoaded).IsFalse();

        await Assert.That(wb.Worksheets.Count).IsEqualTo(1);
        await Assert.That(wb.IsGraphLoaded).IsTrue();
        await Assert.That(wb.Worksheet("Data").Cell("B3").GetValue<double>()).IsEqualTo(2.5);
    }

    [Test]
    public async Task Properties_set_before_the_workbook_is_read_are_not_read_over()
    {
        using var wb = Load(PlainWorkbook());

        wb.Properties.Title = "A new title";
        wb.Properties.Company = "A new company";
        _ = wb.Worksheets.Count;

        await Assert.That(wb.Properties.Title).IsEqualTo("A new title");
        await Assert.That(wb.Properties.Company).IsEqualTo("A new company");

        using var saved = new MemoryStream();
        wb.SaveAs(saved);
        using var reloaded = new XLWorkbook(saved);
        await Assert.That(reloaded.Properties.Title).IsEqualTo("A new title");
        await Assert.That(reloaded.Properties.Company).IsEqualTo("A new company");
    }

    [Test]
    public async Task A_change_of_properties_saves_a_thousand_rows_without_reading_the_workbook()
    {
        XLWorkbook.KeepsUntouchedPackages = true;
        using var wb = Load(ThousandRows());

        wb.Properties.Title = "A new title";
        wb.Properties.Category = "A new category";
        using var saved = new MemoryStream();
        wb.SaveAs(saved);

        await Assert.That(wb.IsGraphLoaded).IsFalse();
        await Assert.That(wb.UntouchedSaves).IsEqualTo(1);

        using var reloaded = new XLWorkbook(saved);
        await Assert.That(reloaded.Properties.Title).IsEqualTo("A new title");
        await Assert.That(reloaded.Properties.Category).IsEqualTo("A new category");
        await Assert.That(reloaded.Worksheet("Data").Cell(1000, 8).GetValue<double>()).IsEqualTo(1000 * 8);
    }

    [Test]
    public async Task A_workbook_nothing_read_is_saved_after_the_caller_closed_the_stream_it_was_loaded_from()
    {
        XLWorkbook.KeepsUntouchedPackages = true;
        var source = new MemoryStream(PlainWorkbook());
        using var wb = new XLWorkbook(source);
        source.Dispose();

        wb.Properties.Title = "A new title";
        using var saved = new MemoryStream();
        wb.SaveAs(saved);

        await Assert.That(wb.IsGraphLoaded).IsFalse();
        using var reloaded = new XLWorkbook(saved);
        await Assert.That(reloaded.Properties.Title).IsEqualTo("A new title");
        await Assert.That(reloaded.Worksheet("Data").Cell("A2").GetText()).IsEqualTo("two");
    }

    /// <summary>
    /// The workbook is read from the copy, so the read does not need the caller's stream. A save of
    /// the model still copies the package from that stream, as it does after a load in the constructor.
    /// </summary>
    [Test]
    public async Task The_workbook_is_read_after_the_caller_closed_its_stream_and_a_save_of_the_model_needs_the_stream_as_before()
    {
        var package = PlainWorkbook();

        var source = new MemoryStream(package);
        using var wb = new XLWorkbook(source);
        source.Dispose();

        await Assert.That(wb.Worksheet("Data").Cell("A2").GetText()).IsEqualTo("two");
        var saveOfTheModel = Catch(() => wb.SaveAs(new MemoryStream()));

        XLWorkbook.DefersGraphLoad = false;
        var eagerSource = new MemoryStream(package);
        using var eager = new XLWorkbook(eagerSource);
        eagerSource.Dispose();
        var saveAfterAnEagerLoad = Catch(() => eager.SaveAs(new MemoryStream()));

        await Assert.That(saveOfTheModel).IsTypeOf<ObjectDisposedException>();
        await Assert.That(saveAfterAnEagerLoad).IsTypeOf<ObjectDisposedException>();
    }

    [Test]
    public async Task A_workbook_loaded_from_a_file_is_read_from_the_copy_after_the_file_is_gone()
    {
        string path;
        XLWorkbook wb;
        using (var file = new TemporaryFile(Path.ChangeExtension(Path.Combine(Path.GetTempPath(), Path.GetRandomFileName()), "xlsx")))
        {
            path = file.Path;
            File.WriteAllBytes(path, PlainWorkbook());
            wb = new XLWorkbook(path);
        }

        using (wb)
        {
            await Assert.That(File.Exists(path)).IsFalse();
            await Assert.That(wb.IsGraphLoaded).IsFalse();
            await Assert.That(wb.Worksheet("Data").Cell("A2").GetText()).IsEqualTo("two");
        }
    }

    [Test]
    public async Task An_edit_made_after_a_save_that_kept_the_package_is_in_the_next_save()
    {
        XLWorkbook.KeepsUntouchedPackages = true;
        using var wb = Load(PlainWorkbook());

        wb.Properties.Title = "First";
        using var first = new MemoryStream();
        wb.SaveAs(first);
        await Assert.That(wb.UntouchedSaves).IsEqualTo(1);
        await Assert.That(wb.IsGraphLoaded).IsFalse();

        wb.Worksheet("Data").Cell("C5").Value = "Edited after the save";
        wb.Properties.Subject = "Second";
        using var second = new MemoryStream();
        wb.SaveAs(second);

        await Assert.That(wb.UntouchedSaves).IsEqualTo(1);
        using var reloaded = new XLWorkbook(second);
        await Assert.That(reloaded.Worksheet("Data").Cell("C5").GetText()).IsEqualTo("Edited after the save");
        await Assert.That(reloaded.Worksheet("Data").Cell("A2").GetText()).IsEqualTo("two");
        await Assert.That(reloaded.Properties.Title).IsEqualTo("First");
        await Assert.That(reloaded.Properties.Subject).IsEqualTo("Second");
    }

    [Test]
    public async Task A_save_in_place_that_keeps_the_package_writes_over_what_the_stream_holds()
    {
        XLWorkbook.KeepsUntouchedPackages = true;
        var package = PlainWorkbook();
        using var origin = new MemoryStream();
        origin.Write(package);
        using var wb = new XLWorkbook(origin);

        wb.Properties.Title = "In place";
        wb.Save();
        wb.Properties.Title = "In place again";
        wb.SaveAs(origin);

        await Assert.That(wb.UntouchedSaves).IsEqualTo(2);
        await Assert.That(wb.IsGraphLoaded).IsFalse();
        using var reloaded = new XLWorkbook(new MemoryStream(origin.ToArray()));
        await Assert.That(reloaded.Properties.Title).IsEqualTo("In place again");
        await Assert.That(reloaded.Worksheet("Data").Cell("A2").GetText()).IsEqualTo("two");
    }

    [Test]
    public async Task Two_threads_that_ask_for_the_workbook_first_at_the_same_time_get_one_model()
    {
        var package = ThousandRows();
        for (var round = 0; round < 20; round++)
        {
            using var wb = Load(package);
            using var start = new Barrier(2);

            (IXLWorksheets Sheets, double Sum) Read()
            {
                start.SignalAndWait();
                var sheets = wb.Worksheets;

                // Read as the slices hold them: a column or a cell made to read through is a write.
                var cells = ((XLWorksheet)sheets.Worksheet("Data")).Internals.CellsCollection;
                var sum = 0d;
                for (var row = 1; row <= 1000; row++)
                    sum += cells.ValueSlice.GetCellValue(new XLibur.Excel.Coordinates.Point(row, 1)).GetNumber();

                return (sheets, sum);
            }

            var read = await Task.WhenAll(Task.Run(Read), Task.Run(Read));

            await Assert.That(read[0].Sheets).IsSameReferenceAs(read[1].Sheets);
            await Assert.That(read[0].Sum).IsEqualTo(1000 * 1001 / 2d);
            await Assert.That(read[1].Sum).IsEqualTo(read[0].Sum);
        }
    }

    [Test]
    [Arguments("xl/workbook.xml", "<x:sheets>", "<x:sheets><x:sheet r:id=\"rId9\" sheetId=\"9\" />")]
    [Arguments("xl/workbook.xml", "</x:sheets>", "</x:sheet>")]
    [Arguments("xl/styles.xml", "</x:fonts>", "</x:font>")]
    public async Task A_part_that_cannot_be_read_fails_the_first_read_and_every_read_after_it_with_the_same_exception(
        string part, string find, string replacement)
    {
        var source = new MemoryStream();
        source.Write(PlainWorkbook());
        var package = source.RewritePart(part, xml => xml.Contains(find, StringComparison.Ordinal)
            ? xml.Replace(find, replacement, StringComparison.Ordinal)
            : throw new InvalidOperationException($"{part} has no {find}.")).ToArray();

        XLWorkbook.DefersGraphLoad = false;
        var atLoad = Catch(() => new XLWorkbook(new MemoryStream(package)).Dispose());
        await Assert.That(atLoad).IsNotNull();

        XLWorkbook.DefersGraphLoad = true;
        using var wb = new XLWorkbook(new MemoryStream(package));
        await Assert.That(wb.Properties.Title).IsEqualTo("The title");

        var first = Catch(() => _ = wb.Worksheets);
        var second = Catch(() => _ = wb.DefinedNames);
        var third = Catch(() => wb.Use1904DateSystem = true);

        await Assert.That(first?.GetType()).IsEqualTo(atLoad!.GetType());
        await Assert.That(first?.Message).IsEqualTo(atLoad.Message);
        await Assert.That(second).IsSameReferenceAs(first);
        await Assert.That(third).IsSameReferenceAs(first);
        await Assert.That(wb.IsGraphLoaded).IsFalse();

        XLWorkbook.KeepsUntouchedPackages = true;
        await Assert.That(Catch(() => wb.SaveAs(new MemoryStream()))).IsSameReferenceAs(first);
        await Assert.That(Catch(wb.Dispose)).IsNull();
    }

    [Test]
    public async Task A_workbook_disposed_before_it_is_read_lets_go_of_the_package_and_is_not_read_afterwards()
    {
        var wb = Load(PlainWorkbook());

        wb.Dispose();
        wb.Dispose();

        await Assert.That(wb.IsGraphLoaded).IsFalse();
        await Assert.That(() => _ = wb.Worksheets).Throws<ObjectDisposedException>();
        await Assert.That(() => wb.SaveAs(new MemoryStream())).Throws<ObjectDisposedException>();
    }

    [Test]
    public async Task A_load_that_cannot_wait_reads_the_workbook_in_the_constructor()
    {
        var package = PlainWorkbook();

        using (var strict = new XLWorkbook(TestHelper.OpenResource(StrictWorkbook)))
            await Assert.That(strict.IsGraphLoaded).IsTrue().Because("a Strict package");

        using (var encrypted = new XLWorkbook(TestHelper.OpenResource(EncryptedWorkbook), new LoadOptions { Password = "Password" }))
            await Assert.That(encrypted.IsGraphLoaded).IsTrue().Because("an encrypted file");

        using (var recalculated = new XLWorkbook(new MemoryStream(package), new LoadOptions { RecalculateAllFormulas = true }))
            await Assert.That(recalculated.IsGraphLoaded).IsTrue().Because("a recalculation at load");

        var malformedTarget = new MemoryStream();
        malformedTarget.Write(package);
        malformedTarget.RewritePart("xl/worksheets/_rels/sheet1.xml.rels",
            xml => xml.Replace("http://example.com/", "http://exa mple.com/", StringComparison.Ordinal));
        using (var openedByTheSdk = new XLWorkbook(malformedTarget))
            await Assert.That(openedByTheSdk.IsGraphLoaded).IsTrue().Because("a package the SDK has to open");

        using (var unseekable = new XLWorkbook(new ForwardOnlyStream(package)))
            await Assert.That(unseekable.IsGraphLoaded).IsTrue().Because("a stream that cannot seek");

        using (var file = new TemporaryFile(Path.ChangeExtension(Path.Combine(Path.GetTempPath(), Path.GetRandomFileName()), "xltx")))
        {
            File.WriteAllBytes(file.Path, package);
            using var template = XLWorkbook.OpenFromTemplate(file.Path);
            await Assert.That(template.IsGraphLoaded).IsTrue().Because("a template");
        }

        using (var created = new XLWorkbook())
            await Assert.That(created.IsGraphLoaded).IsTrue().Because("a new workbook");

        XLWorkbook.MaxDeferredPackageBytes = package.Length - 1;
        using (var large = Load(package))
            await Assert.That(large.IsGraphLoaded).IsTrue().Because("a package too large to copy");

        XLWorkbook.MaxDeferredPackageBytes = package.Length;
        using (var small = Load(package))
            await Assert.That(small.IsGraphLoaded).IsFalse();

        XLWorkbook.DefersGraphLoad = false;
        using (var eager = Load(package))
            await Assert.That(eager.IsGraphLoaded).IsTrue().Because("the switch");
    }

    [Test]
    public async Task A_load_that_read_the_workbook_in_the_constructor_writes_the_model()
    {
        XLWorkbook.KeepsUntouchedPackages = true;
        using var wb = new XLWorkbook(new MemoryStream(PlainWorkbook()), new LoadOptions { RecalculateAllFormulas = true });

        wb.Properties.Title = "A new title";
        using var saved = new MemoryStream();
        wb.SaveAs(saved, new SaveOptions());

        await Assert.That(wb.UntouchedSaves).IsEqualTo(0);
        using var reloaded = new XLWorkbook(saved);
        await Assert.That(reloaded.Properties.Title).IsEqualTo("A new title");
    }

    [Test]
    [Arguments("xl/workbook.xml", "</x:sheets>", "</x:sheet>")]
    [Arguments("xl/styles.xml", "</x:fonts>", "</x:font>")]
    [Arguments("xl/worksheets/sheet1.xml", "</x:row>", "<x:c r=\"Z1\" t=\"zz\"><x:v>1</x:v></x:c></x:row>")]
    public async Task With_EagerLoad_a_part_or_a_cell_that_cannot_be_read_fails_the_constructor(
        string part, string find, string replacement)
    {
        var source = new MemoryStream();
        source.Write(PlainWorkbook());
        var package = source.RewritePart(part, xml => xml.Contains(find, StringComparison.Ordinal)
            ? xml.Replace(find, replacement, StringComparison.Ordinal)
            : throw new InvalidOperationException($"{part} has no {find}.")).ToArray();

        using (var waiting = new XLWorkbook(new MemoryStream(package)))
            await Assert.That(waiting.IsGraphLoaded).IsFalse();

        var eager = Catch(() => new XLWorkbook(new MemoryStream(package), new LoadOptions { EagerLoad = true }).Dispose());

        await Assert.That(eager).IsNotNull();
        var onFirstUse = Catch(() =>
        {
            using var wb = new XLWorkbook(new MemoryStream(package));
            foreach (var ws in wb.Worksheets)
                _ = ws.LastCellUsed();
        });
        await Assert.That(eager!.GetType()).IsEqualTo(onFirstUse!.GetType());
        await Assert.That(eager.Message).IsEqualTo(onFirstUse.Message);
    }

    [Test]
    public async Task With_EagerLoad_the_constructor_reads_the_workbook_and_every_cell_and_a_save_writes_the_model()
    {
        XLWorkbook.KeepsUntouchedPackages = true;
        var package = PlainWorkbook();

        using (var waiting = Load(package))
        {
            _ = waiting.Worksheets.Count;
            await Assert.That(Pending(waiting)).IsEqualTo(1).Because("the sheet is one whose cells wait");
        }

        using var wb = new XLWorkbook(new MemoryStream(package), new LoadOptions { EagerLoad = true });
        await Assert.That(wb.IsGraphLoaded).IsTrue();
        await Assert.That(Pending(wb)).IsEqualTo(0);

        wb.Properties.Title = "A new title";
        using var saved = new MemoryStream();
        wb.SaveAs(saved);

        await Assert.That(wb.UntouchedSaves).IsEqualTo(0);
        using var reloaded = new XLWorkbook(saved);
        await Assert.That(reloaded.Properties.Title).IsEqualTo("A new title");
        await Assert.That(reloaded.Worksheet("Data").Cell("A2").GetText()).IsEqualTo("two");
    }

    private static int Pending(XLWorkbook wb)
    {
        var pending = 0;
        foreach (var ws in wb.WorksheetsInternal)
        {
            if (ws.Internals.CellsCollection.IsPending)
                pending++;
        }

        return pending;
    }

    private static IEnumerable<string> Fixtures() => TestHelper.ListResourceFiles(name =>
        name.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase)
        || name.EndsWith(".xlsm", StringComparison.OrdinalIgnoreCase));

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

    private static XLWorkbook? TryLoad(byte[] package)
    {
        try
        {
            return Load(package);
        }
        catch (Exception)
        {
            return null;
        }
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
        ws.Cell("B4").SetHyperlink(new XLHyperlink("http://example.com/"));
        wb.Properties.Title = "The title";
        wb.Properties.Company = "The company";
        wb.Properties.Manager = "The manager";
        wb.Properties.Created = new DateTime(2020, 1, 2, 3, 4, 5, DateTimeKind.Utc);
        return Save(wb);
    }

    /// <summary>The workbook of the properties round trip that is measured: 1,000 rows of 8 numbers.</summary>
    private static byte[] ThousandRows()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Data");
        for (var row = 1; row <= 1000; row++)
        {
            for (var column = 1; column <= 8; column++)
                ws.Cell(row, column).Value = row * column;
        }

        return Save(wb);
    }

    /// <summary>
    /// How a load that leaves the workbook unread differs from one that reads it in the constructor,
    /// in what a caller sees of <paramref name="package"/>: the model, and the file a save of the
    /// model writes. Empty when nothing differs.
    /// </summary>
    /// <remarks>
    /// A save does not write every part the same way twice: a relationship id can be new each time.
    /// So the package is saved twice from a load in the constructor, and a part is compared only
    /// when those two saves agree on it.
    /// </remarks>
    private static string Differences(byte[] package, out bool deferred)
    {
        var differences = new StringBuilder();
        var atLoad = Model(package, defer: false, out _);
        var onFirstUse = Model(package, defer: true, out deferred);
        if (atLoad != onFirstUse)
            differences.AppendLine($"  model{Environment.NewLine}{DeferredCellsTests.FirstDifference(atLoad, onFirstUse)}");

        var saved = SavedParts(package, defer: false);
        var savedAgain = SavedParts(package, defer: false);
        var savedOnFirstUse = SavedParts(package, defer: true);
        foreach (var part in saved.Keys.Union(savedOnFirstUse.Keys).Order(StringComparer.Ordinal))
        {
            var expected = saved.GetValueOrDefault(part, "<no such part>");
            var actual = savedOnFirstUse.GetValueOrDefault(part, "<no such part>");
            if (expected == savedAgain.GetValueOrDefault(part) && expected != actual)
                differences.AppendLine($"  saved {part}{Environment.NewLine}{DeferredCellsTests.FirstDifference(expected, actual)}");
        }

        return differences.ToString();
    }

    /// <summary>The model, or the exception the load or the first read threw.</summary>
    private static string Model(byte[] package, bool defer, out bool deferred)
    {
        deferred = false;
        XLWorkbook.DefersGraphLoad = defer;
        try
        {
            using var wb = Load(package);
            deferred = !wb.IsGraphLoaded;
            var properties = Describe(wb.Properties);
            if (deferred && wb.IsGraphLoaded)
                return "The properties read the workbook.";

            return properties + DescribeWorkbook(wb) + DeferredCellsTests.Describe(wb);
        }
        catch (Exception e)
        {
            return $"{e.GetType().FullName}: {e.Message}";
        }
        finally
        {
            XLWorkbook.DefersGraphLoad = true;
        }
    }

    /// <summary>Every part a save of the model writes, or an exception in place of them.</summary>
    private static Dictionary<string, string> SavedParts(byte[] package, bool defer)
    {
        XLWorkbook.DefersGraphLoad = defer;
        try
        {
            using var wb = Load(package);
            return DeferredCellsTests.PartsOf(Save(wb));
        }
        catch (Exception e)
        {
            return new Dictionary<string, string> { ["<exception>"] = $"{e.GetType().FullName}: {e.Message}" };
        }
        finally
        {
            XLWorkbook.DefersGraphLoad = true;
        }
    }

    private static string Describe(XLWorkbookProperties properties)
    {
        var description = new StringBuilder();
        foreach (var property in typeof(XLWorkbookProperties).GetProperties().OrderBy(p => p.Name, StringComparer.Ordinal))
        {
            var value = property.GetValue(properties);
            var text = value is DateTime date ? $"{date:O} {date.Kind}" : Convert.ToString(value, CultureInfo.InvariantCulture);
            description.AppendLine($"property {property.Name}=[{text}] null={value is null}");
        }

        return description.ToString();
    }

    private static string DescribeWorkbook(XLWorkbook wb)
    {
        var description = new StringBuilder();
        description.AppendLine(string.Create(CultureInfo.InvariantCulture,
            $"workbook 1904={wb.Use1904DateSystem} calculate={wb.CalculateMode} onSave={wb.CalculationOnSave} force={wb.ForceFullCalculation} fullOnLoad={wb.FullCalculationOnLoad} precision={wb.FullPrecision} reference={wb.ReferenceStyle} protected={wb.IsProtected} passwordProtected={wb.IsPasswordProtected} rowHeight={wb.RowHeight} columnWidth={wb.ColumnWidth} font={wb.Style.Font.FontName} {wb.Style.Font.FontSize} readOnlyRecommended={wb.FileSharing.ReadOnlyRecommended} pivotCaches={wb.PivotCaches.Count()} persons={wb.Persons.Count()} unsupportedSheets={wb.UnsupportedSheets.Count}"));

        foreach (var sheet in wb.Worksheets.OrderBy(ws => ws.Position))
            description.AppendLine($"sheet {sheet.Position} [{sheet.Name}] {sheet.Visibility} tables={sheet.Tables.Count()} pictures={sheet.Pictures.Count} pivots={sheet.PivotTables.Count()}");

        foreach (var name in wb.DefinedNames.OrderBy(n => n.Name, StringComparer.Ordinal))
            description.AppendLine($"name [{name.Name}]=[{name.RefersTo}] visible={name.Visible}");

        foreach (var custom in wb.CustomProperties.OrderBy(p => p.Name, StringComparer.Ordinal))
            description.AppendLine(string.Create(CultureInfo.InvariantCulture, $"custom [{custom.Name}] {custom.Type}=[{custom.Value}]"));

        return description.ToString();
    }

    private sealed class ForwardOnlyStream(byte[] content) : Stream
    {
        private readonly MemoryStream _content = new(content, writable: false);

        public override bool CanRead => true;

        public override bool CanSeek => false;

        public override bool CanWrite => false;

        public override long Length => throw new NotSupportedException();

        public override long Position
        {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }

        public override int Read(byte[] buffer, int offset, int count) => _content.Read(buffer, offset, count);

        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();

        public override void SetLength(long value) => throw new NotSupportedException();

        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

        public override void Flush()
        {
        }
    }
}
