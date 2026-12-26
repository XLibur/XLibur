using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Reflection;
using System.Threading.Tasks;
using XLibur.Excel;
using XLibur.Excel.IO.Packaging;
using XLibur.Tests.Utils;
using LoadOptions = XLibur.Excel.LoadOptions;
using SaveOptions = XLibur.Excel.SaveOptions;

namespace XLibur.Tests.Excel.Saving;

public class UntouchedSaveTests
{
    // The suite is serial, and sets every switch before each test, so the switches set here reach
    // no other test.
    [Before(HookType.Test)]
    public void KeepUntouchedPackages()
    {
        LoadBehaviour.DefersGraph = true;
        LoadBehaviour.KeepsUntouchedPackages = true;
    }

    private const string StrictWorkbook = @"TryToLoad\LO\xlsx\universal-content-strict.xlsx";

    private const string EncryptedWorkbook = @"Encrypted\Encrypted_XL365.xlsx";

    [Test]
    [Arguments(null)]
    [Arguments(@"Other\ExcelAuthored\ConditionalFormats.xlsx")]
    [Arguments(@"Other\ExcelAuthored\PivotFilters.xlsx")]
    [Arguments(@"Other\ExcelAuthored\LetFormulas.xlsx")]
    public async Task A_change_of_properties_keeps_the_bytes_of_every_other_entry(string? resource)
    {
        using var source = resource is null ? NewWorkbook() : TestHelper.OpenResource(resource);
        var before = ZipEntry.ReadAll(source.ToArray());

        using var saved = new MemoryStream();
        using (var wb = new XLWorkbook(source))
        {
            wb.Properties.Title = "A new title";
            wb.Properties.Category = "A new category";
            wb.SaveAs(saved);

            await Assert.That(wb.UntouchedSaves).IsEqualTo(1);
            await Assert.That(wb.IsGraphLoaded).IsFalse();
        }

        var after = ZipEntry.ReadAll(saved.ToArray());
        await Assert.That(after.Keys.Order()).IsEquivalentTo(before.Keys.Order());

        var changed = before.Keys.Where(name => !before[name].Equals(after[name])).ToList();
        await Assert.That(changed).IsEquivalentTo(new[] { CorePropertiesPart(before) });

        using var reloaded = new XLWorkbook(saved);
        await Assert.That(reloaded.Properties.Title).IsEqualTo("A new title");
        await Assert.That(reloaded.Properties.Category).IsEqualTo("A new category");
    }

    [Test]
    public async Task A_save_with_no_change_writes_the_package_as_it_was()
    {
        using var source = NewWorkbook();

        using var saved = new MemoryStream();
        using (var wb = new XLWorkbook(source))
        {
            wb.SaveAs(saved);
            await Assert.That(wb.UntouchedSaves).IsEqualTo(1);
        }

        await Assert.That(saved.ToArray().AsSpan().SequenceEqual(source.ToArray())).IsTrue();
    }

    [Test]
    [Arguments(CompressionLevel.NoCompression)]
    [Arguments(CompressionLevel.Fastest)]
    [Arguments(CompressionLevel.Optimal)]
    [Arguments(CompressionLevel.SmallestSize)]
    public async Task A_save_with_no_change_at_any_compression_level_writes_the_package_as_it_was(CompressionLevel level)
    {
        using var source = TestHelper.OpenResource(@"Other\ExcelAuthored\ConditionalFormats.xlsx");

        using var saved = new MemoryStream();
        using (var wb = new XLWorkbook(source))
        {
            wb.SaveAs(saved, new SaveOptions { CompressionLevel = level });
            await Assert.That(wb.UntouchedSaves).IsEqualTo(1);
        }

        await Assert.That(saved.ToArray().AsSpan().SequenceEqual(source.ToArray())).IsTrue();
    }

    [Test]
    public async Task The_core_properties_are_the_ones_a_save_of_the_model_writes()
    {
        using var source = NewWorkbook();

        using var kept = new MemoryStream();
        using (var wb = new XLWorkbook(source))
        {
            SetEveryProperty(wb.Properties);
            wb.SaveAs(kept);
            await Assert.That(wb.UntouchedSaves).IsEqualTo(1);
        }

        using var written = new MemoryStream();
        using (var wb = new XLWorkbook(source))
        {
            SetEveryProperty(wb.Properties);
            _ = wb.Worksheets.Count;
            wb.SaveAs(written);
            await Assert.That(wb.UntouchedSaves).IsEqualTo(0);
        }

        var keptEntries = ZipEntry.ReadAll(kept.ToArray());
        var coreProperties = CorePropertiesPart(keptEntries);
        await Assert.That(kept.ReadPart(coreProperties)).IsEqualTo(written.ReadPart(coreProperties));
        await Assert.That(keptEntries[coreProperties]).IsEqualTo(ZipEntry.ReadAll(written.ToArray())[coreProperties]);

        using var reloadedKept = new XLWorkbook(kept);
        using var reloadedWritten = new XLWorkbook(written);
        foreach (var property in typeof(XLWorkbookProperties).GetProperties())
        {
            await Assert.That(property.GetValue(reloadedKept.Properties))
                .IsEqualTo(property.GetValue(reloadedWritten.Properties));
        }

        await Assert.That(reloadedKept.Properties.Title).IsEqualTo("Title");
        await Assert.That(reloadedKept.Properties.Subject).IsNull();
        await Assert.That(reloadedKept.Properties.Created.ToUniversalTime())
            .IsEqualTo(new DateTime(2020, 1, 2, 3, 4, 5, DateTimeKind.Utc));
    }

    public enum ArchiveLayout
    {
        CorePropertiesFirst,
        CorePropertiesLast,
        ArchiveComment,
        DataDescriptors,
        NoCoreProperties,
    }

    [Test]
    [Arguments(ArchiveLayout.CorePropertiesFirst)]
    [Arguments(ArchiveLayout.CorePropertiesLast)]
    [Arguments(ArchiveLayout.ArchiveComment)]
    [Arguments(ArchiveLayout.DataDescriptors)]
    [Arguments(ArchiveLayout.NoCoreProperties)]
    public async Task A_change_of_properties_keeps_every_other_part_whatever_the_layout_of_the_archive(ArchiveLayout layout)
    {
        using var workbook = NewWorkbook();
        var source = WithLayout(workbook.ToArray(), layout);
        var before = ReadContent(source);

        using var first = new MemoryStream();
        using var second = new MemoryStream();
        using (var wb = new XLWorkbook(new MemoryStream(source)))
        {
            wb.Properties.Title = "First";
            wb.SaveAs(first);
            wb.Properties.Title = "A second title, longer than the first";
            wb.SaveAs(second);
            await Assert.That(wb.UntouchedSaves).IsEqualTo(2);
        }

        foreach (var (saved, title) in new[] { (first, "First"), (second, "A second title, longer than the first") })
        {
            var after = ReadContent(saved.ToArray());
            var untouched = before.Keys.Where(name => !IsCoreProperties(name)
                && (layout != ArchiveLayout.NoCoreProperties || name is not ("_rels/.rels" or "[Content_Types].xml")));
            foreach (var name in untouched)
                await Assert.That(after[name]).IsEqualTo(before[name]).Because(name);

            await Assert.That(after.Keys.Count(IsCoreProperties)).IsEqualTo(1);

            // The archive path moves the entry it writes to the end, so the order says which path ran.
            if (layout != ArchiveLayout.NoCoreProperties)
                await Assert.That(after.Keys.SequenceEqual(before.Keys)).IsTrue();

            using var reloaded = new XLWorkbook(saved);
            await Assert.That(reloaded.Properties.Title).IsEqualTo(title);
            await Assert.That(reloaded.Worksheet("Data").Cell("A2").GetDouble()).IsEqualTo(1.5);
        }
    }

    [Test]
    public async Task Core_properties_the_workbook_does_not_model_are_kept()
    {
        using var source = NewWorkbook();
        var part = CorePropertiesPart(ZipEntry.ReadAll(source.ToArray()));
        source.RewritePart(part, xml => xml.Replace("</coreProperties>",
            "<revision>7</revision><version>1.2</version><dc:language>en-AU</dc:language></coreProperties>"));
        source.Position = 0;

        using var saved = new MemoryStream();
        using (var wb = new XLWorkbook(source))
        {
            wb.Properties.Title = "A new title";
            wb.SaveAs(saved);
            await Assert.That(wb.UntouchedSaves).IsEqualTo(1);
        }

        using var package = System.IO.Packaging.Package.Open(saved, FileMode.Open, FileAccess.Read);
        await Assert.That(package.PackageProperties.Title).IsEqualTo("A new title");
        await Assert.That(package.PackageProperties.Revision).IsEqualTo("7");
        await Assert.That(package.PackageProperties.Version).IsEqualTo("1.2");
        await Assert.That(package.PackageProperties.Language).IsEqualTo("en-AU");
    }

    [Test]
    public async Task A_workbook_with_a_strict_relationship_below_the_root_writes_the_model()
    {
        using var source = NewWorkbook();
        source.RewritePart("xl/_rels/workbook.xml.rels", xml => xml.Replace(
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme",
            "http://purl.oclc.org/ooxml/officeDocument/relationships/theme"));
        source.Position = 0;
        using var wb = new XLWorkbook(source);

        await AssertWritesTheModel(wb);
    }

    [Test]
    public async Task An_archive_that_is_not_plain_is_not_spliced()
    {
        var zip = TwoEntries();
        const int secondLocal = 30 + 1 + 4;
        const int directory = 2 * secondLocal;
        const int secondCentral = directory + 46 + 1;
        await Assert.That(ZipEntrySplice.Find(zip, "b")).IsNotNull();
        await Assert.That(ZipEntrySplice.Find(zip, "c")).IsNull();

        var damaged = new Dictionary<string, byte[]>
        {
            ["duplicate name"] = With(zip, directory + 46, (byte)'b'),
            ["encrypted"] = With(zip, directory + 8, 1),
            ["zip64 size"] = With(zip, directory + 20, 0xFF, 0xFF, 0xFF, 0xFF),
            ["zip64 offset"] = With(zip, directory + 42, 0xFF, 0xFF, 0xFF, 0xFF),
            ["same offset"] = With(zip, directory + 42, secondLocal),
            ["size over the next entry"] = With(zip, directory + 20, 5),
            ["extra field over the next entry"] = With(zip, 28, 1),
            ["damaged header of another entry"] = With(zip, 0, 0),
            ["unknown method"] = With(zip, secondCentral + 10, 12),
            ["content over the limit"] = With(With(zip, secondCentral + 10, 8), secondCentral + 24, 1, 0, 16),
            ["truncated"] = zip[..^1],
            ["bytes after the end"] = [.. zip, 0],
            ["end record in the comment"] = [.. With(zip, zip.Length - 2, 25), .. zip[^22..], 1, 2, 3],
        };
        foreach (var (name, bytes) in damaged)
            await Assert.That(ZipEntrySplice.Find(bytes, "b")).IsNull().Because(name);
    }

    private static byte[] TwoEntries()
    {
        using var zip = new MemoryStream();
        using (var archive = new ZipArchive(zip, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var name in new[] { "a", "b" })
            {
                using var stream = archive.CreateEntry(name, CompressionLevel.NoCompression).Open();
                stream.Write("text"u8);
            }
        }

        return zip.ToArray();
    }

    private static byte[] With(byte[] zip, int at, params byte[] values)
    {
        var changed = (byte[])zip.Clone();
        values.CopyTo(changed, at);
        return changed;
    }

    private static bool IsCoreProperties(string name) =>
        name == "docProps/core.xml" || name.EndsWith(".psmdcp", StringComparison.Ordinal);

    private static Dictionary<string, string> ReadContent(byte[] zip)
    {
        using var archive = new ZipArchive(new MemoryStream(zip), ZipArchiveMode.Read);
        var content = new Dictionary<string, string>();
        foreach (var entry in archive.Entries)
        {
            using var stream = entry.Open();
            using var copy = new MemoryStream();
            stream.CopyTo(copy);
            content.Add(entry.FullName, Convert.ToHexString(copy.ToArray()));
        }

        return content;
    }

    private static byte[] WithLayout(byte[] package, ArchiveLayout layout)
    {
        using var source = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read);
        var entries = source.Entries.OrderBy(entry => IsCoreProperties(entry.FullName) == (layout != ArchiveLayout.CorePropertiesFirst));
        using var seekable = new MemoryStream();
        var streamed = new WriteOnlyStream();
        using (var target = new ZipArchive(layout == ArchiveLayout.DataDescriptors ? streamed : seekable, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var entry in entries)
            {
                if (layout == ArchiveLayout.NoCoreProperties && IsCoreProperties(entry.FullName))
                    continue;

                using var read = new StreamReader(entry.Open());
                var text = read.ReadToEnd();
                if (layout == ArchiveLayout.NoCoreProperties && entry.FullName == "_rels/.rels")
                    text = System.Text.RegularExpressions.Regex.Replace(text, "<Relationship [^>]*core-properties\"[^>]*/>", "");

                using var write = new StreamWriter(target.CreateEntry(entry.FullName).Open());
                write.Write(text);
            }

            if (layout == ArchiveLayout.ArchiveComment)
                target.Comment = "A comment after the end record";
        }

        return (layout == ArchiveLayout.DataDescriptors ? streamed.Written : seekable).ToArray();
    }

    [Test]
    public async Task A_date_that_is_not_set_is_stamped_with_the_time_of_each_save()
    {
        using var source = NewWorkbook();
        var start = DateTime.UtcNow.AddSeconds(-1);

        using var saved = new MemoryStream();
        using (var wb = new XLWorkbook(source))
        {
            wb.Properties.Modified = DateTime.MinValue;
            wb.SaveAs(saved);
            await Assert.That(wb.UntouchedSaves).IsEqualTo(1);
        }

        using var reloaded = new XLWorkbook(saved);
        await Assert.That(reloaded.Properties.Modified.ToUniversalTime()).IsGreaterThanOrEqualTo(start);
    }

    [Test]
    public async Task A_second_save_writes_the_properties_set_since_the_first()
    {
        using var source = NewWorkbook();
        using var wb = new XLWorkbook(source);

        wb.Properties.Title = "First";
        using var first = new MemoryStream();
        wb.SaveAs(first);

        wb.Properties.Title = "Second";
        using var second = new MemoryStream();
        wb.SaveAs(second);

        await Assert.That(wb.UntouchedSaves).IsEqualTo(2);
        using var reloadedFirst = new XLWorkbook(first);
        using var reloadedSecond = new XLWorkbook(second);
        await Assert.That(reloadedFirst.Properties.Title).IsEqualTo("First");
        await Assert.That(reloadedSecond.Properties.Title).IsEqualTo("Second");
    }

    /// <summary>
    /// The first save leaves the package it wrote to the next, so a save with no change since writes
    /// those bytes and nothing else: it rewrites no part, and so never reads back what it wrote.
    /// </summary>
    [Test]
    public async Task A_second_save_with_no_change_since_the_first_writes_the_bytes_of_the_first()
    {
        using var source = NewWorkbook();
        using var wb = new XLWorkbook(source);

        wb.Properties.Title = "A new title";
        using var first = new MemoryStream();
        wb.SaveAs(first);

        using var second = new WriteOnlyStream();
        wb.SaveAs(second);

        await Assert.That(wb.UntouchedSaves).IsEqualTo(2);
        await Assert.That(second.Written.ToArray().AsSpan().SequenceEqual(first.ToArray())).IsTrue();
    }

    [Test]
    public async Task A_property_set_after_a_save_with_no_change_is_in_the_next_save()
    {
        using var source = NewWorkbook();
        using var wb = new XLWorkbook(source);

        using var first = new MemoryStream();
        wb.SaveAs(first);

        wb.Properties.Title = "Set after the save";
        using var second = new MemoryStream();
        wb.SaveAs(second);

        await Assert.That(wb.UntouchedSaves).IsEqualTo(2);
        using var reloaded = new XLWorkbook(second);
        await Assert.That(reloaded.Properties.Title).IsEqualTo("Set after the save");
    }

    [Test]
    public async Task A_property_set_back_to_its_loaded_value_after_a_save_is_in_the_next_save()
    {
        using var source = NewWorkbook();
        using var wb = new XLWorkbook(source);
        var loadedTitle = wb.Properties.Title;

        wb.Properties.Title = "Saved once";
        using var first = new MemoryStream();
        wb.SaveAs(first);

        wb.Properties.Title = loadedTitle;
        using var second = new MemoryStream();
        wb.SaveAs(second);

        await Assert.That(wb.UntouchedSaves).IsEqualTo(2);
        using var reloaded = new XLWorkbook(second);
        await Assert.That(reloaded.Properties.Title).IsEqualTo(loadedTitle);
    }

    [Test]
    public async Task An_edit_through_a_sheet_held_from_before_a_save_is_in_the_next_save()
    {
        using var source = NewWorkbook();
        using var wb = new XLWorkbook(source);
        var ws = wb.Worksheet("Data");

        using var first = new MemoryStream();
        wb.SaveAs(first);
        await Assert.That(wb.IsGraphLoaded).IsTrue();

        ws.Cell("A1").Value = "Edited after the save";
        using var second = new MemoryStream();
        wb.SaveAs(second);

        await Assert.That(wb.UntouchedSaves).IsEqualTo(0);
        using var reloaded = new XLWorkbook(second);
        await Assert.That(reloaded.Worksheet("Data").Cell("A1").GetText()).IsEqualTo("Edited after the save");
    }

    [Test]
    public async Task A_sheet_copied_in_from_another_workbook_is_saved()
    {
        using var source = NewWorkbook();
        using var wb = new XLWorkbook(source);
        using var other = new XLWorkbook();
        other.AddWorksheet("Copied").Cell("A1").Value = 5;

        other.Worksheet("Copied").CopyTo(wb);
        using var saved = new MemoryStream();
        wb.SaveAs(saved);

        using var reloaded = new XLWorkbook(saved);
        await Assert.That(reloaded.Worksheet("Copied").Cell("A1").Value).IsEqualTo(5);
    }

    [Test]
    public async Task A_change_of_company_or_manager_writes_the_model()
    {
        using var source = NewWorkbook();

        using var saved = new MemoryStream();
        using (var wb = new XLWorkbook(source))
        {
            wb.Properties.Company = "A company";
            wb.Properties.Manager = "A manager";
            wb.SaveAs(saved);
            await Assert.That(wb.UntouchedSaves).IsEqualTo(0);
        }

        using var reloaded = new XLWorkbook(saved);
        await Assert.That(reloaded.Properties.Company).IsEqualTo("A company");
        await Assert.That(reloaded.Properties.Manager).IsEqualTo("A manager");
    }

    private static readonly Dictionary<string, Action<SaveOptions>> OptionsThatKeepThePackage = new()
    {
        [nameof(SaveOptions.CompressionLevel)] = o => o.CompressionLevel = CompressionLevel.Optimal,
        [nameof(SaveOptions.DiscardVbaProject)] = o => o.DiscardVbaProject = true,
    };

    private static readonly Dictionary<string, Action<SaveOptions>> OptionsThatWriteTheModel = new()
    {
        [nameof(SaveOptions.ConsolidateConditionalFormatRanges)] = o => o.ConsolidateConditionalFormatRanges = false,
        [nameof(SaveOptions.ConsolidateDataValidationRanges)] = o => o.ConsolidateDataValidationRanges = false,
        [nameof(SaveOptions.EvaluateFormulasBeforeSaving)] = o => o.EvaluateFormulasBeforeSaving = true,
        [nameof(SaveOptions.FilterPrivacy)] = o => o.FilterPrivacy = false,
        [nameof(SaveOptions.GenerateCalculationChain)] = o => o.GenerateCalculationChain = false,
        [nameof(SaveOptions.RewriteUnchangedSheets)] = o => o.RewriteUnchangedSheets = true,
        [nameof(SaveOptions.Password)] = o => o.Password = "secret",
        [nameof(SaveOptions.ValidatePackage)] = o => o.ValidatePackage = true,
        [nameof(SaveOptions.WriteSharedFormulas)] = o => o.WriteSharedFormulas = false,
    };

    [Test]
    public async Task Every_save_option_is_decided()
    {
        var options = typeof(SaveOptions).GetProperties(BindingFlags.Public | BindingFlags.Instance).Select(p => p.Name);

        var decided = OptionsThatWriteTheModel.Keys.Concat(OptionsThatKeepThePackage.Keys);
        await Assert.That(options.Order()).IsEquivalentTo(decided.Order());
    }

    [Test]
    public async Task An_option_that_asks_for_more_than_the_parts_as_they_are_writes_the_model()
    {
        foreach (var (name, set) in OptionsThatWriteTheModel)
            await Assert.That(UntouchedSavesWith(set)).IsEqualTo(0).Because(name);
    }

    [Test]
    public async Task An_option_only_a_change_of_document_type_reads_keeps_the_package()
    {
        foreach (var (name, set) in OptionsThatKeepThePackage)
            await Assert.That(UntouchedSavesWith(set)).IsEqualTo(1).Because(name);
    }

    private static int UntouchedSavesWith(Action<SaveOptions> set)
    {
        using var source = NewWorkbook();
        using var wb = new XLWorkbook(source);
        var options = new SaveOptions();
        set(options);

        using var saved = new MemoryStream();
        wb.SaveAs(saved, options);
        return wb.UntouchedSaves;
    }

    [Test]
    public async Task A_change_of_document_type_writes_the_model()
    {
        using var source = NewWorkbook();
        using var sameType = NewFile("xlsx");
        using var template = NewFile("xltx");
        using var wb = new XLWorkbook(source);

        wb.SaveAs(sameType.Path);
        await Assert.That(wb.UntouchedSaves).IsEqualTo(1);

        wb.SaveAs(template.Path);
        await Assert.That(wb.UntouchedSaves).IsEqualTo(1);

        wb.Save();
        await Assert.That(wb.UntouchedSaves).IsEqualTo(1);
        using var package = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(template.Path, false);
        await Assert.That(package.DocumentType).IsEqualTo(DocumentFormat.OpenXml.SpreadsheetDocumentType.Template);
    }

    [Test]
    public async Task A_workbook_loaded_from_a_file_is_saved_in_place_and_to_another_file()
    {
        using var origin = NewFile("xlsx");
        using var copy = NewFile("xlsx");
        using (var source = NewWorkbook())
            File.WriteAllBytes(origin.Path, source.ToArray());
        var before = ZipEntry.ReadAll(File.ReadAllBytes(origin.Path));

        using (var wb = new XLWorkbook(origin.Path))
        {
            wb.Properties.Title = "In place";
            wb.Save();
            wb.Properties.Title = "Copy";
            wb.SaveAs(copy.Path);
            await Assert.That(wb.UntouchedSaves).IsEqualTo(2);
        }

        foreach (var (file, title) in new[] { (origin.Path, "In place"), (copy.Path, "Copy") })
        {
            var after = ZipEntry.ReadAll(File.ReadAllBytes(file));
            await Assert.That(before.Keys.Where(name => !before[name].Equals(after[name])))
                .IsEquivalentTo(new[] { CorePropertiesPart(before) });
            using var reloaded = new XLWorkbook(file);
            await Assert.That(reloaded.Properties.Title).IsEqualTo(title);
        }
    }

    [Test]
    public async Task A_new_workbook_writes_the_model()
    {
        using var wb = new XLWorkbook();
        await Assert.That(wb.IsGraphLoaded).IsTrue();
    }

    [Test]
    public async Task A_workbook_opened_from_a_template_writes_the_model()
    {
        using var file = NewFile("xltx");
        using (var template = new XLWorkbook())
        {
            template.AddWorksheet("Data");
            template.SaveAs(file.Path);
        }

        using var wb = XLWorkbook.OpenFromTemplate(file.Path);

        await Assert.That(wb.IsGraphLoaded).IsTrue();
    }

    [Test]
    public async Task A_strict_workbook_writes_the_model()
    {
        using var source = TestHelper.OpenResource(StrictWorkbook);
        using var wb = new XLWorkbook(source);

        await AssertWritesTheModel(wb);
    }

    [Test]
    public async Task An_encrypted_workbook_writes_the_model()
    {
        using var source = TestHelper.OpenResource(EncryptedWorkbook);
        using var wb = new XLWorkbook(source, new LoadOptions { Password = "Password" });

        await AssertWritesTheModel(wb);
    }

    [Test]
    public async Task A_workbook_recalculated_when_it_is_loaded_writes_the_model()
    {
        using var source = NewWorkbook();
        using var wb = new XLWorkbook(source, new LoadOptions { RecalculateAllFormulas = true });

        await AssertWritesTheModel(wb);
    }

    [Test]
    public async Task A_workbook_the_sdk_had_to_open_writes_the_model()
    {
        using var source = NewWorkbook();
        source.RewritePart("xl/worksheets/_rels/sheet1.xml.rels",
            xml => xml.Replace("http://example.com/", "http://exa mple.com/"));
        source.Position = 0;
        using var wb = new XLWorkbook(source);

        await AssertWritesTheModel(wb);
    }

    private static async Task AssertWritesTheModel(XLWorkbook wb)
    {
        await Assert.That(wb.IsGraphLoaded).IsTrue();

        wb.Properties.Title = "A new title";
        using var saved = new MemoryStream();
        wb.SaveAs(saved);

        await Assert.That(wb.UntouchedSaves).IsEqualTo(0);
        using var reloaded = new XLWorkbook(saved);
        await Assert.That(reloaded.Properties.Title).IsEqualTo("A new title");
    }

    private static void SetEveryProperty(XLWorkbookProperties properties)
    {
        properties.Author = "Author";
        properties.Title = "Title";
        properties.Subject = null;
        properties.Category = "Category";
        properties.Keywords = "Keywords";
        properties.Comments = "Comments";
        properties.Status = "";
        properties.LastModifiedBy = null;
        properties.Created = new DateTime(2020, 1, 2, 3, 4, 5, DateTimeKind.Utc);
        properties.Modified = new DateTime(2021, 6, 7, 8, 9, 10, DateTimeKind.Utc);
    }

    /// <summary>Excel names the part <c>docProps/core.xml</c>; a package XLibur created has it under a generated name.</summary>
    private static string CorePropertiesPart(Dictionary<string, ZipEntry> entries) =>
        entries.Keys.Single(name => name == "docProps/core.xml" || name.EndsWith(".psmdcp", StringComparison.Ordinal));

    private static TemporaryFile NewFile(string extension) =>
        new(Path.ChangeExtension(Path.Combine(Path.GetTempPath(), Path.GetRandomFileName()), extension));

    private static MemoryStream NewWorkbook()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Data");
        ws.Cell("A1").Value = "Text";
        ws.Cell("A2").Value = 1.5;
        ws.Cell("A3").FormulaA1 = "A2*2";
        ws.Cell("B1").SetHyperlink(new XLHyperlink("http://example.com/"));
        wb.Properties.Subject = "A subject";
        wb.Properties.LastModifiedBy = "Somebody";

        var package = new MemoryStream();
        wb.SaveAs(package);
        package.Position = 0;
        return package;
    }

    /// <summary>A stream a save can write to but not read back or seek in, as a network stream is.</summary>
    private sealed class WriteOnlyStream : Stream
    {
        internal MemoryStream Written { get; } = new();

        public override bool CanRead => false;

        public override bool CanSeek => false;

        public override bool CanWrite => true;

        public override long Length => throw new NotSupportedException();

        public override long Position
        {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }

        public override void Write(byte[] buffer, int offset, int count) => Written.Write(buffer, offset, count);

        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();

        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();

        public override void SetLength(long value) => throw new NotSupportedException();

        public override void Flush()
        {
        }
    }

    /// <summary>A zip entry as the archive stores it: what an entry a save did not write keeps.</summary>
    private sealed record ZipEntry(uint Crc32, ushort Method, string CompressedBytes)
    {
        internal static Dictionary<string, ZipEntry> ReadAll(byte[] zip)
        {
            var entries = new Dictionary<string, ZipEntry>();
            var end = zip.AsSpan().LastIndexOf(new byte[] { 0x50, 0x4B, 0x05, 0x06 });
            var count = BinaryPrimitives.ReadUInt16LittleEndian(zip.AsSpan(end + 10));
            var header = (int)BinaryPrimitives.ReadUInt32LittleEndian(zip.AsSpan(end + 16));
            for (var i = 0; i < count; i++)
            {
                var central = zip.AsSpan(header);
                var method = BinaryPrimitives.ReadUInt16LittleEndian(central[10..]);
                var crc = BinaryPrimitives.ReadUInt32LittleEndian(central[16..]);
                var compressedLength = (int)BinaryPrimitives.ReadUInt32LittleEndian(central[20..]);
                var nameLength = BinaryPrimitives.ReadUInt16LittleEndian(central[28..]);
                var extraLength = BinaryPrimitives.ReadUInt16LittleEndian(central[30..]);
                var commentLength = BinaryPrimitives.ReadUInt16LittleEndian(central[32..]);
                var local = (int)BinaryPrimitives.ReadUInt32LittleEndian(central[42..]);
                var name = System.Text.Encoding.UTF8.GetString(central.Slice(46, nameLength));

                var localHeader = zip.AsSpan(local);
                var data = local + 30 + BinaryPrimitives.ReadUInt16LittleEndian(localHeader[26..])
                           + BinaryPrimitives.ReadUInt16LittleEndian(localHeader[28..]);
                entries.Add(name, new ZipEntry(crc, method, Convert.ToHexString(zip.AsSpan(data, compressedLength))));

                header += 46 + nameLength + extraLength + commentLength;
            }

            return entries;
        }
    }
}
