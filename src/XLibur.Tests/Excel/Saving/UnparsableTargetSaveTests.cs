using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using XLibur.Excel;
using XLibur.Excel.Exceptions;
using XLibur.Tests.Utils;

namespace XLibur.Tests.Excel.Saving;

/// <summary>
/// A save writes an external relationship target that is not a URI as it was read. The SDK reads
/// such a target through a stand-in of its own, <c>rewritten://</c> and a GUID, and a save wrote
/// the stand-in in its place (#1114).
/// </summary>
public class UnparsableTargetSaveTests
{
    private const string Unparsable = "http://[bad";
    private const string Hyperlink = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";
    private const string StrictHyperlink = "http://purl.oclc.org/ooxml/officeDocument/relationships/hyperlink";
    private const string WorkbookRels = "xl/_rels/workbook.xml.rels";

    public enum Shape
    {
        Plain,
        MacroEnabled,
        Chartsheet,
        Strict,
        TemplateNamedXlsx,
        CellHyperlink,
    }

    public enum Open
    {
        Lazy,
        Eager,
        Stream,
    }

    public enum Save
    {
        InPlace,
        AsFile,
        AsStream,
    }

    [Test]
    [MatrixDataSource]
    public async Task A_save_writes_the_target_as_it_was_read(Shape shape, Open open, Save save)
    {
        var (bytes, extension) = Package(shape);
        using var source = new TemporaryFile(TempPath(extension));
        using var target = new TemporaryFile(TempPath(extension));
        File.WriteAllBytes(source.Path, bytes);
        using var sourceStream = new MemoryStream();
        sourceStream.Write(bytes);

        using (var wb = open switch
               {
                   Open.Lazy => new XLWorkbook(source.Path),
                   Open.Eager => new XLWorkbook(source.Path, new LoadOptions { EagerLoad = true }),
                   _ => new XLWorkbook(sourceStream),
               })
        {
            switch (save)
            {
                case Save.InPlace:
                    wb.Save();
                    break;
                case Save.AsFile:
                    wb.SaveAs(target.Path);
                    break;
                default:
                    using (var stream = File.Create(target.Path))
                        wb.SaveAs(stream);
                    break;
            }
        }

        var saved = save != Save.InPlace ? File.ReadAllBytes(target.Path)
            : open == Open.Stream ? sourceStream.ToArray()
            : File.ReadAllBytes(source.Path);

        await Assert.That(ExternalTargets(saved)).IsEquivalentTo([Unparsable]);
    }

    /// <summary>A second save starts from the file the first wrote, so it must find the target there.</summary>
    [Test]
    [Arguments(Shape.Plain)]
    [Arguments(Shape.CellHyperlink)]
    public async Task A_second_save_writes_the_target_as_it_was_read(Shape shape)
    {
        var (bytes, extension) = Package(shape);
        using var source = new TemporaryFile(TempPath(extension));
        File.WriteAllBytes(source.Path, bytes);

        using (var wb = new XLWorkbook(source.Path))
        {
            wb.Save();
            wb.Worksheets.First().Cell("C3").Value = 3;
            wb.Save();
        }

        await Assert.That(ExternalTargets(File.ReadAllBytes(source.Path))).IsEquivalentTo([Unparsable]);
    }

    /// <summary>
    /// A template save writes a new package, so the targets must survive the template's clone and
    /// reach a package that holds none of the template's relationships (#1118).
    /// </summary>
    [Test]
    [Arguments(Save.AsFile)]
    [Arguments(Save.AsStream)]
    public async Task A_template_save_writes_the_target_as_it_was_read(Save save)
    {
        using var source = new TemporaryFile(TempPath(".xlsx"));
        using var target = new TemporaryFile(TempPath(".xlsx"));
        File.WriteAllBytes(source.Path, WithCellHyperlink());

        using (var wb = XLWorkbook.OpenFromTemplate(source.Path))
        {
            await Assert.That(wb.Worksheets.First().Cell("A1").GetHyperlink().ExternalAddress!.ToString())
                .IsEqualTo(Unparsable);
            if (save == Save.AsFile)
                wb.SaveAs(target.Path);
            else
            {
                using var stream = File.Create(target.Path);
                wb.SaveAs(stream);
            }
        }

        await Assert.That(ExternalTargets(File.ReadAllBytes(target.Path))).IsEquivalentTo([Unparsable]);
    }

    /// <summary>
    /// A template save copies a chartsheet's part, relationships and all, from the template, so a
    /// target of its relationships must reach the new package as read too (#1142).
    /// </summary>
    [Test]
    public async Task A_template_save_writes_the_target_of_a_chartsheet_as_it_was_read()
    {
        using var source = new TemporaryFile(TempPath(".xlsx"));
        using var target = new TemporaryFile(TempPath(".xlsx"));
        File.WriteAllBytes(source.Path, Resource(@"Other\PivotTableReferenceFiles\ChartsheetAndPivotTable.xlsx")
            .RewritePart("xl/chartsheets/_rels/sheet1.xml.rels", xml => xml.Replace("</Relationships>",
                $"<Relationship Id=\"rIdUnparsable\" Type=\"{Hyperlink}\" Target=\"{Unparsable}\" TargetMode=\"External\"/></Relationships>",
                StringComparison.Ordinal)).ToArray());

        using (var wb = XLWorkbook.OpenFromTemplate(source.Path))
            wb.SaveAs(target.Path);

        await Assert.That(ExternalTargets(File.ReadAllBytes(target.Path))).IsEquivalentTo([Unparsable]);
    }

    /// <summary>
    /// A sheet copied from a loaded workbook takes its hyperlinks into a workbook whose first save
    /// writes a new package (#1118).
    /// </summary>
    [Test]
    public async Task A_new_workbook_writes_the_target_of_a_copied_sheet_as_it_was_read()
    {
        using var source = new MemoryStream(WithCellHyperlink());
        using var copied = new MemoryStream();

        using (var loaded = new XLWorkbook(source))
        using (var fresh = new XLWorkbook())
        {
            loaded.Worksheets.First().CopyTo(fresh, "C");
            fresh.SaveAs(copied);
        }

        await Assert.That(ExternalTargets(copied.ToArray())).IsEquivalentTo([Unparsable]);
    }

    public enum Failure
    {
        Validation,
        EmptyTable,
    }

    /// <summary>
    /// A save that fails after it opened the package still writes it. The targets must be as read
    /// all the same: a target written as its stand-in is a URI the next load reads as one, and so lost.
    /// </summary>
    [Test]
    [MatrixDataSource]
    public async Task A_save_that_fails_writes_the_target_as_it_was_read(Failure failure, Open open)
    {
        var bytes = WithHyperlinkAndUnknownRelationship();
        using var source = new TemporaryFile(TempPath(".xlsx"));
        File.WriteAllBytes(source.Path, bytes);
        using var sourceStream = new MemoryStream();
        sourceStream.Write(bytes);

        using (var wb = open switch
               {
                   Open.Lazy => new XLWorkbook(source.Path),
                   Open.Eager => new XLWorkbook(source.Path, new LoadOptions { EagerLoad = true }),
                   _ => new XLWorkbook(sourceStream),
               })
        {
            if (failure == Failure.Validation)
            {
                wb.Worksheet("S1").Cell("A1").Style.Alignment.Indent = 999;
                await Assert.That(() => wb.Save(new SaveOptions { ValidatePackage = true }))
                    .Throws<InvalidOperationException>();
            }
            else
            {
                wb.Worksheet("S1").Cell("C3").Value = 3;
                wb.Worksheet("S2").Row(2).Delete();
                await Assert.That(() => wb.Save()).Throws<EmptyTableException>();
            }
        }

        var saved = open == Open.Stream ? sourceStream.ToArray() : File.ReadAllBytes(source.Path);

        await Assert.That(string.Join(" ", ExternalTargets(saved))).IsEqualTo($"{Unparsable} {Unparsable}");
    }

    /// <summary>
    /// S1 holds a cell hyperlink and a relationship of a type XLibur does not know, both to
    /// <see cref="Unparsable"/>; S2 holds a table of one data row.
    /// </summary>
    private static byte[] WithHyperlinkAndUnknownRelationship()
    {
        const string placeholder = "http://example.com/placeholder";
        var package = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("S1");
            ws.Cell("A1").Value = "link";
            ws.Cell("A1").SetHyperlink(new XLHyperlink(new Uri(placeholder)));
            wb.AddWorksheet("S2").Cell("A1").InsertTable(new[] { new { Name = "a" } });
            wb.SaveAs(package);
        }

        return package.RewritePart("xl/worksheets/_rels/sheet1.xml.rels", xml => xml
            .Replace(placeholder, Unparsable, StringComparison.Ordinal)
            .Replace("</Relationships>",
                $"<Relationship Id=\"rIdUnknown\" Type=\"http://example.com/unknown\" Target=\"{Unparsable}\" TargetMode=\"External\"/></Relationships>",
                StringComparison.Ordinal)).ToArray();
    }

    private static string TempPath(string extension) =>
        Path.ChangeExtension(Path.Combine(Path.GetTempPath(), Path.GetRandomFileName()), extension);

    private static (byte[] Bytes, string Extension) Package(Shape shape) => shape switch
    {
        Shape.Plain => (WithWorkbookRelationship(NewWorkbook(), Hyperlink), ".xlsx"),
        Shape.MacroEnabled => (WithWorkbookRelationship(Resource(@"TryToLoad\FileWithButton.xlsm"), Hyperlink), ".xlsm"),
        Shape.Chartsheet => (WithWorkbookRelationship(
            Resource(@"Other\PivotTableReferenceFiles\ChartsheetAndPivotTable.xlsx"), Hyperlink), ".xlsx"),
        Shape.Strict => (WithWorkbookRelationship(
            Resource(@"TryToLoad\LO\xlsx\universal-content-strict.xlsx"), StrictHyperlink), ".xlsx"),
        Shape.TemplateNamedXlsx => (WithWorkbookRelationship(TemplateTyped(NewWorkbook()), Hyperlink), ".xlsx"),
        Shape.CellHyperlink => (WithCellHyperlink(), ".xlsx"),
        _ => throw new ArgumentOutOfRangeException(nameof(shape)),
    };

    private static MemoryStream NewWorkbook()
    {
        var package = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            wb.AddWorksheet().Cell("A1").Value = 1;
            wb.SaveAs(package);
        }

        return package;
    }

    private static MemoryStream Resource(string path)
    {
        var package = new MemoryStream();
        using (var resource = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(path)))
            resource.CopyTo(package);

        return package;
    }

    private static MemoryStream TemplateTyped(MemoryStream package) =>
        package.RewritePart("[Content_Types].xml", xml => xml.Replace(
            "spreadsheetml.sheet.main+xml", "spreadsheetml.template.main+xml", StringComparison.Ordinal));

    private static byte[] WithWorkbookRelationship(MemoryStream package, string type) =>
        package.RewritePart(WorkbookRels, xml => xml.Replace("</Relationships>",
            $"<Relationship Id=\"rIdUnparsable\" Type=\"{type}\" Target=\"{Unparsable}\" TargetMode=\"External\"/></Relationships>",
            StringComparison.Ordinal)).ToArray();

    private static byte[] WithCellHyperlink()
    {
        const string placeholder = "http://example.com/placeholder";
        var package = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = "link";
            ws.Cell("A1").SetHyperlink(new XLHyperlink(new Uri(placeholder)));
            wb.SaveAs(package);
        }

        return package.RewritePart("xl/worksheets/_rels/sheet1.xml.rels",
            xml => xml.Replace(placeholder, Unparsable, StringComparison.Ordinal)).ToArray();
    }

    private static List<string> ExternalTargets(byte[] package)
    {
        using var stream = new MemoryStream(package);
        using var archive = new System.IO.Compression.ZipArchive(stream);
        var targets = new List<string>();
        foreach (var entry in archive.Entries.Where(e => e.FullName.EndsWith(".rels", StringComparison.Ordinal)))
        {
            using var part = entry.Open();
            targets.AddRange(System.Xml.Linq.XDocument.Load(part).Root!.Elements()
                .Where(r => (string?)r.Attribute("TargetMode") == "External")
                .Select(r => (string)r.Attribute("Target")!));
        }

        return targets;
    }
}
