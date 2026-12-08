using System;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using XLibur.Excel;
using XLibur.Tests.Utils;

namespace XLibur.Tests.Excel.Loading;

/// <summary>
/// A template open reads the template without the copy the SDK makes of a package it opens to
/// read, as a plain open does (#1124). A package the SDK has to repair still goes through that
/// copy, which the SDK deletes when the open ends, whether it succeeds or fails (#1105).
/// </summary>
public class TemplateTempFileTests
{
    [Test]
    public async Task A_template_opens_without_a_temporary_folder()
    {
        using var file = new TemporaryFile();
        File.WriteAllBytes(file.Path, Template(malformedUri: false));

        using var wb = WithTemporaryFolder(Path.Combine(Path.GetTempPath(), Path.GetRandomFileName(), "missing"),
            () => XLWorkbook.OpenFromTemplate(file.Path));

        await Assert.That(wb.Worksheets.First().Cell("A1").Value).IsEqualTo(1);
    }

    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task A_template_open_leaves_no_temporary_file(bool refused)
    {
        using var file = new TemporaryFile();
        File.WriteAllBytes(file.Path, Template(malformedUri: true, deepStyles: refused));
        var folder = Directory.CreateTempSubdirectory().FullName;
        try
        {
            WithTemporaryFolder(folder, () =>
            {
                try
                {
                    using var wb = XLWorkbook.OpenFromTemplate(file.Path);
                    _ = wb.Worksheets.Count;
                }
                catch (XLibur.Excel.IO.PartStructureException) when (refused)
                {
                    // The open this case is about.
                }

                return 0;
            });

            await Assert.That(Directory.EnumerateFileSystemEntries(folder)).IsEmpty();
            await Assert.That(() => File.Delete(file.Path)).ThrowsNothing();
        }
        finally
        {
            Directory.Delete(folder, recursive: true);
        }
    }

    /// <summary>Runs <paramref name="action"/> with <see cref="Path.GetTempPath"/> at <paramref name="folder"/>.</summary>
    private static T WithTemporaryFolder<T>(string folder, Func<T> action)
    {
        var tmp = Environment.GetEnvironmentVariable("TMP");
        var temp = Environment.GetEnvironmentVariable("TEMP");
        var tmpDir = Environment.GetEnvironmentVariable("TMPDIR");
        Environment.SetEnvironmentVariable("TMP", folder);
        Environment.SetEnvironmentVariable("TEMP", folder);
        Environment.SetEnvironmentVariable("TMPDIR", folder);
        try
        {
            return action();
        }
        finally
        {
            Environment.SetEnvironmentVariable("TMP", tmp);
            Environment.SetEnvironmentVariable("TEMP", temp);
            Environment.SetEnvironmentVariable("TMPDIR", tmpDir);
        }
    }

    private static byte[] Template(bool malformedUri, bool deepStyles = false)
    {
        var package = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            wb.AddWorksheet().Cell("A1").Value = 1;
            wb.SaveAs(package);
        }

        if (malformedUri)
        {
            package.RewritePart("xl/_rels/workbook.xml.rels", xml => xml.Replace("</Relationships>",
                "<Relationship Id=\"rIdBad\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink\" " +
                "Target=\"http://[bad\" TargetMode=\"External\"/></Relationships>", StringComparison.Ordinal));
        }

        if (deepStyles)
        {
            package.RewritePart("xl/styles.xml", xml =>
            {
                var rootEnd = xml.LastIndexOf("</", StringComparison.Ordinal);
                return xml[..rootEnd] + string.Concat(Enumerable.Repeat("<deep>", 200)) +
                       string.Concat(Enumerable.Repeat("</deep>", 200)) + xml[rootEnd..];
            });
        }

        return package.ToArray();
    }
}
