using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.ExceptionServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using XLibur.Excel;
using XLibur.Excel.IO;
using XLibur.Tests.Utils;

namespace XLibur.Tests.Excel.Loading;

/// <summary>
/// A package whose parts relate to one another in a chain longer than 128 parts is refused when it
/// is opened. The SDK walks such a chain by recursion when it clones a template and when a save
/// looks for the parts a part reaches, and a long chain overflowed the stack there (#1109).
/// </summary>
public class PartChainLoadingTests
{
    private const int Limit = 128;

    private const string ChainType = "http://example.org/chain";

    public enum OpenPath
    {
        Deferred,
        Eager,
        File,
        Template,

        /// <summary>A relationship target that is no URI, which sends the open through the SDK's own copy of the package.</summary>
        MalformedUri,
    }

    /// <summary>The workbook part is the first part of the chain, so a chain hung off it of one part fewer is at the limit.</summary>
    [Test]
    [MatrixDataSource]
    public async Task A_chain_at_the_limit_opens_and_saves(OpenPath path)
    {
        var package = WithChain(Limit - 1, malformedUri: path == OpenPath.MalformedUri);
        using var file = new TemporaryFile();
        using var saved = new MemoryStream();

        using (var wb = Open(package, path, file.Path))
        {
            wb.Worksheets.First().Cell("B2").Value = 2;
            wb.SaveAs(saved);
        }

        using var reloaded = new XLWorkbook(saved);
        await Assert.That(reloaded.Worksheets.First().Cell("B2").Value).IsEqualTo(2);
    }

    [Test]
    [MatrixDataSource]
    public async Task A_chain_past_the_limit_is_refused(OpenPath path)
    {
        var package = WithChain(Limit, malformedUri: path == OpenPath.MalformedUri);
        using var file = new TemporaryFile();

        await Assert.That(() =>
        {
            using var wb = Open(package, path, file.Path);
            _ = wb.Worksheets.First().Cell("A1").Value;
        }).Throws<PartStructureException>();
    }

    /// <summary>
    /// The chains of the issue, on a thread with a 256 KB stack: a template open, and a save of a
    /// workbook loaded from a stream, each overflowed the stack.
    /// </summary>
    [Test]
    [Arguments(OpenPath.Template)]
    [Arguments(OpenPath.Deferred)]
    public async Task A_long_chain_is_refused_rather_than_overflowing_the_stack(OpenPath path)
    {
        var package = WithChain(2_000, malformedUri: false);
        using var file = new TemporaryFile();

        await Assert.That(() => OnSmallStack(() =>
        {
            using var wb = Open(package, path, file.Path);
            wb.Worksheets.First().Cell("B2").Value = 2;
            wb.SaveAs(new MemoryStream());
        })).Throws<PartStructureException>();
    }

    private static XLWorkbook Open(byte[] package, OpenPath path, string file)
    {
        switch (path)
        {
            case OpenPath.Deferred:
            case OpenPath.MalformedUri:
                return new XLWorkbook(new MemoryStream(package));
            case OpenPath.Eager:
                return new XLWorkbook(new MemoryStream(package), new LoadOptions { EagerLoad = true });
            case OpenPath.File:
                File.WriteAllBytes(file, package);
                return new XLWorkbook(file);
            case OpenPath.Template:
                File.WriteAllBytes(file, package);
                return XLWorkbook.OpenFromTemplate(file);
            default:
                throw new ArgumentOutOfRangeException(nameof(path));
        }
    }

    /// <summary>
    /// A workbook whose workbook part relates to <c>xl/chain/p0.chain</c>, each part of which relates
    /// to the next, <paramref name="length"/> parts in all.
    /// </summary>
    private static byte[] WithChain(int length, bool malformedUri)
    {
        var package = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            wb.AddWorksheet().Cell("A1").Value = 1;
            wb.SaveAs(package);
        }

        var unparsable = malformedUri
            ? "<Relationship Id=\"rIdBad\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink\" " +
              "Target=\"http://[bad\" TargetMode=\"External\"/>"
            : "";
        package.RewritePart("xl/_rels/workbook.xml.rels", xml => xml.Replace("</Relationships>",
            Link("chain/p0.chain") + unparsable + "</Relationships>", StringComparison.Ordinal));
        package.RewritePart("[Content_Types].xml", xml => xml.Replace("</Types>",
            "<Default Extension=\"chain\" ContentType=\"application/xml\"/></Types>", StringComparison.Ordinal));

        package.Position = 0;
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true))
        {
            for (var i = 0; i < length; i++)
            {
                Write(archive, $"xl/chain/p{i}.chain", "<a/>");
                if (i + 1 < length)
                {
                    Write(archive, $"xl/chain/_rels/p{i}.chain.rels",
                        "<?xml version=\"1.0\" encoding=\"utf-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                        Link($"p{i + 1}.chain") + "</Relationships>");
                }
            }
        }

        return package.ToArray();
    }

    private static string Link(string target) =>
        $"<Relationship Id=\"rIdChain\" Type=\"{ChainType}\" Target=\"{target}\"/>";

    private static void Write(ZipArchive archive, string name, string content)
    {
        using var stream = archive.CreateEntry(name).Open();
        stream.Write(Encoding.UTF8.GetBytes(content));
    }

    /// <summary>Runs <paramref name="action"/> on a thread with a 256 KB stack.</summary>
    private static int OnSmallStack(Action action)
    {
        ExceptionDispatchInfo? failure = null;
        var thread = new Thread(() =>
        {
            try
            {
                action();
            }
            catch (Exception e)
            {
                failure = ExceptionDispatchInfo.Capture(e);
            }
        }, maxStackSize: 256 * 1024);
        thread.Start();
        thread.Join();
        failure?.Throw();
        return 0;
    }
}
