using System.IO.Compression;
using System.Text;
using XLibur.Operations.Workbooks;

namespace XLibur.Operations.Tests;

public class WorkbookLoaderTests
{
    /// <summary>
    /// A load leaves the cells of a plain sheet unread until something reads one. The loader reads
    /// them, so a cell that cannot be read is refused as input, not by a later operation.
    /// </summary>
    [Test]
    public async Task A_malformed_cell_in_a_plain_sheet_is_unreadable_input()
    {
        var package = WithSheetXml(PlainWorkbook(), xml => xml.Replace(" r=\"A1\"", " r=\"A1\" t=\"zz\"", StringComparison.Ordinal));

        await Expect.Refused(() => WorkbookLoader.Load(package, "malformed.xlsx", Limits.Default, recalculate: false),
            ErrorKind.BadInput, "unreadable_workbook");
    }

    private static byte[] PlainWorkbook()
    {
        using var workbook = WorkbookLoader.Create();
        var sheet = workbook.AddWorksheet("Data");
        sheet.Cell("A1").Value = 1;
        sheet.Cell("A2").Value = 2;
        using var saved = new MemoryStream();
        workbook.SaveAs(saved);
        return saved.ToArray();
    }

    private static byte[] WithSheetXml(byte[] package, Func<string, string> rewrite)
    {
        using var buffer = new MemoryStream();
        buffer.Write(package);
        using (var archive = new ZipArchive(buffer, ZipArchiveMode.Update, leaveOpen: true))
        {
            var entry = archive.GetEntry("xl/worksheets/sheet1.xml") ?? throw new InvalidOperationException("No sheet1.xml.");
            string xml;
            using (var reader = new StreamReader(entry.Open(), Encoding.UTF8))
                xml = reader.ReadToEnd();

            var rewritten = rewrite(xml);
            if (rewritten == xml)
                throw new InvalidOperationException("The rewrite changed nothing.");

            entry.Delete();
            using var writer = new StreamWriter(archive.CreateEntry("xl/worksheets/sheet1.xml").Open(), new UTF8Encoding(false));
            writer.Write(rewritten);
        }

        return buffer.ToArray();
    }
}
