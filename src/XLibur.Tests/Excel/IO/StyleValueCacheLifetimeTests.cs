using System.IO;
using System.IO.Packaging;
using System.Linq;
using System.Threading.Tasks;
using DocumentFormat.OpenXml.Packaging;
using XLibur.Excel;
using XLibur.Excel.IO;

namespace XLibur.Tests.Excel.IO;

/// <summary>
/// A sheet's cells can be read after the load only if their styles can still be resolved then.
/// <see cref="StyleValueCache"/> decodes a <c>cellXfs</c> entry the first time a cell asks for it,
/// from the stylesheet the load read, and the load disposes its document when it ends.
/// </summary>
public class StyleValueCacheLifetimeTests
{
    [Test]
    public async Task Styles_resolve_after_the_document_they_were_read_from_is_disposed()
    {
        var file = WorkbookWithStyles();

        var whileOpen = ResolveEveryCellFormat(file, disposeFirst: false);
        var afterDispose = ResolveEveryCellFormat(file, disposeFirst: true);

        // Style values are interned, so the same style is the same object.
        await Assert.That(whileOpen.Distinct().Count()).IsGreaterThanOrEqualTo(6);
        await Assert.That(afterDispose.Length).IsEqualTo(whileOpen.Length);
        for (var i = 0; i < whileOpen.Length; i++)
        {
            await Assert.That(ReferenceEquals(afterDispose[i], whileOpen[i])).IsTrue()
                .Because($"cellXfs[{i}] must decode to the same style once the document is gone.");
        }
    }

    /// <summary>
    /// Resolves each <c>cellXfs</c> index through a cache made as the load makes it. With
    /// <paramref name="disposeFirst"/>, nothing is resolved until the document, its package and the
    /// stream under them are disposed, so every style is decoded without them.
    /// </summary>
    private static XLStyleValue[] ResolveEveryCellFormat(byte[] file, bool disposeFirst)
    {
        var stream = new MemoryStream(file, writable: false);
        var package = Package.Open(stream, FileMode.Open, FileAccess.Read);
        var document = SpreadsheetDocument.Open(package);
        try
        {
            var stylesheet = document.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
            var cache = new StyleValueCache(StylesheetData.From(stylesheet));
            var count = stylesheet.CellFormats!.ChildElements.Count;

            if (disposeFirst)
                Dispose(document, package, stream);

            return Enumerable.Range(0, count).Select(cache.Resolve).ToArray();
        }
        finally
        {
            Dispose(document, package, stream);
        }
    }

    private static void Dispose(SpreadsheetDocument document, Package package, Stream stream)
    {
        document.Dispose();
        package.Close();
        stream.Dispose();
    }

    private static byte[] WorkbookWithStyles()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Styles");

        ws.Cell("A1").Style.Font.Bold = true;
        ws.Cell("A2").Style.Font.SetFontName("Courier New").Font.SetFontSize(14).Font.SetFontColor(XLColor.Red);
        ws.Cell("A3").Style.Fill.BackgroundColor = XLColor.Yellow;
        ws.Cell("A4").Style.Border.SetOutsideBorder(XLBorderStyleValues.Thick).Border.SetOutsideBorderColor(XLColor.Blue);
        ws.Cell("A5").Style.NumberFormat.Format = "0.000\" kg\"";
        ws.Cell("A6").Style.NumberFormat.NumberFormatId = 14;
        ws.Cell("A7").Style.Alignment.SetHorizontal(XLAlignmentHorizontalValues.Center).Alignment.SetWrapText();
        ws.Cell("A8").Style.Protection.SetLocked(false).Protection.SetHidden();
        for (var row = 1; row <= 8; row++)
            ws.Cell(row, 1).Value = row;

        using var stream = new MemoryStream();
        wb.SaveAs(stream);
        return stream.ToArray();
    }
}
