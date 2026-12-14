using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Threading.Tasks;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using XLibur.Excel;

namespace XLibur.Tests.Excel.Saving;

public class CalculationChainSaveTests
{
    [Test]
    public async Task A_save_writes_the_calculation_chain_without_reading_the_one_the_file_had()
    {
        var package = WithUnreadableCalculationChain();
        using var wb = new XLWorkbook(new MemoryStream(package));
        wb.Worksheet("Sheet1").Cell("B1").Value = 5;

        using var saved = new MemoryStream();
        wb.SaveAs(saved);

        await Assert.That(ChainedCells(saved)).IsEquivalentTo(["A1"]);
    }

    private static byte[] WithUnreadableCalculationChain()
    {
        using var package = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("Sheet1");
            ws.Cell("A1").FormulaA1 = "1+1";
            ws.Cell("B1").FormulaA1 = "A1*2";
            wb.SaveAs(package);
        }

        using (var zip = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true))
        {
            zip.GetEntry("xl/calcChain.xml")!.Delete();
            using var writer = new StreamWriter(zip.CreateEntry("xl/calcChain.xml").Open());
            writer.Write("""<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="A1" i="1""");
        }

        return package.ToArray();
    }

    private static string[] ChainedCells(MemoryStream saved)
    {
        saved.Position = 0;
        using var document = SpreadsheetDocument.Open(saved, false);
        return document.WorkbookPart!.CalculationChainPart!.CalculationChain!
            .Elements<CalculationCell>()
            .Select(c => c.CellReference!.Value!)
            .ToArray();
    }
}
