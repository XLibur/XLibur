using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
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

    [Test]
    public async Task The_chain_lists_each_formula_cell_by_sheet_and_an_array_formula_cell_by_cell()
    {
        using var wb = new XLWorkbook();
        var one = wb.AddWorksheet("One");
        one.Cell("A1").FormulaA1 = "1+1";
        one.Range("B2:C3").FormulaArrayA1 = "A1*2";
        wb.AddWorksheet("Values").Cell("A1").Value = 1;
        wb.AddWorksheet("Three").Cell("XFD1048576").FormulaA1 = "One!A1";

        using var saved = new MemoryStream();
        wb.SaveAs(saved);

        await Assert.That(CalculationChainXml(saved)).IsEqualTo(
            """<?xml version="1.0" encoding="utf-8"?><calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">"""
            + """<c r="A1" i="1" /><c r="B2" i="1" a="1" /><c r="B2" i="1" /><c r="C2" i="1" /><c r="B3" i="1" /><c r="C3" i="1" />"""
            + """<c r="XFD1048576" i="3" /></calcChain>""");
    }

    [Test]
    public async Task A_chain_of_many_formulas_lists_every_one_in_order()
    {
        const int rows = 6000;
        using var wb = new XLWorkbook();
        foreach (var name in new[] { "One", "Two" })
        {
            var ws = wb.AddWorksheet(name);
            for (var row = 1; row <= rows; row++)
            {
                ws.Cell(row, 2).FormulaA1 = $"A{row}*2";
                ws.Cell(row, 28).FormulaA1 = $"A{row}*3";
            }
        }

        using var saved = new MemoryStream();
        wb.SaveAs(saved);

        var expected = string.Concat(Enumerable.Range(1, 2).SelectMany(sheet =>
            Enumerable.Range(1, rows).Select(row => $"""<c r="B{row}" i="{sheet}" /><c r="AB{row}" i="{sheet}" />""")));
        await Assert.That(CalculationChainXml(saved) == """<?xml version="1.0" encoding="utf-8"?><calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">"""
            + expected + "</calcChain>").IsTrue();
    }

    [Test]
    public async Task A_workbook_without_formulas_has_no_calculation_chain()
    {
        using var wb = new XLWorkbook();
        wb.AddWorksheet("Sheet1").Cell("A1").Value = 1;

        using var saved = new MemoryStream();
        wb.SaveAs(saved);

        using var zip = new ZipArchive(saved, ZipArchiveMode.Read);
        await Assert.That(zip.GetEntry("xl/calcChain.xml")).IsNull();
    }

    private static string CalculationChainXml(MemoryStream saved)
    {
        saved.Position = 0;
        using var zip = new ZipArchive(saved, ZipArchiveMode.Read, leaveOpen: true);
        using var part = zip.GetEntry("xl/calcChain.xml")!.Open();
        using var bytes = new MemoryStream();
        part.CopyTo(bytes);
        return Encoding.UTF8.GetString(bytes.ToArray());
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
