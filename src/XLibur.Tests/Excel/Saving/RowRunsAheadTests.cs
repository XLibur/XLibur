using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.Saving;

/// <summary>
/// Pool threads write the rows of a large sheet. The file must be the one the saving thread writes on
/// its own, which is how a save that evaluates formulas writes a sheet with a formula.
/// </summary>
public class RowRunsAheadTests
{
    private const int Rows = 9000;

    [Test]
    [Arguments("plain")]
    [Arguments("formulas")]
    [Arguments("formulaColumns")]
    [Arguments("formulaDates1904")]
    [Arguments("specialFormulas")]
    [Arguments("rowAttributes")]
    [Arguments("specialCells")]
    [Arguments("sparse")]
    [Arguments("wide")]
    [Arguments("dates1904")]
    public async Task ASheetWrittenInRunsIsTheSameAsOneWrittenInOrder(string content)
    {
        var inRuns = SheetXml(content, evaluate: false);
        var inOrder = SheetXml(content, evaluate: true);

        await Assert.That(inRuns.AsSpan().SequenceEqual(inOrder)).IsTrue();
    }

    [Test]
    public async Task AFormulaWithAnOldResultIsWrittenWithoutIt()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        for (var row = 1; row <= Rows; row++)
        {
            ws.Cell(row, 1).Value = row;
            ws.Cell(row, 2).FormulaA1 = $"A{row}*2";
        }

        wb.RecalculateAllFormulas();
        ws.Cell(5000, 1).Value = 1;

        var xml = Encoding.UTF8.GetString(SavedSheetXml(wb, evaluate: false));

        await Assert.That(xml).Contains("""<c r="B4999"><f>A4999*2</f><v>9998</v></c>""");
        await Assert.That(xml).Contains("""<c r="B5000"><f>A5000*2</f></c>""");
    }

    private static void Fill(XLWorkbook wb, IXLWorksheet ws, string content)
    {
        if (content == "sparse")
        {
            foreach (var row in new[] { 2, 3, 5000, 400_000, 400_001, XLHelper.MaxRowNumber })
                ws.Cell(row, 1 + row % 3).Value = row;
            return;
        }

        if (content == "wide")
        {
            for (var row = 1; row <= 200; row++)
            {
                for (var column = 1; column <= 300; column++)
                    ws.Cell(row, column).Value = row * column;
            }

            return;
        }

        wb.Use1904DateSystem = content is "dates1904" or "formulaDates1904";
        for (var row = 1; row <= Rows; row++)
        {
            ws.Cell(row, 1).Value = $"text {row % 1000}";
            ws.Cell(row, 2).Value = row / 7d;
            ws.Cell(row, 3).Value = new DateTime(2024, 1, 1).AddDays(row % 400);
            ws.Cell(row, 4).Value = row % 2 == 0;
        }

        switch (content)
        {
            case "formulas":
                foreach (var row in new[] { 1, 2, 3000, 3277, 3278, 6554, 6555, Rows })
                    ws.Cell(row, 6).FormulaA1 = $"B{row}*2";
                break;
            case "formulaColumns":
                for (var row = 1; row <= Rows; row++)
                {
                    ws.Cell(row, 6).FormulaA1 = $"B{row}*1.1";
                    ws.Cell(row, 7).FormulaA1 = $"IF(D{row},A{row}&\" <&_x0041_>\",\"\")";
                    ws.Cell(row, 8).FormulaA1 = $"NOT(D{row})";
                }

                ws.Range(1, 6, Rows, 6).Style.Font.Bold = true;
                break;
            case "formulaDates1904":
                for (var row = 1; row <= Rows; row++)
                {
                    ws.Cell(row, 6).FormulaA1 = $"C{row}+1";
                    ws.Cell(row, 6).Style.DateFormat.Format = "yyyy-mm-dd";
                }

                break;
            case "specialFormulas":
                for (var row = 1; row <= Rows; row++)
                    ws.Cell(row, 6).FormulaA1 = $"B{row}*2";
                ws.Cell(100, 6).FormulaA1 = "1/0";
                ws.Cell(3277, 6).FormulaA1 = "F3277+1";
                ws.Range(5000, 7, 5002, 7).FormulaArrayA1 = "B5000:B5002*2";
                ws.Cell(7000, 8).SetDynamicFormulaA1("B1:B3*2");
                break;
            case "rowAttributes":
                foreach (var row in new[] { 1, 40, 41, 3277, 3278, 6000, Rows, Rows + 5, Rows + 9 })
                    ws.Row(row).Height = 30;
                ws.Row(4000).Hide();
                ws.Row(7000).Style.Font.Bold = true;
                ws.Row(7500).Delete();
                ws.Column(2).Style.Font.Italic = true;
                break;
            case "specialCells":
                ws.Cell(10, 1).Value = XLError.DivisionByZero;
                ws.Cell(3277, 4).Value = Blank.Value;
                ws.Cell(3277, 4).Style.Fill.BackgroundColor = XLColor.Red;
                ws.Cell(5000, 1).ShareString = false;
                ws.Cell(5001, 1).GetRichText().AddText("rich").SetBold();
                ws.Cell(8000, 3).Value = TimeSpan.FromHours(30);
                ws.Range(6000, 1, 6100, 4).Clear();
                break;
        }
    }

    private static byte[] SheetXml(string content, bool evaluate)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        Fill(wb, ws, content);
        ws.Cell(1, 5).FormulaA1 = "1+1";
        wb.RecalculateAllFormulas();
        return SavedSheetXml(wb, evaluate);
    }

    private static byte[] SavedSheetXml(XLWorkbook wb, bool evaluate)
    {
        using var saved = new MemoryStream();
        wb.SaveAs(saved, new SaveOptions { EvaluateFormulasBeforeSaving = evaluate });
        using var zip = new ZipArchive(saved, ZipArchiveMode.Read);
        using var sheet = zip.Entries.Single(entry => entry.FullName.EndsWith("sheet1.xml", StringComparison.Ordinal)).Open();
        using var xml = new MemoryStream();
        sheet.CopyTo(xml);
        return xml.ToArray();
    }
}
