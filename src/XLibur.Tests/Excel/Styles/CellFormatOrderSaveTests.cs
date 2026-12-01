using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Xml.Linq;
using XLibur.Excel;
using XLibur.Tests.Utils;

namespace XLibur.Tests.Excel.Styles;

/// <summary>
/// A new workbook's <c>cellXfs</c> start with the default style, then hold each other style once, in
/// the order the sheet, its columns, its rows and then its cells, row by row, first use it.
/// </summary>
public class CellFormatOrderSaveTests
{
    private static readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    [Test]
    public async Task Cell_formats_follow_the_order_columns_rows_and_cells_first_use_them()
    {
        using var saved = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet();
            ws.Column(7).Style.Fill.BackgroundColor = XLColor.Red;
            ws.Row(9).Style.Font.Bold = true;
            ws.Cell("B2").Style.Font.Italic = true;
            ws.Cell("D2").Style.Border.BottomBorder = XLBorderStyleValues.Dashed;
            ws.Cell("A3").Style.Font.FontSize = 14;
            ws.Cell("A4").Style.Font.Italic = true;
            ws.Cell("E6").Style.Font.Underline = XLFontUnderlineValues.Single;
            ws.Cell("C6").Value = "no style of its own";
            wb.SaveAs(saved);
        }

        var sheet = XDocument.Parse(saved.Sheet1Xml());
        var column = sheet.Descendants(Main + "col").Single(c => (int)c.Attribute("min")! <= 7 && (int)c.Attribute("max")! >= 7);
        var row = sheet.Descendants(Main + "row").Single(r => (string?)r.Attribute("r") == "9");

        await Assert.That((int)column.Attribute("style")!).IsEqualTo(1);
        await Assert.That((int)row.Attribute("s")!).IsEqualTo(2);
        await Assert.That(StyleIndex(sheet, "B2")).IsEqualTo(3);
        await Assert.That(StyleIndex(sheet, "D2")).IsEqualTo(4);
        await Assert.That(StyleIndex(sheet, "A3")).IsEqualTo(5);
        await Assert.That(StyleIndex(sheet, "A4")).IsEqualTo(3);
        await Assert.That(StyleIndex(sheet, "C6")).IsEqualTo(0);
        await Assert.That(StyleIndex(sheet, "E6")).IsEqualTo(6);
        // Where the styled row meets the styled column, the cell holds both styles (#1030).
        await Assert.That(StyleIndex(sheet, "G9")).IsEqualTo(7);

        var cellXfs = XDocument.Parse(saved.ReadPart("xl/styles.xml")).Root!
            .Element(Main + "cellXfs")!.Elements(Main + "xf");
        await Assert.That(cellXfs.Count()).IsEqualTo(8);
    }

    [Test]
    public async Task A_loaded_cell_in_a_styled_column_keeps_the_columns_style()
    {
        using var source = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet();
            ws.Column(2).Style.Font.Italic = true;
            ws.Cell("B2").Value = 1;
            wb.SaveAs(source);
        }

        using var saved = new MemoryStream();
        using (var wb = new XLWorkbook(source))
        {
            wb.Worksheet(1).Cell("C5").Value = 2;
            wb.SaveAs(saved);
        }

        using var reloaded = new XLWorkbook(saved);
        await Assert.That(reloaded.Worksheet(1).Cell("B2").Style.Font.Italic).IsTrue();
        await Assert.That(reloaded.Worksheet(1).Cell("C5").Style.Font.Italic).IsFalse();
    }

    [Test]
    public async Task A_style_repeated_in_a_run_and_used_again_later_keeps_its_first_place()
    {
        using var saved = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet();
            ws.Range("A1:C1").Style.Font.Italic = true;
            ws.Range("D1:E1").Style.Font.Bold = true;
            ws.Cell("F1").Style.Font.Italic = true;
            ws.Range("A2:B2").Style.Font.FontSize = 14;
            ws.Cell("C2").Style.Font.Bold = true;
            var second = wb.AddWorksheet();
            second.Cell("A1").Style.Font.FontSize = 14;
            second.Cell("A2").Style.Font.Strikethrough = true;
            wb.SaveAs(saved);
        }

        var sheet = XDocument.Parse(saved.Sheet1Xml());
        await Assert.That(StyleIndex(sheet, "C1")).IsEqualTo(1);
        await Assert.That(StyleIndex(sheet, "D1")).IsEqualTo(2);
        await Assert.That(StyleIndex(sheet, "F1")).IsEqualTo(1);
        await Assert.That(StyleIndex(sheet, "B2")).IsEqualTo(3);
        await Assert.That(StyleIndex(sheet, "C2")).IsEqualTo(2);

        var secondSheet = XDocument.Parse(saved.ReadPart("xl/worksheets/sheet2.xml"));
        await Assert.That(StyleIndex(secondSheet, "A1")).IsEqualTo(3);
        await Assert.That(StyleIndex(secondSheet, "A2")).IsEqualTo(4);
        await Assert.That(CellXfCount(saved)).IsEqualTo(5);
    }

    /// <summary>
    /// The styles are read from the cells as they are at each save, so a style first used between
    /// two saves of the same workbook gets its <c>cellXf</c> in the second.
    /// </summary>
    [Test]
    public async Task A_style_first_used_after_a_save_gets_a_cell_format_on_the_next_save()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("B2").Style.Font.Bold = true;
        using var first = new MemoryStream();
        wb.SaveAs(first);
        await Assert.That(CellXfCount(first)).IsEqualTo(2);

        ws.Row(1).InsertRowsAbove(2);
        ws.Cell("B9").Style.Font.Italic = true;
        using var second = new MemoryStream();
        wb.SaveAs(second);

        var sheet = XDocument.Parse(second.Sheet1Xml());
        await Assert.That(StyleIndex(sheet, "B4")).IsEqualTo(1);
        await Assert.That(StyleIndex(sheet, "B9")).IsEqualTo(2);
        await Assert.That(CellXfCount(second)).IsEqualTo(3);
    }

    private static int CellXfCount(Stream saved) =>
        XDocument.Parse(saved.ReadPart("xl/styles.xml")).Root!.Element(Main + "cellXfs")!.Elements(Main + "xf").Count();

    private static int StyleIndex(XDocument sheet, string cellReference)
    {
        var cell = sheet.Descendants(Main + "c").Single(c => (string?)c.Attribute("r") == cellReference);
        return (int?)cell.Attribute("s") ?? 0;
    }
}
