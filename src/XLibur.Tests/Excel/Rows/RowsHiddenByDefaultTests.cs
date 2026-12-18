using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using XLibur.Excel;

namespace XLibur.Tests.Excel.Rows;

/// <summary>
/// <see cref="IXLWorksheet.RowsHiddenByDefault"/> is Excel's <c>sheetFormatPr/@zeroHeight</c>: the
/// rows a sheet does not write are hidden, so hiding the rows below the data costs one attribute (#1444).
/// </summary>
public class RowsHiddenByDefaultTests
{
    private static XElement SheetXml(Stream xlsx, string sheetName = "Sheet1")
    {
        xlsx.Position = 0;
        using var doc = SpreadsheetDocument.Open(xlsx, isEditable: false);
        var workbookPart = doc.WorkbookPart!;
        var sheet = workbookPart.Workbook!.Descendants<DocumentFormat.OpenXml.Spreadsheet.Sheet>()
            .Single(s => s.Name == sheetName);
        using var stream = workbookPart.GetPartById(sheet.Id!.Value!).GetStream();
        return XDocument.Load(stream).Root!;
    }

    private static XElement SheetFormatPr(XElement sheet) => sheet.Element(sheet.Name.Namespace + "sheetFormatPr")!;

    private static XElement[] Rows(XElement sheet) => sheet.Descendants(sheet.Name.Namespace + "row").ToArray();

    [Test]
    public async Task Hiding_rows_by_default_writes_zeroHeight_and_only_the_rows_with_data()
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("Sheet1");
            for (var r = 1; r <= 2004; r++)
                ws.Cell(r, 1).Value = r;
            ws.RowsHiddenByDefault = true;
            wb.SaveAs(ms);
        }

        var sheet = SheetXml(ms);
        await Assert.That(SheetFormatPr(sheet).Attribute("zeroHeight")?.Value).IsEqualTo("1");
        var rows = Rows(sheet);
        await Assert.That(rows.Select(r => (int)r.Attribute("r")!)).IsEquivalentTo(Enumerable.Range(1, 2004));
        await Assert.That(rows.Any(r => r.Attribute("hidden") is not null)).IsFalse();
    }

    [Test]
    public async Task A_sheet_that_does_not_hide_rows_by_default_writes_no_zeroHeight()
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            wb.AddWorksheet("Sheet1").Cell("A1").Value = "x";
            wb.SaveAs(ms);
        }

        await Assert.That(SheetFormatPr(SheetXml(ms)).Attribute("zeroHeight")).IsNull();
    }

    [Test]
    public async Task An_empty_row_the_sheet_holds_is_written_and_shown()
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("Sheet1");
            ws.Cell("A1").Value = "x";
            ws.RowsHiddenByDefault = true;
            ws.Row(5).Unhide();
            wb.SaveAs(ms);
        }

        var rows = Rows(SheetXml(ms));
        await Assert.That(rows.Select(r => (int)r.Attribute("r")!)).IsEquivalentTo([1, 5]);
        await Assert.That(rows.Any(r => r.Attribute("hidden") is not null)).IsFalse();
    }

    [Test]
    public async Task A_hidden_row_with_data_stays_hidden()
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("Sheet1");
            ws.Cell("A1").Value = "shown";
            ws.Cell("A2").Value = "hidden";
            ws.Row(2).Hide();
            ws.RowsHiddenByDefault = true;
            wb.SaveAs(ms);
        }

        var row2 = Rows(SheetXml(ms)).Single(r => (int)r.Attribute("r")! == 2);
        await Assert.That(row2.Attribute("hidden")?.Value).IsEqualTo("1");
    }

    [Test]
    public async Task The_setting_survives_a_load_and_a_resave()
    {
        using var first = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("Sheet1");
            ws.Cell("A1").Value = "x";
            ws.RowsHiddenByDefault = true;
            wb.SaveAs(first);
        }

        first.Position = 0;
        using var second = new MemoryStream();
        using (var wb = new XLWorkbook(first))
        {
            var ws = wb.Worksheet("Sheet1");
            await Assert.That(ws.RowsHiddenByDefault).IsTrue();
            ws.Cell("A2").Value = "y";
            wb.SaveAs(second);
        }

        var sheet = SheetXml(second);
        await Assert.That(SheetFormatPr(sheet).Attribute("zeroHeight")?.Value).IsEqualTo("1");
        await Assert.That(Rows(sheet).Select(r => (int)r.Attribute("r")!)).IsEquivalentTo([1, 2]);
    }

    [Test]
    public async Task Turning_the_setting_off_removes_zeroHeight_from_a_loaded_file()
    {
        using var first = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("Sheet1");
            ws.Cell("A1").Value = "x";
            ws.RowsHiddenByDefault = true;
            wb.SaveAs(first);
        }

        first.Position = 0;
        using var second = new MemoryStream();
        using (var wb = new XLWorkbook(first))
        {
            wb.Worksheet("Sheet1").RowsHiddenByDefault = false;
            wb.SaveAs(second);
        }

        await Assert.That(SheetFormatPr(SheetXml(second)).Attribute("zeroHeight")).IsNull();
    }

    [Test]
    public async Task A_loaded_sheet_reports_the_rows_Excel_hides_as_hidden_and_keeps_them_hidden()
    {
        using var first = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("Sheet1");
            ws.Cell("A1").Value = "x";
            ws.RowsHiddenByDefault = true;
            wb.SaveAs(first);
        }

        first.Position = 0;
        using var second = new MemoryStream();
        using (var wb = new XLWorkbook(first))
        {
            var ws = wb.Worksheet("Sheet1");
            await Assert.That(ws.Row(2005).IsHidden).IsTrue();
            await Assert.That(ws.Row(1).IsHidden).IsFalse();
            wb.SaveAs(second);
        }

        var rows = Rows(SheetXml(second));
        await Assert.That(rows.Where(r => r.Attribute("hidden") is null).Select(r => (int)r.Attribute("r")!))
            .IsEquivalentTo([1]);
    }

    [Test]
    public async Task A_row_with_cells_is_shown_and_an_empty_row_is_hidden()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        ws.RowsHiddenByDefault = true;
        ws.Cell("A3").Value = "x";

        await Assert.That(ws.Row(3).IsHidden).IsFalse();
        await Assert.That(ws.Row(4).IsHidden).IsTrue();
    }

    [Test]
    public async Task Hiding_the_rows_to_the_last_row_hides_them_by_default()
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("Sheet1");
            for (var r = 1; r <= 2004; r++)
                ws.Cell(r, 1).Value = r;
            ws.Rows(2005, XLHelper.MaxRowNumber).Hide();

            await Assert.That(ws.RowsHiddenByDefault).IsTrue();
            await Assert.That(ws.Row(2005).IsHidden).IsTrue();
            await Assert.That(ws.Row(XLHelper.MaxRowNumber).IsHidden).IsTrue();
            await Assert.That(ws.Row(2004).IsHidden).IsFalse();
            wb.SaveAs(ms);
        }

        var sheet = SheetXml(ms);
        await Assert.That(SheetFormatPr(sheet).Attribute("zeroHeight")?.Value).IsEqualTo("1");
        var rows = Rows(sheet);
        await Assert.That(rows.Count(r => r.Attribute("hidden") is null)).IsEqualTo(2004);
        await Assert.That(rows.Where(r => r.Attribute("hidden") is not null).Select(r => (int)r.Attribute("r")!))
            .IsEquivalentTo([2005, XLHelper.MaxRowNumber]);
    }

    [Test]
    public async Task Hiding_the_rows_to_the_last_row_keeps_the_empty_rows_above_shown_and_hides_data_below()
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("Sheet1");
            ws.Cell("A1").Value = "above";
            ws.Cell("A20").Value = "below";
            ws.Rows(10, XLHelper.MaxRowNumber).Hide();
            wb.SaveAs(ms);
        }

        var rows = Rows(SheetXml(ms));
        await Assert.That(rows.Where(r => r.Attribute("hidden") is null).Select(r => (int)r.Attribute("r")!))
            .IsEquivalentTo(Enumerable.Range(1, 9));
        await Assert.That(rows.Where(r => r.Attribute("hidden") is not null).Select(r => (int)r.Attribute("r")!))
            .IsEquivalentTo([20]);
    }

    [Test]
    public async Task Hiding_only_the_last_few_rows_hides_them_one_by_one()
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("Sheet1");
            ws.Rows(XLHelper.MaxRowNumber - 4, XLHelper.MaxRowNumber).Hide();
            await Assert.That(ws.RowsHiddenByDefault).IsFalse();
            wb.SaveAs(ms);
        }

        var sheet = SheetXml(ms);
        await Assert.That(SheetFormatPr(sheet).Attribute("zeroHeight")).IsNull();
        await Assert.That(Rows(sheet).Count(r => r.Attribute("hidden")?.Value == "1")).IsEqualTo(5);
    }

    [Test]
    public async Task Showing_the_rows_to_the_last_row_turns_the_setting_off_and_keeps_the_rows_above_hidden()
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("Sheet1");
            ws.Cell("A1").Value = "x";
            ws.RowsHiddenByDefault = true;
            ws.Rows(5, XLHelper.MaxRowNumber).Unhide();

            await Assert.That(ws.RowsHiddenByDefault).IsFalse();
            await Assert.That(ws.Row(3).IsHidden).IsTrue();
            await Assert.That(ws.Row(5).IsHidden).IsFalse();
            wb.SaveAs(ms);
        }

        var sheet = SheetXml(ms);
        await Assert.That(SheetFormatPr(sheet).Attribute("zeroHeight")).IsNull();
        await Assert.That(Rows(sheet).Where(r => r.Attribute("hidden") is not null).Select(r => (int)r.Attribute("r")!))
            .IsEquivalentTo([2, 3, 4]);
    }

    [Test]
    public async Task An_empty_row_stays_hidden_on_a_sheet_with_column_styles()
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("Sheet1");
            ws.Column(1).Style.Fill.BackgroundColor = XLColor.Red;
            ws.Cell("B1").Value = "x";
            ws.RowsHiddenByDefault = true;

            await Assert.That(ws.Row(2005).IsHidden).IsTrue();
            wb.SaveAs(ms);
        }

        var row2005 = Rows(SheetXml(ms)).SingleOrDefault(r => (int)r.Attribute("r")! == 2005);
        await Assert.That(row2005?.Attribute("hidden")?.Value ?? "1").IsEqualTo("1");
    }

    [Test]
    public async Task A_row_that_gets_a_value_after_it_was_made_is_shown()
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("Sheet1");
            ws.RowsHiddenByDefault = true;
            ws.Row(5).Height = 30;
            ws.Cell(5, 1).Value = "x";

            await Assert.That(ws.Row(5).IsHidden).IsFalse();
            wb.SaveAs(ms);
        }

        var row5 = Rows(SheetXml(ms)).Single(r => (int)r.Attribute("r")! == 5);
        await Assert.That(row5.Attribute("hidden")).IsNull();
    }

    [Test]
    public async Task A_styled_cell_without_a_value_does_not_show_its_row()
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("Sheet1");
            ws.Cell("A1").Value = "x";
            ws.Cell("A3000").Style.Fill.BackgroundColor = XLColor.Red;
            ws.RowsHiddenByDefault = true;
            wb.SaveAs(ms);
        }

        var row3000 = Rows(SheetXml(ms)).Single(r => (int)r.Attribute("r")! == 3000);
        await Assert.That(row3000.Attribute("hidden")?.Value).IsEqualTo("1");
    }

    [Test]
    public async Task A_shown_empty_row_of_a_loaded_file_stays_shown()
    {
        using var first = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("Sheet1");
            ws.Cell("A1").Value = "x";
            ws.RowsHiddenByDefault = true;
            ws.Row(10).Unhide();
            wb.SaveAs(first);
        }

        first.Position = 0;
        using var second = new MemoryStream();
        using (var wb = new XLWorkbook(first))
        {
            var ws = wb.Worksheet("Sheet1");
            await Assert.That(ws.Row(10).IsHidden).IsFalse();
            ws.Cell("A2").Value = "y";
            wb.SaveAs(second);
        }

        var row10 = Rows(SheetXml(second)).Single(r => (int)r.Attribute("r")! == 10);
        await Assert.That(row10.Attribute("hidden")).IsNull();
    }

    [Test]
    public async Task Hiding_to_the_last_row_in_a_loaded_sheet_rewrites_its_rows()
    {
        using var first = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("Sheet1");
            for (var r = 1; r <= 10; r++)
                ws.Cell(r, 1).Value = r;
            ws.Cell(15, 1).Value = 15;
            wb.SaveAs(first);
        }

        first.Position = 0;
        using var second = new MemoryStream();
        using (var wb = new XLWorkbook(first))
        {
            wb.Worksheet("Sheet1").Rows(20, XLHelper.MaxRowNumber).Hide();
            wb.SaveAs(second);
        }

        var sheet = SheetXml(second);
        await Assert.That(SheetFormatPr(sheet).Attribute("zeroHeight")?.Value).IsEqualTo("1");
        await Assert.That(Rows(sheet).Where(r => r.Attribute("hidden") is null).Select(r => (int)r.Attribute("r")!))
            .IsEquivalentTo(Enumerable.Range(1, 19));
    }

    [Test]
    public async Task A_value_written_below_rows_hidden_to_the_last_row_shows_its_row_unless_the_row_is_hidden()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        ws.Cell("A1").Value = "x";
        ws.Rows(10, XLHelper.MaxRowNumber).Hide();
        ws.Cell("A20").Value = "shown";
        ws.Row(30).Hide();
        ws.Cell("A30").Value = "hidden";

        await Assert.That(ws.Row(20).IsHidden).IsFalse();
        await Assert.That(ws.Row(30).IsHidden).IsTrue();
    }

    [Test]
    public async Task Rows_past_the_last_row_are_none()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");

        await Assert.That(ws.Rows(XLHelper.MaxRowNumber + 5, XLHelper.MaxRowNumber).Count()).IsEqualTo(0);
    }

    [Test]
    public async Task Hiding_rows_to_the_last_row_by_address_hides_them_by_default()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        ws.Cell("A1").Value = "x";
        ws.Rows("2005:1048576").Hide();

        await Assert.That(ws.RowsHiddenByDefault).IsTrue();
        await Assert.That(((XLWorksheet)ws).Internals.RowsCollection.Count).IsLessThan(2005);
    }

    [Test]
    public async Task Copying_a_worksheet_copies_the_setting()
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("Sheet1");
            ws.Cell("A1").Value = "x";
            ws.RowsHiddenByDefault = true;
            var copy = ws.CopyTo("Copy");
            await Assert.That(copy.RowsHiddenByDefault).IsTrue();
            wb.SaveAs(ms);
        }

        await Assert.That(SheetFormatPr(SheetXml(ms, "Copy")).Attribute("zeroHeight")?.Value).IsEqualTo("1");
    }
}
