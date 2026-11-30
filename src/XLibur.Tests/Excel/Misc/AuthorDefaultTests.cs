using System;
using System.IO;
using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.Misc;

public class AuthorDefaultTests
{
    [Test]
    public async Task A_new_workbook_and_its_sheets_default_to_the_user_name()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();

        await Assert.That(wb.Author).IsEqualTo(Environment.UserName);
        await Assert.That(ws.Author).IsEqualTo(Environment.UserName);
        await Assert.That(ws.Cell("A1").CreateComment().Author).IsEqualTo(Environment.UserName);
    }

    [Test]
    public async Task A_sheet_keeps_the_author_the_workbook_had_when_the_sheet_was_added()
    {
        using var wb = new XLWorkbook();
        var addedFirst = wb.AddWorksheet();
        wb.Author = "Second";
        var addedSecond = wb.AddWorksheet();
        wb.Author = "Third";

        await Assert.That(addedFirst.Author).IsEqualTo(Environment.UserName);
        await Assert.That(addedSecond.Author).IsEqualTo("Second");
        await Assert.That(wb.Author).IsEqualTo("Third");
        await Assert.That(addedSecond.Cell("A1").CreateComment().Author).IsEqualTo("Second");
    }

    [Test]
    public async Task A_sheet_author_set_directly_is_kept()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Author = "Sheet";
        wb.Author = "Workbook";

        await Assert.That(ws.Author).IsEqualTo("Sheet");
    }

    [Test]
    public async Task The_sheets_of_a_loaded_workbook_default_to_the_user_name()
    {
        using var saved = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet();
            ws.Author = "Writer";
            ws.Cell("A1").Value = 1;
            wb.SaveAs(saved);
        }

        using var loaded = new XLWorkbook(saved);
        var sheet = loaded.Worksheet(1);

        await Assert.That(loaded.Author).IsEqualTo(Environment.UserName);
        await Assert.That(sheet.Author).IsEqualTo(Environment.UserName);
        await Assert.That(sheet.Cell("B1").CreateComment().Author).IsEqualTo(Environment.UserName);
    }
}
