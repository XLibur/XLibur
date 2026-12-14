using System;
using System.Globalization;
using System.IO;
using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>
/// A formula uses the date system of its workbook (#1212). The functions themselves are checked
/// against Excel by the conformance corpus, in <c>workbook-1904.tsv</c>. These tests cover what the
/// corpus cannot set up: a cell that holds a date, the saved file, and the way a value is shown.
/// </summary>
public class DateSystemTests
{
    private static readonly DateTime Day = new(2020, 1, 15, 0, 0, 0, DateTimeKind.Unspecified);

    // Excel 16.0.20527: DATE(2020,1,15) is 43845 in the 1900 date system and 42383 in the 1904 one.
    [Test]
    [Arguments(false, 43845)]
    [Arguments(true, 42383)]
    public async Task A_formula_reads_a_date_cell_as_a_serial_of_the_workbook_date_system(bool use1904, double serial)
    {
        using var wb = new XLWorkbook();
        wb.Use1904DateSystem = use1904;
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = Day;
        ws.Cell("B1").FormulaA1 = "=A1+0";
        ws.Cell("C1").FormulaA1 = "=YEAR(A1)";
        ws.Cell("D1").FormulaA1 = "=A1=DATE(2020,1,15)";

        await Assert.That(ws.Cell("B1").Value).IsEqualTo((XLCellValue)serial);
        await Assert.That(ws.Cell("C1").Value).IsEqualTo((XLCellValue)2020);
        await Assert.That(ws.Cell("D1").Value.GetBoolean()).IsTrue();
    }

    [Test]
    public async Task A_duration_cell_is_the_same_number_in_both_date_systems()
    {
        using var wb = new XLWorkbook();
        wb.Use1904DateSystem = true;
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = TimeSpan.FromHours(30);
        ws.Cell("B1").FormulaA1 = "=A1+0";

        await Assert.That(ws.Cell("B1").Value).IsEqualTo((XLCellValue)1.25);
    }

    [Test]
    public async Task An_array_formula_and_a_defined_name_use_the_workbook_date_system()
    {
        using var wb = new XLWorkbook();
        wb.Use1904DateSystem = true;
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = Day;
        ws.Range("B1").FormulaArrayA1 = "=A1+0";
        wb.DefinedNames.Add("TheDay", "DATE(2020,1,15)");
        ws.Cell("C1").FormulaA1 = "=TheDay";

        await Assert.That(ws.Cell("B1").Value).IsEqualTo((XLCellValue)42383);
        await Assert.That(ws.Cell("C1").Value).IsEqualTo((XLCellValue)42383);
    }

    [Test]
    public async Task An_expression_reads_a_formula_it_has_to_calculate_first_in_the_workbook_date_system()
    {
        using var wb = new XLWorkbook();
        wb.Use1904DateSystem = true;
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = Day;
        ws.Cell("B1").FormulaA1 = "=A1";

        await Assert.That(ws.Evaluate("YEAR(B1)+A1")).IsEqualTo((XLCellValue)(2020 + 42383));
    }

    [Test]
    public async Task The_next_evaluation_uses_a_date_system_changed_since_the_last_one()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();

        var in1900 = ws.Evaluate("DATE(2020,1,15)");
        wb.Use1904DateSystem = true;
        var in1904 = ws.Evaluate("DATE(2020,1,15)");

        await Assert.That(in1900).IsEqualTo((XLCellValue)43845);
        await Assert.That(in1904).IsEqualTo((XLCellValue)42383);
    }

    [Test]
    public async Task An_expression_without_a_workbook_uses_the_1900_date_system()
    {
        await Assert.That(XLWorkbook.EvaluateExpr("DATE(2020,1,15)")).IsEqualTo((XLCellValue)43845);
    }

    [Test]
    public async Task Today_and_now_are_serials_of_the_workbook_date_system()
    {
        using var wb = new XLWorkbook();
        wb.Use1904DateSystem = true;
        var ws = wb.AddWorksheet();

        // The year is the same whichever side of midnight each call falls on, but for New Year's Eve.
        var before = DateTime.Today.Year;
        var today = ws.Evaluate("YEAR(TODAY())").GetNumber();
        var now = ws.Evaluate("YEAR(NOW())").GetNumber();
        var after = DateTime.Today.Year;

        await Assert.That(today).IsBetween(before, after);
        await Assert.That(now).IsBetween(before, after);
        await Assert.That(ws.Evaluate("TODAY()=INT(NOW())").GetBoolean()).IsTrue();
    }

    [Test]
    public async Task A_saved_1904_workbook_holds_the_serials_Excel_reads()
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            wb.Use1904DateSystem = true;
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = Day;
            ws.Cell("B1").FormulaA1 = "=A1+1";
            ws.Cell("C1").FormulaA1 = "=DATE(2020,1,15)";
            ws.Cell("C1").Style.DateFormat.Format = "yyyy-mm-dd";
            wb.RecalculateAllFormulas();
            wb.SaveAs(stream);
        }

        stream.Position = 0;
        using var loaded = new XLWorkbook(stream);
        var sheet = loaded.Worksheet(1);

        await Assert.That(loaded.Use1904DateSystem).IsTrue();
        await Assert.That(sheet.Cell("A1").GetDateTime()).IsEqualTo(Day);
        await Assert.That(sheet.Cell("B1").CachedValue).IsEqualTo((XLCellValue)42384);

        // The loader types a number shown as a date as a date: 42383 in the file is 15 January 2020.
        // A formula still reads the number the file holds.
        await Assert.That(sheet.Cell("C1").CachedValue).IsEqualTo((XLCellValue)Day);
        sheet.Cell("D1").FormulaA1 = "=C1+0";
        await Assert.That(sheet.Cell("D1").Value).IsEqualTo((XLCellValue)42383);
    }

    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task A_date_is_shown_as_the_same_day_in_both_date_systems(bool use1904)
    {
        using var wb = new XLWorkbook();
        wb.Use1904DateSystem = use1904;
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = Day;
        ws.Cell("B1").FormulaA1 = "=DATE(2020,1,15)";
        ws.Cell("C1").FormulaA1 = "=A1+0.25";
        ws.Range("A1:B1").Style.DateFormat.Format = "yyyy-mm-dd";
        ws.Cell("C1").Style.DateFormat.Format = "yyyy-mm-dd hh:mm";

        await Assert.That(ws.Cell("A1").GetFormattedString(CultureInfo.InvariantCulture)).IsEqualTo("2020-01-15");
        await Assert.That(ws.Cell("B1").GetFormattedString(CultureInfo.InvariantCulture)).IsEqualTo("2020-01-15");
        await Assert.That(ws.Cell("C1").GetFormattedString(CultureInfo.InvariantCulture)).IsEqualTo("2020-01-15 06:00");
    }
}
