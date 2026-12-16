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

    // Excel 16.0.20527, 1904 date system. A cell holds the serial and shows the text; the formula
    // column is what Excel calculates from it.
    //   1.5208333333333333    [h]:mm               36:30                =A1*24 is 36.5
    //   0.006944444444444444  yyyy-mm-dd hh:mm     1904-01-01 00:10     =TEXT(A1,"[mm]") is 10
    //   0.006944444444444444  yyyy-mm-dd hh:mm     1904-01-01 00:10     =TEXT(A1,"[ss]") is 600
    //   0.1                   yyyy-mm-dd hh:mm:ss  1904-01-01 02:24:00  =A1*10 is 1
    //   0.7                   d/m/yyyy h:mm        1/1/1904 16:48       =A1*10 is 7
    [Test]
    [Arguments(1.5208333333333333, "[h]:mm", XLDataType.TimeSpan, "36:30", "=A1*24", "36.5")]
    [Arguments(0.006944444444444444, "yyyy-mm-dd hh:mm", XLDataType.DateTime, "1904-01-01 00:10", "=TEXT(A1,\"[mm]\")", "10")]
    [Arguments(0.006944444444444444, "yyyy-mm-dd hh:mm", XLDataType.DateTime, "1904-01-01 00:10", "=TEXT(A1,\"[ss]\")", "600")]
    [Arguments(0.1, "yyyy-mm-dd hh:mm:ss", XLDataType.DateTime, "1904-01-01 02:24:00", "=A1*10", "1")]
    [Arguments(0.7, "d/m/yyyy h:mm", XLDataType.DateTime, "1/1/1904 16:48", "=A1*10", "7")]
    public async Task A_loaded_1904_time_keeps_the_serial_the_file_holds(
        double fileSerial, string format, XLDataType loadedAs, string shown, string formula, string result)
    {
        using var loaded = Reload(Workbook1904With(fileSerial, format));
        var ws = loaded.Worksheet(1);
        ws.Cell("B1").FormulaA1 = formula;
        ws.Cell("C1").FormulaA1 = "=A1+0";
        ws.Cell("C1").Style.DateFormat.Format = format;

        await Assert.That(ws.Cell("A1").DataType).IsEqualTo(loadedAs);
        await Assert.That(ws.Cell("B1").Value.ToString(CultureInfo.InvariantCulture)).IsEqualTo(result);
        await Assert.That(ws.Cell("C1").Value).IsEqualTo((XLCellValue)fileSerial);
        await Assert.That(ws.Cell("A1").GetFormattedString(CultureInfo.InvariantCulture)).IsEqualTo(shown);
        await Assert.That(ws.Cell("C1").GetFormattedString(CultureInfo.InvariantCulture)).IsEqualTo(shown);
    }

    [Test]
    public async Task A_loaded_1904_time_is_saved_as_the_serial_the_file_held()
    {
        using var first = Reload(Workbook1904With(1.5208333333333333, "[h]:mm"));
        using var second = Reload(first);
        var ws = second.Worksheet(1);
        ws.Cell("B1").FormulaA1 = "=A1*24";

        await Assert.That(ws.Cell("B1").Value).IsEqualTo((XLCellValue)36.5);
    }

    [Test]
    public async Task A_loaded_1904_time_is_the_same_moment_in_the_1900_date_system()
    {
        using var loaded = Reload(Workbook1904With(1.5208333333333333, "yyyy-mm-dd hh:mm"));
        var ws = loaded.Worksheet(1);
        var moment = ws.Cell("A1").GetDateTime();

        loaded.Use1904DateSystem = false;
        ws.Cell("B1").FormulaA1 = "=A1+0";

        await Assert.That(moment).IsEqualTo(new DateTime(1904, 1, 2, 12, 30, 0, DateTimeKind.Unspecified));
        await Assert.That(ws.Cell("A1").GetDateTime()).IsEqualTo(moment);
        await Assert.That(ws.Cell("B1").Value.GetNumber()).IsEqualTo(1463.5208333333333).Within(1e-9);

        using var saved = Reload(loaded);
        await Assert.That(saved.Worksheet(1).Cell("A1").GetDateTime()).IsEqualTo(moment);
    }

    // Excel 16.0.20527: DATE(2020,1,15) is 43845 in the 1900 date system and 42383 in the 1904 one.
    [Test]
    public async Task A_formula_is_calculated_again_after_the_date_system_changes()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = Day;
        ws.Cell("B1").FormulaA1 = "=A1+0";
        ws.Cell("C1").FormulaA1 = "=DATE(2020,1,15)";
        var in1900 = (ws.Cell("B1").Value, ws.Cell("C1").Value);

        wb.Use1904DateSystem = true;
        var in1904 = (ws.Cell("B1").Value, ws.Cell("C1").Value);

        wb.SetUse1904DateSystem(false);
        var backIn1900 = (ws.Cell("B1").Value, ws.Cell("C1").Value);

        await Assert.That(in1900).IsEqualTo(((XLCellValue)43845, (XLCellValue)43845));
        await Assert.That(in1904).IsEqualTo(((XLCellValue)42383, (XLCellValue)42383));
        await Assert.That(backIn1900).IsEqualTo(in1900);
    }

    private static XLWorkbook Workbook1904With(double fileSerial, string format)
    {
        var wb = new XLWorkbook { Use1904DateSystem = true };
        var cell = wb.AddWorksheet().Cell("A1");
        cell.Value = fileSerial;
        cell.Style.DateFormat.Format = format;
        return wb;
    }

    private static XLWorkbook Reload(XLWorkbook workbook)
    {
        using (workbook)
        {
            var stream = new MemoryStream();
            workbook.SaveAs(stream);
            stream.Position = 0;
            return new XLWorkbook(stream);
        }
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

    // Excel 16.0.20527 shows 2020-01-15 06:00 as 1052286:00 in the 1900 date system, where its
    // serial is 43845.25, and as 1017198:00 in the 1904 one, where it is 42383.25.
    [Test]
    [Arguments(false, "1052286:00")]
    [Arguments(true, "1017198:00")]
    public async Task An_elapsed_time_counts_from_the_first_day_of_the_workbook_date_system(bool use1904, string shown)
    {
        using var wb = new XLWorkbook();
        wb.Use1904DateSystem = use1904;
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = Day.AddHours(6);
        ws.Cell("B1").FormulaA1 = "=A1+0";
        ws.Range("A1:B1").Style.DateFormat.Format = "[h]:mm";

        await Assert.That(ws.Cell("A1").GetFormattedString(CultureInfo.InvariantCulture)).IsEqualTo(shown);
        await Assert.That(ws.Cell("B1").GetFormattedString(CultureInfo.InvariantCulture)).IsEqualTo(shown);
    }

    // Excel 16.0.20527 shows the 1904 serial -0.75, 1903-12-31 06:00, as -1904-01-01 18:00 (#1265).
    [Test]
    public async Task A_date_before_1904_is_shown_as_Excel_shows_its_negative_serial()
    {
        using var wb = new XLWorkbook();
        wb.Use1904DateSystem = true;
        var cell = wb.AddWorksheet().Cell("A1");
        cell.Value = new DateTime(1903, 12, 31, 6, 0, 0, DateTimeKind.Unspecified);
        cell.Style.DateFormat.Format = "yyyy-mm-dd hh:mm";

        await Assert.That(cell.GetFormattedString(CultureInfo.InvariantCulture)).IsEqualTo("-1904-01-01 18:00");
    }

    // Excel 16.0.20527, 1904 date system. A negative serial is shown as a minus sign and the date of
    // its magnitude. A format with a section for negative numbers shows that section instead (#1265).
    [Test]
    [Arguments(-1, "yyyy-mm-dd", "-1904-01-02")]
    [Arguments(-1.5, "[h]:mm", "-36:00")]
    [Arguments(-1361.25, "yyyy-mm-dd hh:mm", "-1907-09-23 06:00")]
    [Arguments(-1, "yyyy-mm-dd\" a;b\"", "-1904-01-02 a;b")]
    [Arguments(-1, "yyyy-mm-dd\\;", "-1904-01-02;")]
    [Arguments(-1, "yyyy-mm-dd;0", "1")]
    [Arguments(-1, "0;yyyy-mm-dd", "1904-01-02")]
    [Arguments(-1, "yyyy-mm-dd;@", "-1904-01-02")]
    [Arguments(-1.5, "0;[h]:mm", "36:00")]
    [Arguments(-0.7601, "hh:mm:ss", "-18:14:33")]
    [Arguments(-0.7601, "[h]:mm:ss;-[h]:mm:ss", "-18:14:33")]
    [Arguments(-0.999995, "yyyy-mm-dd hh:mm:ss", "-1904-01-02 00:00:00")]
    public async Task A_negative_1904_serial_is_shown_as_Excel_shows_it(double fileSerial, string format, string shown)
    {
        using var loaded = Reload(Workbook1904With(fileSerial, format));
        var ws = loaded.Worksheet(1);
        ws.Cell("B1").FormulaA1 = "=A1+0";
        ws.Cell("B1").Style.DateFormat.Format = format;

        await Assert.That(ws.Cell("A1").GetFormattedString(CultureInfo.InvariantCulture)).IsEqualTo(shown);
        await Assert.That(ws.Cell("B1").GetFormattedString(CultureInfo.InvariantCulture)).IsEqualTo(shown);
    }

    // Excel 16.0.20527: DATE(2020,1,15) is 43845 in the 1900 date system and 42383 in the 1904 one.
    [Test]
    [Arguments(false, 43845)]
    [Arguments(true, 42383)]
    public async Task A_number_read_as_a_date_is_a_serial_of_the_workbook_date_system(bool use1904, double serial)
    {
        using var wb = new XLWorkbook();
        wb.Use1904DateSystem = use1904;
        var ws = wb.AddWorksheet();
        ws.Cell("A1").FormulaA1 = "=DATE(2020,1,15)";
        ws.Cell("A2").Value = serial;
        ws.Cell("A3").Value = TimeSpan.FromDays(serial);

        await Assert.That(ws.Cell("A1").GetValue<DateTime>()).IsEqualTo(Day);
        await Assert.That(ws.Cell("A2").GetValue<DateTime?>()).IsEqualTo(Day);
        await Assert.That(ws.Cell("A3").TryGetValue(out DateTime fromDuration)).IsTrue();
        await Assert.That(fromDuration).IsEqualTo(Day);
        await Assert.That(ws.GetValue<DateTime>(2, 1)).IsEqualTo(Day);
    }
}
