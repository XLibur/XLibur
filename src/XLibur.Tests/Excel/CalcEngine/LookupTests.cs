
using XLibur.Excel;
using System;
using System.Linq;
using System.Threading.Tasks;

namespace XLibur.Tests.Excel.CalcEngine;

[SetCulture("en-US")]
public class LookupTests
{
    private static IXLWorksheet ws = null!;

    #region Setup and teardown

    [After(HookType.Class)]
    public static void Dispose()
    {
        ws.Workbook.Dispose();
    }

    [Before(HookType.Test)]
    public void Init()
    {
        ws = SetupWorkbook();
    }

    private static IXLWorksheet SetupWorkbook()
    {
        var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Data");
        var data = new object[]
        {
            new {Id=1, OrderDate = DateTime.Parse("2015-01-06"), Region = "East", Rep = "Jones", Item = "Pencil", Units = 95, UnitCost = 1.99, Total = 189.05 },
            new {Id=2, OrderDate = DateTime.Parse("2015-01-23"), Region = "Central", Rep = "Kivell", Item = "Binder", Units = 50, UnitCost = 19.99, Total = 999.5},
            new {Id=3, OrderDate = DateTime.Parse("2015-02-09"), Region = "Central", Rep = "Jardine", Item = "Pencil", Units = 36, UnitCost = 4.99, Total = 179.64},
            new {Id=4, OrderDate = DateTime.Parse("2015-02-26"), Region = "Central", Rep = "Gill", Item = "Pen", Units = 27, UnitCost = 19.99, Total = 539.73},
            new {Id=5, OrderDate = DateTime.Parse("2015-03-15"), Region = "West", Rep = "Sorvino", Item = "Pencil", Units = 56, UnitCost = 2.99, Total = 167.44},
            new {Id=6, OrderDate = DateTime.Parse("2015-04-01"), Region = "East", Rep = "Jones", Item = "Binder", Units = 60, UnitCost = 4.99, Total = 299.4},
            new {Id=7, OrderDate = DateTime.Parse("2015-04-18"), Region = "Central", Rep = "Andrews", Item = "Pencil", Units = 75, UnitCost = 1.99, Total = 149.25},
            new {Id=8, OrderDate = DateTime.Parse("2015-05-05"), Region = "Central", Rep = "Jardine", Item = "Pencil", Units = 90, UnitCost = 4.99, Total = 449.1},
            new {Id=9, OrderDate = DateTime.Parse("2015-05-22"), Region = "West", Rep = "Thompson", Item = "Pencil", Units = 32, UnitCost = 1.99, Total = 63.68},
            new {Id=10, OrderDate = DateTime.Parse("2015-06-08"), Region = "East", Rep = "Jones", Item = "Binder", Units = 60, UnitCost = 8.99, Total = 539.4},
            new {Id=11, OrderDate = DateTime.Parse("2015-06-25"), Region = "Central", Rep = "Morgan", Item = "Pencil", Units = 90, UnitCost = 4.99, Total = 449.1},
            new {Id=12, OrderDate = DateTime.Parse("2015-07-12"), Region = "East", Rep = "Howard", Item = "Binder", Units = 29, UnitCost = 1.99, Total = 57.71},
            new {Id=13, OrderDate = DateTime.Parse("2015-07-29"), Region = "East", Rep = "Parent", Item = "Binder", Units = 81, UnitCost = 19.99, Total = 1619.19},
            new {Id=14, OrderDate = DateTime.Parse("2015-08-15"), Region = "East", Rep = "Jones", Item = "Pencil", Units = 35, UnitCost = 4.99, Total = 174.65},
            new {Id=15, OrderDate = DateTime.Parse("2015-09-01"), Region = "Central", Rep = "Smith", Item = "Desk", Units = 2, UnitCost = 125, Total = 250},
            new {Id=16, OrderDate = DateTime.Parse("2015-09-18"), Region = "East", Rep = "Jones", Item = "Pen Set", Units = 16, UnitCost = 15.99, Total = 255.84},
            new {Id=17, OrderDate = DateTime.Parse("2015-10-05"), Region = "Central", Rep = "Morgan", Item = "Binder", Units = 28, UnitCost = 8.99, Total = 251.72},
            new {Id=18, OrderDate = DateTime.Parse("2015-10-22"), Region = "East", Rep = "Jones", Item = "Pen", Units = 64, UnitCost = 8.99, Total = 575.36},
            new {Id=19, OrderDate = DateTime.Parse("2015-11-08"), Region = "East", Rep = "Parent", Item = "Pen", Units = 15, UnitCost = 19.99, Total = 299.85},
            new {Id=20, OrderDate = DateTime.Parse("2015-11-25"), Region = "Central", Rep = "Kivell", Item = "Pen Set", Units = 96, UnitCost = 4.99, Total = 479.04},
            new {Id=21, OrderDate = DateTime.Parse("2015-12-12"), Region = "Central", Rep = "Smith", Item = "Pencil", Units = 67, UnitCost = 1.29, Total = 86.43},
            new {Id=22, OrderDate = DateTime.Parse("2015-12-29"), Region = "East", Rep = "Parent", Item = "Pen Set", Units = 74, UnitCost = 15.99, Total = 1183.26},
            new {Id=23, OrderDate = DateTime.Parse("2016-01-15"), Region = "Central", Rep = "Gill", Item = "Binder", Units = 46, UnitCost = 8.99, Total = 413.54},
            new {Id=24, OrderDate = DateTime.Parse("2016-02-01"), Region = "Central", Rep = "Smith", Item = "Binder", Units = 87, UnitCost = 15, Total = 1305},
            new {Id=25, OrderDate = DateTime.Parse("2016-02-18"), Region = "East", Rep = "Jones", Item = "Binder", Units = 4, UnitCost = 4.99, Total = 19.96},
            new {Id=26, OrderDate = DateTime.Parse("2016-03-07"), Region = "West", Rep = "Sorvino", Item = "Binder", Units = 7, UnitCost = 19.99, Total = 139.93},
            new {Id=27, OrderDate = DateTime.Parse("2016-03-24"), Region = "Central", Rep = "Jardine", Item = "Pen Set", Units = 50, UnitCost = 4.99, Total = 249.5},
            new {Id=28, OrderDate = DateTime.Parse("2016-04-10"), Region = "Central", Rep = "Andrews", Item = "Pencil", Units = 66, UnitCost = 1.99, Total = 131.34},
            new {Id=29, OrderDate = DateTime.Parse("2016-04-27"), Region = "East", Rep = "Howard", Item = "Pen", Units = 96, UnitCost = 4.99, Total = 479.04},
            new {Id=30, OrderDate = DateTime.Parse("2016-05-14"), Region = "Central", Rep = "Gill", Item = "Pencil", Units = 53, UnitCost = 1.29, Total = 68.37},
            new {Id=31, OrderDate = DateTime.Parse("2016-05-31"), Region = "Central", Rep = "Gill", Item = "Binder", Units = 80, UnitCost = 8.99, Total = 719.2},
            new {Id=32, OrderDate = DateTime.Parse("2016-06-17"), Region = "Central", Rep = "Kivell", Item = "Desk", Units = 5, UnitCost = 125, Total = 625},
            new {Id=33, OrderDate = DateTime.Parse("2016-07-04"), Region = "East", Rep = "Jones", Item = "Pen Set", Units = 62, UnitCost = 4.99, Total = 309.38},
            new {Id=34, OrderDate = DateTime.Parse("2016-07-21"), Region = "Central", Rep = "Morgan", Item = "Pen Set", Units = 55, UnitCost = 12.49, Total = 686.95},
            new {Id=35, OrderDate = DateTime.Parse("2016-08-07"), Region = "Central", Rep = "Kivell", Item = "Pen Set", Units = 42, UnitCost = 23.95, Total = 1005.9},
            new {Id=36, OrderDate = DateTime.Parse("2016-08-24"), Region = "West", Rep = "Sorvino", Item = "Desk", Units = 3, UnitCost = 275, Total = 825},
            new {Id=37, OrderDate = DateTime.Parse("2016-09-10"), Region = "Central", Rep = "Gill", Item = "Pencil", Units = 7, UnitCost = 1.29, Total = 9.03},
            new {Id=38, OrderDate = DateTime.Parse("2016-09-27"), Region = "West", Rep = "Sorvino", Item = "Pen", Units = 76, UnitCost = 1.99, Total = 151.24},
            new {Id=39, OrderDate = DateTime.Parse("2016-10-14"), Region = "West", Rep = "Thompson", Item = "Binder", Units = 57, UnitCost = 19.99, Total = 1139.43},
            new {Id=40, OrderDate = DateTime.Parse("2016-10-31"), Region = "Central", Rep = "Andrews", Item = "Pencil", Units = 14, UnitCost = 1.29, Total = 18.06},
            new {Id=41, OrderDate = DateTime.Parse("2016-11-17"), Region = "Central", Rep = "Jardine", Item = "Binder", Units = 11, UnitCost = 4.99, Total = 54.89},
            new {Id=42, OrderDate = DateTime.Parse("2016-12-04"), Region = "Central", Rep = "Jardine", Item = "Binder", Units = 94, UnitCost = 19.99, Total = 1879.06},
            new {Id=43, OrderDate = DateTime.Parse("2016-12-21"), Region = "Central", Rep = "Andrews", Item = "Binder", Units = 28, UnitCost = 4.99, Total = 139.72}
        };
        ws.FirstCell()
            .CellBelow()
            .CellRight()
            .InsertTable(data);

        return ws;
    }

    #endregion Setup and teardown

    [Test]
    public async Task Column()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Data");
        wb.AddWorksheet("Other");

        // If no argument, function uses the address of the cell that contains the formula
        await Assert.That(ws.Cell("D1").SetFormulaA1("COLUMN()").Value).IsEqualTo(4);

        // With a reference, it returns the column number
        await Assert.That(ws.Cell("A1").SetFormulaA1("COLUMN(Z14)").Value).IsEqualTo(26);

        // If a single column is used, return the column number
        await Assert.That(ws.Cell("A2").SetFormulaA1("COLUMN(C:C)").Value).IsEqualTo(3);

        // Return a horizontal array for multiple columns. SUMPRODUCT takes the array, where Excel stores SUM(COLUMN(C:D)) as SUM(@COLUMN(C:D)).
        await Assert.That(ws.Cell("A3").SetFormulaA1("SUMPRODUCT(COLUMN(C:D))").Value).IsEqualTo(3 + 4);
        await Assert.That(ws.Cell("A3").SetFormulaA1("SUMPRODUCT(COLUMN(E1:G10))").Value).IsEqualTo(5 + 6 + 7);

        // Not contiguous range (multiple areas) returns #REF!
        await Assert.That(ws.Cell("A4").SetFormulaA1("COLUMN((D5:G10,I8:K12))").Value).IsEqualTo(XLError.CellReference);

        // Invalid references return #REF!
        await Assert.That(ws.Cell("A5").SetFormulaA1("COLUMN(NonExistent!F10)").Value).IsEqualTo(XLError.CellReference);

        // Return column number even for different worksheet
        await Assert.That(ws.Cell("A6").SetFormulaA1("COLUMN(Other!E7)").Value).IsEqualTo(5);

        // Unexpected types return error
        await Assert.That(ws.Cell("A8").SetFormulaA1("COLUMN(TRUE)").Value).IsEqualTo(XLError.IncompatibleValue);
        await Assert.That(ws.Cell("A7").SetFormulaA1("COLUMN(5)").Value).IsEqualTo(XLError.IncompatibleValue);
        await Assert.That(ws.Cell("A8").SetFormulaA1("COLUMN(\"C5\")").Value).IsEqualTo(XLError.IncompatibleValue);
        await Assert.That(ws.Cell("A9").SetFormulaA1("COLUMN(#DIV/0!)").Value).IsEqualTo(XLError.DivisionByZero);
        await Assert.That(ws.Cell("A10").SetFormulaA1("COLUMN(\"C5\")").Value).IsEqualTo(XLError.IncompatibleValue);
    }

    [Test]
    public async Task Columns_Blank_ReturnsValueError()
    {
        await Assert.That(XLWorkbook.EvaluateExpr("COLUMNS(IF(TRUE,,))")).IsEqualTo(XLError.IncompatibleValue);
    }

    [Test]
    [Arguments("0")]
    [Arguments("1")]
    [Arguments("99")]
    [Arguments("-10")]
    [Arguments("TRUE")]
    [Arguments("FALSE")]
    [Arguments("\"\"")]
    [Arguments("\"A\"")]
    [Arguments("\"Hello World\"")]
    public async Task Columns_ScalarValues_ReturnsOne(string value)
    {
        await Assert.That(XLWorkbook.EvaluateExpr($"COLUMNS({value})")).IsEqualTo(1);
    }

    [Test]
    public async Task Columns_Error_ReturnsError()
    {
        await Assert.That(XLWorkbook.EvaluateExpr("COLUMNS(#DIV/0!)")).IsEqualTo(XLError.DivisionByZero);
    }

    [Test]
    [Arguments("{1}", 1)]
    [Arguments("{1;2;3}", 1)]
    [Arguments("{1,2,3,4;5,6,7,8}", 4)]
    [Arguments("{TRUE,\"Z\";#DIV/0!,4}", 2)]
    public async Task Columns_Arrays_ReturnsNumberOfColumns(string array, int expectedColumnCount)
    {
        await Assert.That(XLWorkbook.EvaluateExpr($"COLUMNS({array})")).IsEqualTo(expectedColumnCount);
    }

    [Test]
    [Arguments("A1", 1)]
    [Arguments("A1:A6", 1)]
    [Arguments("B2:D6", 3)]
    [Arguments("E7:AA14", 23)]
    public async Task Columns_References_ReturnsNumberOfColumns(string range, int expectedColumnCount)
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        await Assert.That(sheet.Evaluate($"COLUMNS({range})")).IsEqualTo(expectedColumnCount);
    }

    [Test]
    public async Task Columns_NonContiguousReferences_ReturnsReferenceError()
    {
        // Spec says #NULL!, but Excel says #REF!
        await Assert.That(XLWorkbook.EvaluateExpr("COLUMNS((A1,C3))")).IsEqualTo(XLError.CellReference);
    }

    [Test]
    public async Task Hlookup()
    {
        // Since HLOOKUP requires values to be sorted, we can't use created data.
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Cell("B2").InsertData(new[]
        {
            new object[] { 1, 3, 5, 10 },
            new object[] { "A", "B", "C", "D" },
        });

        // Range lookup false = exact match
        var value = sheet.Evaluate("HLOOKUP(3,B2:E3,2,FALSE)");
        await Assert.That(value).IsEqualTo("B");

        // Text values are looked up case-insensitive.
        value = sheet.Evaluate(@"HLOOKUP(""c"",B3:E3,1,FALSE)");
        await Assert.That(value).IsEqualTo("C");

        // Value is not present in the range for exact search
        // Empty string is not the same as blank.
        await Assert.That(ws.Evaluate(@"HLOOKUP("""",A2:E2,1,FALSE)")).IsEqualTo(XLError.NoValueAvailable);
        await Assert.That(ws.Evaluate("HLOOKUP(50,B2:E3,1,FALSE)")).IsEqualTo(XLError.NoValueAvailable);

        // Value in approximate search that is lower than the first element
        await Assert.That(ws.Evaluate("HLOOKUP(-10,B2:E3,2,TRUE)")).IsEqualTo(XLError.NoValueAvailable);
    }

    [Test]
    public async Task Hlookup_UnexpectedArguments()
    {
        // Lookup value can't be an error
        await Assert.That(XLWorkbook.EvaluateExpr("HLOOKUP(#DIV/0!,{1,2},1)")).IsEqualTo(XLError.DivisionByZero);

        // Text value can't be over 255 chars
        await Assert.That(XLWorkbook.EvaluateExpr($"HLOOKUP(\"{new string('A', 256)}\",{{\"A\"}},1)")).IsEqualTo(XLError.IncompatibleValue);

        // Range can only be an array or a reference. If another type, it returns the error #N/A
        await Assert.That(XLWorkbook.EvaluateExpr(@"HLOOKUP(""value"",1,1)")).IsEqualTo(XLError.NoValueAvailable);
        await Assert.That(XLWorkbook.EvaluateExpr(@"HLOOKUP(""value"",TRUE,1)")).IsEqualTo(XLError.NoValueAvailable);

        // If range is a non-contiguous range, #N/A
        await Assert.That(ws.Evaluate(@"HLOOKUP(""Units"",(B2:I5,B6:I10),1)")).IsEqualTo(XLError.NoValueAvailable);

        // The row index number must be at most the same as height of the range. It is 5 here, but range is 4 cell high.
        await Assert.That(ws.Evaluate(@"HLOOKUP(""Units"",B2:I5,5,FALSE)")).IsEqualTo(XLError.CellReference);

        // The row index number must be at least 1. It is 0 here.
        await Assert.That(XLWorkbook.EvaluateExpr("HLOOKUP(1,{1,2},0,FALSE)")).IsEqualTo(XLError.IncompatibleValue);
    }

    [Test]
    public async Task Lookup_searches_before_it_checks_the_index_is_inside_the_table()
    {
        // Recorded in Excel: a missing value is #N/A even when the index is past the table.
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Cell("A1").Value = 1;
        sheet.Cell("B1").Value = 2;
        sheet.Cell("C1").Value = 3;
        sheet.Cell("A2").Value = "a";
        sheet.Cell("B2").Value = "b";
        sheet.Cell("C2").Value = "c";
        sheet.Cell("E1").Value = "5";

        await Assert.That(sheet.Evaluate("HLOOKUP(0,A1:C2,5)")).IsEqualTo(XLError.NoValueAvailable);
        await Assert.That(sheet.Evaluate("HLOOKUP(99,A1:C2,5,FALSE)")).IsEqualTo(XLError.NoValueAvailable);
        await Assert.That(sheet.Evaluate("HLOOKUP(2,A1:C2,5)")).IsEqualTo(XLError.CellReference);
        await Assert.That(sheet.Evaluate("HLOOKUP(2,B1,2)")).IsEqualTo(XLError.CellReference);
        await Assert.That(sheet.Evaluate("HLOOKUP(2,J10,2)")).IsEqualTo(XLError.NoValueAvailable);
        await Assert.That(sheet.Evaluate("HLOOKUP(2,E1,2)")).IsEqualTo(XLError.NoValueAvailable);
        await Assert.That(sheet.Evaluate("VLOOKUP(99,A1:C2,5,FALSE)")).IsEqualTo(XLError.NoValueAvailable);
    }

    [Test]
    public async Task Hlookup_truncates_row_index_number_parameter()
    {
        // If the row index number is not a whole number, it is truncated, so here 1.9 is truncated to 1
        await Assert.That(ws.Evaluate("HLOOKUP(7,{5,7,9},1.9)")).IsEqualTo(7);
    }

    [Test]
    public async Task Hlookup_converts_blank_lookup_value_to_number_zero()
    {
        using var wb = new XLWorkbook();
        var worksheet = wb.AddWorksheet();
        worksheet.Cell("A1").InsertData(new[]
        {
            new object[] { -1, 0, 1 },
            new object[] { "-one", "zero", "one"},
        });

        var actual = worksheet.Evaluate("HLOOKUP(IF(TRUE,,),A1:C2,2)");

        await Assert.That(actual).IsEqualTo("zero");
    }

    [Test]
    public async Task Hlookup_approximate_search_omits_values_with_different_type()
    {
        using var wb = new XLWorkbook();
        var worksheet = wb.AddWorksheet();
        worksheet.Cell("A1").Value = "0";
        worksheet.Cell("B1").Value = "1";
        worksheet.Cell("C1").Value = 1;
        worksheet.Cell("D1").Value = "0";
        worksheet.Cell("E1").Value = "text";
        worksheet.Cell("F1").Value = Blank.Value;
        worksheet.Cell("G1").Value = 2;
        worksheet.Cell("A2").InsertData(Enumerable.Range(1, 7).Select(x => $"Column {x}"), true);

        var actual = worksheet.Evaluate("HLOOKUP(1.9,A1:G2,2,TRUE)");
        await Assert.That(actual).IsEqualTo("Column 3");
    }

    [Test]
    public async Task Hlookup_with_range_containing_only_cells_with_different_type_returns_NA_error()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Cell("A1").Value = "text";
        await Assert.That(sheet.Evaluate("HLOOKUP(1,A1,1,TRUE)")).IsEqualTo(XLError.NoValueAvailable);
    }

    [Test]
    public async Task Hlookup_approximate_search_returns_last_column_for_multiple_equal_values()
    {
        var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Cell("A1").InsertData(new object[]
        {
            new object[] { 1, 3, 3, 3, 3, 3, 3, 9 },
            new object[] { "A", "B", "C", "D", "E", "F", "G", "H" },
        });

        // If there is a section of values with same value, return the value at the highest column
        var actual = sheet.Evaluate("HLOOKUP(3, A1:H2, 2, TRUE)");
        await Assert.That(actual).IsEqualTo("G");

        // If the last value is in the highest column, just return value outright
        actual = sheet.Evaluate("HLOOKUP(3, B1:G2, 2, TRUE)");
        await Assert.That(actual).IsEqualTo("G");
    }

    [Test]
    public async Task Hyperlink()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();

        var cell = sheet.Cell("B3");
        cell.FormulaA1 = "HYPERLINK(\"http://github.com/XLibur/XLibur\")";
        await Assert.That(cell.Value).IsEqualTo("http://github.com/XLibur/XLibur");
        await Assert.That(cell.HasHyperlink).IsFalse();

        cell = sheet.Cell("B4");
        cell.FormulaA1 = "HYPERLINK(\"mailto:jsmith@github.com\", \"jsmith@github.com\")";
        await Assert.That(cell.Value).IsEqualTo("jsmith@github.com");
        await Assert.That(cell.HasHyperlink).IsFalse();

        cell = sheet.Cell("B5");
        cell.FormulaA1 = "HYPERLINK(\"[Test.xlsx]Sheet1!A5\", \"Cell A5\")";
        await Assert.That(cell.Value).IsEqualTo("Cell A5");
        await Assert.That(cell.HasHyperlink).IsFalse();
    }

    [Test]
    public async Task Index_reference()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Cell("B2").Value = "B2";
        sheet.Cell("B4").Value = "B4";
        sheet.Cell("B5").Value = "B5";
        sheet.Cell("E2").Value = "E2";
        sheet.Cell("E4").Value = "E4";

        // A single cell
        await AssertIndex("INDEX(B2:J12, 3, 4)", 1, 1, "E4");

        // Row number is omitted, so take all rows from the range. The result is a column E2:E12
        await AssertIndex("INDEX(B2:J12, 0, 4)", 11, 1, "E2");
        await AssertIndex("INDEX(B2:J12, , 4)", 11, 1, "E2");

        // Column number is omitted, so take all column from the range. The result is a column B4:J4
        await AssertIndex("INDEX(B2:J12, 3, 0)", 1, 9, "B4");
        await AssertIndex("INDEX(B2:J12, 3, )", 1, 9, "B4");

        // The range is a row and there is only one parameter. Take the index from the row.
        await AssertIndex("INDEX(B2:I2, 4)", 1, 1, "E2");

        // The range is a column and there is only one parameter. Take the index from the column.
        await AssertIndex("INDEX(B2:B12, 4)", 1, 1, "B5");

        // Take whole range.
        await AssertIndex("INDEX(B2:J12, 0, 0)", 11, 9, "B2");

        // Select second area from multi-area reference
        await AssertIndex("INDEX((H4:J10, B2:J12, A1), 1, 1, 2)", 1, 1, "B2");
        return;

        async Task AssertIndex(string formula, int rows, int cols, XLCellValue value)
        {
            await Assert.That(sheet.Evaluate($"INDEX({formula},1,1)")).IsEqualTo(value);
            await Assert.That(sheet.Evaluate($"ROWS({formula})")).IsEqualTo(rows);
            await Assert.That(sheet.Evaluate($"COLUMNS({formula})")).IsEqualTo(cols);
            await Assert.That(sheet.Evaluate($"ISREF({formula})")).IsEqualTo(ExpectedCellValue.From(true));
        }
    }

    [Test]
    public async Task Index_reference_errors()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();

        // Row bounds
        await Assert.That(sheet.Evaluate("INDEX(A1, -1, 1)")).IsEqualTo(XLError.IncompatibleValue);
        await Assert.That(sheet.Evaluate("INDEX(B3:C5, 4, 1)")).IsEqualTo(XLError.CellReference);

        // Column bounds
        await Assert.That(sheet.Evaluate("INDEX(A1, 1, -1)")).IsEqualTo(XLError.IncompatibleValue);
        await Assert.That(sheet.Evaluate("INDEX(B3:C5, 1, 3)")).IsEqualTo(XLError.CellReference);

        // Area bounds
        await Assert.That(sheet.Evaluate("INDEX((A1, B1, C1), 1, 1, 0)")).IsEqualTo(XLError.IncompatibleValue);
        await Assert.That(sheet.Evaluate("INDEX((A1, B1, C1),1, 1, 4)")).IsEqualTo(XLError.CellReference);
    }

    [Test]
    public async Task Index_array()
    {
        // A single element
        await AssertIndex("INDEX({1,2,3;4,5,6}, 2, 3)", 1, 1, 6);

        // Row number is omitted, so take all rows from the array at third column. The result is a column {3;6}
        await AssertIndex("INDEX({1,2,3;4,5,6}, 0, 3)", 2, 1, 3);
        await AssertIndex("INDEX({1,2,3;4,5,6}, , 3)", 2, 1, 3);

        // Column number is omitted, so take all columns from the array at second row. The result is a row {4,5,6}
        await AssertIndex("INDEX({1,2,3;4,5,6}, 2, 0)", 1, 3, 4);
        await AssertIndex("INDEX({1,2,3;4,5,6}, 2, )", 1, 3, 4);

        // The array is a row and there is only one parameter. Take the index from the row.
        await AssertIndex("INDEX({1,2,3,4,5,6,7}, 5)", 1, 1, 5);

        // The array is a column and there is only one parameter. Take the index from the column.
        await AssertIndex("INDEX({1;2;3;4;5;6;7}, 6)", 1, 1, 6);

        // Take whole range.
        await AssertIndex("INDEX({1,2,3;4,5,6}, 0, 0)", 2, 3, 1);

        return;

        async Task AssertIndex(string formula, int rows, int cols, XLCellValue value)
        {
            await Assert.That(XLWorkbook.EvaluateExpr(formula)).IsEqualTo(value);
            await Assert.That(XLWorkbook.EvaluateExpr($"ROWS({formula})")).IsEqualTo(rows);
            await Assert.That(XLWorkbook.EvaluateExpr($"COLUMNS({formula})")).IsEqualTo(cols);
            await Assert.That(XLWorkbook.EvaluateExpr($"ISREF({formula})")).IsEqualTo(ExpectedCellValue.From(false));
        }
    }

    [Test]
    public async Task Index_array_errors()
    {
        // Row bounds
        await Assert.That(XLWorkbook.EvaluateExpr("INDEX({1}, -1, 1)")).IsEqualTo(XLError.IncompatibleValue);
        await Assert.That(XLWorkbook.EvaluateExpr("INDEX({1,2;3,4;5,6}, 4, 1)")).IsEqualTo(XLError.CellReference);

        // Column bounds
        await Assert.That(XLWorkbook.EvaluateExpr("INDEX({1}, 1, -1)")).IsEqualTo(XLError.IncompatibleValue);
        await Assert.That(XLWorkbook.EvaluateExpr("INDEX({1,2;3,4;5,6}, 1, 3)")).IsEqualTo(XLError.CellReference);

        // Area bounds
        await Assert.That(XLWorkbook.EvaluateExpr("INDEX({1}, 1, 1, 0)")).IsEqualTo(XLError.IncompatibleValue);
        await Assert.That(XLWorkbook.EvaluateExpr("INDEX({1}, 1, 1, 2)")).IsEqualTo(XLError.CellReference);
    }

    [Test]
    public async Task Index_scalar()
    {
        await Assert.That(XLWorkbook.EvaluateExpr("INDEX(\"Text\", 1, 1)")).IsEqualTo("Text");
        await Assert.That(XLWorkbook.EvaluateExpr("INDEX(\"Text\", 0, 0)")).IsEqualTo("Text");
        await Assert.That(XLWorkbook.EvaluateExpr("TYPE(INDEX(\"Text\", 1, 1))")).IsEqualTo(2);
        await Assert.That(XLWorkbook.EvaluateExpr("INDEX(IF(TRUE,), 1, 1)")).IsEqualTo(XLError.IncompatibleValue);

        await Assert.That(XLWorkbook.EvaluateExpr("INDEX(\"Text\", -1, 1)")).IsEqualTo(XLError.IncompatibleValue);
        await Assert.That(XLWorkbook.EvaluateExpr("INDEX(\"Text\", 2, 1)")).IsEqualTo(XLError.CellReference);
        await Assert.That(XLWorkbook.EvaluateExpr("INDEX(\"Text\", 1, -1)")).IsEqualTo(XLError.IncompatibleValue);
        await Assert.That(XLWorkbook.EvaluateExpr("INDEX(\"Text\", 1, 2)")).IsEqualTo(XLError.CellReference);
        await Assert.That(XLWorkbook.EvaluateExpr("INDEX(\"Text\", 1, 1, 0)")).IsEqualTo(XLError.IncompatibleValue);
        await Assert.That(XLWorkbook.EvaluateExpr("INDEX(\"Text\", 1, 1, 2)")).IsEqualTo(XLError.CellReference);
    }

    [Test]
    [Arguments(@"MATCH(""Rep"", B2:I2, 0)", 4)]
    [Arguments(@"MATCH(""Rep"", A2:Z2, 0)", 5)]
    [Arguments(@"MATCH(""REP"", B2:I2, 0)", 4)]
    [Arguments("MATCH(95, B3:I3, 0)", 6)]
    [Arguments("MATCH(DATE(2015,1,6), B3:I3, 0)", 2)]
    [Arguments("MATCH(1.99, 3:3, 0)", 8)]
    [Arguments("MATCH(43, B:B, 0)", 45)]
    [Arguments(@"MATCH(""cENtraL"", D3:D45, 0)", 2)]
    [Arguments("MATCH(4.99, H:H, 0)", 5)]
    [Arguments(@"MATCH(""Rapture"", B2:I2, 1)", 2)]
    [Arguments("MATCH(22.5, B3:B45, 1)", 22)]
    [Arguments(@"MATCH(""Rep"", B2:I2)", 4)]
    [Arguments(@"MATCH(""Rep"", B2:I2, 1)", 4)]
    [Arguments("MATCH(40, G3:G6, -1)", 2)]
    [Arguments(@"MATCH(""Rep"", B2:I5)", XLError.NoValueAvailable)]
    [Arguments(@"MATCH(""Dummy"", B2:I2, 0)", XLError.NoValueAvailable)]
    [Arguments("MATCH(4.5,B3:B45,-1)", XLError.NoValueAvailable)]
    public async Task Match_demo_sheet(string formula, object result)
    {
        var actual = ws.Evaluate(formula);
        await Assert.That(actual).IsEqualTo(ExpectedCellValue.From(result));
    }

    [Test]
    public async Task Match_examples()
    {
        // Examples from specification
        await Assert.That(XLWorkbook.EvaluateExpr("MATCH(39,{25,38,40,41},1)")).IsEqualTo(2);
        await Assert.That(XLWorkbook.EvaluateExpr("MATCH(41,{25,38,40,41},0)")).IsEqualTo(4);

        // Example from office website
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Cell("A1").InsertData(new object[]
        {
            ("Product", "Count"),
            ("Bananas", 25),
            ("Oranges", 38),
            ("Apples", 40),
            ("Pears", 41),
        });

        await Assert.That(sheet.Evaluate("MATCH(39,B2:B5,1)")).IsEqualTo(2);
        await Assert.That(sheet.Evaluate("MATCH(41,B2:B5,0)")).IsEqualTo(4);
        await Assert.That(sheet.Evaluate("MATCH(40,B2:B5,-1)")).IsEqualTo(XLError.NoValueAvailable);
    }

    [Test]
    [Arguments("MATCH(5, {10,5,4,5,5,5,5,5}, -1)", 2)] // Doesn't use bisection, otherwise it would pick later position
    [Arguments("MATCH(5, {10,4,5}, -1)", 1)] // Because 4 is less than the target, search stops. Values should be descending.
    [Arguments("MATCH(5, {\"5\",10,\"4\",FALSE,TRUE,#DIV/0!,5,3}, -1)", 7)] // Non-target values are ignored
    [Arguments("MATCH(6, {\"4\",10,\"4\",FALSE,TRUE,#DIV/0!,5,3}, -1)", 2)] // Returned position is of the correct type, not just before less than target.
    [Arguments("MATCH(5, {\"5\"}, -1)", XLError.NoValueAvailable)] // String values are not converted to numbers
    [Arguments("MATCH(5, {4}, -1)", XLError.NoValueAvailable)]
    [Arguments("MATCH(5, {10}, -1)", 1)]
    [Arguments("MATCH(5, {TRUE}, -1)", XLError.NoValueAvailable)]
    [Arguments("MATCH(\"c\", {\"E\",4,\"D\",\"B\"}, -1)", 3)]
    [Arguments("MATCH(FALSE, {TRUE,TRUE,\"FALSE\",0,FALSE,FALSE}, -1)", 5)]
    public async Task Match_from_descending(string formula, object result)
    {
        var actual = XLWorkbook.EvaluateExpr(formula);
        await Assert.That(actual).IsEqualTo(ExpectedCellValue.From(result));
    }

    [Test]
    [Arguments("MATCH(35,{25,38,24,35,70},0)", 4)] // Finds value even in unsorted
    [Arguments("MATCH(35,{\"35\",38,24,35,70},0)", 4)] // String values are not converted, must match type
    [Arguments("MATCH(1,{5},0)", XLError.NoValueAvailable)] // Nothing found
    [Arguments("MATCH(\"35\",{35,38,24,\"35\",70},0)", 4)] // String target is not converted, must match type
    [Arguments("MATCH(\"c*\",{\"a\",\"cd\"},0)", 2)] // Consider string targets wildcards
    [Arguments("MATCH(TRUE, {0,\"TRUE\",FALSE,TRUE,1},0)", 4)]
    public async Task Match_from_unsorted(string formula, object result)
    {
        var actual = XLWorkbook.EvaluateExpr(formula);
        await Assert.That(actual).IsEqualTo(ExpectedCellValue.From(result));
    }

    [Test]
    [Arguments("MATCH(39,{25,38,38,38,40,41},1)", 4)] // When there is a sequence of target values, return last one
    [Arguments("MATCH(20,{25,38,40},1)", XLError.NoValueAvailable)] // Nothing found, even smallest value is greater than target
    [Arguments("MATCH(25,{20,TRUE,FALSE,38,40},1)", 1)] // If found value is <= target, return position of value, not subsequent types that are ignored
    [Arguments("MATCH(8, {FALSE;FALSE}, 1)", XLError.NoValueAvailable)] // Not even one value of target type
    [Arguments("MATCH(5, {1,2,3}, 1)", 3)] // If target value is greater than the last element of same type, return the position of the last element
    [Arguments("MATCH(\"zzz\",{\"a\";\"b\";1;2},1)", 2)] // The last text, not the numbers after it
    public async Task Match_from_ascending(string formula, object result)
    {
        var actual = XLWorkbook.EvaluateExpr(formula);
        await Assert.That(actual).IsEqualTo(ExpectedCellValue.From(result));
    }

    [Test]
    [Arguments("MATCH(17, {14;5;3;5;11;12;11;13;13;4})", 10)]
    [Arguments("MATCH(12, {5;15;18;18;11;1;15;17})", 1)]
    [Arguments("MATCH(4, {10,3,FALSE, FALSE,FALSE})", XLError.NoValueAvailable)]
    [Arguments("MATCH(8, {14;0;17;FALSE;8})", XLError.NoValueAvailable)]
    public async Task Match_from_ascending_matches_excel(string formula, object result)
    {
        // The bisection algorithm should match Excel. That is checked by supplying
        // non-ascending data and checking the result against Excel result. Use random
        // generator to generate formulas + compare with Excel when modifying the algorithm.
        var actual = XLWorkbook.EvaluateExpr(formula);
        await Assert.That(actual).IsEqualTo(ExpectedCellValue.From(result));
    }

    [Test]
    [Arguments("MATCH(#DIV/0!,{1,2,3},1)", XLError.DivisionByZero)] // Scalar argument is error -> propagate
    [Arguments("MATCH(IF(TRUE,),{1,2,3},1)", XLError.NoValueAvailable)] // Return not found for blank value
    [Arguments("MATCH(1,{1,2;3,4},1)", XLError.NoValueAvailable)] // Must be either row or column, the array is 2x2
    [Arguments("MATCH(1,{3,2,1},-2)", 3)] // Match type can be negative for match type -1
    [Arguments("MATCH(1,{1,2,3}, 2)", 1)] // Match type can be positive for match type 1
    [Arguments("MATCH(2,{1;2;3}, 2)", 2)] // Match returns position from start both in row or column
    [Arguments("MATCH(2,{1,2,3}, 2)", 2)] // Match returns position from start both in row or column
    [Arguments("MATCH(3,{1,2,3,4,5})", 3)] // Default match type is 1 (ascending bisection)
    [Arguments("MATCH(3,3)", XLError.NoValueAvailable)] // Scalar values are not converted to 1x1 array
    public async Task Match_edge_conditions(string formula, object result)
    {
        var actual = XLWorkbook.EvaluateExpr(formula);
        await Assert.That(actual).IsEqualTo(ExpectedCellValue.From(result));
    }

    [Test]
    public async Task Match_accepts_single_cell_as_values()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Cell("A1").Value = 5;
        await Assert.That(sheet.Evaluate("MATCH(5, A1)")).IsEqualTo(1);
    }

    [Test]
    public async Task Row()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Data");
        wb.AddWorksheet("Other");

        // If no argument, function uses the address of the cell that contains the formula
        await Assert.That(ws.Cell("M60").SetFormulaA1("ROW()").Value).IsEqualTo(60);

        // With a reference, it returns the row number
        await Assert.That(ws.Cell("A1").SetFormulaA1("ROW(C12)").Value).IsEqualTo(12);

        // If a full row reference to a single row is used, return the row number
        await Assert.That(ws.Cell("A2").SetFormulaA1("ROW(40:40)").Value).IsEqualTo(40);

        // Return a vertical array for multiple rows. SUMPRODUCT takes the array, where Excel stores SUM(ROW(4:7)) as SUM(@ROW(4:7)).
        await Assert.That(ws.Cell("A3").SetFormulaA1("SUMPRODUCT(ROW(4:7))").Value).IsEqualTo(4 + 5 + 6 + 7);
        await Assert.That(ws.Cell("A4").SetFormulaA1("SUMPRODUCT(ROW(C2:Z4))").Value).IsEqualTo(2 + 3 + 4);

        // Not contiguous range (multiple areas) returns #REF!
        await Assert.That(ws.Cell("A5").SetFormulaA1("ROW((D5:G10,I8:K12))").Value).IsEqualTo(XLError.CellReference);

        // Invalid references return #REF!
        await Assert.That(ws.Cell("A6").SetFormulaA1("ROW(NonExistent!F10)").Value).IsEqualTo(XLError.CellReference);

        // Return row number even for different worksheet
        await Assert.That(ws.Cell("A7").SetFormulaA1("ROW(Other!E14)").Value).IsEqualTo(14);

        // Unexpected types return error
        await Assert.That(ws.Cell("A8").SetFormulaA1("ROW(IF(TRUE,TRUE))").Value).IsEqualTo(XLError.IncompatibleValue);
        await Assert.That(ws.Cell("A9").SetFormulaA1("ROW(IF(TRUE,5))").Value).IsEqualTo(XLError.IncompatibleValue);
        await Assert.That(ws.Cell("A10").SetFormulaA1("ROW(IF(TRUE,\"G15\"))").Value).IsEqualTo(XLError.IncompatibleValue);
        await Assert.That(ws.Cell("A11").SetFormulaA1("ROW(#DIV/0!)").Value).IsEqualTo(XLError.DivisionByZero);

        // Properly works even in array formulas, where border between references and arrays blurs.
        ws.Range("A12:A13").FormulaArrayA1 = "ROW(2:3)";
        await Assert.That(ws.Cell("A12").Value).IsEqualTo(2);
        await Assert.That(ws.Cell("A13").Value).IsEqualTo(3);
    }

    [Test]
    public async Task Rows_Blank_ReturnsValueError()
    {
        await Assert.That(XLWorkbook.EvaluateExpr("ROWS(IF(TRUE,,))")).IsEqualTo(XLError.IncompatibleValue);
    }

    [Test]
    [Arguments("0")]
    [Arguments("1")]
    [Arguments("99")]
    [Arguments("-10")]
    [Arguments("TRUE")]
    [Arguments("FALSE")]
    [Arguments("\"\"")]
    [Arguments("\"A\"")]
    [Arguments("\"Hello World\"")]
    public async Task Rows_ScalarValues_ReturnsOne(string value)
    {
        await Assert.That(XLWorkbook.EvaluateExpr($"ROWS({value})")).IsEqualTo(1);
    }

    [Test]
    public async Task Rows_Error_ReturnsError()
    {
        await Assert.That(XLWorkbook.EvaluateExpr("ROWS(#DIV/0!)")).IsEqualTo(XLError.DivisionByZero);
    }

    [Test]
    [Arguments("{1}", 1)]
    [Arguments("{1;2;3}", 3)]
    [Arguments("{1,2,3,4;5,6,7,8;9,10,11,12}", 3)]
    [Arguments("{TRUE;#DIV/0!}", 2)]
    public async Task Rows_Arrays_ReturnsNumberOfRows(string array, int expectedColumnCount)
    {
        await Assert.That(XLWorkbook.EvaluateExpr($"ROWS({array})")).IsEqualTo(expectedColumnCount);
    }

    [Test]
    [Arguments("C3", 1)]
    [Arguments("B3:E12", 10)]
    [Arguments("AA21:AC400", 380)]
    public async Task Rows_References_ReturnsNumberOfColumns(string range, int expectedColumnCount)
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        await Assert.That(sheet.Evaluate($"ROWS({range})")).IsEqualTo(expectedColumnCount);
    }

    [Test]
    public async Task Rows_NonContiguousReferences_ReturnsReferenceError()
    {
        // Spec says #NULL!, but Excel says #REF!
        await Assert.That(XLWorkbook.EvaluateExpr("ROWS((A1,C3))")).IsEqualTo(XLError.CellReference);
    }

    [Test]
    public async Task Vlookup()
    {
        // Range lookup false = exact match
        var value = ws.Evaluate("=VLOOKUP(3,Data!$B$2:$I$71,3,FALSE)");
        await Assert.That(value).IsEqualTo("Central");

        value = ws.Evaluate("=VLOOKUP(DATE(2015,5,22),Data!C:I,7,FALSE)");
        await Assert.That(value).IsEqualTo(63.68);

        value = ws.Evaluate(@"=VLOOKUP(""Central"",Data!D:E,2,FALSE)");
        await Assert.That(value).IsEqualTo("Kivell");

        // Case insensitive lookup
        value = ws.Evaluate(@"=VLOOKUP(""central"",Data!D:E,2,FALSE)");
        await Assert.That(value).IsEqualTo("Kivell");

        // Range lookup true = approximate match
        value = ws.Evaluate("=VLOOKUP(3,Data!$B$2:$I$71,8,TRUE)");
        await Assert.That(value).IsEqualTo(179.64);

        value = ws.Evaluate("=VLOOKUP(3,Data!$B$2:$I$71,8)");
        await Assert.That(value).IsEqualTo(179.64);

        value = ws.Evaluate("=VLOOKUP(3,Data!$B$2:$I$71,8,)");
        await Assert.That(value).IsEqualTo(179.64);

        value = ws.Evaluate("=VLOOKUP(14.5,Data!$B$2:$I$71,8,TRUE)");
        await Assert.That(value).IsEqualTo(174.65);

        value = ws.Evaluate("=VLOOKUP(50,Data!$B$2:$I$71,8,TRUE)");
        await Assert.That(value).IsEqualTo(139.72);
    }

    [Test]
    public async Task Vlookup_ElementNotFound_ReturnsNotAvailableError()
    {
        // Value not present in the range for exact search
        await Assert.That(ws.Evaluate(@"=VLOOKUP("""",Data!$B$2:$I$71,3,FALSE)")).IsEqualTo(XLError.NoValueAvailable);
        await Assert.That(ws.Evaluate("=VLOOKUP(50,Data!$B$2:$I$71,3,FALSE)")).IsEqualTo(XLError.NoValueAvailable);

        // Value in approximate search that is lower than first element
        await Assert.That(ws.Evaluate("=VLOOKUP(-1,Data!$B$2:$I$71,2,TRUE)")).IsEqualTo(XLError.NoValueAvailable);
    }

    [Test]
    public async Task Vlookup_UnexpectedArguments()
    {
        // Lookup value can't be an error
        await Assert.That(ws.Evaluate("=VLOOKUP(#DIV/0!,B2:I71,1)")).IsEqualTo(XLError.DivisionByZero);

        // Text value can't be over 255 chars
        await Assert.That(ws.Evaluate($"=VLOOKUP(\"{new string('A', 256)}\",B2:I71,1)")).IsEqualTo(XLError.IncompatibleValue);

        await Assert.That(ws.Evaluate("=VLOOKUP(1,1,1)")).IsEqualTo(XLError.NoValueAvailable);
        await Assert.That(ws.Evaluate("=VLOOKUP(1,TRUE,1)")).IsEqualTo(XLError.NoValueAvailable);
        await Assert.That(ws.Evaluate("=VLOOKUP(1,\"5\",1)")).IsEqualTo(XLError.NoValueAvailable);
        await Assert.That(ws.Evaluate("=VLOOKUP(1,\"x\",1)")).IsEqualTo(XLError.IncompatibleValue);

        // If range is a non-contiguous range, #N/A
        await Assert.That(ws.Evaluate("=VLOOKUP(1,(B2:I5,B6:I10),1)")).IsEqualTo(XLError.NoValueAvailable);

        // The column index must be at most the same as width of the range. It is 9 here, but range is 8 cell wide.
        await Assert.That(ws.Evaluate("=VLOOKUP(20,B2:I71,9,FALSE)")).IsEqualTo(XLError.CellReference);
        // The column index must be at least 1. It is 0 here.
        await Assert.That(ws.Evaluate("=VLOOKUP(20,B2:I71,0,FALSE)")).IsEqualTo(XLError.IncompatibleValue);
    }

    [Test]
    public async Task Vlookup_ColumnIndexParameter_UsesValueSemantic()
    {
        // If column index is not a whole number, it is truncated, so here 1.9 is truncated to 1
        await Assert.That(ws.Evaluate("=VLOOKUP(14,B2:I71,1.9)")).IsEqualTo(14.0);

        // Column index is evaluated using a VALUE semantic
        await Assert.That(ws.Evaluate("=VLOOKUP(3,B2:I71,\"2 5/2\")")).IsEqualTo("Jardine");
    }

    [Test]
    [Arguments("\"TRUE\"")]
    [Arguments("1")]
    [Arguments("TRUE")]
    public async Task Vlookup_FlagParameter_CoercedToBoolean(string flagValue)
    {
        await Assert.That(ws.Evaluate($"VLOOKUP(5,B2:I71,1,{flagValue})")).IsEqualTo(5.0);
    }

    [Test]
    public async Task Vlookup_BlankLookupValue_BehavesAsZero()
    {
        using var wb = new XLWorkbook();
        var worksheet = wb.AddWorksheet();
        worksheet.Cell("A1").InsertData(Enumerable.Range(-5, 10).Select(x => new object[] { x, $"Row with value {x}" }));

        var actual = worksheet.Evaluate("VLOOKUP(IF(TRUE,,),A1:B10,2)");

        await Assert.That(actual).IsEqualTo("Row with value 0");
    }

    [Test]
    public async Task Vlookup_ApproximateSearch_OmitsValuesWithDifferentType()
    {
        using var wb = new XLWorkbook();
        var worksheet = wb.AddWorksheet();
        worksheet.Cell("A1").Value = "0";
        worksheet.Cell("A2").Value = "1";
        worksheet.Cell("A3").Value = 1;
        worksheet.Cell("A4").Value = "0";
        worksheet.Cell("A5").Value = "text";
        worksheet.Cell("A6").Value = Blank.Value;
        worksheet.Cell("A7").Value = 2;
        worksheet.Cell("B1").InsertData(Enumerable.Range(1, 7).Select(x => $"Row {x}"));

        var actual = worksheet.Evaluate("VLOOKUP(1.9,A1:B7,2,TRUE)");
        await Assert.That(actual).IsEqualTo("Row 3");
    }

    [Test]
    public async Task Vlookup_OnlyCellsWithDifferentType_ReturnsNotAvailable()
    {
        using var wb = new XLWorkbook();
        var worksheet = wb.AddWorksheet();
        await Assert.That(worksheet.Evaluate("VLOOKUP(1,A1,1,TRUE)")).IsEqualTo(XLError.NoValueAvailable);
    }

    [Test]
    public async Task Vlookup_OnlyOneValueSurroundedByIgnoredTypes()
    {
        using var wb = new XLWorkbook();
        var worksheet = wb.AddWorksheet();
        worksheet.Cell("A3").Value = 5;

        await Assert.That(worksheet.Evaluate("VLOOKUP(6,A1:A5,1,TRUE)")).IsEqualTo(5);
    }

    [Test]
    public async Task Vlookup_ResultAtTheHighestCellWithTrailingDifferentTypeAtTheEnd()
    {
        using var wb = new XLWorkbook();
        var worksheet = wb.AddWorksheet();
        worksheet.Cell("A1").Value = 1;
        worksheet.Cell("A2").Value = 2;
        worksheet.Cell("A3").Value = 3;
        worksheet.Cell("A4").Value = Blank.Value;

        await Assert.That(worksheet.Evaluate("VLOOKUP(3,A1:A4,1,TRUE)")).IsEqualTo(3);
    }

    [Test]
    public async Task Vlookup_ApproximateSearch_ReturnsLastRowForMultipleEqualValues()
    {
        var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Cell("A1").Value = 1;
        sheet.Cell("A2").Value = 3;
        sheet.Cell("A3").Value = 3;
        sheet.Cell("A4").Value = 3;
        sheet.Cell("A5").Value = 3;
        sheet.Cell("A6").Value = 3;
        sheet.Cell("A7").Value = 3;
        sheet.Cell("A8").Value = 9;
        sheet.Cell("B1").InsertData(Enumerable.Range(1, 8));

        // If there is a section of values with same value, return the value at the highest row
        var actual = sheet.Evaluate("VLOOKUP(3, A1:B8, 2, TRUE)");
        await Assert.That(actual).IsEqualTo(7);

        // If the last value is in the highest row, just return value outright
        actual = sheet.Evaluate("VLOOKUP(3, A2:B7, 2, TRUE)");
        await Assert.That(actual).IsEqualTo(7);
    }

    [Test]
    public async Task Vlookup_CanSearchArrays()
    {
        await Assert.That(XLWorkbook.EvaluateExpr("VLOOKUP(4, {1,2; 3,2; 5,3; 7,4}, 2)")).IsEqualTo(2);
    }

    [Test]
    public async Task Vlookup_Wildcard_AsteriskMatchesAnyCharacters()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Cell("A1").Value = "Apple";
        sheet.Cell("A2").Value = "Banana";
        sheet.Cell("A3").Value = "Avocado";
        sheet.Cell("B1").Value = 1;
        sheet.Cell("B2").Value = 2;
        sheet.Cell("B3").Value = 3;

        await Assert.That(sheet.Evaluate(@"VLOOKUP(""A*"",A1:B3,2,FALSE)")).IsEqualTo(1);
        await Assert.That(sheet.Evaluate(@"VLOOKUP(""B*"",A1:B3,2,FALSE)")).IsEqualTo(2);
        await Assert.That(sheet.Evaluate(@"VLOOKUP(""*pple"",A1:B3,2,FALSE)")).IsEqualTo(1);
    }

    [Test]
    public async Task Vlookup_Wildcard_IsCaseInsensitive()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Cell("A1").Value = "Apple";
        sheet.Cell("A2").Value = "Banana";
        sheet.Cell("B1").Value = 1;
        sheet.Cell("B2").Value = 2;

        // Lowercase pattern against uppercase cell value
        await Assert.That(sheet.Evaluate(@"VLOOKUP(""a*"",A1:B2,2,FALSE)")).IsEqualTo(1);
        await Assert.That(sheet.Evaluate(@"VLOOKUP(""*pple"",A1:B2,2,FALSE)")).IsEqualTo(1);

        // Uppercase pattern against mixed-case cell value
        await Assert.That(sheet.Evaluate(@"VLOOKUP(""*PPLE"",A1:B2,2,FALSE)")).IsEqualTo(1);
        await Assert.That(sheet.Evaluate(@"VLOOKUP(""BANANA"",A1:B2,2,FALSE)")).IsEqualTo(2);
    }

    [Test]
    public async Task Vlookup_Wildcard_QuestionMarkMatchesSingleCharacter()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Cell("A1").Value = "Ab";
        sheet.Cell("A2").Value = "Abc";
        sheet.Cell("A3").Value = "Abcd";
        sheet.Cell("B1").Value = 1;
        sheet.Cell("B2").Value = 2;
        sheet.Cell("B3").Value = 3;

        // A? matches exactly two characters starting with A
        await Assert.That(sheet.Evaluate(@"VLOOKUP(""A?"",A1:B3,2,FALSE)")).IsEqualTo(1);

        // A?? matches exactly three characters starting with A
        await Assert.That(sheet.Evaluate(@"VLOOKUP(""A??"",A1:B3,2,FALSE)")).IsEqualTo(2);
    }

    [Test]
    public async Task Vlookup_Wildcard_EscapedWildcardMatchesLiteral()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Cell("A1").Value = "A*B";
        sheet.Cell("A2").Value = "AXB";
        sheet.Cell("B1").Value = 1;
        sheet.Cell("B2").Value = 2;

        // ~* matches literal asterisk
        await Assert.That(sheet.Evaluate(@"VLOOKUP(""A~*B"",A1:B2,2,FALSE)")).IsEqualTo(1);
    }

    [Test]
    public async Task Vlookup_Wildcard_NoMatch_ReturnsNA()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Cell("A1").Value = "Apple";
        sheet.Cell("B1").Value = 1;

        await Assert.That(sheet.Evaluate(@"VLOOKUP(""Z*"",A1:B1,2,FALSE)")).IsEqualTo(XLError.NoValueAvailable);
    }

    [Test]
    public async Task Vlookup_Wildcard_NonTextLookupStillWorks()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Cell("A1").Value = 10;
        sheet.Cell("A2").Value = 20;
        sheet.Cell("B1").Value = "ten";
        sheet.Cell("B2").Value = "twenty";

        await Assert.That(sheet.Evaluate("VLOOKUP(10,A1:B2,2,FALSE)")).IsEqualTo("ten");
    }

    [Test]
    public async Task Hlookup_Wildcard_AsteriskMatchesAnyCharacters()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Cell("A1").Value = "Apple";
        sheet.Cell("B1").Value = "Banana";
        sheet.Cell("C1").Value = "Avocado";
        sheet.Cell("A2").Value = 1;
        sheet.Cell("B2").Value = 2;
        sheet.Cell("C2").Value = 3;

        await Assert.That(sheet.Evaluate(@"HLOOKUP(""A*"",A1:C2,2,FALSE)")).IsEqualTo(1);
        await Assert.That(sheet.Evaluate(@"HLOOKUP(""B*"",A1:C2,2,FALSE)")).IsEqualTo(2);
    }

    [Test]
    public async Task Hlookup_Wildcard_QuestionMarkMatchesSingleCharacter()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Cell("A1").Value = "Ab";
        sheet.Cell("B1").Value = "Abc";
        sheet.Cell("A2").Value = 1;
        sheet.Cell("B2").Value = 2;

        await Assert.That(sheet.Evaluate(@"HLOOKUP(""A?"",A1:B2,2,FALSE)")).IsEqualTo(1);
    }

    [Test]
    public async Task Hlookup_Wildcard_EscapedWildcardMatchesLiteral()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Cell("A1").Value = "A*B";
        sheet.Cell("B1").Value = "AXB";
        sheet.Cell("A2").Value = 1;
        sheet.Cell("B2").Value = 2;

        await Assert.That(sheet.Evaluate(@"HLOOKUP(""A~*B"",A1:B2,2,FALSE)")).IsEqualTo(1);
    }

    [Test]
    public async Task Hlookup_Wildcard_NoMatch_ReturnsNA()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Cell("A1").Value = "Apple";
        sheet.Cell("A2").Value = 1;

        await Assert.That(sheet.Evaluate(@"HLOOKUP(""Z*"",A1:A2,2,FALSE)")).IsEqualTo(XLError.NoValueAvailable);
    }

    #region INDIRECT

    [Test]
    public async Task Indirect_BasicA1Reference()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Cell("A1").Value = 42;
        await Assert.That(sheet.Evaluate("INDIRECT(\"A1\")")).IsEqualTo(42);
    }

    [Test]
    public async Task Indirect_AbsoluteReference()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Cell("B2").Value = "Hello";
        await Assert.That(sheet.Evaluate("INDIRECT(\"$B$2\")")).IsEqualTo("Hello");
    }

    [Test]
    public async Task Indirect_RangeReference_ReturnsReferenceUsableByOtherFunctions()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Cell("A1").Value = 1;
        sheet.Cell("A2").Value = 2;
        sheet.Cell("B1").Value = 3;
        sheet.Cell("B2").Value = 4;
        await Assert.That(sheet.Evaluate("SUM(INDIRECT(\"A1:B2\"))")).IsEqualTo(10.0);
    }

    [Test]
    public async Task Indirect_EmptyString_ReturnsCellReferenceError()
    {
        await Assert.That(XLWorkbook.EvaluateExpr("INDIRECT(\"\")")).IsEqualTo(XLError.CellReference);
    }

    [Test]
    public async Task Indirect_SheetPrefix()
    {
        using var wb = new XLWorkbook();
        var sheet1 = wb.AddWorksheet("Sheet1");
        var sheet2 = wb.AddWorksheet("Sheet2");
        sheet2.Cell("A1").Value = 99;
        await Assert.That(sheet1.Evaluate("INDIRECT(\"Sheet2!A1\")")).IsEqualTo(99);
    }

    [Test]
    public async Task Indirect_InvalidReference_ReturnsCellReferenceError()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        await Assert.That(sheet.Evaluate("INDIRECT(\"XYZ\")")).IsEqualTo(XLError.CellReference);
    }

    [Test]
    [Arguments("A99999999999")]
    [Arguments("A1:A99999999999")]
    [Arguments("A1:B")]
    [Arguments("$:$")]
    [Arguments("ZZZZ1")]
    public async Task Indirect_address_shaped_text_naming_no_cell_returns_reference_error(string address)
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        await Assert.That(sheet.Evaluate($"INDIRECT(\"{address}\")")).IsEqualTo(XLError.CellReference);
    }

    [Test]
    public async Task Indirect_DefinedName()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Cell("C3").Value = 77;
        wb.DefinedNames.Add("MyRange", "Sheet1!$C$3");
        await Assert.That(sheet.Evaluate("INDIRECT(\"MyRange\")")).IsEqualTo(77);
    }

    [Test]
    public async Task Indirect_SheetScopedDefinedName()
    {
        using var wb = new XLWorkbook();
        var sheet1 = wb.AddWorksheet("Sheet1");
        var sheet2 = wb.AddWorksheet("Sheet2");
        sheet2.Cell("B2").Value = 55;
        sheet2.DefinedNames.Add("LocalName", "Sheet2!$B$2");
        await Assert.That(sheet1.Evaluate("INDIRECT(\"Sheet2!LocalName\")")).IsEqualTo(55);
    }

    [Test]
    public async Task Indirect_A1FlagTrue_SameAsDefault()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Cell("A1").Value = 5;
        await Assert.That(sheet.Evaluate("INDIRECT(\"A1\", TRUE)")).IsEqualTo(5);
    }

    [Test]
    public async Task Indirect_R1C1Style()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Cell("A1").Value = 123;
        await Assert.That(sheet.Evaluate("INDIRECT(\"R1C1\", FALSE)")).IsEqualTo(123);
    }

    [Test]
    public async Task Indirect_QuotedSheetNameWithApostrophe()
    {
        using var wb = new XLWorkbook();
        var sheet1 = wb.AddWorksheet("Main");
        var sheet2 = wb.AddWorksheet("Bob's");
        sheet2.Cell("A1").Value = 42;
        await Assert.That(sheet1.Evaluate("INDIRECT(\"'Bob''s'!A1\")")).IsEqualTo(42);
    }

    [Test]
    public async Task Indirect_unescapes_apostrophe_inside_quoted_sheet_name()
    {
        // #625: the sheet name is unquoted and its doubled apostrophe collapsed exactly once.
        using var wb = new XLWorkbook();
        var main = wb.AddWorksheet("Main");
        wb.AddWorksheet("O'Brien").Cell("A1").Value = 42;
        wb.AddWorksheet("O''Kelly").Cell("A1").Value = 7;

        await Assert.That(main.Evaluate("INDIRECT(\"'O''Brien'!A1\")")).IsEqualTo(42);
        await Assert.That(main.Evaluate("INDIRECT(\"'O''''Kelly'!A1\")")).IsEqualTo(7);
    }

    [Test]
    public async Task Indirect_R1C1Range()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Cell("A1").Value = 1;
        sheet.Cell("A2").Value = 2;
        sheet.Cell("C3").Value = 10;
        await Assert.That(sheet.Evaluate("SUM(INDIRECT(\"R1C1:R3C3\", FALSE))")).IsEqualTo(13.0);
    }

    [Test]
    [Arguments("R1C1\n", 1, 1)]
    [Arguments("R1C1\n\n", 1, 1)]
    [Arguments("R1C1 ", 1, 1)]
    [Arguments("r2c3", 2, 3)]
    [Arguments("R1048576C16384", 1048576, 16384)]
    public async Task Indirect_R1C1_resolves(string text, int row, int column)
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Cell("A1").Value = text;

        await Assert.That(sheet.Evaluate("ROW(INDIRECT(A1, FALSE))")).IsEqualTo(row);
        await Assert.That(sheet.Evaluate("COLUMN(INDIRECT(A1, FALSE))")).IsEqualTo(column);
    }

    [Test]
    [Arguments("R1C1\r")]
    [Arguments("\nR1C1")]
    [Arguments("R1C")]
    [Arguments("RC1")]
    [Arguments("R0C1")]
    [Arguments("R1C0")]
    [Arguments("R1048577C1")]
    [Arguments("R1C16385")]
    [Arguments("R99999999999C1")]
    [Arguments("R1C99999999999")]
    [Arguments("R+1C1")]
    [Arguments("R١C١")] // Arabic-Indic digits: '\d' matched them and int.TryParse then rejected them
    [Arguments("R1C1\0")] // int.TryParse ignores trailing NULs; the regex did not
    [Arguments("R1\0C1")]
    [Arguments("R1C1\0\0")]
    [Arguments("R1C1\n\0")]
    public async Task Indirect_R1C1_is_a_reference_error(string text)
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Cell("A1").Value = text;

        await Assert.That(sheet.Evaluate("INDIRECT(A1, FALSE)")).IsEqualTo(XLError.CellReference);
    }

    /// <summary>
    /// INDIRECT read an R1C1 cell with a regex with a 150 ms timeout, and the timeout is wall-clock
    /// time: a thread descheduled or paused by GC mid-match threw RegexMatchTimeoutException out of
    /// the cell's value, whatever the text (#818). It is a scan now. This pins the scan to the
    /// regex's language, and the oracle is the old pattern with no timeout. Its '$' let one final
    /// line feed through; INDIRECT now drops any run of trailing spaces and line feeds, as Excel
    /// does (#820), so the oracle allows that run instead. The inputs are built from the pieces of
    /// a valid reference, so that a fair share of them resolve.
    /// </summary>
    [Test]
    public async Task Indirect_R1C1_resolves_the_language_the_regex_accepted()
    {
        var oracle = new System.Text.RegularExpressions.Regex(
            @"^R(\d+)C(\d+)[ \n]*\z",
            System.Text.RegularExpressions.RegexOptions.IgnoreCase
            | System.Text.RegularExpressions.RegexOptions.CultureInvariant);

        // '٣' is an Arabic-Indic digit, which '\d' matches; 'ſ' and 'K' (Kelvin) are the letters
        // that fold to ASCII under some case mappings.
        string[] numbers = ["0", "1", "9", "42", "16384", "16385", "1048576", "1048577", "2147483647", "2147483648", "99999999999", "٣", "1٣", "007"];
        string[] letters = ["R", "r", "C", "c", "x", "ſ", "K", ""];
        // '\0' because int.TryParse ignores trailing NULs, which the regex never matched.
        string[] separators = ["", "\n", "\r", " ", "-", "+", ":", "\0"];

        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        var random = new Random(7);
        var resolved = 0;
        const int cases = 100_000;
        for (var i = 0; i < cases; i++)
        {
            var text = string.Concat(
                random.Next(10) == 0 ? separators[random.Next(separators.Length)] : "",
                random.Next(12) == 0 ? letters[random.Next(letters.Length)] : "R",
                random.Next(3) == 0 ? numbers[random.Next(numbers.Length)] : random.Next(1, 20000).ToString(),
                random.Next(12) == 0 ? separators[random.Next(separators.Length)] : "",
                random.Next(12) == 0 ? letters[random.Next(letters.Length)] : "C",
                random.Next(3) == 0 ? numbers[random.Next(numbers.Length)] : random.Next(1, 20000).ToString(),
                random.Next(4) == 0 ? separators[random.Next(separators.Length)] : "");

            XLCellValue expected = XLError.CellReference;
            var match = oracle.Match(text);
            if (match.Success
                && int.TryParse(match.Groups[1].Value, out var row)
                && int.TryParse(match.Groups[2].Value, out var column)
                && row is >= 1 and <= XLHelper.MaxRowNumber
                && column is >= 1 and <= XLHelper.MaxColumnNumber)
            {
                expected = row;
                resolved++;
            }

            sheet.Cell("A1").Value = text;
            var actual = sheet.Evaluate("ROW(INDIRECT(A1, FALSE))");
            if (!actual.Equals(expected))
                await Assert.That(actual).IsEqualTo(expected).Because($"'{text}'");
        }

        // Guards the generator: if almost nothing resolves, the test says little.
        await Assert.That(resolved).IsGreaterThan(cases / 4).Because($"{resolved} of {cases} resolved");
    }

    /// <summary>
    /// Excel reads INDIRECT's text as formula syntax, so spaces and line feeds may follow a token:
    /// at the end, around ':' and after '!'. Measured in Excel 365 over COM on 2026-10-26, with
    /// <c>Data!A1</c> = 123, <c>Data!B2</c> = 7 and the name <c>Foo</c> = <c>Data!$A$1</c> (#820).
    /// </summary>
    [Test]
    [Arguments("INDIRECT(\"A1\"&CHAR(10))", 123)]
    [Arguments("INDIRECT(\"$A$1\"&CHAR(10))", 123)]
    [Arguments("INDIRECT(\"A1\"&CHAR(10)&CHAR(10))", 123)]
    [Arguments("INDIRECT(\"A1 \")", 123)]
    [Arguments("INDIRECT(\"A1 \"&CHAR(10))", 123)]
    [Arguments("INDIRECT(\"A1\"&CHAR(10)&\" \")", 123)]
    [Arguments("SUM(INDIRECT(\"A1:B2\"&CHAR(10)))", 130)]
    [Arguments("SUM(INDIRECT(\"Data!A1:B2\"&CHAR(10)))", 130)]
    [Arguments("SUM(INDIRECT(\"A1 :A1\"))", 123)]
    [Arguments("SUM(INDIRECT(\"A1: A1\"))", 123)]
    [Arguments("INDIRECT(\"Data!A1 \")", 123)]
    [Arguments("INDIRECT(\"Data! A1\")", 123)]
    [Arguments("INDIRECT(\"Foo \")", 123)]
    [Arguments("INDIRECT(\"Foo\"&CHAR(10))", 123)]
    [Arguments("INDIRECT(\"R1C1\"&CHAR(10),FALSE)", 123)]
    [Arguments("INDIRECT(\"R1C1 \",FALSE)", 123)]
    [Arguments("INDIRECT(\"R1C1 \"&CHAR(10),FALSE)", 123)]
    [Arguments("SUM(INDIRECT(\"R1C1:R1C1\"&CHAR(10),FALSE))", 123)]
    [Arguments("SUM(INDIRECT(\"R1C1 :R1C1\",FALSE))", 123)]
    public async Task Indirect_allows_spaces_and_line_feeds_after_a_token(string formula, double expected)
    {
        using var wb = new XLWorkbook();
        var data = wb.AddWorksheet("Data");
        data.Cell("A1").Value = 123;
        data.Cell("B2").Value = 7;
        wb.DefinedNames.Add("Foo", "Data!$A$1");

        await Assert.That(data.Evaluate(formula)).IsEqualTo(expected);
    }

    /// <summary>
    /// Excel gives <c>#REF!</c> for leading whitespace, and for a trailing tab, CR, VT, FF or NBSP.
    /// </summary>
    [Test]
    [Arguments("INDIRECT(\" A1\")")]
    [Arguments("INDIRECT(CHAR(10)&\"A1\")")]
    [Arguments("INDIRECT(\" R1C1\",FALSE)")]
    [Arguments("INDIRECT(\"A1\"&CHAR(9))")]
    [Arguments("INDIRECT(\"A1\"&CHAR(13))")]
    [Arguments("INDIRECT(\"A1\"&CHAR(11))")]
    [Arguments("INDIRECT(\"A1\"&CHAR(12))")]
    [Arguments("INDIRECT(\"A1\"&CHAR(160))")]
    [Arguments("INDIRECT(\" \")")]
    [Arguments("INDIRECT(CHAR(10))")]
    [Arguments("INDIRECT(\"Data! \")")]
    [Arguments("INDIRECT(\" \",FALSE)")]
    [Arguments("INDIRECT(\"A1 : \")")]
    public async Task Indirect_rejects_leading_whitespace_and_other_trailing_whitespace(string formula)
    {
        using var wb = new XLWorkbook();
        var data = wb.AddWorksheet("Data");
        data.Cell("A1").Value = 123;

        await Assert.That(data.Evaluate(formula)).IsEqualTo(XLError.CellReference);
    }

    [Test]
    public async Task Indirect_NonExistentSheet_ReturnsCellReferenceError()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        await Assert.That(sheet.Evaluate("INDIRECT(\"NoSuchSheet!A1\")")).IsEqualTo(XLError.CellReference);
    }

    [Test]
    public async Task Indirect_DynamicReference()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Cell("A1").Value = "B2";
        sheet.Cell("B2").Value = 100;
        await Assert.That(sheet.Evaluate("INDIRECT(A1)")).IsEqualTo(100);
    }

    #endregion

    #region ADDRESS, CHOOSE and LOOKUP, with the values of Microsoft's function pages

    // https://support.microsoft.com/office/address-function-d0c26c0d-3991-446b-8de4-ab46431d4f89
    [Test]
    [Arguments("ADDRESS(2,3)", "$C$2")]
    [Arguments("ADDRESS(2,3,2)", "C$2")]
    [Arguments("ADDRESS(2,3,3)", "$C2")]
    [Arguments("ADDRESS(2,3,4)", "C2")]
    [Arguments("ADDRESS(2,3,2,FALSE)", "R2C[3]")]
    [Arguments("ADDRESS(2,3,1,FALSE)", "R2C3")]
    [Arguments("ADDRESS(2,3,3,FALSE)", "R[2]C3")]
    [Arguments("ADDRESS(2,3,4,FALSE)", "R[2]C[3]")]
    [Arguments("ADDRESS(2,3,1,FALSE,\"[Book1]Sheet1\")", "[Book1]Sheet1!R2C3")]
    [Arguments("ADDRESS(2,3,1,FALSE,\"EXCEL SHEET\")", "'EXCEL SHEET'!R2C3")]
    [Arguments("ADDRESS(1,1,1,TRUE,\"Sheet1\")", "Sheet1!$A$1")]
    [Arguments("ADDRESS(1,1,1,TRUE,\"O'Kelly\")", "'O''Kelly'!$A$1")]
    [Arguments("ADDRESS(1048576,16384)", "$XFD$1048576")]
    [Arguments("ADDRESS(2.9,3.9)", "$C$2")]
    public async Task Address_returns_the_text_of_the_cell(string formula, string expected)
    {
        await Assert.That(ws.Evaluate(formula)).IsEqualTo(expected);
    }

    [Test]
    [Arguments("ADDRESS(0,1)")]
    [Arguments("ADDRESS(1,0)")]
    [Arguments("ADDRESS(1048577,1)")]
    [Arguments("ADDRESS(1,16385)")]
    [Arguments("ADDRESS(1,1,0)")]
    [Arguments("ADDRESS(1,1,5)")]
    public async Task Address_outside_the_sheet_or_abs_num_is_value_error(string formula)
    {
        await Assert.That(ws.Evaluate(formula)).IsEqualTo(XLError.IncompatibleValue);
    }

    // https://support.microsoft.com/office/choose-function-fc5c184f-cb62-4ec7-a46e-38653b98f5bc
    [Test]
    public async Task Choose_returns_the_chosen_value()
    {
        await Assert.That(ws.Evaluate("CHOOSE(2,\"1st\",\"2nd\",\"3rd\")")).IsEqualTo("2nd");
        await Assert.That(ws.Evaluate("CHOOSE(3.9,10,20,30)")).IsEqualTo(30);
    }

    [Test]
    [Arguments("CHOOSE(0,1,2)")]
    [Arguments("CHOOSE(3,1,2)")]
    [Arguments("CHOOSE(\"x\",1,2)")]
    public async Task Choose_index_out_of_range_is_value_error(string formula)
    {
        await Assert.That(ws.Evaluate(formula)).IsEqualTo(XLError.IncompatibleValue);
    }

    [Test]
    public async Task Choose_with_an_array_index_chooses_for_each_element()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Cell("A1").Value = 1;
        sheet.Cell("A2").Value = 2;
        sheet.Cell("B1").Value = "x";
        sheet.Cell("B2").Value = "y";

        await Assert.That(sheet.Evaluate("SUM(CHOOSE({1,2},A1,A2))")).IsEqualTo(3);
        await Assert.That(sheet.Evaluate("VLOOKUP(\"y\",CHOOSE({1,2},B1:B2,A1:A2),2,FALSE)")).IsEqualTo(2);
        await Assert.That(sheet.Evaluate("INDEX(CHOOSE({1,2},\"a\",\"b\"),1,2)")).IsEqualTo("b");
        await Assert.That(sheet.Evaluate("INDEX(CHOOSE({1,3},\"a\",\"b\"),1,2)")).IsEqualTo(XLError.IncompatibleValue);
    }

    [Test]
    public async Task Choose_keeps_the_size_of_a_chosen_range_in_a_dynamic_formula()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Cell("A1").Value = 1;
        sheet.Cell("A2").Value = 2;
        sheet.Cell("A3").Value = 3;
        sheet.Cell("B1").Value = "x";
        sheet.Cell("B2").Value = "y";
        sheet.Cell("B3").Value = "z";

        sheet.Cell("D1").SetDynamicFormulaA1("CHOOSE(1,A1:A3)");
        sheet.Cell("F1").SetDynamicFormulaA1("CHOOSE({2,1},A1:A3,B1:B3)");
        wb.RecalculateAllFormulas();

        await Assert.That(sheet.Cell("D3").Value).IsEqualTo(3);
        await Assert.That(sheet.Cell("F3").Value).IsEqualTo("z");
        await Assert.That(sheet.Cell("G3").Value).IsEqualTo(3);
    }

    [Test]
    public async Task Lookup_reads_the_lookup_value_from_a_cell()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Cell("A1").Value = 2;
        sheet.Cell("B1").Value = 1;
        sheet.Cell("B2").Value = 2;
        sheet.Cell("C1").Value = "one";
        sheet.Cell("C2").Value = "two";

        await Assert.That(sheet.Evaluate("LOOKUP(A1,B1:B2,C1:C2)")).IsEqualTo("two");
    }

    [Test]
    public async Task Choose_and_Address_read_numbers_from_cell_references()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Cell("A1").Value = 2;
        sheet.Cell("B1").Value = 3;

        await Assert.That(sheet.Evaluate("CHOOSE(A1,\"a\",\"b\")")).IsEqualTo("b");
        await Assert.That(sheet.Evaluate("ADDRESS(A1,B1)")).IsEqualTo("$C$2");
    }

    [Test]
    public async Task Choose_returns_a_reference_when_the_chosen_value_is_one()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Cell("A1").Value = 1;
        sheet.Cell("A2").Value = 2;
        sheet.Cell("B1").Value = 10;
        sheet.Cell("B2").Value = 20;

        await Assert.That(sheet.Evaluate("SUM(CHOOSE(2,A1:A2,B1:B2))")).IsEqualTo(30);
        await Assert.That(sheet.Evaluate("SUM(A1:CHOOSE(2,B1,B2))")).IsEqualTo(33);
    }

    [Test]
    public async Task Choose_recalculates_when_a_cell_of_the_chosen_range_changes()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Cell("A1").Value = 1;
        sheet.Cell("B1").Value = 10;
        sheet.Cell("C1").FormulaA1 = "SUM(CHOOSE(2,A1,B1))";

        await Assert.That(sheet.Cell("C1").Value).IsEqualTo(10);

        sheet.Cell("B1").Value = 15;

        await Assert.That(sheet.Cell("C1").Value).IsEqualTo(15);
    }

    // https://support.microsoft.com/office/lookup-function-446d94af-663b-451d-8251-369d5e3864cb
    [Test]
    [Arguments(4.19, "orange")]
    [Arguments(5.75, "yellow")]
    [Arguments(7.66, "blue")]
    [Arguments(4.14, "red")]
    public async Task Lookup_vector_form_finds_the_largest_value_not_above(double lookup, string expected)
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        double[] keys = [4.14, 4.19, 5.17, 5.77, 6.39];
        string[] colors = ["red", "orange", "yellow", "green", "blue"];
        for (var i = 0; i < keys.Length; i++)
        {
            sheet.Cell(i + 1, 1).Value = keys[i];
            sheet.Cell(i + 1, 2).Value = colors[i];
        }

        await Assert.That(sheet.Evaluate($"LOOKUP({lookup.ToString(System.Globalization.CultureInfo.InvariantCulture)},A1:A5,B1:B5)")).IsEqualTo(expected);
    }

    [Test]
    public async Task Lookup_vector_form_below_the_first_value_is_not_available()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Cell("A1").Value = 4.14;
        sheet.Cell("A2").Value = 4.19;
        sheet.Cell("B1").Value = "red";
        sheet.Cell("B2").Value = "orange";

        await Assert.That(sheet.Evaluate("LOOKUP(0,A1:A2,B1:B2)")).IsEqualTo(XLError.NoValueAvailable);
    }

    [Test]
    public async Task Lookup_vector_form_reads_a_row_vector_and_a_column_result()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet();
        sheet.Cell("A1").Value = 1;
        sheet.Cell("B1").Value = 5;
        sheet.Cell("C1").Value = 9;
        sheet.Cell("A3").Value = "one";
        sheet.Cell("A4").Value = "five";
        sheet.Cell("A5").Value = "nine";

        await Assert.That(sheet.Evaluate("LOOKUP(6,A1:C1,A3:A5)")).IsEqualTo("five");
    }

    // The array form examples of the same page.
    [Test]
    [Arguments("LOOKUP(\"C\",{\"a\",\"b\",\"c\",\"d\";5,2,3,4})", 3)]
    [Arguments("LOOKUP(\"bump\",{\"a\",1;\"b\",2;\"c\",3})", 2)]
    public async Task Lookup_array_form(string formula, int expected)
    {
        await Assert.That(ws.Evaluate(formula)).IsEqualTo(expected);
    }

    #endregion
}
