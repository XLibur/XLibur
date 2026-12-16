using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using XLibur.Excel;
using XLibur.Excel.CalcEngine;
using XLibur.Excel.CalcEngine.Exceptions;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>
/// What CELL reads from a cell besides its value, which the conformance corpus cannot set up:
/// number formats, alignment, protection, column widths, other sheets, saved workbooks and the
/// active cell (#1372). The expected values are from Excel 16.0.20625.
/// </summary>
public class CellFunctionTests
{
    /// <summary>
    /// A number format of <c>CellFormatCodes.tsv</c>, which <c>tools/excel-conformance/Record-CellFormatCodes.ps1</c>
    /// records, and what Excel gives for it. Each is checked as Excel was given it and as it stores
    /// it, where the two differ: a file Excel writes holds <c>$0.00</c> for <c>"$"0.00</c>, and
    /// another program may write either.
    /// </summary>
    public sealed record FormatRow(string Format, string Code, double Color, double Parentheses)
    {
        public override string ToString() => Format;
    }

    [Test]
    [MethodDataSource(nameof(FormatCodes))]
    public async Task Format_GivesTheCodeExcelGives(FormatRow row)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = -1.5;
        ws.Cell("A1").Style.NumberFormat.Format = row.Format;

        await Assert.That(ws.Evaluate("CELL(\"format\",A1)")).IsEqualTo(row.Code);
        await Assert.That(ws.Evaluate("CELL(\"color\",A1)")).IsEqualTo(row.Color);
        await Assert.That(ws.Evaluate("CELL(\"parentheses\",A1)")).IsEqualTo(row.Parentheses);
    }

    /// <summary>
    /// A file holds an indexed color as <c>[Color10]</c>. The Excel that recorded the table, in
    /// English (United Kingdom), takes it only as <c>[Colour10]</c>, and gives F0- and 1 for
    /// <c>[Colour10]0;[Colour3]-0</c>, so it is not in the table.
    /// </summary>
    [Test]
    public async Task Format_WithAnIndexedColor_IsColored()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Style.NumberFormat.Format = "[Color10]0;[Color3]-0";

        await Assert.That(ws.Evaluate("CELL(\"format\",A1)")).IsEqualTo("F0-");
        await Assert.That(ws.Evaluate("CELL(\"color\",A1)")).IsEqualTo(1);
    }

    /// <summary>
    /// A built-in format has an id and no format text in the file. The codes are those recorded for
    /// the format text Excel gives each id in English (United States).
    /// </summary>
    [Test]
    [Arguments(0, "G")]
    [Arguments(1, "F0")]
    [Arguments(2, "F2")]
    [Arguments(3, ",0")]
    [Arguments(4, ",2")]
    [Arguments(5, "C0")]
    [Arguments(6, "C0-")]
    [Arguments(7, "C2")]
    [Arguments(8, "C2-")]
    [Arguments(9, "P0")]
    [Arguments(10, "P2")]
    [Arguments(11, "S2")]
    [Arguments(12, "G")]
    [Arguments(13, "G")]
    [Arguments(14, "D4")]
    [Arguments(15, "D1")]
    [Arguments(16, "D2")]
    [Arguments(17, "D3")]
    [Arguments(18, "D7")]
    [Arguments(19, "D6")]
    [Arguments(20, "D9")]
    [Arguments(21, "D8")]
    [Arguments(22, "D4")]
    [Arguments(37, ",0")]
    [Arguments(38, ",0-")]
    [Arguments(39, ",2")]
    [Arguments(40, ",2-")]
    [Arguments(45, "G")]
    [Arguments(46, "G")]
    [Arguments(47, "G")]
    [Arguments(48, "S1")]
    [Arguments(49, "G")]
    public async Task Format_OfABuiltInFormat_IsTheCodeOfItsFormatText(int id, string code)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Style.NumberFormat.NumberFormatId = id;

        await Assert.That(ws.Evaluate("CELL(\"format\",A1)")).IsEqualTo(code);
    }

    [Test]
    public async Task Format_OfADateValue_IsTheCodeOfTheDateFormatItGets()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = new DateTime(2020, 1, 1);

        await Assert.That(ws.Evaluate("CELL(\"format\",A1)")).IsEqualTo("D4");
    }

    [Test]
    [Arguments(XLAlignmentHorizontalValues.General, "'")]
    [Arguments(XLAlignmentHorizontalValues.Left, "'")]
    [Arguments(XLAlignmentHorizontalValues.Justify, "'")]
    [Arguments(XLAlignmentHorizontalValues.Distributed, "'")]
    [Arguments(XLAlignmentHorizontalValues.Right, "\"")]
    [Arguments(XLAlignmentHorizontalValues.Center, "^")]
    [Arguments(XLAlignmentHorizontalValues.CenterContinuous, "^")]
    [Arguments(XLAlignmentHorizontalValues.Fill, "\\")]
    public async Task Prefix_OfText_FollowsTheAlignment(XLAlignmentHorizontalValues alignment, string prefix)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("A1:C1").Style.Alignment.Horizontal = alignment;
        ws.Cell("A1").Value = "x";
        ws.Cell("B1").Value = 5;

        await Assert.That(ws.Evaluate("CELL(\"prefix\",A1)")).IsEqualTo(prefix);
        await Assert.That(ws.Evaluate("CELL(\"prefix\",B1)")).IsEqualTo(string.Empty);
        await Assert.That(ws.Evaluate("CELL(\"prefix\",C1)")).IsEqualTo(string.Empty);
    }

    [Test]
    public async Task Protect_OfAnUnlockedCell_IsZero()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Style.Protection.Locked = false;

        await Assert.That(ws.Evaluate("CELL(\"protect\",A1)")).IsEqualTo(0);
        await Assert.That(ws.Evaluate("CELL(\"protect\",A2)")).IsEqualTo(1);
    }

    /// <summary>
    /// Excel rounds the width to a whole number of characters, gives 0 for a hidden column, and
    /// tells in a second element whether the column has the sheet's width.
    /// </summary>
    [Test]
    [Arguments(20d, 20d, false)]
    [Arguments(10.4, 10d, false)]
    [Arguments(10.5, 11d, false)]
    [Arguments(10.6, 11d, false)]
    [Arguments(8.43, 8d, true)]
    public async Task Width_IsTheRoundedColumnWidth(double columnWidth, double width, bool isSheetWidth)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Column(1).Width = columnWidth;

        await Assert.That(ws.Evaluate("CELL(\"width\",A1)")).IsEqualTo(width);
        await Assert.That(ws.Evaluate("INDEX(CELL(\"width\",A1),2)")).IsEqualTo(isSheetWidth);
        await Assert.That(ws.Evaluate("CELL(\"width\",A1:B1)")).IsEqualTo(width);
    }

    [Test]
    public async Task Width_OfTheSheetsDefaultWidth_IsTheSheetWidth()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.ColumnWidth = 12;

        await Assert.That(ws.Evaluate("CELL(\"width\",A1)")).IsEqualTo(12);
        await Assert.That(ws.Evaluate("INDEX(CELL(\"width\",A1),2)").GetBoolean()).IsTrue();
    }

    [Test]
    public async Task Width_OfAHiddenColumn_IsZero()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Column(1).Hide();

        await Assert.That(ws.Evaluate("CELL(\"width\",A1)")).IsEqualTo(0);
    }

    /// <summary>
    /// A cell on another sheet is named with its workbook and sheet, quoted when either needs it.
    /// Excel names an unsaved workbook BookN, and XLibur names it Book1.
    /// </summary>
    [Test]
    [Arguments("Sheet2!B2", "[Book1]Sheet2!$B$2")]
    [Arguments("'My Sheet'!B2", "'[Book1]My Sheet'!$B$2")]
    [Arguments("'O''K'!B2", "'[Book1]O''K'!$B$2")]
    [Arguments("('My Sheet'!B2,'My Sheet'!C3)", "'[Book1]My Sheet'!$B$2,$C$3")]
    [Arguments("'My Sheet'!C:C", "'[Book1]My Sheet'!$C$1")]
    [Arguments("Sheet1!B2", "$B$2")]
    public async Task Address_OnAnotherSheet_NamesTheWorkbookAndSheet(string reference, string address)
    {
        using var wb = NewBook();

        await Assert.That(wb.Worksheet("Sheet1").Evaluate($"CELL(\"address\",{reference})")).IsEqualTo(address);
    }

    [Test]
    [Arguments("Sheet2!B2", "'[Book Space.xlsx]Sheet2'!$B$2")]
    [Arguments("'My Sheet'!B2", "'[Book Space.xlsx]My Sheet'!$B$2")]
    [Arguments("Sheet1!B2", "$B$2")]
    public async Task Address_OnAnotherSheetOfASavedWorkbook_NamesTheFile(string reference, string address)
    {
        var dir = Directory.CreateTempSubdirectory("xlibur-cell-");
        try
        {
            var path = Path.Combine(dir.FullName, "Book Space.xlsx");
            using (var wb = NewBook())
                wb.SaveAs(path);

            using var loaded = new XLWorkbook(path);
            await Assert.That(loaded.Worksheet("Sheet1").Evaluate($"CELL(\"address\",{reference})")).IsEqualTo(address);
        }
        finally
        {
            dir.Delete(true);
        }
    }

    [Test]
    public async Task Filename_OfAnUnsavedWorkbook_IsEmpty()
    {
        using var wb = NewBook();

        await Assert.That(wb.Worksheet("Sheet1").Evaluate("CELL(\"filename\",'My Sheet'!A1)")).IsEqualTo(string.Empty);
    }

    [Test]
    public async Task Filename_OfASavedWorkbook_IsItsPathAndTheSheet()
    {
        var dir = Directory.CreateTempSubdirectory("xlibur-cell-");
        try
        {
            var path = Path.Combine(dir.FullName, "Cell Test.xlsx");
            var folder = dir.FullName + Path.DirectorySeparatorChar;
            using var wb = NewBook();
            wb.SaveAs(path);
            var ws = wb.Worksheet("Sheet1");

            await Assert.That(ws.Evaluate("CELL(\"filename\",A1)")).IsEqualTo(folder + "[Cell Test.xlsx]Sheet1");
            await Assert.That(ws.Evaluate("CELL(\"filename\",'O''K'!A1)")).IsEqualTo(folder + "[Cell Test.xlsx]O'K");

            using var loaded = new XLWorkbook(path);
            await Assert.That(loaded.Worksheet("My Sheet").Evaluate("CELL(\"filename\",A1)")).IsEqualTo(folder + "[Cell Test.xlsx]My Sheet");
        }
        finally
        {
            dir.Delete(true);
        }
    }

    /// <summary>
    /// With no reference Excel reads the active cell of the active sheet when it calculates, not
    /// the cell changed last: CELL("address") stays $C$3 after an edit of A2.
    /// </summary>
    [Test]
    public async Task NoReference_ReadsTheActiveCell()
    {
        using var wb = NewBook();
        var ws = wb.Worksheet("Sheet1");
        ws.Cell("C3").Value = 7;
        ws.SetActiveCell("C3");

        await Assert.That(ws.Evaluate("CELL(\"address\")")).IsEqualTo("$C$3");
        await Assert.That(ws.Evaluate("CELL(\"contents\")")).IsEqualTo(7);

        var other = wb.Worksheet("My Sheet");
        other.SetActiveCell("D4");
        other.SetTabActive();

        await Assert.That(ws.Evaluate("CELL(\"address\")")).IsEqualTo("'[Book1]My Sheet'!$D$4");
        await Assert.That(ws.Evaluate("CELL(\"row\")")).IsEqualTo(4);
        await Assert.That(ws.Evaluate("CELL(\"filename\")")).IsEqualTo(string.Empty);
    }

    [Test]
    public async Task NoReference_IsRecalculated_WhenTheActiveCellChanges()
    {
        using var wb = NewBook();
        var ws = wb.Worksheet("Sheet1");
        ws.Cell("C3").Value = 7;
        ws.SetActiveCell("C3");
        ws.Cell("K1").FormulaA1 = "CELL(\"contents\")";
        await Assert.That(ws.Cell("K1").Value).IsEqualTo(7);

        ws.Cell("C3").Value = 8;

        await Assert.That(ws.Cell("K1").Value).IsEqualTo(8);
    }

    /// <summary>
    /// Microsoft documents the info type as "color". Excel names it in the language of its user
    /// interface, and the one that recorded these cases, in English (United Kingdom), knows it as
    /// "colour", where "color" is #VALUE!. XLibur follows English (United States).
    /// </summary>
    [Test]
    public async Task Colour_IsNotAnInfoType()
    {
        using var wb = NewBook();

        await Assert.That(wb.Worksheet("Sheet1").Evaluate("CELL(\"colour\",A1)")).IsEqualTo(XLError.IncompatibleValue);
    }

    [Test]
    public async Task CalledWithoutAGrid_IsNoValue_ForAValueThatIsNoReference()
    {
        var library = new XLFunctionLibrary();

        await Assert.That(library.TryInvoke("CELL", ["row", 1], out var cell)).IsTrue();
        await Assert.That(cell).IsEqualTo(XLError.IncompatibleValue);
        await Assert.That(library.TryInvoke("AREAS", [1], out var areas)).IsTrue();
        await Assert.That(areas).IsEqualTo(XLError.IncompatibleValue);
    }

    [Test]
    public async Task CalledWithoutAGrid_WithNoReference_Throws()
    {
        await Assert.That(() => new XLFunctionLibrary().TryInvoke("CELL", ["row"], out _)).Throws<XLNoWorksheetContextException>();
    }

    /// <summary>
    /// A dynamic array formula lifts CELL over an array of info types or of references, and AREAS
    /// over an array of references. Excel 16.0.20625 spills these.
    /// </summary>
    [Test]
    [Arguments("CELL({\"row\",\"col\"},B3)", 3d, 2d)]
    [Arguments("CELL(\"row\",INDIRECT({\"A2\",\"A3\"}))", 2d, 3d)]
    [Arguments("AREAS(INDIRECT({\"A1\",\"B1\"}))", 1d, 1d)]
    public async Task DynamicFormula_LiftsOverAnArray(string formula, double first, double second)
    {
        using var wb = NewBook();
        var ws = wb.Worksheet("Sheet1");
        ws.Cell("M10").SetDynamicFormulaA1(formula);

        await Assert.That(ws.Cell("M10").Value).IsEqualTo(first);
        await Assert.That(ws.Cell("N10").Value).IsEqualTo(second);
    }

    [Test]
    public async Task DynamicFormula_SpillsTheWidthAndWhetherItIsTheSheetWidth()
    {
        using var wb = NewBook();
        var ws = wb.Worksheet("Sheet1");
        ws.Cell("M10").SetDynamicFormulaA1("CELL(\"width\",A1)");

        await Assert.That(ws.Cell("M10").Value).IsEqualTo(8);
        await Assert.That(ws.Cell("N10").Value.GetBoolean()).IsTrue();
    }

    [Test]
    public async Task Areas_OfAUnionOnTwoSheets_IsNoValue()
    {
        using var wb = NewBook();

        await Assert.That(wb.Worksheet("Sheet1").Evaluate("AREAS((Sheet1!A1,Sheet2!A1))")).IsEqualTo(XLError.IncompatibleValue);
    }

    private static XLWorkbook NewBook()
    {
        var wb = new XLWorkbook();
        wb.AddWorksheet("Sheet1");
        wb.AddWorksheet("Sheet2");
        wb.AddWorksheet("My Sheet");
        wb.AddWorksheet("O'K");
        return wb;
    }

    public static IEnumerable<Func<FormatRow>> FormatCodes()
    {
        var assembly = typeof(CellFunctionTests).Assembly;
        var name = assembly.GetManifestResourceNames().Single(x => x.EndsWith(".Other.CellFormatCodes.tsv", StringComparison.Ordinal));
        using var stream = assembly.GetManifestResourceStream(name)!;
        using var reader = new StreamReader(stream);
        var rows = new List<FormatRow>();
        while (reader.ReadLine() is { } line)
        {
            if (line.StartsWith("# excel_build:", StringComparison.Ordinal) || line.StartsWith("# format,", StringComparison.Ordinal))
                continue;

            var f = line.Split('\t');
            var (color, parentheses) = (double.Parse(f[3], CultureInfo.InvariantCulture), double.Parse(f[4], CultureInfo.InvariantCulture));
            rows.Add(new FormatRow(f[1], f[2], color, parentheses));
            if (f[0] != f[1])
                rows.Add(new FormatRow(f[0], f[2], color, parentheses));
        }

        foreach (var row in rows)
            yield return () => row;
    }
}
