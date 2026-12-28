using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>
/// Excel refuses a change of one cell of an array formula. The next calculation used to write over
/// such a change (#1567).
/// </summary>
public class ArrayFormulaPartChangeTests
{
    private const string Text = "text";

    public static IEnumerable<(string, Action<IXLWorksheet>)> PartChanges()
    {
        yield return ("cell value", ws => ws.Cell("E2").Value = 50);
        yield return ("value of the first cell", ws => ws.Cell("E1").Value = 50);
        yield return ("blank value", ws => ws.Cell("E2").Value = Blank.Value);
        yield return ("sheet value", ws => ws.SetCellValue(2, 5, 50));
        yield return ("cell formula", ws => ws.Cell("E2").FormulaA1 = "1+1");
        yield return ("cell formula removed", ws => ws.Cell("E2").FormulaA1 = "");
        yield return ("cell R1C1 formula", ws => ws.Cell("E2").FormulaR1C1 = "1+1");
        yield return ("dynamic formula", ws => ws.Cell("E2").SetDynamicFormulaA1("{1;2}"));
        yield return ("cell clear", ws => ws.Cell("E2").Clear());
        yield return ("new rich text", ws => ws.Cell("E2").CreateRichText());
        yield return ("rich text edit", ws => ws.Cell("E2").GetRichText().AddText(Text));
        yield return ("cell copy", ws => ws.Cell("H9").CopyTo(ws.Cell("E2")));
        yield return ("range copy", ws => ws.Range("H8:H9").CopyTo(ws.Cell("E1")));
        yield return ("range value", ws => ws.Range("E2:F9").Value = 50);
        yield return ("range formula", ws => ws.Range("E2:F9").FormulaA1 = "1+1");
        yield return ("range R1C1 formula", ws => ws.Range("E2:F9").FormulaR1C1 = "1+1");
        yield return ("range clear", ws => ws.Range("D1:F2").Clear());
        yield return ("range contents clear", ws => ws.Range("D1:F2").Clear(XLClearOptions.Contents));
        yield return ("row clear", ws => ws.Row(2).Clear());
        yield return ("rows clear", ws => ws.Rows(1, 2).Clear());
        yield return ("range rows clear", ws => ws.Range("D1:F2").Rows().Clear());
        yield return ("cells value", ws => ws.Cells("E1:E2").Value = 50);
        yield return ("cells formula", ws => ws.Cells("E1:E2").FormulaA1 = "1+1");
        yield return ("cells clear", ws => ws.Cells("E1:E2").Clear());
        yield return ("ranges value", ws => ws.Ranges("H8:H9,E1:E2").Value = 50);
        yield return ("ranges clear", ws => ws.Ranges("H8:H9,E1:E2").Clear());
        yield return ("insert data", ws => ws.Cell("E2").InsertData(new[] { 7, 8, 9 }));
        yield return ("insert table", ws => ws.Cell("E2").InsertTable(new[] { new { v = 4 }, new { v = 5 } }));
        yield return ("merge part", ws => ws.Range("E2:F2").Merge());
        yield return ("merge whole", ws => ws.Range("E1:E3").Merge());
    }

    [Test]
    [MethodDataSource(nameof(PartChanges))]
    public async Task ChangeOfPartOfAnArrayFormulaIsRefusedAndChangesNothing(string name, Action<IXLWorksheet> change)
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);

        await Assert.That(() => change(ws)).Throws<InvalidOperationException>().Because(name);

        await Assert.That(Values(ws, "D1:F5")).IsEqualTo(",1,,,2,,,3,,,,,,,").Because(name);
        await Assert.That(Values(ws, "H8:H9")).IsEqualTo("80,90").Because(name);
        await Assert.That(ws.Range("E1:E3").Cells().All(c => c.HasArrayFormula)).IsTrue().Because(name);
        await Assert.That(ws.Range("E1:E3").Cells().All(c => c.DataType == XLDataType.Number)).IsTrue().Because(name);
        await Assert.That(ws.MergedRanges.Count).IsEqualTo(0).Because(name);
    }

    public static IEnumerable<(string, string, Action<IXLWorksheet>)> WholeChanges()
    {
        yield return ("range value", "50,50,50", ws => ws.Range("E1:E3").Value = 50);
        yield return ("range set value", "50,50,50", ws => ws.Range("D1:F3").SetValue(50));
        yield return ("range formula", "2,2,2", ws => ws.Range("E1:E3").FormulaA1 = "1+1");
        yield return ("range R1C1 formula", "2,2,2", ws => ws.Range("E1:E3").FormulaR1C1 = "1+1");
        yield return ("range clear", ",,", ws => ws.Range("E1:E3").Clear());
        yield return ("range contents clear", ",,", ws => ws.Range("E1:E3").Clear(XLClearOptions.Contents));
        yield return ("column clear", ",,", ws => ws.Column("E").Clear());
        yield return ("rows clear", ",,", ws => ws.Rows(1, 3).Clear());
        yield return ("columns clear", ",,", ws => ws.Columns("D:E").Clear());
        yield return ("range rows clear", ",,", ws => ws.Range("D1:F3").Rows().Clear());
        yield return ("range columns clear", ",,", ws => ws.Range("D1:F3").Columns().Clear());
        yield return ("cells value", "50,50,50", ws => ws.Cells("E1:E3").Value = 50);
        yield return ("cells formula", "2,2,2", ws => ws.Cells("E1:E3").FormulaA1 = "1+1");
        yield return ("cells with a formula", "50,50,50", ws => ws.CellsUsed(c => c.HasArrayFormula).Value = 50);
        yield return ("cells clear", ",,", ws => ws.Cells("E1:E3").Clear());
        yield return ("ranges value", "50,50,50", ws => ws.Ranges("E1:E2,E3:E4").Value = 50);
        yield return ("ranges clear", ",,", ws => ws.Ranges("E1:E2,E3:E4").Clear());
        yield return ("range copy", "80,90,", ws => ws.Range("H8:H10").CopyTo(ws.Cell("E1")));
        yield return ("insert data", "7,8,9", ws => ws.Cell("E1").InsertData(new[] { 7, 8, 9 }));
        yield return ("new array formula", "4,5,6", ws => ws.Range("E1:E3").FormulaArrayA1 = "{4;5;6}");
    }

    [Test]
    [MethodDataSource(nameof(WholeChanges))]
    public async Task ChangeOfAWholeArrayFormulaIsMade(string name, string expected, Action<IXLWorksheet> change)
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("H1").FormulaA1 = "COUNT(E1:E3)";
        _ = ws.Cell("H1").Value;

        change(ws);

        await Assert.That(Values(ws, "E1:E3")).IsEqualTo(expected).Because(name);
        var count = expected.Split(',').Count(v => v.Length > 0);
        if (!name.StartsWith("rows", StringComparison.Ordinal))
            await Assert.That(ws.Cell("H1").Value).IsEqualTo((XLCellValue)count).Because(name);

        // Nothing of the old formula is left to write over the change.
        wb.RecalculateAllFormulas();
        await Assert.That(Values(ws, "E1:E3")).IsEqualTo(expected).Because(name);
    }

    [Test]
    public async Task TextOverAWholeArrayFormulaIsKeptByASave()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);

        ws.Range("E1:E3").Value = Text;

        using var ms = new MemoryStream();
        wb.SaveAs(ms);
        using var loaded = new XLWorkbook(ms);
        var cells = loaded.Worksheet("Sheet").Range("E1:E3").Cells().ToList();
        await Assert.That(cells.All(c => c.GetText() == Text && !c.HasFormula)).IsTrue();
        await Assert.That(cells.All(c => c.ShareString)).IsTrue();
    }

    [Test]
    public async Task ArrayFormulaOfOneCellCanBeChanged()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet");
        ws.Range("E2:E2").FormulaArrayA1 = "SUM({1;2})";
        ws.Range("G2:G2").FormulaArrayA1 = "SUM({1;2})";
        wb.RecalculateAllFormulas();

        ws.Cell("E2").Value = 50;
        ws.Cell("G2").Clear();

        await Assert.That(Values(ws, "E2:G2")).IsEqualTo("50,,");
        await Assert.That(ws.Cell("E2").HasFormula).IsFalse();
    }

    [Test]
    public async Task FormatAndCommentOfPartOfAnArrayFormulaCanBeChanged()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);

        ws.Cell("E2").Style.Font.Bold = true;
        ws.Cell("E2").CreateComment().AddText(Text);
        ws.Cell("E3").Clear(XLClearOptions.AllFormats);
        ws.Range("E1:E2").Clear(XLClearOptions.Comments);

        await Assert.That(Values(ws, "E1:E3")).IsEqualTo("1,2,3");
        await Assert.That(ws.Cell("E2").HasArrayFormula).IsTrue();
        await Assert.That(ws.Cell("E2").HasComment).IsFalse();
    }

    [Test]
    public async Task ReadOfRichTextDoesNotChangeTheCell()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);

        await Assert.That(ws.Cell("E2").GetRichText().Text).IsEqualTo("2");

        await Assert.That(ws.Cell("E2").Value).IsEqualTo((XLCellValue)2);
        await Assert.That(ws.Cell("E2").HasRichText).IsFalse();
    }

    [Test]
    public async Task SortDoesNotMoveTheCellsOfAnArrayFormula()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);

        await Assert.That(() => ws.Range("E1:E3").Sort(1, XLSortOrder.Descending)).Throws<InvalidOperationException>();

        await Assert.That(ws.Range("E1:E3").Cells().All(c => c.HasArrayFormula)).IsTrue();
    }

    [Test]
    public async Task TableOverAnArrayFormulaKeepsTheFormula()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);

        var table = ws.Range("E1:E3").CreateTable();

        await Assert.That(table.Fields.Single().Name).IsEqualTo("1");
        await Assert.That(ws.Range("E1:E3").Cells().All(c => c.HasArrayFormula)).IsTrue();
    }

    [Test]
    public async Task ArrayFormulaOfALoadedFileIsGuarded()
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            CreateSheet(wb);
            wb.SaveAs(ms);
        }

        using var loaded = new XLWorkbook(ms);
        var ws = loaded.Worksheet("Sheet");

        await Assert.That(() => ws.Cell("E2").Value = 50).Throws<InvalidOperationException>();
        ws.Range("E1:E3").Value = 50;
        await Assert.That(Values(ws, "E1:E3")).IsEqualTo("50,50,50");
    }

    private static IXLWorksheet CreateSheet(XLWorkbook wb)
    {
        var ws = wb.AddWorksheet("Sheet");
        ws.Range("E1:E3").FormulaArrayA1 = "{1;2;3}";
        ws.Cell("H8").Value = 80;
        ws.Cell("H9").Value = 90;
        wb.RecalculateAllFormulas();
        return ws;
    }

    private static string Values(IXLWorksheet ws, string range)
        => string.Join(',', ws.Range(range).Cells().Select(c => c.Value.ToString()));
}
