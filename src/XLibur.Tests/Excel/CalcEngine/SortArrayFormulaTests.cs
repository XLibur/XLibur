using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using XLibur.Excel;
using XLibur.Excel.Coordinates;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>
/// A sort of a range with array formulas and dynamic arrays. A sort used to make each dynamic-array formula
/// it moved a plain one, and to stop at an array formula with the rows half sorted (#1584).
/// </summary>
/// <remarks>
/// What is sorted, what is refused and the values are what Excel 16.0.20625 does with the same cells.
/// </remarks>
public class SortArrayFormulaTests
{
    private const string OneCell = "SUM($H$1:$H$3*$I$1:$I$3)";

    /// <summary>A1:A3 hold 3, 1, 2. The rows are sorted by one of the columns.</summary>
    public static IEnumerable<(string Name, Action<IXLWorksheet> Fill, string Range, int Key, string Expected)> Sorted()
    {
        yield return ("one-cell result", ws => ws.Cell("B1").SetDynamicFormulaA1(OneCell), "A1:B3", 1, "1,,,|2,,,|3,140,,");
        yield return ("spill to the right", SpillRight, "A1:C3", 1, "1,1,10,|2,2,20,|3,3,30,");
        yield return ("by a spilled column", SpillRight, "A1:C3", 3, "1,1,10,|2,2,20,|3,3,30,");
        yield return ("blocked formula", ws =>
        {
            ws.Cell("B1").SetDynamicFormulaA1("{7;8;9}");
            ws.Cell("B2").Value = "user";
        }, "A1:B3", 1, "1,user,,|2,,,|3,7,,|,8,,|,9,,");
        yield return ("one-cell array formula", ws => ws.Range("B1:B1").FormulaArrayA1 = OneCell, "A1:B3", 1, "1,,,|2,,,|3,140,,");
        yield return ("one-cell array formula that reads its row", ws => ws.Range("B1:B1").FormulaArrayA1 = "SUM(A1*$I$1:$I$3)", "A1:B3", 1, "1,,,|2,,,|3,180,,");
        yield return ("array formula in each row", ArrayRight, "A1:C3", 1, "1,1,10,|2,2,20,|3,3,30,");
    }

    /// <summary>A sort of the rows of A1:B3 by column A, which Excel refuses.</summary>
    public static IEnumerable<(string Name, Action<IXLWorksheet> Fill, string Range)> Refused()
    {
        yield return ("spill out of the range", SpillRight, "A1:B3");
        yield return ("spill into the range", SpillRight, "C1:D3");
        yield return ("spill down", ws => ws.Cell("B1").SetDynamicFormulaA1("{7;8;9}"), "A1:B3");
        yield return ("spill down past the range", ws => ws.Cell("B1").SetDynamicFormulaA1("{7;8;9;10}"), "A1:B3");
        yield return ("spill down from above the range", ws => ws.Cell("B1").SetDynamicFormulaA1("{6;7;8;9}"), "A2:B4");
        yield return ("spill over two of the rows", ws => ws.Cell("B1").SetDynamicFormulaA1("{7;8}"), "A1:B3");
        yield return ("array formula down", ws => ws.Range("B1:B3").FormulaArrayA1 = "$I$1:$I$3", "A1:B3");
        yield return ("array formula out of the range", ArrayRight, "A1:B3");
        yield return ("rows in order already", ws =>
        {
            for (var row = 1; row <= 3; row++)
                ws.Cell(row, 1).Value = row;
            ws.Range("B1:B3").FormulaArrayA1 = "$I$1:$I$3";
        }, "A1:B3");
    }

    [Test]
    [MethodDataSource(nameof(Sorted))]
    public async Task FormulaMovesWithItsRow(string name, Action<IXLWorksheet> fill, string range, int key, string expected)
    {
        foreach (var calculateFirst in new[] { true, false })
        {
            using var wb = new XLWorkbook();
            var ws = CreateSheet(wb, fill);
            if (calculateFirst)
                wb.RecalculateAllFormulas();

            var kinds = Kinds(ws);
            ws.Range(range).Sort(key);

            await Assert.That(Rows(ws, expected)).IsEqualTo(expected);
            await Assert.That(Kinds(ws)).IsEqualTo(kinds);

            using var ms = new MemoryStream();
            wb.SaveAs(ms);
            using var loaded = new XLWorkbook(ms);
            await Assert.That(Rows(loaded.Worksheet(1), expected)).IsEqualTo(expected);
            await Assert.That(Kinds(loaded.Worksheet(1))).IsEqualTo(kinds);

            loaded.RecalculateAllFormulas();
            await Assert.That(Rows(loaded.Worksheet(1), expected)).IsEqualTo(expected);
        }
    }

    [Test]
    [MethodDataSource(nameof(Refused))]
    public async Task SplitArrayIsRefusedAndNothingChanges(string name, Action<IXLWorksheet> fill, string range)
    {
        foreach (var calculateFirst in new[] { true, false })
        {
            using var wb = new XLWorkbook();
            var ws = CreateSheet(wb, fill);
            if (calculateFirst)
                wb.RecalculateAllFormulas();

            await Assert.That(() => ws.Range(range).Sort(1)).Throws<InvalidOperationException>();

            using var expected = new XLWorkbook();
            var untouched = CreateSheet(expected, fill);
            await Assert.That(Content(ws)).IsEqualTo(Content(untouched));
        }
    }

    [Test]
    public async Task DataTableIsRefused()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, _ => { });
        var cell = Area.Parse("B1:B1");
        ((XLWorksheet)ws).Internals.CellsCollection.FormulaSlice.Set(cell.FirstPoint,
            XLCellFormula.DataTable1D(cell, Point.Parse("C5"), false, false));

        await Assert.That(() => ws.Range("A1:B3").Sort(1)).Throws<InvalidOperationException>();

        await Assert.That(ws.Cell("A1").Value).IsEqualTo((XLCellValue)3);
    }

    [Test]
    public async Task ColumnsMoveWithTheirFormula()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet");
        ws.Cell("A1").Value = 2;
        ws.Cell("B1").Value = 1;
        ws.Cell("A2").SetDynamicFormulaA1("A1*{1;10}");
        ws.Range("B4:B5").FormulaArrayA1 = "B1*{1;10}";
        wb.RecalculateAllFormulas();

        ws.Range("A1:B5").SortLeftToRight();

        await Assert.That(Content(ws, "A1:B5")).IsEqualTo(
            "1,2|,2 B1*{1;10}|,20|1 A1*{1;10},|10 A1*{1;10},");
        await Assert.That(ws.Cell("A4").FormulaReference!.ToString()).IsEqualTo("A4:A5");
    }

    [Test]
    public async Task ColumnsOfASpillToTheRightAreRefused()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, SpillRight);

        await Assert.That(() => ws.Range("A1:C3").SortLeftToRight()).Throws<InvalidOperationException>();
    }

    [Test]
    public async Task MovedArrayFormulaCoversItsNewCells()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, ArrayRight);

        ws.Range("A1:C3").Sort(1);

        for (var row = 1; row <= 3; row++)
        {
            await Assert.That(ws.Cell(row, 3).FormulaReference!.ToString()).IsEqualTo($"B{row}:C{row}");
            await Assert.That(ws.Cell(row, 3).FormulaA1).IsEqualTo($"A{row}*{{1,10}}");
        }

        ws.Cell("A2").Value = 7;
        await Assert.That(ws.Cell("C2").Value).IsEqualTo((XLCellValue)70);
    }

    [Test]
    public async Task FormulaThatReadsAMovedSpillFollowsLaterEdits()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, SpillRight);
        ws.Cell("F1").FormulaA1 = "SUM(C1:C3)";
        ws.Cell("F2").FormulaA1 = "C3";
        _ = ws.Cell("F1").Value;
        ws.Cell("A3").Value = 5;
        _ = ws.Cell("F2").Value;

        ws.Range("A1:C3").Sort(1);
        await Assert.That(ws.Cell("F2").Value).IsEqualTo((XLCellValue)50);

        ws.Cell("A3").Value = 6;
        await Assert.That(ws.Cell("F2").Value).IsEqualTo((XLCellValue)60);
        await Assert.That(ws.Cell("F1").Value).IsEqualTo((XLCellValue)100);
    }

    [Test]
    public async Task FormulaBlockedByAMovedCellIsCalculatedAgain()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet");
        ws.Cell("B1").SetDynamicFormulaA1("{7;8;9}");
        ws.Cell("B3").Value = "user";
        ws.Cell("A3").Value = 3;
        ws.Cell("A4").Value = 1;
        ws.Cell("F1").FormulaA1 = "SUM(B1:B3)";
        await Assert.That(ws.Cell("B1").Value).IsEqualTo((XLCellValue)XLError.SpillRange);
        _ = ws.Cell("F1").Value;

        ws.Range("A3:B4").Sort(1);

        await Assert.That(ws.Cell("F1").Value).IsEqualTo((XLCellValue)24);
        await Assert.That(Content(ws, "B1:B4")).IsEqualTo("7 {7;8;9}|8|9|user");
    }

    [Test]
    public async Task PlainFormulaStaysPlain()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, s => s.Cell("B1").FormulaA1 = "A1*2");

        ws.Range("A1:B3").Sort(1);

        await Assert.That(Content(ws, "A1:B3")).IsEqualTo("1,|2,|3,6 A3*2");
        await Assert.That(Kinds(ws)).IsEqualTo("plain 1x1");
    }

    private static void SpillRight(IXLWorksheet ws)
    {
        for (var row = 1; row <= 3; row++)
            ws.Cell(row, 2).SetDynamicFormulaA1($"A{row}*{{1,10}}");
    }

    private static void ArrayRight(IXLWorksheet ws)
    {
        for (var row = 1; row <= 3; row++)
            ws.Range(row, 2, row, 3).FormulaArrayA1 = $"A{row}*{{1,10}}";
    }

    private static IXLWorksheet CreateSheet(XLWorkbook wb, Action<IXLWorksheet> fill)
    {
        var ws = wb.AddWorksheet("Sheet");
        ws.Cell("A1").InsertData(new[] { 3, 1, 2 });
        ws.Cell("H1").InsertData(new[] { 1, 2, 3 });
        ws.Cell("I1").InsertData(new[] { 10, 20, 30 });
        fill(ws);
        return ws;
    }

    /// <summary>The values from A1, as many as there are in <paramref name="expected"/>.</summary>
    private static string Rows(IXLWorksheet ws, string expected)
    {
        var rows = expected.Split('|');
        var range = ws.Range(1, 1, rows.Length, rows[0].Split(',').Length);
        return string.Join('|', range.Rows().Select(row => string.Join(',', row.Cells().Select(c => c.Value.ToString()))));
    }

    private static string Content(IXLWorksheet ws, string range = "A1:D7")
        => string.Join('|', ws.Range(range).Rows().Select(row => string.Join(',', row.Cells().Select(
            c => c.HasFormula ? $"{c.Value} {c.FormulaA1}" : c.Value.ToString()))));

    /// <summary>The kind of each formula in column B, with the size of an array formula.</summary>
    private static string Kinds(IXLWorksheet ws)
        => string.Join(',', ws.Range("B1:B7").Cells(c => c.HasFormula).Select(c =>
        {
            var formula = ((XLCell)c).Formula!;
            var kind = formula.IsDynamicArray ? "dynamic" : formula.Type == FormulaType.Array ? "array" : "plain";
            return formula.Type == FormulaType.Array ? $"{kind} {formula.Range.Width}x{formula.Range.Height}" : $"{kind} 1x1";
        }));
}
