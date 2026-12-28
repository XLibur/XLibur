using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>
/// A dynamic-array formula that is replaced or cleared takes the values it spilled with it. They used
/// to stay, and a new formula in the cell showed <c>#SPILL!</c> because of them (#1575).
/// </summary>
public class RemovedSpillTests
{
    public static IEnumerable<(string, string, Action<IXLWorksheet>)> Changes()
    {
        yield return ("value", "9,,,40", ws => ws.Cell("E1").Value = 9);
        yield return ("blank value", ",,,40", ws => ws.Cell("E1").Value = Blank.Value);
        yield return ("clear", ",,,40", ws => ws.Cell("E1").Clear());
        yield return ("contents clear", ",,,40", ws => ws.Cell("E1").Clear(XLClearOptions.Contents));
        yield return ("shorter dynamic formula", "4,5,,40", ws => ws.Cell("E1").SetDynamicFormulaA1("{4;5}"));
        yield return ("same dynamic formula", "1,2,3,40", ws => ws.Cell("E1").SetDynamicFormulaA1("{1;2;3}"));
        yield return ("longer dynamic formula", "#SPILL!,,,40", ws => ws.Cell("E1").SetDynamicFormulaA1("{1;2;3;4}"));
        yield return ("formula", "2,,,40", ws => ws.Cell("E1").FormulaA1 = "1+1");
        yield return ("R1C1 formula", "2,,,40", ws => ws.Cell("E1").FormulaR1C1 = "1+1");
        yield return ("formula removed", "1,,,40", ws => ws.Cell("E1").FormulaA1 = "");
        yield return ("array formula of one cell", "9,,,40", ws => ws.Range("E1:E1").FormulaArrayA1 = "9");
        yield return ("array formula", "8,9,,40", ws => ws.Range("E1:E2").FormulaArrayA1 = "{8;9}");
        yield return ("rich text", "x,,,40", ws => ws.Cell("E1").CreateRichText().ClearText().AddText("x"));
        yield return ("copy", "40,,,40", ws => ws.Cell("E4").CopyTo(ws.Cell("E1")));
        yield return ("range value", "7,7,,40", ws => ws.Range("E1:E2").Value = 7);
        yield return ("range clear", ",,,40", ws => ws.Range("E1:E2").Clear());
        yield return ("row clear", ",,,40", ws => ws.Row(1).Clear());
        yield return ("used cells value", "7,7,7,7", ws => ws.Column("E").CellsUsed().Value = 7);
        yield return ("used cells formula", "2,2,2,2", ws => ws.Column("E").CellsUsed().FormulaA1 = "1+1");
        yield return ("insert data", "7,8,,40", ws => ws.Cell("E1").InsertData(new[] { 7, 8 }));
        yield return ("insert data over all", "7,8,9,10", ws => ws.Cell("E1").InsertData(new[] { 7, 8, 9, 10 }));
    }

    [Test]
    [MethodDataSource(nameof(Changes))]
    public async Task FormulaThatLeavesItsCellTakesItsSpilledValues(string name, string expected, Action<IXLWorksheet> change)
    {
        foreach (var hasTree in new[] { false, true })
        {
            using var wb = new XLWorkbook();
            var ws = CreateSheet(wb);
            ws.Cell("G10").FormulaA1 = "COUNT(E2:E3)";
            ws.Cell("G11").FormulaA1 = "E3&\"\"";
            wb.RecalculateAllFormulas();
            if (hasTree)
                ws.Cell("Z99").Value = 1;

            change(ws);

            await Assert.That(Values(ws, "E1:E4")).IsEqualTo(expected).Because(name);
            var values = expected.Split(',');
            await Assert.That(ws.Cell("G10").Value).IsEqualTo((XLCellValue)values[1..3].Count(v => v.Length > 0)).Because(name);
            await Assert.That(ws.Cell("G11").GetText()).IsEqualTo(values[2]).Because(name);

            wb.RecalculateAllFormulas();
            await Assert.That(Values(ws, "E1:E4")).IsEqualTo(expected).Because(name);
        }
    }

    [Test]
    public async Task ValueInTheWayOfTheOldFormulaStays()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("E2").Value = 50;
        await Assert.That(ws.Cell("E1").Value).IsEqualTo(XLError.SpillRange);

        ws.Cell("E1").Value = 9;

        await Assert.That(Values(ws, "E1:E4")).IsEqualTo("9,50,,40");
    }

    [Test]
    public async Task ValueOfAnotherFormulaInTheClearedAreaStays()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet");
        ws.Cell("E2").Value = 50;
        ws.Cell("E1").SetDynamicFormulaA1("{1;2;3}");
        ws.Cell("D2").SetDynamicFormulaA1("{7,8,9}");
        wb.RecalculateAllFormulas();

        // Both can spill now. The second takes the cells, and the first is not calculated yet.
        ws.Cell("E2").Clear();
        _ = ws.Cell("D2").Value;
        ws.Cell("E1").Clear();

        await Assert.That(Values(ws, "D1:F3")).IsEqualTo(",,,7,8,9,,,");
    }

    [Test]
    public async Task FormulaThatTheSpilledValuesWereInTheWayOfSpills()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("D2").SetDynamicFormulaA1("{7,8,9}");
        await Assert.That(ws.Cell("D2").Value).IsEqualTo(XLError.SpillRange);

        ws.Cell("E1").Clear();

        await Assert.That(Values(ws, "D2:F2")).IsEqualTo("7,8,9");
    }

    [Test]
    public async Task FormulaOfALoadedFileTakesItsSpilledValues()
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            CreateSheet(wb);
            wb.SaveAs(ms);
        }

        using var loaded = new XLWorkbook(ms);
        var ws = loaded.Worksheet("Sheet");
        ws.Cell("E1").SetDynamicFormulaA1("{4;5}");

        await Assert.That(Values(ws, "E1:E4")).IsEqualTo("4,5,,40");
    }

    [Test]
    public async Task ValueWrittenIntoTheSpillOfALoadedFormulaStays()
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            CreateSheet(wb);
            wb.SaveAs(ms);
        }

        using var loaded = new XLWorkbook(ms);
        var ws = loaded.Worksheet("Sheet");
        ws.Cell("E2").Value = 50;
        ws.Cell("E1").Clear();

        await Assert.That(Values(ws, "E1:E4")).IsEqualTo(",50,,40");
    }

    [Test]
    public async Task ReplacedFormulaCanBeSavedAndLoaded()
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            CreateSheet(wb).Cell("E1").Value = 9;
            wb.SaveAs(ms);
        }

        using var loaded = new XLWorkbook(ms);

        await Assert.That(Values(loaded.Worksheet("Sheet"), "E1:E4")).IsEqualTo("9,,,40");
    }

    [Test]
    public async Task RangeClearRemovesTheHyperlinkOfASpilledCell()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("E2").SetHyperlink(new XLHyperlink("https://example.com"));

        ws.Range("E1:E3").Clear();

        await Assert.That(ws.Hyperlinks.Count()).IsEqualTo(0);
    }

    [Test]
    [Arguments("E2:E2", "2,,,40")]
    [Arguments("E3:E4", "3,40,,40")]
    // The target of this copy overlaps its source, which a copy empties first.
    [Arguments("E2:E4", ",,40,40")]
    public async Task SpilledValuesCanBeCopiedOverTheirFormula(string source, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("E3").Style.Font.Bold = true;

        ws.Range(source).CopyTo(ws.Cell("E1"));

        await Assert.That(Values(ws, "E1:E4")).IsEqualTo(expected);
        await Assert.That(ws.Cell("E1").Style.Font.Bold).IsEqualTo(source == "E3:E4");
    }

    [Test]
    public async Task RowOfSpilledValuesCanBeCopiedOverTheirFormula()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet");
        ws.Cell("E1").SetDynamicFormulaA1("{1,2;3,4}");
        wb.RecalculateAllFormulas();

        ws.Row(2).CopyTo(ws.Row(1));

        await Assert.That(Values(ws, "E1:F2")).IsEqualTo("3,4,,");
    }

    [Test]
    public async Task ColumnOfSpilledValuesCanBeCopiedOverTheirFormula()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet");
        ws.Cell("E1").SetDynamicFormulaA1("{1,2;3,4}");
        wb.RecalculateAllFormulas();

        ws.Column("F").CopyTo(ws.Column("E"));

        await Assert.That(Values(ws, "E1:F2")).IsEqualTo("2,,4,");
    }

    [Test]
    public async Task SortKeepsEachValue()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("D1").InsertData(new[] { 1, 2, 3, 4 });

        ws.Range("D1:E4").Sort("1 DESC");

        await Assert.That(ws.Cell("E1").Value).IsEqualTo((XLCellValue)40);
        await Assert.That(ws.Range("E1:E4").Cells().Any(c => c.Value.IsBlank)).IsFalse();
    }

    private static IXLWorksheet CreateSheet(XLWorkbook wb)
    {
        var ws = wb.AddWorksheet("Sheet");
        ws.Cell("E4").Value = 40;
        ws.Cell("E1").SetDynamicFormulaA1("{1;2;3}");
        wb.RecalculateAllFormulas();
        return ws;
    }

    private static string Values(IXLWorksheet ws, string range)
        => string.Join(',', ws.Range(range).Cells().Select(c => c.Value.ToString()));
}
