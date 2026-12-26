using System.Collections.Generic;
using System.Threading.Tasks;
using XLibur.Excel;
using XLibur.Excel.CalcEngine;
using XLibur.Excel.CalcEngine.Functions;
using XLibur.Excel.Coordinates;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>
/// A recalculation with many exact lookups in one column indexes the column. Each lookup must give
/// what a search of the cells gives, which is how a formula evaluated on its own looks up.
/// </summary>
public class ColumnIndexCacheTests
{
    private const int Rows = 60;

    private static readonly string[] Texts =
    [
        "apple", "APPLE", "Kiwi", "\u212Aiwi", "sun", "\u0130", "\u0131", "i", "I", "stra\u00DFe", "STRASSE",
        "a*", "a?c", "abc", "~", "5", "", " apple",
    ];

    [Test]
    public async Task IndexedLookupsMatchASearchOfTheCells()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        for (var row = 1; row <= Rows; row++)
        {
            ws.Cell(row, 1).Value = (row % 7) switch
            {
                0 => row % 5,
                1 => new System.DateTime(2024, 1, row % 20 + 1),
                2 => row % 2 == 0,
                3 => Blank.Value,
                _ => Texts[row % Texts.Length],
            };
            ws.Cell(row, 2).Value = row;
        }

        var formulas = new List<string>();
        foreach (var text in Texts)
        {
            formulas.Add($"MATCH(\"{text}\",A1:A{Rows},0)");
            formulas.Add($"VLOOKUP(\"{text}\",A1:B{Rows},2,FALSE)");
        }

        foreach (var value in new[] { "0", "1", "4", "-0", "45300", "DATE(2024,1,9)", "TRUE", "FALSE", "\"ap*\"", "\"a~*\"", "\"?pple\"", "C1", "\"none\"" })
        {
            formulas.Add($"MATCH({value},A1:A{Rows},0)");
            formulas.Add($"VLOOKUP({value},A1:B{Rows},2,FALSE)");
        }

        // The first round makes the searches that get the column indexed, and the next ones read the
        // index. The results go to another sheet, because a write to the searched one drops its index.
        var lookups = wb.AddWorksheet();
        const int rounds = 3;
        for (var i = 0; i < formulas.Count * rounds; i++)
            lookups.Cell(i + 1, 5).FormulaA1 = formulas[i % formulas.Count].Replace("A1:", "Sheet1!A1:");

        wb.RecalculateAllFormulas();

        for (var i = 0; i < formulas.Count * rounds; i++)
        {
            var formula = formulas[i % formulas.Count];
            await Assert.That(lookups.Cell(i + 1, 5).CachedValue).IsEqualTo(ws.Evaluate(formula)).Because($"{formula}, round {i / formulas.Count}");
        }
    }

    [Test]
    public async Task AWildcardLookupFindsALongSHoweverOftenItRuns()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A3").Value = "\u017Fun";
        var lookups = wb.AddWorksheet();
        for (var row = 1; row <= 200; row++)
            lookups.Cell(row, 1).FormulaA1 = "MATCH(\"sun\",Sheet1!A1:A10,0)";

        wb.RecalculateAllFormulas();

        for (var row = 1; row <= 200; row++)
            await Assert.That(lookups.Cell(row, 1).CachedValue).IsEqualTo((XLCellValue)3);
    }

    [Test]
    public async Task LookupsInAColumnOfFormulasReadTheirCalculatedValues()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        for (var row = 1; row <= Rows; row++)
        {
            ws.Cell(row, 1).FormulaA1 = $"MATCH({Rows + 1}-ROW(),C1:C{Rows},0)";
            ws.Cell(row, 3).FormulaA1 = "ROW()+0";
        }

        wb.RecalculateAllFormulas();

        for (var row = 1; row <= Rows; row++)
            await Assert.That(ws.Cell(row, 1).CachedValue.GetNumber()).IsEqualTo(Rows + 1 - row);
    }

    [Test]
    public async Task AColumnIsIndexedAfterEnoughSearchesAndAgainAfterAWrite()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        for (var row = 1; row <= Rows; row++)
            ws.Cell(row, 1).Value = $"T{row}";

        var cells = ws.Internals.CellsCollection;
        var area = new Area(1, 1, Rows, 1);
        var cache = new ColumnIndexCache();
        bool Find(string text, out int index) => cache.TryFindText(cells, area, DateSystem.Excel1900, text, out index);

        await Assert.That(Find("t5", out _)).IsFalse();
        cache.RecordSearch(cells, area, 100 * Rows);
        await Assert.That(Find("t5", out var found)).IsTrue();
        await Assert.That(found).IsEqualTo(4);

        ws.Cell(1, 1).Value = "T5";
        await Assert.That(Find("t5", out _)).IsFalse();
        cache.RecordSearch(cells, area, 100 * Rows);
        await Assert.That(Find("t5", out found)).IsTrue();
        await Assert.That(found).IsEqualTo(0);

        ws.Cell(2, 1).FormulaA1 = "1+1";
        cache.RecordSearch(cells, area, 100 * Rows);
        await Assert.That(Find("t5", out _)).IsFalse();
        cache.RecordSearch(cells, area, 100 * Rows);
        await Assert.That(Find("t5", out _)).IsFalse();
    }
}
