using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using XLibur.Excel;
using XLibur.Excel.CalcEngine;
using XLibur.Excel.Coordinates;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>
/// The dependency tree reads a formula that has an AST through it, and follows each defined name in
/// it. It parsed the text of the name again for every formula that uses the name (#1559). It now reads
/// the tree that evaluation keeps for that text.
/// </summary>
public class DefinedNamePrecedentsTests
{
    private const int Calls = 1_000;

    /// <summary>
    /// One formula measured 496 bytes, and 2,768 when it parsed the text of the name, on net8.0 and net10.0
    /// alike. The ceiling sits between the two.
    /// </summary>
    private const long CeilingBytesPerCall = 1_000;

    /// <summary>
    /// This asserts on <b>allocation</b>, which is exact and repeatable, not on elapsed time.
    /// </summary>
    [Test]
    public async Task The_text_of_a_name_is_not_parsed_for_each_formula()
    {
        using var wb = new XLWorkbook();
        wb.AddWorksheet("Sheet");
        wb.DefinedNames.Add("Total", "Sheet!$B$1+" + string.Join("+", Enumerable.Range(1, 40)));
        var point = new Point(1, 1);
        var area = new SheetArea("Sheet", new Area(point, point));
        var formula = XLCellFormula.NormalA1("Total*2");
        _ = formula.GetAst(wb.CalcEngine, point);
        var tree = new DependencyTree();
        await Assert.That(tree.GetPrecedents(area, formula, wb).Areas).HasSingleItem();

        var before = GC.GetAllocatedBytesForCurrentThread();
        for (var i = 0; i < Calls; i++)
            tree.GetPrecedents(area, formula, wb);
        var perCall = (GC.GetAllocatedBytesForCurrentThread() - before) / Calls;

        await Assert.That(perCall).IsLessThan(CeilingBytesPerCall);
    }

    /// <summary>
    /// The tree of a name belongs to the text it was parsed from, so a new text is read, and so is the
    /// text that a sheet rename writes.
    /// </summary>
    [Test]
    public async Task A_name_is_read_from_the_text_it_has_now()
    {
        using var wb = new XLWorkbook();
        wb.AddWorksheet("Sheet");
        var rates = wb.AddWorksheet("Rates");
        wb.DefinedNames.Add("Rate", "Rates!$B$1");
        await Assert.That(PrecedentsOfRate(wb)).IsEquivalentTo([new SheetArea("Rates", Area.Parse("B1"))]);

        wb.DefinedName("Rate")!.RefersTo = "Rates!$B$2";
        await Assert.That(PrecedentsOfRate(wb)).IsEquivalentTo([new SheetArea("Rates", Area.Parse("B2"))]);

        rates.Name = "New rates";
        await Assert.That(PrecedentsOfRate(wb)).IsEquivalentTo([new SheetArea("New rates", Area.Parse("B2"))]);
    }

    /// <summary>Four cells with <c>A1*Rate</c> filled down share one AST, which the tree is built from.</summary>
    [Test]
    public async Task Formulas_follow_a_name_after_its_sheet_is_renamed()
    {
        using var wb = new XLWorkbook();
        var sheet = wb.AddWorksheet("Sheet");
        var rates = wb.AddWorksheet("Rates");
        rates.Cell("B1").Value = 10;
        wb.DefinedNames.Add("Rate", "Rates!$B$1");
        for (var row = 1; row <= 4; row++)
        {
            sheet.Cell(row, 1).Value = row;
            sheet.Cell(row, 2).FormulaA1 = $"A{row}*Rate";
        }

        wb.RecalculateAllFormulas();
        sheet.Cell("D1").Value = 1;
        rates.Name = "New rates";
        wb.RecalculateAllFormulas();
        var formulas = sheet.Range("B1:B4").Cells().ToList();

        rates.Cell("B2").Value = 500;
        await Assert.That(formulas.Any(cell => cell.NeedsRecalculation)).IsFalse();

        rates.Cell("B1").Value = 100;
        await Assert.That(formulas.All(cell => cell.NeedsRecalculation)).IsTrue();
        await Assert.That(formulas[^1].Value).IsEqualTo(4 * 100);
    }

    /// <summary>
    /// #489. What a name with refused text reads is unknown, so a formula that uses it depends on
    /// every cell, each time it is read.
    /// </summary>
    [Test]
    public async Task A_formula_that_uses_a_refused_name_depends_on_every_cell()
    {
        using var wb = new XLWorkbook();
        wb.AddWorksheet("Sheet");
        // Kept as a load keeps it: the public Add refuses text that the parser refuses.
        wb.DefinedNamesInternal.Add("Bad", "'[Book2.xlsx]Sheet1'!A1", null, validateName: true,
            validateRangeAddress: false);
        var point = new Point(1, 1);
        var area = new SheetArea("Sheet", new Area(point, point));
        var tree = new DependencyTree();

        for (var i = 0; i < 2; i++)
        {
            var formula = XLCellFormula.NormalA1("Bad+1");
            _ = formula.GetAst(wb.CalcEngine, point);
            var precedents = tree.GetPrecedents(area, formula, wb);
            await Assert.That(precedents.HasUnknownPrecedents).IsTrue();
            await Assert.That(precedents.Areas).IsEmpty();
        }
    }

    private static IReadOnlyCollection<SheetArea> PrecedentsOfRate(XLWorkbook wb)
    {
        var point = new Point(1, 1);
        var formula = XLCellFormula.NormalA1("Rate*2");
        _ = formula.GetAst(wb.CalcEngine, point);
        return [.. new DependencyTree().GetPrecedents(new SheetArea("Sheet", new Area(point, point)), formula, wb).Areas];
    }
}
