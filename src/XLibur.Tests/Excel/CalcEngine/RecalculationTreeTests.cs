using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>
/// A recalculation of the whole workbook builds no dependency tree. The first edit after it does, and
/// must reach every formula that reads the edited cell.
/// </summary>
public class RecalculationTreeTests
{
    [Test]
    public async Task Recalculating_BuildsNoDependencyTree_AndTheNextEditDoes()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = 5;
        ws.Cell("B1").FormulaA1 = "C1+1";
        ws.Cell("C1").FormulaA1 = "A1*2";

        wb.RecalculateAllFormulas();

        await Assert.That(wb.CalcEngine.HasDependencyTree).IsFalse();
        await Assert.That(ws.Cell("B1").CachedValue.GetNumber()).IsEqualTo(11d);

        ws.Cell("A1").Value = 7;

        await Assert.That(wb.CalcEngine.HasDependencyTree).IsTrue();
        await Assert.That(ws.Cell("B1").Value.GetNumber()).IsEqualTo(15d);
    }

    [Test]
    public async Task AFormulaAddedAfterARecalculation_FollowsLaterEdits()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = 5;
        ws.Cell("B1").FormulaA1 = "A1*2";
        wb.RecalculateAllFormulas();

        ws.Cell("C1").FormulaA1 = "B1+1";
        wb.RecalculateAllFormulas();
        await Assert.That(ws.Cell("C1").CachedValue.GetNumber()).IsEqualTo(11d);

        ws.Cell("A1").Value = 1;
        wb.RecalculateAllFormulas();

        await Assert.That(ws.Cell("C1").CachedValue.GetNumber()).IsEqualTo(3d);
    }

    [Test]
    public async Task AnEditAfterARecalculation_ReachesTheReadersOfASpill()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = 3;
        ws.Cell("B1").SetDynamicFormulaA1("SEQUENCE(A1)");
        ws.Cell("D1").FormulaA1 = "SUM(B1:B10)";
        wb.RecalculateAllFormulas();
        await Assert.That(ws.Cell("D1").CachedValue.GetNumber()).IsEqualTo(6d);

        ws.Cell("A1").Value = 4;

        await Assert.That(ws.Cell("D1").Value.GetNumber()).IsEqualTo(10d);
        await Assert.That(ws.Cell("B4").Value.GetNumber()).IsEqualTo(4d);
    }

    /// <summary>
    /// The first reader of a table rewrites a header that is a number as text. The formulas that read
    /// the header must see the text, and must not be dirty after the recalculation.
    /// </summary>
    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task ReadersOfARewrittenTableHeader_AreCalculatedFromItsText(bool recalculatedBefore)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("B3").Value = 2023;
        ws.Cell("C3").Value = 2024;
        ws.Cell("C4").Value = 2;
        ws.Cell("A1").FormulaA1 = "ISNUMBER(C3)";
        if (recalculatedBefore)
            wb.RecalculateAllFormulas();

        ws.Range("B3:C5").CreateTable("Years");
        ws.Cell("E9").FormulaA1 = "SUM(Years[2024])";
        wb.RecalculateAllFormulas();

        await Assert.That(ws.Cell("E9").CachedValue).IsEqualTo((XLCellValue)2);
        await Assert.That(ws.Cell("A1").CachedValue).IsEqualTo((XLCellValue)false);
        await Assert.That(ws.Cell("A1").NeedsRecalculation).IsFalse();
    }

    [Test]
    public async Task AnEditAfterRecalculatingOneSheet_ReachesTheOtherSheet()
    {
        using var wb = new XLWorkbook();
        var data = wb.AddWorksheet("Data");
        var other = wb.AddWorksheet("Other");
        data.Cell("A1").Value = 5;
        data.Cell("B1").FormulaA1 = "A1*2";
        other.Cell("A1").FormulaA1 = "Data!B1+1";
        wb.RecalculateAllFormulas();

        data.Cell("A1").Value = 6;
        data.RecalculateAllFormulas();
        await Assert.That(data.Cell("B1").CachedValue.GetNumber()).IsEqualTo(12d);
        await Assert.That(other.Cell("A1").Value.GetNumber()).IsEqualTo(13d);

        data.Cell("A1").Value = 7;
        await Assert.That(other.Cell("A1").Value.GetNumber()).IsEqualTo(15d);
    }
}
