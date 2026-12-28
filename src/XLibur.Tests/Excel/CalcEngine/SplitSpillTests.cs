using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>
/// An insert or a delete that goes through the cells a dynamic-array formula spilled into. The spilled
/// values used to move as if they had been typed in, and the formula then wrote over a value of the user
/// that moved into its range (#1576).
/// </summary>
public class SplitSpillTests
{
    /// <summary>E1 spills 1, 2, 3 down, and E4 holds 40.</summary>
    public static IEnumerable<(string, string, Action<IXLWorksheet>)> RowChanges()
    {
        yield return ("delete row 2", "#SPILL!,,40,,", ws => ws.Row(2).Delete());
        yield return ("delete rows 2 and 3", "#SPILL!,40,,,", ws => ws.Rows(2, 3).Delete());
        yield return ("delete rows 2 and 4", "1,2,3,,", ws => ws.Rows("2,4").Delete());
        yield return ("delete cell E2", "#SPILL!,,40,,", ws => ws.Range("E2:E2").Delete(XLShiftDeletedCells.ShiftCellsUp));
        yield return ("delete the formula", ",,40,,", ws => ws.Row(1).Delete());
        yield return ("delete the formula and a cell", ",40,,,", ws => ws.Rows(1, 2).Delete());
        yield return ("delete all of it", "40,,,,", ws => ws.Rows(1, 3).Delete());
        yield return ("delete a row below", "1,2,3,,", ws => ws.Row(4).Delete());
        yield return ("insert above row 2", "1,2,3,,40", ws => ws.Row(2).InsertRowsAbove(1));
        yield return ("insert below row 1", "1,2,3,,40", ws => ws.Row(1).InsertRowsBelow(1));
        yield return ("insert above cell E3", "1,2,3,,40", ws => ws.Range("E3:E3").InsertRowsAbove(1));
        yield return ("insert above row 1", ",1,2,3,40", ws => ws.Row(1).InsertRowsAbove(1));
        yield return ("insert above row 4", "1,2,3,,40", ws => ws.Row(4).InsertRowsAbove(1));
        yield return ("insert twice", "1,2,3,,", ws =>
        {
            ws.Row(2).InsertRowsAbove(1);
            ws.Row(3).InsertRowsAbove(1);
        });
        yield return ("insert and delete", "1,2,3,40,", ws =>
        {
            ws.Row(2).InsertRowsAbove(1);
            ws.Row(2).Delete();
        });
        yield return ("cell E2 moves right", "1,2,3,40,", ws => ws.Range("E2:E2").InsertColumnsBefore(1));
        yield return ("cell D2 is deleted", "1,2,3,40,", ws => ws.Range("D2:D2").Delete(XLShiftDeletedCells.ShiftCellsLeft));
        yield return ("another column", "1,2,3,40,", ws => ws.Range("F2:F2").InsertRowsAbove(1));
    }

    [Test]
    [MethodDataSource(nameof(RowChanges))]
    public async Task ValuesOfTheUserStayAndSpilledValuesDoNot(string name, string expected, Action<IXLWorksheet> change)
    {
        foreach (var isLoaded in new[] { false, true })
        {
            using var created = CreateBook();
            using var stream = new MemoryStream();
            created.SaveAs(stream);
            using var loaded = new XLWorkbook(stream);
            var wb = isLoaded ? loaded : created;
            var ws = wb.Worksheet("Sheet");

            change(ws);

            await Assert.That(Values(ws, "E1:E5")).IsEqualTo(expected).Because(name);
            await Assert.That(ws.Range("A1:D5").CellsUsed().Count()).IsEqualTo(0).Because(name);
            await Assert.That(ws.Range("F1:F5").CellsUsed().Count()).IsEqualTo(0).Because(name);

            wb.RecalculateAllFormulas();
            await Assert.That(Values(ws, "E1:E5")).IsEqualTo(expected).Because(name);
        }
    }

    [Test]
    public async Task ColumnChangeThroughASpill()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet");
        ws.Cell("D5").Value = 40;
        ws.Cell("A5").SetDynamicFormulaA1("{1,2,3}");
        ws.Cell("A1").FormulaA1 = "SUM(A5:D5)";
        wb.RecalculateAllFormulas();

        ws.Column("B").InsertColumnsBefore(1);
        await Assert.That(Values(ws, "A5:E5")).IsEqualTo("1,2,3,,40");
        await Assert.That(ws.Cell("A1").Value).IsEqualTo(46);

        ws.Column("B").Delete();
        ws.Column("B").Delete();
        await Assert.That(Values(ws, "A5:E5")).IsEqualTo("#SPILL!,,40,,");
        await Assert.That(ws.Cell("C5").HasFormula).IsFalse();

        ws.Cell("C5").Clear();
        await Assert.That(Values(ws, "A5:E5")).IsEqualTo("1,2,3,,");
    }

    /// <summary>
    /// The formula had <c>#SPILL!</c>, and the cell in its way was cleared. Nothing in the area it needs is
    /// its own before it is calculated.
    /// </summary>
    [Test]
    public async Task ChangeThroughTheAreaOfASpillNotCalculatedYet()
    {
        using var wb = CreateBook();
        var ws = wb.Worksheet("Sheet");
        ws.Cell("E3").Value = 50;
        await Assert.That(ws.Cell("E1").Value).IsEqualTo(XLError.SpillRange);
        ws.Cell("E3").Clear();

        ws.Row(2).Delete();

        await Assert.That(Values(ws, "E1:E5")).IsEqualTo("#SPILL!,,40,,");
    }

    [Test]
    public async Task RefusedInsertLeavesTheSpill()
    {
        using var wb = CreateBook();
        var ws = wb.Worksheet("Sheet");
        ws.Range("G1:G3").FormulaArrayA1 = "{7;8;9}";
        wb.RecalculateAllFormulas();

        await Assert.That(() => ws.Row(2).InsertRowsAbove(1)).Throws<InvalidOperationException>();
        await Assert.That(() => ws.Row(2).Delete()).Throws<InvalidOperationException>();

        await Assert.That(ws.Cell("E3").CachedValue).IsEqualTo(3);
    }

    /// <summary>
    /// The formula has no range before its first calculation. The insert used to give it the one of a cell
    /// in column A, and the next read of the formula ended the process with a stack overflow.
    /// </summary>
    [Test]
    public async Task MoveOfAFormulaThatWasNeverCalculated()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet");
        ws.Cell("E1").SetDynamicFormulaA1("{1;2;3}");

        ws.Row(1).InsertRowsAbove(2);
        ws.Column("A").InsertColumnsBefore(1);

        await Assert.That(ws.Cell("F3").FormulaReference).IsNull();
        await Assert.That(Values(ws, "F1:F5")).IsEqualTo(",,1,2,3");
        await Assert.That(ws.Range("A1:E5").CellsUsed().Count()).IsEqualTo(0);
    }

    /// <summary>The range of a formula without one is the area A1:A1, which is a real range here.</summary>
    [Test]
    [Arguments("{7}", "7,,")]
    [Arguments("{1;2;3}", "1,2,3")]
    [Arguments("{1;2;3;4;5;6}", "#SPILL!,,")]
    public async Task FormulaInTheFirstCell(string formula, string expected)
    {
        foreach (var isSplit in new[] { false, true })
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet("Sheet");
            ws.Cell("A5").Value = 40;
            ws.Cell("A1").SetDynamicFormulaA1(formula);
            wb.RecalculateAllFormulas();

            if (isSplit)
            {
                ws.Row(2).InsertRowsAbove(1);
                ws.Row(2).Delete();
            }

            ws.Row(1).InsertRowsAbove(1);
            ws.Column(1).InsertColumnsBefore(1);

            await Assert.That(ws.Cell("B2").FormulaReference!.ToString())
                .IsEqualTo(!isSplit && expected == "1,2,3" ? "B2:B4" : "B2:B2");
            await Assert.That(Values(ws, "B2:B4")).IsEqualTo(expected);
            await Assert.That(ws.Range("A1:A9").CellsUsed().Count()).IsEqualTo(0);
        }
    }

    /// <summary>
    /// The formula spills the error of the cell it reads, so its own cell shows <c>#SPILL!</c> although
    /// nothing is in its way.
    /// </summary>
    [Test]
    public async Task SpilledErrorsAreNotTakenForABlockedFormula()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet");
        ws.Cell("A1").SetDynamicFormulaA1("{1;2}");
        ws.Cell("A2").Value = 9;
        ws.Cell("E1").SetDynamicFormulaA1("{1;2;3}+$A$1");
        await Assert.That(Values(ws, "E1:E3")).IsEqualTo("#SPILL!,#SPILL!,#SPILL!");
        ws.Row(9).InsertRowsAbove(1);

        ws.Cell("E2").Value = 5;

        await Assert.That(Values(ws, "E1:E3")).IsEqualTo("#SPILL!,5,");
    }

    [Test]
    public async Task RangeThatStartsAtAnotherCellIsNotEmptied()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet");
        ws.Cell("G2").Value = 50;
        ws.Cell("E1").SetDynamicFormulaA1("{1;2;3}");
        ws.Cell("E1").FormulaReference = ws.Range("G1:G2").RangeAddress;

        await Assert.That(Values(ws, "E1:E3")).IsEqualTo("1,2,3");
        await Assert.That(ws.Cell("G2").Value).IsEqualTo(50);
    }

    private static XLWorkbook CreateBook()
    {
        var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet");
        ws.Cell("E4").Value = 40;
        ws.Cell("E1").SetDynamicFormulaA1("{1;2;3}");
        wb.RecalculateAllFormulas();
        return wb;
    }

    private static string Values(IXLWorksheet ws, string range)
        => string.Join(",", ws.Range(range).Cells().Select(c => c.Value.ToString()));
}
