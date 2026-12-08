using System;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.CalcEngine;

public class ArrayFormulaEditGuardTests
{
    [Test]
    public async Task FormulaReferenceNullIsRejectedForArrayFormula()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("C3:D4").FormulaArrayA1 = "B1:C2*2";

        await Assert.That(() => ws.Cell("C3").FormulaReference = null).Throws<ArgumentException>();
        await Assert.That(ws.Cell("C3").FormulaReference!.ToStringRelative()).IsEqualTo("C3:D4");
    }

    [Test]
    public async Task FormulaReferenceNotStartingAtTheCellIsRejectedForArrayFormula()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("C3:D4").FormulaArrayA1 = "B1:C2*2";

        await Assert.That(() => ws.Cell("C3").FormulaReference = ws.Range("A1:B2").RangeAddress)
            .Throws<ArgumentException>();
        await Assert.That(ws.Cell("C3").FormulaReference!.ToStringRelative()).IsEqualTo("C3:D4");
    }

    [Test]
    public async Task FormulaReferenceNullClearsTheRangeOfANormalFormula()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("A1:A2").FormulaA1 = "1+2";

        ws.Cell("A1").FormulaReference = null;

        await Assert.That(ws.Cell("A1").FormulaReference).IsNull();
    }

    [Test]
    [Arguments("A1:A1")]
    [Arguments("B1:B1")]
    [Arguments("A2:B2")]
    public async Task InsertCellsThatSplitAnArrayFormulaIsRefused(string insertAt)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("A1:B2").FormulaArrayA1 = "C1:D2*2";

        await Assert.That(() => ws.Range(insertAt).InsertRowsAbove(1)).Throws<InvalidOperationException>();
        await Assert.That(ws.Cell("A1").FormulaReference!.ToStringRelative()).IsEqualTo("A1:B2");
        await Assert.That(ws.Cell("A3").HasFormula).IsFalse();
    }

    [Test]
    public async Task InsertColumnsThatSplitAnArrayFormulaIsRefused()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("A1:B2").FormulaArrayA1 = "C1:D2*2";

        await Assert.That(() => ws.Column(2).InsertColumnsBefore(1)).Throws<InvalidOperationException>();
        await Assert.That(() => ws.Range("A1:A1").InsertColumnsBefore(1)).Throws<InvalidOperationException>();
        await Assert.That(ws.Cell("A1").FormulaReference!.ToStringRelative()).IsEqualTo("A1:B2");
    }

    [Test]
    public async Task DeleteThatSplitsAnArrayFormulaIsRefused()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("A1:B2").FormulaArrayA1 = "C1:D2*2";

        await Assert.That(() => ws.Row(2).Delete()).Throws<InvalidOperationException>();
        await Assert.That(() => ws.Range("A1:A1").Delete(XLShiftDeletedCells.ShiftCellsUp))
            .Throws<InvalidOperationException>();
        await Assert.That(() => ws.Column(1).Delete()).Throws<InvalidOperationException>();
        await Assert.That(ws.Cell("A1").FormulaReference!.ToStringRelative()).IsEqualTo("A1:B2");
        await Assert.That(ws.Cell("B2").HasArrayFormula).IsTrue();
    }

    [Test]
    public async Task ScatteredRowDeleteThatSplitsAnArrayFormulaChangesNothing()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("A2:B3").FormulaArrayA1 = "1+2";
        ws.Cell("A7").Value = "below";

        // The runs are deleted bottom-up, so row 6 would go before row 2 is found to split the array.
        await Assert.That(() => ws.Rows("2:2,6:6").Delete()).Throws<InvalidOperationException>();
        await Assert.That(ws.Cell("A7").GetString()).IsEqualTo("below");
        await Assert.That(ws.Cell("A2").FormulaReference!.ToStringRelative()).IsEqualTo("A2:B3");
    }

    [Test]
    public async Task ScatteredColumnDeleteThatSplitsAnArrayFormulaChangesNothing()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("A1:B2").FormulaArrayA1 = "1+2";
        ws.Cell("E1").Value = "right";

        // The runs are deleted right to left, so column D would go before column A is found to split the array.
        await Assert.That(() => ws.Columns("A:A,D:D").Delete()).Throws<InvalidOperationException>();
        await Assert.That(ws.Cell("E1").GetString()).IsEqualTo("right");
        await Assert.That(ws.Cell("A1").FormulaReference!.ToStringRelative()).IsEqualTo("A1:B2");
    }

    [Test]
    public async Task RangeRowsDeleteRemovesAWholeMultiRowArray()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("A1:A2").FormulaArrayA1 = "1+2";
        ws.Cell("A3").Value = "below";

        ws.Range("A1:B2").Rows().Delete();

        await Assert.That(ws.CellsUsed(c => c.HasFormula).Any()).IsFalse();
        await Assert.That(ws.Cell("A1").GetString()).IsEqualTo("below");
    }

    [Test]
    public async Task RangeColumnsDeleteRemovesAWholeMultiColumnArray()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("A1:B1").FormulaArrayA1 = "1+2";
        ws.Cell("C1").Value = "right";

        ws.Range("A1:B2").Columns().Delete();

        await Assert.That(ws.CellsUsed(c => c.HasFormula).Any()).IsFalse();
        await Assert.That(ws.Cell("A1").GetString()).IsEqualTo("right");
    }

    [Test]
    public async Task ScatteredRangeRowsDeleteThatSplitsAnArrayFormulaChangesNothing()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("A2:B3").FormulaArrayA1 = "1+2";
        ws.Cell("A7").Value = "below";

        // Bottom-up, row 6 would go before row 2 is found to split the array.
        await Assert.That(() => ws.Range("A1:B6").Rows(r => r.RowNumber() is 2 or 6).Delete())
            .Throws<InvalidOperationException>();
        await Assert.That(ws.Cell("A7").GetString()).IsEqualTo("below");
        await Assert.That(ws.Cell("A2").FormulaReference!.ToStringRelative()).IsEqualTo("A2:B3");
    }

    [Test]
    public async Task ScatteredRangeColumnsDeleteThatSplitsAnArrayFormulaChangesNothing()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("A1:B2").FormulaArrayA1 = "1+2";
        ws.Cell("E1").Value = "right";

        // Right to left, column D would go before column A is found to split the array.
        await Assert.That(() => ws.Range("A1:D2").Columns(c => c.ColumnNumber() is 1 or 4).Delete())
            .Throws<InvalidOperationException>();
        await Assert.That(ws.Cell("E1").GetString()).IsEqualTo("right");
        await Assert.That(ws.Cell("A1").FormulaReference!.ToStringRelative()).IsEqualTo("A1:B2");
    }

    [Test]
    public async Task ShiftsThatMoveOrRemoveTheWholeArrayAreAllowed()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("B2:C3").FormulaArrayA1 = "1+2";

        ws.Row(1).InsertRowsAbove(1);
        ws.Column(1).InsertColumnsBefore(1);
        ws.Range("C1:D1").InsertRowsAbove(1);
        await Assert.That(ws.Cell("C4").FormulaReference!.ToStringRelative()).IsEqualTo("C4:D5");

        ws.Range("C1:D1").Delete(XLShiftDeletedCells.ShiftCellsUp);
        ws.Range("A3:A5").Delete(XLShiftDeletedCells.ShiftCellsLeft);
        await Assert.That(ws.Cell("B3").FormulaReference!.ToStringRelative()).IsEqualTo("B3:C4");

        ws.Rows(3, 4).Delete();
        await Assert.That(ws.CellsUsed(c => c.HasFormula).Any()).IsFalse();
    }

    [Test]
    public async Task ArrayFormulaSurvivesSaveAfterAWholeArrayShift()
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet();
            ws.Range("A1:B1").FormulaArrayA1 = "C1:D1*2";
            ws.Range("A1:B1").InsertRowsAbove(1);
            wb.SaveAs(stream);
        }

        using var reloaded = new XLWorkbook(stream);
        var sheet = reloaded.Worksheet(1);
        await Assert.That(sheet.Cell("A2").FormulaA1).IsEqualTo("C1:D1*2");
        await Assert.That(sheet.Cell("B2").FormulaReference!.ToStringRelative()).IsEqualTo("A2:B2");
    }
}
