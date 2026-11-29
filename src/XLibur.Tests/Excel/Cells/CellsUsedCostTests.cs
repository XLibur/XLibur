using System;
using System.Linq;
using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.Cells;

/// <summary>
/// What walking <c>CellsUsed()</c> costs per cell, and that the style facade a cell wrapper no longer
/// holds itself still behaves as one facade per cell.
/// </summary>
public class CellsUsedCostTests
{
    [Test]
    public async Task CellsUsed_CallsThePredicateOncePerCell()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        for (var r = 1; r <= 10; r++)
            ws.Cell(r, 1).Value = r;

        var calls = 0;
        var yielded = ws.CellsUsed(c =>
        {
            calls++;
            return c.GetValue<int>() % 2 == 0;
        }).Count();

        await Assert.That(yielded).IsEqualTo(5);
        await Assert.That(calls).IsEqualTo(10);
    }

    [Test]
    public async Task CellsUsed_AllocatesNoMoreThanOneTwoFieldWrapperPerCell()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        const int rows = 10_000;
        for (var r = 1; r <= rows; r++)
            ws.Cell(r, 1).Value = r;

        // Warm the JIT outside the measured window.
        long sum = Walk(ws);

        var before = GC.GetAllocatedBytesForCurrentThread();
        sum += Walk(ws);
        var perCell = (GC.GetAllocatedBytesForCurrentThread() - before) / rows;

        await Assert.That(sum).IsGreaterThan(0L);
        // A wrapper is an object header and two fields: 32 B on 64-bit (measured). The ceiling fails
        // at 48 B, the size before the wrapper stopped carrying a style value and a style facade.
        await Assert.That(perCell).IsLessThan(40L);

        static long Walk(IXLWorksheet sheet)
        {
            long total = 0;
            foreach (var cell in sheet.CellsUsed())
                total += cell.Address.RowNumber;
            return total;
        }
    }

    [Test]
    public async Task Style_ReadTwiceThroughOneCell_BuildsTheFacadeOnce()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        var cell = ws.Cell(1, 1);

        var first = cell.Style;
        var before = GC.GetAllocatedBytesForCurrentThread();
        var second = cell.Style;
        var allocated = GC.GetAllocatedBytesForCurrentThread() - before;

        await Assert.That(ReferenceEquals(first, second)).IsTrue();
        await Assert.That(allocated).IsEqualTo(0L);
    }

    [Test]
    public async Task Style_EditedThroughOneWrapper_IsSeenThroughAnother()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        ws.Cell(2, 3).Value = 1;

        var fromEnumeration = ws.CellsUsed().Single();
        var held = fromEnumeration.Style;
        ws.Cell(2, 3).Style.Font.Bold = true;
        held.Fill.BackgroundColor = XLColor.Red;

        var style = ws.Cell(2, 3).Style;
        await Assert.That(style.Font.Bold).IsTrue();
        await Assert.That(style.Fill.BackgroundColor).IsEqualTo(XLColor.Red);
        await Assert.That(held.Font.Bold).IsTrue();
    }

    // A1 and A2 share a slot in the collection's 16-slot style-facade cache, so reading A2's style
    // evicts A1's facade and the next read of A1's style builds a new one.

    [Test]
    public async Task Style_HeldAcrossAnEviction_KeepsEditsMadeThroughTheNewFacade()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        var cell = ws.Cell("A1");

        var held = cell.Style;
        _ = ws.Cell("A2").Style;
        cell.Style.Font.Bold = true;
        held.Fill.BackgroundColor = XLColor.Red;

        await Assert.That(cell.Style.Font.Bold).IsTrue();
        await Assert.That(cell.Style.Fill.BackgroundColor).IsEqualTo(XLColor.Red);
        await Assert.That(held.Font.Bold).IsTrue();
    }

    [Test]
    public async Task FontHeldAcrossAnEviction_KeepsEditsMadeThroughTheNewFacade()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        var cell = ws.Cell("A1");

        var heldFont = cell.Style.Font;
        _ = ws.Cell("A2").Style;
        cell.Style.Font.Italic = true;
        heldFont.Bold = true;

        await Assert.That(cell.Style.Font.Italic).IsTrue();
        await Assert.That(cell.Style.Font.Bold).IsTrue();
        await Assert.That(heldFont.Italic).IsTrue();
    }

    [Test]
    public async Task ComponentsHeldAcrossAnEviction_ReadTheCellsCurrentValue()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        var cell = ws.Cell("A1");

        var style = cell.Style;
        var fill = style.Fill;
        var border = style.Border;
        var alignment = style.Alignment;
        var numberFormat = style.NumberFormat;
        var protection = style.Protection;
        _ = ws.Cell("A2").Style;
        cell.Style.Fill.BackgroundColor = XLColor.Red;
        cell.Style.Border.TopBorder = XLBorderStyleValues.Thick;
        cell.Style.Alignment.WrapText = true;
        cell.Style.NumberFormat.Format = "0.00";
        cell.Style.Protection.Hidden = true;

        await Assert.That(fill.BackgroundColor).IsEqualTo(XLColor.Red);
        await Assert.That(border.TopBorder).IsEqualTo(XLBorderStyleValues.Thick);
        await Assert.That(alignment.WrapText).IsTrue();
        await Assert.That(numberFormat.Format).IsEqualTo("0.00");
        await Assert.That(protection.Hidden).IsTrue();

        fill.PatternColor = XLColor.Blue;
        border.BottomBorder = XLBorderStyleValues.Thin;
        alignment.Indent = 2;
        protection.Locked = false;

        await Assert.That(cell.Style.Fill.BackgroundColor).IsEqualTo(XLColor.Red);
        await Assert.That(cell.Style.Border.TopBorder).IsEqualTo(XLBorderStyleValues.Thick);
        await Assert.That(cell.Style.Alignment.WrapText).IsTrue();
        await Assert.That(cell.Style.Protection.Hidden).IsTrue();
        await Assert.That(cell.Style.NumberFormat.Format).IsEqualTo("0.00");
    }

    [Test]
    public async Task Style_HeldOnACellWithNoRecord_ReadsWhatTheRowGivesIt()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");

        var held = ws.Cell("A1").Style;
        ws.Row(1).Style.Font.Bold = true;

        await Assert.That(held.Font.Bold).IsTrue();
    }
}
