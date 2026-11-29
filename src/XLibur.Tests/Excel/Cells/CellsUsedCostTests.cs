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
}
