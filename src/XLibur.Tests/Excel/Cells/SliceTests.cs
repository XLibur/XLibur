using System;
using System.Collections.Generic;
using System.Linq;
using XLibur.Excel;
using XLibur.Excel.Coordinates;
using System.Threading.Tasks;

namespace XLibur.Tests.Excel.Cells;

public class SliceTests
{
    [Test]
    public async Task Stores_Values()
    {
        var slice = new Slice<int>();
        var point = new Point(574, 241);
        slice.Set(point, 1);
        await Assert.That(slice[point]).IsEqualTo(1);
    }

    [Test]
    public async Task Rows_Below_A_Dense_Row_Hold_Only_Their_Own_Cells()
    {
        // Row 1 is dense. The rows below it are narrower, start to its right, grow past it, or
        // turn wide, and each must read back exactly the cells written to it.
        var slice = new Slice<int>();
        for (var column = 1; column <= 15; column++)
            slice.Set(1, column, column);

        slice.Set(2, 1, 100);
        slice.Set(3, 5, 300);
        for (var column = 1; column <= 20; column++)
            slice.Set(4, column, 400 + column);
        slice.Set(5, 1, 500);
        slice.Set(5, 40, 540);

        for (var column = 1; column <= 15; column++)
            await Assert.That(slice[1, column]).IsEqualTo(column);
        await Assert.That(slice[2, 1]).IsEqualTo(100);
        await Assert.That(slice[2, 2]).IsEqualTo(0);
        await Assert.That(slice[2, 15]).IsEqualTo(0);
        await Assert.That(slice[3, 5]).IsEqualTo(300);
        await Assert.That(slice[3, 1]).IsEqualTo(0);
        for (var column = 1; column <= 20; column++)
            await Assert.That(slice[4, column]).IsEqualTo(400 + column);
        await Assert.That(slice[5, 1]).IsEqualTo(500);
        await Assert.That(slice[5, 40]).IsEqualTo(540);
        await Assert.That(slice[5, 2]).IsEqualTo(0);
        await Assert.That(slice.UsedRows).IsEquivalentTo([1, 2, 3, 4, 5]);
        await Assert.That(slice.MaxColumn).IsEqualTo(40);
    }

    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task A_Row_Below_A_Dense_Row_Allocates_Its_Array_Once(bool loadPath)
    {
        // Only the row above differs between the two measurements.
        var underDenseRow = AllocatedWritingRow(loadPath, rowAbove: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15], firstColumn: 1, lastColumn: 15);
        var underEmptyRow = AllocatedWritingRow(loadPath, rowAbove: [], firstColumn: 1, lastColumn: 15);

        // A 15-column row grows its array 4, 8, 16 without a hint and starts at 16 with one.
        await Assert.That(underDenseRow).IsLessThan(underEmptyRow);
    }

    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task A_Row_Below_A_Sparse_Row_Sizes_Itself(bool loadPath)
    {
        // Row 1 spans 16 slots but holds 2 values, so it gives no hint.
        var underSparseRow = AllocatedWritingRow(loadPath, rowAbove: [1, 15], firstColumn: 1, lastColumn: 15);
        var underEmptyRow = AllocatedWritingRow(loadPath, rowAbove: [], firstColumn: 1, lastColumn: 15);

        await Assert.That(underSparseRow).IsEqualTo(underEmptyRow);
    }

    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task A_Row_Starting_Right_Of_A_Dense_Row_Sizes_Itself(bool loadPath)
    {
        // Row 2 holds columns 5 to 7, so it needs 8 slots, not the 16 of the row above.
        var underDenseRow = AllocatedWritingRow(loadPath, rowAbove: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15], firstColumn: 5, lastColumn: 7);
        var underEmptyRow = AllocatedWritingRow(loadPath, rowAbove: [], firstColumn: 5, lastColumn: 7);

        await Assert.That(underDenseRow).IsEqualTo(underEmptyRow);
    }

    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task A_Full_Row_Below_A_Dense_Row_Grows_Its_Array_Once(bool loadPath)
    {
        var underDenseRow = AllocatedGrowingRow(rowAbove: 9);
        var underEmptyRow = AllocatedGrowingRow(rowAbove: 0);

        // The row has 4 slots and gets 5 more values: 8 then 16 slots without a hint, 16 with one.
        await Assert.That(underDenseRow).IsLessThan(underEmptyRow);

        long AllocatedGrowingRow(int rowAbove)
        {
            var slice = new Slice<int>();
            WriteRow(slice, loadPath, 40, 1, 9);
            WriteRow(slice, loadPath, 2, 1, 4);
            WriteRow(slice, loadPath, 1, 1, rowAbove);

            var before = GC.GetAllocatedBytesForCurrentThread();
            WriteRow(slice, loadPath, 2, 5, 9);
            var allocated = GC.GetAllocatedBytesForCurrentThread() - before;

            for (var column = 1; column <= 9; column++)
            {
                if (slice[2, column] != column)
                    throw new InvalidOperationException($"Column {column} holds {slice[2, column]}.");
            }

            return allocated;
        }
    }

    /// <summary>
    /// Bytes this thread allocates writing columns <paramref name="firstColumn"/> to <paramref name="lastColumn"/> of row 2, below a
    /// row 1 holding <paramref name="rowAbove"/>. Row 40 fills columns 1 to 15, so no column is new, and
    /// row 30 is written first to pay one-time costs outside the measurement.
    /// </summary>
    private static long AllocatedWritingRow(bool loadPath, int[] rowAbove, int firstColumn, int lastColumn)
    {
        var slice = new Slice<int>();
        foreach (var column in rowAbove)
            slice.Set(1, column, column);
        for (var column = 1; column <= 15; column++)
            slice.Set(40, column, column);
        WriteRow(slice, loadPath, 30, firstColumn, lastColumn);

        var before = GC.GetAllocatedBytesForCurrentThread();
        WriteRow(slice, loadPath, 2, firstColumn, lastColumn);
        return GC.GetAllocatedBytesForCurrentThread() - before;
    }

    private static void WriteRow(Slice<int> slice, bool loadPath, int row, int firstColumn, int lastColumn)
    {
        for (var column = firstColumn; column <= lastColumn; column++)
        {
            if (loadPath)
                slice.SetNonDefault(row, column, column);
            else
                slice.Set(row, column, column);
        }
    }

    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task Rows_After_A_Full_Block_Allocate_Their_Block_Once(bool loadPath)
    {
        var afterFullBlock = AllocatedWritingSecondBlock(loadPath, rowsInFirstBlock: RowsPerBlock);
        var afterNearlyFullBlock = AllocatedWritingSecondBlock(loadPath, rowsInFirstBlock: RowsPerBlock - 1);

        await Assert.That(afterFullBlock).IsLessThan(afterNearlyFullBlock);
    }

    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task Rows_After_A_Part_Block_Size_Their_Block_Themselves(bool loadPath)
    {
        var afterNearlyFullBlock = AllocatedWritingSecondBlock(loadPath, rowsInFirstBlock: RowsPerBlock - 1);
        var afterOneRow = AllocatedWritingSecondBlock(loadPath, rowsInFirstBlock: 1);

        await Assert.That(afterNearlyFullBlock).IsEqualTo(afterOneRow);
    }

    private const int RowsPerBlock = 32;

    private static long AllocatedWritingSecondBlock(bool loadPath, int rowsInFirstBlock)
    {
        PayOneTimeCosts(loadPath);

        var slice = new Slice<int>();
        WriteColumnOne(slice, loadPath, 1, rowsInFirstBlock);

        var before = GC.GetAllocatedBytesForCurrentThread();
        WriteColumnOne(slice, loadPath, RowsPerBlock + 1, 2 * RowsPerBlock);
        return GC.GetAllocatedBytesForCurrentThread() - before;
    }

    private static void PayOneTimeCosts(bool loadPath)
        => WriteColumnOne(new Slice<int>(), loadPath, 1, 2 * RowsPerBlock);

    private static void WriteColumnOne(Slice<int> slice, bool loadPath, int firstRow, int lastRow)
    {
        for (var row = firstRow; row <= lastRow; row++)
            WriteRow(slice, loadPath, row, 1, 1);
    }

    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task A_Column_Past_A_Full_Block_Of_Columns_Sizes_Its_Block_Itself(bool loadPath)
    {
        var afterFullBlock = AllocatedWritingColumnPastFirstBlock(loadPath, columnsInFirstBlock: ColumnsPerBlock);
        var afterNearlyFullBlock = AllocatedWritingColumnPastFirstBlock(loadPath, columnsInFirstBlock: ColumnsPerBlock - 1);

        await Assert.That(afterFullBlock).IsEqualTo(afterNearlyFullBlock);
    }

    private const int ColumnsPerBlock = 32;

    private static long AllocatedWritingColumnPastFirstBlock(bool loadPath, int columnsInFirstBlock)
    {
        var slice = new Slice<int>();
        WriteRow(slice, loadPath, 30, 1, ColumnsPerBlock + 1);
        WriteRow(slice, loadPath, 2, 1, columnsInFirstBlock);

        var before = GC.GetAllocatedBytesForCurrentThread();
        WriteRow(slice, loadPath, 2, ColumnsPerBlock + 1, ColumnsPerBlock + 1);
        return GC.GetAllocatedBytesForCurrentThread() - before;
    }

    [Test]
    public async Task Setting_Value_To_Default_Clears_Element()
    {
        var slice = new Slice<int>();
        var point = new Point(574, 241);
        slice.Set(point, 1);
        await Assert.That(slice.MaxRow).IsEqualTo(574);
        await Assert.That(slice.MaxColumn).IsEqualTo(241);

        slice.Set(point, 0);

        await Assert.That(slice.MaxRow).IsEqualTo(0);
        await Assert.That(slice.MaxColumn).IsEqualTo(0);
    }

    [Test]
    public async Task Keeps_Track_Of_Max_Used_Coordinates()
    {
        var slice = new Slice<int>();
        slice.Set(54, 32, 1);
        slice.Set(140, 32, 1);
        slice.Set(140, 72, 1);

        await Assert.That(slice.MaxRow).IsEqualTo(140);
        await Assert.That(slice.MaxColumn).IsEqualTo(72);

        slice.Set(140, 72, 0);

        await Assert.That(slice.MaxRow).IsEqualTo(140);
        await Assert.That(slice.MaxColumn).IsEqualTo(32);

        slice.Set(140, 32, 0);

        await Assert.That(slice.MaxRow).IsEqualTo(54);
        await Assert.That(slice.MaxColumn).IsEqualTo(32);

        slice.Set(54, 32, 0);

        await Assert.That(slice.MaxRow).IsEqualTo(0);
        await Assert.That(slice.MaxColumn).IsEqualTo(0);
    }

    [Test]
    public async Task Keeps_Track_Of_Used_Rows()
    {
        var slice = new Slice<int>();
        await Assert.That(slice.UsedRows).IsEmpty();

        slice.Set(new Point(1, 1), 1);
        await Assert.That(slice.UsedRows).IsEquivalentTo([1]);

        slice.Set(new Point(70, 1), 1);
        await Assert.That(slice.UsedRows).IsEquivalentTo([1, 70]);

        slice.Set(new Point(35, 1), 1);
        await Assert.That(slice.UsedRows).IsEquivalentTo([1, 35, 70]);

        slice.Set(new Point(35, 2), 1);
        await Assert.That(slice.UsedRows).IsEquivalentTo([1, 35, 70]);

        slice.Set(new Point(35, 1), 0);
        await Assert.That(slice.UsedRows).IsEquivalentTo([1, 35, 70]);

        slice.Set(new Point(35, 2), 0);
        await Assert.That(slice.UsedRows).IsEquivalentTo([1, 70]);

        slice.Set(new Point(1, 1), 0);
        await Assert.That(slice.UsedRows).IsEquivalentTo([70]);

        slice.Set(new Point(70, 1), 0);
        await Assert.That(slice.UsedRows).IsEmpty();
    }

    [Test]
    public async Task Keeps_Track_Of_Used_Columns()
    {
        var slice = new Slice<int>();
        await Assert.That(slice.UsedColumns).IsEmpty();

        slice.Set(new Point(1, 5), 1);
        await Assert.That(slice.UsedColumns).IsEquivalentTo([5]);

        slice.Set(new Point(1, 750), 1);
        await Assert.That(slice.UsedColumns).IsEquivalentTo([5, 750]);

        slice.Set(new Point(1, 90), 1);
        await Assert.That(slice.UsedColumns).IsEquivalentTo([5, 90, 750]);

        slice.Set(new Point(2, 5), 1);
        await Assert.That(slice.UsedColumns).IsEquivalentTo([5, 90, 750]);

        slice.Set(new Point(1, 5), 0);
        await Assert.That(slice.UsedColumns).IsEquivalentTo([5, 90, 750]);

        slice.Set(new Point(2, 5), 0);
        await Assert.That(slice.UsedColumns).IsEquivalentTo([90, 750]);

        slice.Set(new Point(1, 750), 0);
        await Assert.That(slice.UsedColumns).IsEquivalentTo([90]);

        slice.Set(new Point(1, 90), 0);
        await Assert.That(slice.UsedColumns).IsEmpty();
    }

    [Test]
    public async Task Clear_Range_Sets_Values_To_Default()
    {
        var slice = new Slice<int>();
        var outsideAddress = new Point(1, 1);
        slice.Set(outsideAddress, 1);
        var firstCorner = new Point(50, 20);
        slice.Set(firstCorner, 1);
        var insideAddress = new Point(55, 22);
        slice.Set(insideAddress, 1);
        var lastCorner = new Point(60, 30);
        slice.Set(lastCorner, 1);

        slice.Clear(new Area(firstCorner, lastCorner));
        await Assert.That(slice[outsideAddress]).IsEqualTo(1);
        await Assert.That(slice[firstCorner]).IsEqualTo(0);
        await Assert.That(slice[insideAddress]).IsEqualTo(0);
        await Assert.That(slice[lastCorner]).IsEqualTo(0);
    }

    [Test]
    public async Task InsertAreaAndShiftDown_Moves_Area_Cells_Down_And_Purges_Values_Outside_Worksheet()
    {
        var slice = new Slice<int>();
        slice.Set(1, 1, 1);
        slice.Set(3, 1, 2);
        var purgedAddress = new Point(XLHelper.MaxRowNumber, 2);
        slice.Set(purgedAddress, 3);

        var outsideAddress = new Point(1, 3);
        slice.Set(outsideAddress, 4);

        slice.InsertAreaAndShiftDown(new Area(new Point(1, 1), new Point(2, 2)));

        await Assert.That(slice[3, 1]).IsEqualTo(1);
        await Assert.That(slice[5, 1]).IsEqualTo(2);
        await Assert.That(slice[XLHelper.MaxRowNumber, 2]).IsEqualTo(0);
        await Assert.That(slice[outsideAddress]).IsEqualTo(4);
    }

    [Test]
    [Arguments(1)]
    [Arguments(3)]
    [Arguments(32)]
    [Arguments(70)]
    public async Task InsertAreaAndShiftDown_Over_Whole_Rows_Moves_Every_Cell_Below(int count)
    {
        const int insertAt = 5;
        const int wideColumn = 40;
        var slice = new Slice<int>();
        var expected = new Dictionary<Point, int>();
        for (var row = 1; row <= 200; row += row % 7 == 0 ? 40 : 1)
        {
            foreach (var column in row % 5 == 0 ? new[] { 1, wideColumn } : new[] { 2, 3 })
            {
                var value = row * 100 + column;
                slice.Set(row, column, value);
                expected.Add(new Point(row < insertAt ? row : row + count, column), value);
            }
        }

        slice.Set(XLHelper.MaxRowNumber, wideColumn + 1, 1);

        slice.InsertAreaAndShiftDown(new Area(insertAt, 1, insertAt + count - 1, XLHelper.MaxColumnNumber));

        var actual = new Dictionary<Point, int>();
        using var points = slice.GetEnumerator(Area.Full);
        while (points.MoveNext())
            actual.Add(points.Current, slice[points.Current]);

        await Assert.That(actual.OrderBy(x => x.Value)).IsEquivalentTo(expected.OrderBy(x => x.Value));
        await Assert.That(slice.MaxRow).IsEqualTo(expected.Keys.Max(p => p.Row));
        await Assert.That(slice.MaxColumn).IsEqualTo(wideColumn);
        await Assert.That(slice.UsedColumns.Order()).IsEquivalentTo(new[] { 1, 2, 3, wideColumn });
    }

    [Test]
    public async Task InsertAreaAndShiftDown_Over_Whole_Rows_Does_Not_Allocate_Per_Row()
    {
        const int rows = 5_000;
        var slice = new Slice<int>();
        for (var row = 1; row <= rows; row++)
            slice.Set(row, 1, row);

        var before = GC.GetAllocatedBytesForCurrentThread();
        slice.InsertAreaAndShiftDown(new Area(2, 1, 2, XLHelper.MaxColumnNumber));
        var allocated = GC.GetAllocatedBytesForCurrentThread() - before;

        await Assert.That(slice[rows + 1, 1]).IsEqualTo(rows);
        await Assert.That(allocated).IsLessThan(rows);
    }

    /// <summary>
    /// Rows move a run at a time, so the runs must join up wherever the insert, its height and the
    /// gaps between used rows fall against the blocks of 32 rows.
    /// </summary>
    [Test]
    public async Task InsertAreaAndShiftDown_Over_Whole_Rows_Moves_Sparse_And_Dense_Rows()
    {
        int[] counts = [1, 2, 31, 32, 33, 64, 100, 700];
        for (var seed = 0; seed < 400; seed++)
        {
            var random = new Random(seed);
            var slice = new Slice<int>();
            var model = new Dictionary<int, int>();
            var density = random.NextDouble();
            for (var row = 1; row <= 300; row++)
            {
                if (random.NextDouble() > density || (seed % 3 == 0 && row / 32 % 3 == 1))
                    continue;

                slice.Set(row, 2, row);
                model[row] = row;
            }

            for (var insert = 0; insert < 3; insert++)
            {
                var insertAt = random.Next(1, 330);
                var count = counts[random.Next(counts.Length)];
                slice.InsertAreaAndShiftDown(new Area(insertAt, 1, insertAt + count - 1, XLHelper.MaxColumnNumber));
                model = model.ToDictionary(x => x.Key < insertAt ? x.Key : x.Key + count, x => x.Value);
            }

            await Assert.That(slice.UsedRows.SequenceEqual(model.Keys.Order())).IsTrue().Because($"seed {seed}");
            await Assert.That(model.All(x => slice[x.Key, 2] == x.Value)).IsTrue().Because($"seed {seed}");
            await Assert.That(slice.MaxRow).IsEqualTo(model.Count == 0 ? 0 : model.Keys.Max());
        }
    }

    [Test]
    public async Task InsertAreaAndShiftRight_Moves_Area_Cells_Down_And_Purges_Values_Outside_Worksheet()
    {
        var slice = new Slice<int>();
        slice.Set(1, 1, 1);
        slice.Set(1, 3, 2);
        var purgedAddress = new Point(2, XLHelper.MaxColumnNumber);
        slice.Set(purgedAddress, 3);

        var outsideAddress = new Point(3, 1);
        slice.Set(outsideAddress, 4);

        slice.InsertAreaAndShiftRight(new Area(new Point(1, 1), new Point(2, 2)));

        await Assert.That(slice[1, 3]).IsEqualTo(1);
        await Assert.That(slice[1, 5]).IsEqualTo(2);
        await Assert.That(slice[purgedAddress]).IsEqualTo(0);
        await Assert.That(slice[outsideAddress]).IsEqualTo(4);
    }

    /// <summary>
    /// A row holds its first 32 columns in another form than a wider row, so the inserts here move cells
    /// within that limit, across it and beyond it.
    /// </summary>
    [Test]
    [Arguments(true)]
    [Arguments(false)]
    public async Task InsertAreaAndShiftRight_Over_Whole_Columns_Moves_Sparse_And_Dense_Rows(bool references)
    {
        if (references)
            await InsertWholeColumns(value => value.ToString());
        else
            await InsertWholeColumns(value => value);
    }

    private static async Task InsertWholeColumns<T>(Func<int, T> create)
    {
        int[] widths = [3, 31, 32, 33, 80];
        int[] counts = [1, 2, 31, 32, 33, 70];
        for (var seed = 0; seed < 300; seed++)
        {
            var random = new Random(seed);
            var slice = new Slice<T>();
            var model = new Dictionary<Point, T>();
            var density = random.NextDouble();
            for (var row = 1; row <= 40; row++)
            {
                var width = widths[random.Next(widths.Length)];
                for (var column = 1; column <= width; column++)
                {
                    if (random.NextDouble() > density)
                        continue;

                    var value = create(row * 100 + column);
                    slice.Set(row, column, value);
                    model[new Point(row, column)] = value;
                }
            }

            for (var insert = 0; insert < 3; insert++)
            {
                var insertAt = random.Next(1, 90);
                var count = counts[random.Next(counts.Length)];
                slice.InsertAreaAndShiftRight(new Area(1, insertAt, XLHelper.MaxRowNumber, insertAt + count - 1));
                model = model.ToDictionary(
                    x => x.Key.Column < insertAt ? x.Key : new Point(x.Key.Row, x.Key.Column + count), x => x.Value);
            }

            var actual = new List<Point>();
            using (var points = slice.GetEnumerator(Area.Full))
            {
                while (points.MoveNext())
                    actual.Add(points.Current);
            }

            var expected = model.Keys.OrderBy(p => p.Row).ThenBy(p => p.Column);
            await Assert.That(actual.SequenceEqual(expected)).IsTrue().Because($"seed {seed}");
            await Assert.That(model.All(x => Equals(slice[x.Key], x.Value))).IsTrue().Because($"seed {seed}");
            await Assert.That(slice.UsedColumns.Order().SequenceEqual(model.Keys.Select(p => p.Column).Distinct().Order()))
                .IsTrue().Because($"seed {seed}");
            await Assert.That(slice.MaxColumn).IsEqualTo(model.Keys.Select(p => p.Column).DefaultIfEmpty().Max());

            // A column stays used until its last cell is cleared.
            foreach (var column in model.Keys.GroupBy(p => p.Column))
            {
                foreach (var point in column.Skip(1))
                    slice.Clear(new Area(point, point));

                await Assert.That(slice.UsedColumns.Contains(column.Key)).IsTrue().Because($"seed {seed}");
                slice.Clear(new Area(column.First(), column.First()));
                await Assert.That(slice.UsedColumns.Contains(column.Key)).IsFalse().Because($"seed {seed}");
            }
        }
    }

    [Test]
    public async Task InsertAreaAndShiftRight_Over_Whole_Columns_Purges_Cells_Pushed_Off_The_Sheet()
    {
        var slice = new Slice<int>();
        slice.Set(1, 1, 1);
        slice.Set(2, XLHelper.MaxColumnNumber - 1, 2);
        slice.Set(3, XLHelper.MaxColumnNumber - 2, 3);

        slice.InsertAreaAndShiftRight(new Area(1, 1, XLHelper.MaxRowNumber, 2));

        await Assert.That(slice[1, 3]).IsEqualTo(1);
        await Assert.That(slice[3, XLHelper.MaxColumnNumber]).IsEqualTo(3);
        await Assert.That(slice.UsedRows.Order()).IsEquivalentTo(new[] { 1, 3 });
        await Assert.That(slice.MaxColumn).IsEqualTo(XLHelper.MaxColumnNumber);
    }

    [Test]
    [Arguments(1, true)]
    [Arguments(3, true)]
    [Arguments(32, true)]
    [Arguments(70, true)]
    [Arguments(1, false)]
    [Arguments(3, false)]
    [Arguments(32, false)]
    [Arguments(70, false)]
    public async Task Deleting_Whole_Rows_Moves_Every_Cell_Below(int count, bool shiftArea)
    {
        const int deleteAt = 5;
        const int wideColumn = 40;
        var slice = new Slice<int>();
        var expected = new Dictionary<Point, int>();
        for (var row = 1; row <= 300; row += row % 7 == 0 ? 40 : 1)
        {
            foreach (var column in row % 5 == 0 ? new[] { 1, wideColumn } : new[] { 2, 3 })
            {
                var value = row * 100 + column;
                slice.Set(row, column, value);
                if (row < deleteAt)
                    expected.Add(new Point(row, column), value);
                else if (row >= deleteAt + count)
                    expected.Add(new Point(row - count, column), value);
            }
        }

        // The only cell of the last column is deleted, so the slice gets narrower.
        slice.Set(deleteAt, wideColumn + 1, 1);

        if (shiftArea)
            slice.DeleteAreaAndShiftUp(new Area(deleteAt, 1, deleteAt + count - 1, XLHelper.MaxColumnNumber));
        else
            slice.DeleteRowsAndCompact(XLRowDeletionMap.Create(Enumerable.Range(deleteAt, count))!);

        var actual = new Dictionary<Point, int>();
        using var points = slice.GetEnumerator(Area.Full);
        while (points.MoveNext())
            actual.Add(points.Current, slice[points.Current]);

        await Assert.That(actual.OrderBy(x => x.Value)).IsEquivalentTo(expected.OrderBy(x => x.Value));
        await Assert.That(slice.MaxRow).IsEqualTo(expected.Keys.Max(p => p.Row));
        await Assert.That(slice.MaxColumn).IsEqualTo(wideColumn);
        await Assert.That(slice.UsedColumns.Order()).IsEquivalentTo(new[] { 1, 2, 3, wideColumn });
    }

    [Test]
    [Arguments(true)]
    [Arguments(false)]
    public async Task Deleting_A_Whole_Row_Does_Not_Allocate_Per_Row(bool shiftArea)
    {
        const int rows = 5_000;
        var slice = new Slice<int>();
        for (var row = 1; row <= rows; row++)
            slice.Set(row, 1, row);
        var map = XLRowDeletionMap.Create([2])!;

        var before = GC.GetAllocatedBytesForCurrentThread();
        if (shiftArea)
            slice.DeleteAreaAndShiftUp(new Area(2, 1, 2, XLHelper.MaxColumnNumber));
        else
            slice.DeleteRowsAndCompact(map);
        var allocated = GC.GetAllocatedBytesForCurrentThread() - before;

        await Assert.That(slice[rows - 1, 1]).IsEqualTo(rows);
        await Assert.That(allocated).IsLessThan(rows);
    }

    [Test]
    public async Task A_Row_With_One_Reference_Allocates_No_Array()
    {
        const int rows = 5_000;
        var slice = new Slice<string?>();

        var before = GC.GetAllocatedBytesForCurrentThread();
        for (var row = 1; row <= rows; row++)
            slice.Set(row, 3, "x");
        var allocated = GC.GetAllocatedBytesForCurrentThread() - before;

        await Assert.That(slice[rows, 3]).IsEqualTo("x");
        await Assert.That(allocated / rows).IsLessThan(40);
    }

    [Test]
    public async Task Slice_Of_References_Matches_A_Dictionary_Over_Random_Edits()
    {
        int[] columns = [1, 2, 3, 5, 31, 32, 33, 40];
        for (var seed = 0; seed < 300; seed++)
        {
            var random = new Random(seed);
            var slice = new Slice<string?>();
            var model = new Dictionary<Point, string>();
            for (var step = 0; step < 60; step++)
            {
                var point = new Point(random.Next(1, 40), columns[random.Next(columns.Length)]);
                var value = $"{seed}-{step}";
                var count = random.Next(1, 4);
                switch (random.Next(12))
                {
                    case 0:
                        slice.Set(point, null);
                        model.Remove(point);
                        break;
                    case 1:
                        slice.SetNonDefault(point, value);
                        model[point] = value;
                        break;
                    case 2:
                        slice.InsertAreaAndShiftDown(new Area(point.Row, 1, point.Row + count - 1, XLHelper.MaxColumnNumber));
                        model = model.ToDictionary(x => x.Key.Row < point.Row ? x.Key : new Point(x.Key.Row + count, x.Key.Column), x => x.Value);
                        break;
                    case 3:
                        slice.DeleteAreaAndShiftUp(new Area(point.Row, 1, point.Row + count - 1, XLHelper.MaxColumnNumber));
                        model = model.Where(x => x.Key.Row < point.Row || x.Key.Row >= point.Row + count)
                            .ToDictionary(x => x.Key.Row < point.Row ? x.Key : new Point(x.Key.Row - count, x.Key.Column), x => x.Value);
                        break;
                    case 4:
                        slice.InsertAreaAndShiftRight(new Area(point.Row, point.Column, point.Row, point.Column + count - 1));
                        model = model.ToDictionary(x => x.Key.Row != point.Row || x.Key.Column < point.Column ? x.Key : new Point(x.Key.Row, x.Key.Column + count), x => x.Value);
                        break;
                    case 5:
                        var other = new Point(random.Next(1, 40), columns[random.Next(columns.Length)]);
                        slice.Swap(point, other);
                        var hadPoint = model.Remove(point, out var atPoint);
                        var hadOther = model.Remove(other, out var atOther);
                        if (point == other)
                            hadOther = false;
                        if (hadPoint)
                            model[other] = atPoint!;
                        if (hadOther)
                            model[point] = atOther!;
                        break;
                    case 6:
                        slice.DeleteAreaAndShiftLeft(new Area(point.Row, point.Column, point.Row, point.Column + count - 1));
                        model = model.Where(x => x.Key.Row != point.Row || x.Key.Column < point.Column || x.Key.Column >= point.Column + count)
                            .ToDictionary(x => x.Key.Row != point.Row || x.Key.Column < point.Column ? x.Key : new Point(x.Key.Row, x.Key.Column - count), x => x.Value);
                        break;
                    case 7:
                        slice.DeleteRowsAndCompact(XLRowDeletionMap.Create(Enumerable.Range(point.Row, count))!);
                        model = model.Where(x => x.Key.Row < point.Row || x.Key.Row >= point.Row + count)
                            .ToDictionary(x => x.Key.Row < point.Row ? x.Key : new Point(x.Key.Row - count, x.Key.Column), x => x.Value);
                        break;
                    case 8:
                        slice.Clear(new Area(point.Row, point.Column, point.Row + count - 1, point.Column + count - 1));
                        model = model.Where(x => x.Key.Row < point.Row || x.Key.Row >= point.Row + count
                                                 || x.Key.Column < point.Column || x.Key.Column >= point.Column + count)
                            .ToDictionary(x => x.Key, x => x.Value);
                        break;
                    default:
                        slice.Set(point, value);
                        model[point] = value;
                        break;
                }
            }

            foreach (var reverse in new[] { false, true })
            {
                var seen = new Dictionary<Point, string?>();
                using var points = slice.GetEnumerator(Area.Full, reverse);
                while (points.MoveNext())
                    seen.Add(points.Current, slice[points.Current]);

                var same = seen.Count == model.Count && model.All(x => seen.TryGetValue(x.Key, out var v) && v == x.Value);
                await Assert.That(same).IsTrue().Because($"seed {seed}, reverse {reverse}");
            }

            var values = new Slice<string?>.Enumerator(slice, Area.Full);
            while (values.MoveNext())
            {
                if (values.Current != model[values.Point])
                    Assert.Fail($"seed {seed}: enumerator value at {values.Point}");
            }

            await Assert.That(slice.MaxColumn).IsEqualTo(model.Count == 0 ? 0 : model.Keys.Max(x => x.Column));
            await Assert.That(slice.MaxRow).IsEqualTo(model.Count == 0 ? 0 : model.Keys.Max(x => x.Row));
        }
    }

    [Test]
    public async Task DeleteAreaAndShiftUp_Moves_Area_Cells_Up()
    {
        var slice = new Slice<int>();
        var aboveAddress = new Point(1, 3);
        slice.Set(aboveAddress, 1);
        var firstCorner = new Point(2, 2);
        slice.Set(firstCorner, 2);
        var secondCorner = new Point(4, 5);
        slice.Set(secondCorner, 3);
        var rightAddress = new Point(3, 6);
        slice.Set(rightAddress, 4);
        var belowAddress = new Point(5, 3);
        slice.Set(belowAddress, 5);
        var leftAddress = new Point(3, 1);
        slice.Set(leftAddress, 6);

        var deleteArea = new Area(firstCorner, secondCorner);
        slice.DeleteAreaAndShiftUp(deleteArea);
        await Assert.That(slice[firstCorner]).IsEqualTo(0);
        await Assert.That(slice[secondCorner]).IsEqualTo(0);
        await Assert.That(slice[belowAddress.Row - deleteArea.Height, belowAddress.Column]).IsEqualTo(5);
        await Assert.That(slice[aboveAddress]).IsEqualTo(1);
        await Assert.That(slice[rightAddress]).IsEqualTo(4);
        await Assert.That(slice[leftAddress]).IsEqualTo(6);
    }

    [Test]
    public async Task DeleteAreaAndShiftLeft_Moves_Area_Cells_Left()
    {
        var slice = new Slice<int>();
        var leftAddress = new Point(3, 1);
        slice.Set(leftAddress, 1);
        var firstCorner = new Point(2, 2);
        slice.Set(firstCorner, 2);
        var secondCorner = new Point(5, 4);
        slice.Set(secondCorner, 3);
        var belowAddress = new Point(6, 3);
        slice.Set(belowAddress, 4);
        var rightAddress = new Point(3, 5);
        slice.Set(rightAddress, 5);
        var aboveAddress = new Point(1, 3);
        slice.Set(aboveAddress, 6);

        var deleteArea = new Area(firstCorner, secondCorner);
        slice.DeleteAreaAndShiftLeft(deleteArea);
        await Assert.That(slice[firstCorner]).IsEqualTo(0);
        await Assert.That(slice[secondCorner]).IsEqualTo(0);
        await Assert.That(slice[rightAddress.Row, rightAddress.Column - deleteArea.Width]).IsEqualTo(5);
        await Assert.That(slice[leftAddress]).IsEqualTo(1);
        await Assert.That(slice[belowAddress]).IsEqualTo(4);
        await Assert.That(slice[aboveAddress]).IsEqualTo(6);
    }
}
