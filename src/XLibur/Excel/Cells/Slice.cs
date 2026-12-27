using System;
using System.Collections;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using XLibur.Excel.Coordinates;

namespace XLibur.Excel;

/// <summary>
/// Slice is a sparse array that stores a part of cell information (e.g., only values,
/// only styles ...). Slice has the same size as a worksheet. If some cells are pushed out
/// of the permitted range, they are gone.
/// </summary>
/// <remarks>
/// <see cref="RefAt"/> is a ref return, so if the underlying value changes, the returned value
/// also changes. The indexer returns a copy.
/// </remarks>
/// <typeparam name="TElement">The type of data stored in the slice.</typeparam>
internal sealed partial class Slice<TElement> : ISlice
{
    private readonly TElement _defaultValue = default!;

    /// <summary>
    /// The content of the slice. Note that LUT uses an index that starts from 0,
    /// so rows and columns must be adjusted to retrieve the value.
    /// </summary>
    private Lut<RowData> _data;

    /// <summary>
    /// Key is the column number, value is the number of cells in the column that are used.
    /// </summary>
    private readonly Dictionary<int, int> _columnUsage = new();

    private int _version;

    internal Slice()
    {
        _data = NewRowTable();
    }

    private static Lut<RowData> NewRowTable() => new(startBucketFullAfterFullBucket: true);

    /// <inheritdoc />
    public int Version => _version;

    /// <summary>
    /// Get the slice value at the specified point of the sheet.
    /// </summary>
    internal TElement this[Point point] => this[point.Row, point.Column];

    /// <summary>
    /// Get the slice value at the specified point of the sheet.
    /// </summary>
    internal TElement this[int row, int column] => _data.Get(row - 1).Get(column - 1);

    /// <summary>
    /// The value at the point by reference, which saves copying a large struct. Only for a slice of
    /// value types: a row of a slice of references can hold its only element outside an array, where
    /// a reference to it could turn into one to something else when the row changes.
    /// </summary>
    /// <exception cref="NotSupportedException">The slice holds references.</exception>
    internal ref readonly TElement RefAt(Point point)
    {
        if (!typeof(TElement).IsValueType)
            throw new NotSupportedException("A slice of references gives its values by value.");

        return ref _data.Get(point.Row - 1).GetRef(point.Column - 1);
    }

    /// <inheritdoc />
    public bool IsEmpty => MaxRow == 0;

    /// <inheritdoc />
    public int MaxColumn { get; private set; }

    /// <inheritdoc />
    public int MaxRow => _data.MaxUsedIndex + 1;

    /// <inheritdoc />
    public IEnumerable<int> UsedRows
    {
        get
        {
            var rowsEnumerator = new Lut<RowData>.LutEnumerator(_data, XLHelper.MinRowNumber - 1, XLHelper.MaxRowNumber - 1);
            while (rowsEnumerator.MoveNext())
            {
                if (rowsEnumerator.Current.IsNonEmpty)
                    yield return rowsEnumerator.Index + 1;
            }
        }
    }

    /// <summary>
    /// Is the row one of <see cref="UsedRows"/>?
    /// </summary>
    public bool IsRowUsed(int row) => _data.Get(row - 1).IsNonEmpty;

    /// <inheritdoc />
    public Dictionary<int, int>.KeyCollection UsedColumns => _columnUsage.Keys;

    /// <summary>The number of used cells.</summary>
    internal int UsedCount
    {
        get
        {
            var count = 0;
            foreach (var used in _columnUsage.Values)
                count += used;

            return count;
        }
    }

    /// <inheritdoc />
    public void Reset()
    {
        _data = NewRowTable();
        _columnUsage.Clear();
        MaxColumn = 0;
        _version++;
    }

    /// <inheritdoc />
    public void Clear(Area range)
    {
        var enumerator = new Enumerator(this, range);
        while (enumerator.MoveNext())
        {
            Set(enumerator.Point, in _defaultValue);
        }
    }

    /// <inheritdoc />
    public void DeleteAreaAndShiftLeft(Area rangeToDelete)
    {
        Clear(rangeToDelete);

        var noCellsToShift = rangeToDelete.LastPoint.Column == XLHelper.MaxColumnNumber;
        if (noCellsToShift)
            return;

        var shiftDistance = rangeToDelete.Width;
        var shiftRange = rangeToDelete.RightRange();
        var cellEnumerator = new Enumerator(this, shiftRange);
        while (cellEnumerator.MoveNext())
        {
            var srcPoint = cellEnumerator.Point;
            var dstPoint = new Point(srcPoint.Row, srcPoint.Column - shiftDistance);
            Set(dstPoint, in cellEnumerator.Current);
            Set(srcPoint, in _defaultValue);
        }
    }

    /// <inheritdoc />
    public void DeleteAreaAndShiftUp(Area rangeToDelete)
    {
        Clear(rangeToDelete);

        var noCellsToShift = rangeToDelete.LastPoint.Row == XLHelper.MaxRowNumber;
        if (noCellsToShift)
            return;

        var shiftDistance = rangeToDelete.Height;
        if (CoversUsedColumns(rangeToDelete))
        {
            ShiftRowsUp(rangeToDelete.LastPoint.Row + 1, shiftDistance);
            return;
        }

        var shiftRange = rangeToDelete.BelowRange();
        var cellEnumerator = new Enumerator(this, shiftRange);
        while (cellEnumerator.MoveNext())
        {
            var srcPoint = cellEnumerator.Point;
            var dstPoint = new Point(srcPoint.Row - shiftDistance, srcPoint.Column);
            Set(dstPoint, in cellEnumerator.Current);
            Set(srcPoint, in _defaultValue);
        }
    }

    /// <summary>
    /// Removes a set of whole rows and closes the gaps, in one pass.
    /// </summary>
    /// <remarks>
    /// The slice stores a row's entire set of columns as one <c>RowData</c>, so a surviving row moves
    /// by assigning that value at its new index. <see cref="DeleteAreaAndShiftUp"/> moves whole rows
    /// too, but walks every row below once for each block deleted. This takes the whole deletion at
    /// once, so each used row moves at most once.
    /// <para>
    /// Rows are walked upward. Every surviving row's destination is at or above where it currently
    /// sits and destinations rise with sources, so a row is never written over one that has not been
    /// read yet, and no temporary copy is needed. Each row's old slot is cleared as it leaves, so the
    /// slots between the last destination and the next row are always empty.
    /// </para>
    /// </remarks>
    public void DeleteRowsAndCompact(XLRowDeletionMap map)
    {
        var lastUsedRow = MaxRow;
        if (lastUsedRow == 0)
            return;

        var rows = new Lut<RowData>.LutEnumerator(_data, XLHelper.MinRowNumber - 1, lastUsedRow - 1);
        while (rows.MoveNext())
        {
            var index = rows.Index;
            var data = rows.Current;
            if (map.IsDeleted(index + 1))
            {
                // The row is going away, so every cell in it stops counting toward its column.
                ReleaseColumnUsage(in data);
                _data.Set(index, default);
                continue;
            }

            var target = map.MapFirst(index + 1) - 1;
            if (target == index)
                continue;

            _data.SetNonDefault(target, data);
            _data.Set(index, default);
        }

        if (map.Count > 0)
            _version++;

        RefreshMaxColumnAfterRowDeletion();
    }

    private void RefreshMaxColumnAfterRowDeletion()
    {
        if (_columnUsage.Count == 0)
            MaxColumn = 0;
        else if (MaxColumn > 0 && !_columnUsage.ContainsKey(MaxColumn))
            MaxColumn = CalculateMaxColumn();
    }

    /// <summary>
    /// Drops a departing row's cells from the per-column usage counts.
    /// </summary>
    private void ReleaseColumnUsage(in RowData data)
    {
        var columns = data.GetColumnEnumerator(XLHelper.MinColumnNumber - 1, XLHelper.MaxColumnNumber - 1);
        while (columns.MoveNext())
            DecrementColumnUsage(columns.Index + 1);
    }

    /// <summary>
    /// Get enumerator over used values of the range.
    /// </summary>
    public IEnumerator<Point> GetEnumerator(Area range, bool reverse = false)
    {
        return !reverse ? new Enumerator(this, range) : new ReverseEnumerator(this, range);
    }

    /// <inheritdoc />
    public void InsertAreaAndShiftDown(Area range)
    {
        var hasSpaceBelow = range.LastPoint.Row < XLHelper.MaxRowNumber;
        if (!hasSpaceBelow)
        {
            Clear(range);
            return;
        }

        var shiftDistance = range.Height;

        // Purged range might contain some cells that wouldn't be overwritten during shift => clear.
        var purgedRange = new Area(
            new Point(XLHelper.MaxRowNumber - shiftDistance + 1, range.FirstPoint.Column),
            new Point(XLHelper.MaxRowNumber, range.LastPoint.Column));
        Clear(purgedRange);

        if (CoversUsedColumns(range))
        {
            ShiftRowsDown(range.FirstPoint.Row, shiftDistance);
            return;
        }

        var shiftedRange = new Area(
            range.FirstPoint,
            new Point(XLHelper.MaxRowNumber - shiftDistance, range.LastPoint.Column));
        var cellEnumerator = new ReverseEnumerator(this, shiftedRange);
        while (cellEnumerator.MoveNext())
        {
            var srcPoint = cellEnumerator.Point;
            var dstPoint = new Point(srcPoint.Row + shiftDistance, srcPoint.Column);
            Set(dstPoint, in cellEnumerator.Current);
            Set(srcPoint, in _defaultValue);
        }
    }

    /// <summary>
    /// Moves every used row from <paramref name="firstRow"/> on down by <paramref name="distance"/>
    /// rows. The caller has already cleared the rows that would leave the sheet.
    /// </summary>
    /// <remarks>
    /// A row moves as its one <c>RowData</c> value, as in <see cref="DeleteRowsAndCompact"/>, so the
    /// row keeps its storage. Every cell keeps its column, so the column usage does not change.
    /// </remarks>
    private void ShiftRowsDown(int firstRow, int distance)
    {
        if (MaxRow < firstRow)
            return;

        _data.ShiftUpFrom(firstRow - 1, distance);
        _version++;
    }

    /// <summary>
    /// Moves every used row from <paramref name="firstRow"/> on up by <paramref name="distance"/>
    /// rows. The caller has already cleared the rows they move into. The mirror of
    /// <see cref="ShiftRowsDown"/>, walked from the first row to the last for the same reason.
    /// </summary>
    private void ShiftRowsUp(int firstRow, int distance)
    {
        if (MaxRow < firstRow)
            return;

        var rows = new Lut<RowData>.LutEnumerator(_data, firstRow - 1, MaxRow - 1);
        while (rows.MoveNext())
        {
            var row = rows.Current;
            _data.SetNonDefault(rows.Index - distance, row);
            _data.Set(rows.Index, default);
        }

        _version++;
    }

    /// <summary>
    /// Does the area span every column the slice uses? Then a shift can move whole rows.
    /// </summary>
    private bool CoversUsedColumns(Area area)
        => area.FirstPoint.Column == XLHelper.MinColumnNumber && area.LastPoint.Column >= MaxColumn;

    /// <inheritdoc />
    public void InsertAreaAndShiftRight(Area range)
    {
        var hasSpaceRight = range.LastPoint.Column < XLHelper.MaxColumnNumber;
        if (!hasSpaceRight)
        {
            Clear(range);
            return;
        }

        var shiftDistance = range.Width;

        // Purged range might contain some cells that wouldn't be overwritten during shift => clear.
        var purgedRange = new Area(
            new Point(range.FirstPoint.Row, XLHelper.MaxColumnNumber - shiftDistance + 1),
            new Point(range.LastPoint.Row, XLHelper.MaxColumnNumber));
        Clear(purgedRange);

        if (CoversUsedRows(range))
        {
            ShiftColumnsRight(range.FirstPoint.Column, shiftDistance);
            return;
        }

        var shiftedRange = new Area(
            range.FirstPoint,
            new Point(range.LastPoint.Row, XLHelper.MaxColumnNumber - shiftDistance));
        var enumerator = new ReverseEnumerator(this, shiftedRange);
        while (enumerator.MoveNext())
        {
            var srcPoint = enumerator.Point;
            var dstPoint = new Point(srcPoint.Row, srcPoint.Column + shiftDistance);
            Set(dstPoint, in enumerator.Current);
            Set(srcPoint, in _defaultValue);
        }
    }

    /// <summary>
    /// Moves every used cell from <paramref name="firstColumn"/> on right by <paramref name="distance"/>
    /// columns. The caller has already cleared the columns that would leave the sheet.
    /// </summary>
    /// <remarks>
    /// Each row moves its cells as one block. Every row takes part, so a column keeps its number of
    /// used cells and only the column it is counted under changes.
    /// </remarks>
    private void ShiftColumnsRight(int firstColumn, int distance)
    {
        if (MaxColumn < firstColumn)
            return;

        var rows = new Lut<RowData>.LutEnumerator(_data, XLHelper.MinRowNumber - 1, MaxRow - 1);
        while (rows.MoveNext())
            rows.Current.ShiftRight(firstColumn - 1, distance);

        for (var column = MaxColumn; column >= firstColumn; column--)
        {
            if (_columnUsage.Remove(column, out var used))
                _columnUsage.Add(column + distance, used);
        }

        MaxColumn += distance;
        _version++;
    }

    /// <summary>
    /// Does the area span every row the slice uses? Then a shift can move each row's cells at once.
    /// </summary>
    private bool CoversUsedRows(Area area)
        => area.FirstPoint.Row == XLHelper.MinRowNumber && area.LastPoint.Row >= MaxRow;

    public bool IsUsed(Point address)
    {
        ref readonly var rowData = ref _data.Get(address.Row - 1);
        return rowData.IsUsed(address.Column - 1);
    }

    public void Swap(Point sp1, Point sp2)
    {
        var value1 = this[sp1];
        var value2 = this[sp2];
        Set(sp1, in value2);
        Set(sp2, in value1);
    }

    internal void Set(Point point, in TElement value)
        => Set(point.Row, point.Column, in value);

    internal void Set(int row, int column, in TElement value)
    {
        if (EqualityComparer<TElement>.Default.Equals(value, _defaultValue))
            ClearElement(row, column);
        else
            SetNonDefault(row, column, in value);
    }

    private void ClearElement(int row, int column)
    {
        ref readonly var existing = ref _data.Get(row - 1);
        if (existing.IsEmpty)
            return;

        // Copy the struct so we can mutate it.
        var rd = existing;
        var wasUsed = rd.IsUsed(column - 1);
        rd.Set(column - 1, _defaultValue);

        // Write back (outer Lut detects default RowData and clears its bitmap).
        _data.Set(row - 1, rd);

        if (wasUsed)
            ReleaseColumn(column);

        _version++;
    }

    /// <summary>
    /// Counts a newly used cell toward its column and extends <see cref="MaxColumn"/> if needed.
    /// </summary>
    private void ClaimColumn(int column)
    {
        CollectionsMarshal.GetValueRefOrAddDefault(_columnUsage, column, out _)++;
        if (column > MaxColumn)
            MaxColumn = column;
    }

    /// <summary>
    /// Drops a no-longer-used cell from its column count and recalculates <see cref="MaxColumn"/> if
    /// the last column became empty.
    /// </summary>
    private void ReleaseColumn(int column)
    {
        var newCount = DecrementColumnUsage(column);
        if (newCount == 0 && MaxColumn == column)
        {
            MaxColumn = CalculateMaxColumn();
        }
    }

    /// <summary>
    /// Fast path for bulk-loading non-default values. The caller guarantees that <paramref name="value"/>
    /// is not <c>default</c>, so we skip <see cref="EqualityComparer{T}"/> checks and the
    /// "was-used-now-unused" bookkeeping that cannot happen during a load of non-default data.
    /// </summary>
    internal void SetNonDefault(Point point, in TElement value)
        => SetNonDefault(point.Row, point.Column, in value);

    /// <inheritdoc cref="SetNonDefault(Point, in TElement)"/>
    internal void SetNonDefault(int row, int column, in TElement value)
    {
        _version++;
        if (!_data.IsUsed(row - 1))
        {
            var rowData = RowData.CreateForSet(column - 1, value, NarrowLengthFromRowAbove(row, column));
            _data.SetNonDefault(row - 1, rowData);
            ClaimColumn(column);
            return;
        }

        // A used row stays used when it gets a value, so it can change in place.
        ref var existing = ref _data.GetUsedForUpdate(row - 1);
        var wasUsed = existing.IsUsed(column - 1);
        if (existing.IsNarrowArrayTooShortFor(column - 1))
            existing.LengthenNarrowArray(NarrowLengthFromRowAbove(row, existing.FirstNarrowIndex + 1));

        existing.SetNonDefault(column - 1, value);
        if (!wasUsed)
            ClaimColumn(column);
    }

    /// <summary>
    /// The length to start a new row's array with, or to lengthen a full one to: that of the row above,
    /// when the row above is dense and this row starts at or before it. An empty row above is passed
    /// over once, because sheets often style every second row.
    /// </summary>
    /// <param name="row">The row the array is for.</param>
    /// <param name="column">The first column of that row with a value.</param>
    /// <remarks>
    /// Rows are written top to bottom, a load always and most edits too, and a dense row is usually
    /// followed by one of the same width. Without the hint, a 15-column row grows its array from 4 to
    /// 8 to 16 slots and throws the first two away. A sparse row above gives no hint, and neither does
    /// a dense row above a row that starts to its right, so a sparse row is sized by its own first
    /// column, or needs no array while it holds one reference.
    /// </remarks>
    private int NarrowLengthFromRowAbove(int row, int column)
    {
        if (row <= 1)
            return 0;

        ref readonly var above = ref _data.Get(row - 2);
        if (above.IsEmpty && row > 2)
            above = ref _data.Get(row - 3);

        return above.NarrowLengthForRowBelow(column - 1);
    }

    private int CalculateMaxColumn()
    {
        var maxColIdx = -1;
        var rowEnumerator = new Lut<RowData>.LutEnumerator(_data, XLHelper.MinRowNumber - 1, XLHelper.MaxRowNumber - 1);
        while (rowEnumerator.MoveNext())
            maxColIdx = Math.Max(maxColIdx, rowEnumerator.Current.MaxUsedIndex);

        return maxColIdx + 1;
    }

    private int DecrementColumnUsage(int column)
    {
        if (!_columnUsage.TryGetValue(column, out var count))
            return 0;

        if (count > 1)
            return _columnUsage[column] = count - 1;

        _columnUsage.Remove(column);
        return 0;
    }

    /// <summary>
    /// Enumerator that returns used values from a specified range.
    /// </summary>
    [DebuggerDisplay("{Point}:{Current}")]
    internal sealed class Enumerator : IEnumerator<Point>
    {
        private readonly Area _range;
        private ColumnEnumerator _columnsEnumerator;
        private Lut<RowData>.LutEnumerator _rowsEnumerator;

        internal Enumerator(Slice<TElement> slice, Area range)
        {
            _range = range;

            _columnsEnumerator = default;
            _rowsEnumerator = new Lut<RowData>.LutEnumerator(
                slice._data,
                range.FirstPoint.Row - 1,
                range.LastPoint.Row - 1);
        }

        public ref readonly TElement Current => ref _columnsEnumerator.Current;

        public Point Point => new(_rowsEnumerator.Index + 1, _columnsEnumerator.Index + 1);

        /// <summary>
        /// The movement is columns first, then rows.
        /// </summary>
        public bool MoveNext()
        {
            while (!_columnsEnumerator.MoveNext())
            {
                if (!_rowsEnumerator.MoveNext())
                    return false;

                _columnsEnumerator = _rowsEnumerator.Current.GetColumnEnumerator(
                    _range.FirstPoint.Column - 1,
                    _range.LastPoint.Column - 1);
            }

            return true;
        }

        void IEnumerator.Reset() => throw new NotSupportedException();

        Point IEnumerator<Point>.Current => Point;

        object IEnumerator.Current => Point;

        void IDisposable.Dispose() { }
    }

    [DebuggerDisplay("{Point}:{Current}")]
    private sealed class ReverseEnumerator : IEnumerator<Point>
    {
        private readonly Area _range;
        private ReverseColumnEnumerator _columnsEnumerator;
        private Lut<RowData>.ReverseLutEnumerator _rowsEnumerator;

        internal ReverseEnumerator(Slice<TElement> slice, Area range)
        {
            _range = range;
            _columnsEnumerator = default;
            _rowsEnumerator = new Lut<RowData>.ReverseLutEnumerator(
                slice._data,
                range.FirstPoint.Row - 1,
                range.LastPoint.Row - 1);
        }

        public ref readonly TElement Current => ref _columnsEnumerator.Current;

        public Point Point => new(_rowsEnumerator.Index + 1, _columnsEnumerator.Index + 1);

        public bool MoveNext()
        {
            while (!_columnsEnumerator.MoveNext())
            {
                if (!_rowsEnumerator.MoveNext())
                    return false;

                _columnsEnumerator = _rowsEnumerator.Current.GetReverseColumnEnumerator(
                    _range.FirstPoint.Column - 1,
                    _range.LastPoint.Column - 1);
            }
            return true;
        }

        void IEnumerator.Reset() => throw new NotSupportedException();

        Point IEnumerator<Point>.Current => Point;

        object IEnumerator.Current => Point;

        public void Dispose()
        {
            GC.SuppressFinalize(this);
        }
    }
}
