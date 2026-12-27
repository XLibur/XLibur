using System;
using System.Collections.Generic;
using System.Threading;
using XLibur.Excel.Coordinates;
using static XLibur.Excel.XLWorkbook;
using Element = XLibur.Excel.IO.Utf8SheetDataWriter.Element;

namespace XLibur.Excel.IO;

/// <summary>
/// The rows of a large sheet, cut into runs that pool threads write while the saving thread appends
/// the runs before them. Formatting the cells is most of what a save of a new workbook does, and
/// nothing in a row depends on the row before it.
/// </summary>
/// <remarks>
/// A run holds only rows whose every cell is plain (see <see cref="SheetDataWriter.PlainCellRule"/>),
/// and ends before the first row that is not. The saving thread writes the rest of that run's rows
/// itself, as it writes a small sheet. It also writes a run that no pool thread has started, so a
/// save never waits for a pool that has no thread to spare.
/// </remarks>
internal sealed class RowRunsAhead : IDisposable
{
    /// <summary>
    /// The cells of a run, when every column of its rows is used. They take about 5 ms to write, and
    /// their XML is a little smaller than a <see cref="Packaging.PartContent"/> block.
    /// </summary>
    private const int CellsPerRun = 16 * 1024;

    private const int FewestRuns = 2;

    /// <summary>
    /// With two processors, one run ahead competes with the compression for the second one, and the
    /// save takes longer than one that writes the rows in order.
    /// </summary>
    private const int FewestRunsAhead = 2;

    /// <summary>Bounds the runs of a sheet with a few cells spread over a million rows.</summary>
    private const int MostRuns = 256;

    /// <summary>The runs started and not yet appended. Each holds a buffer of its rows' XML.</summary>
    private static readonly int MaxRunsAhead = Math.Min(6, Environment.ProcessorCount - 1);

    private readonly XLWorksheet _sheet;
    private readonly SaveContext _context;
    private readonly SheetDataWriter.PlainCellRule _plainCells;
    private readonly Utf8SheetDataWriter _writer;
    private readonly int _maxColumn;
    private readonly int _lastRow;
    private readonly int _rowsPerRun;
    private readonly Queue<Run> _started = new();
    private int _nextRow = 1;
    private volatile bool _abandoned;

    private RowRunsAhead(Utf8SheetDataWriter writer, XLWorksheet sheet, SaveContext context,
        SheetDataWriter.PlainCellRule plainCells, int maxColumn, int rowsPerRun)
    {
        _writer = writer;
        _sheet = sheet;
        _context = context;
        _plainCells = plainCells;
        _maxColumn = maxColumn;
        _lastRow = sheet.Internals.CellsCollection.MaxRowUsed;
        _rowsPerRun = rowsPerRun;
    }

    /// <summary>
    /// The runs of <paramref name="sheet"/>, or <c>null</c> when it is too small or the machine
    /// has too few processors for them to pay, or when the save may calculate formulas as it writes: that writes to the cells the runs read.
    /// </summary>
    internal static RowRunsAhead? TryStart(Utf8SheetDataWriter writer, XLWorksheet sheet, SaveContext context,
        SaveOptions options, SheetDataWriter.PlainCellRule plainCells, int maxColumn)
    {
        var cells = sheet.Internals.CellsCollection;
        if (MaxRunsAhead < FewestRunsAhead || maxColumn == 0 || sheet.RowsHiddenByDefault
            || (options.EvaluateFormulasBeforeSaving && !cells.FormulaSlice.IsEmpty))
            return null;

        var lastRow = cells.MaxRowUsed;
        var rowsPerRun = Math.Max(CellsPerRun / maxColumn + 1, lastRow / MostRuns + 1);
        return lastRow < (long)rowsPerRun * FewestRuns
            ? null
            : new RowRunsAhead(writer, sheet, context, plainCells, maxColumn, rowsPerRun);
    }

    /// <summary>
    /// Takes the next run in row order, and starts the ones after it.
    /// </summary>
    /// <param name="rows">The numbers of the rows that have attributes, in order. A run ends before one.</param>
    /// <returns><c>null</c> after the last run.</returns>
    internal Run? Next(IReadOnlyList<int> rows)
    {
        while (_started.Count < MaxRunsAhead && _nextRow <= _lastRow)
        {
            var run = new Run(this, _nextRow, Math.Min(_lastRow, _nextRow + _rowsPerRun - 1), rows);
            _nextRow = run.LastRow + 1;
            _started.Enqueue(run);
            run.Start();
        }

        if (!_started.TryPeek(out var next))
            return null;

        next.Finish();
        _started.Dequeue();
        return next;
    }

    /// <summary>
    /// Returns once no thread reads the sheet, whether or not every run was taken.
    /// </summary>
    public void Dispose()
    {
        _abandoned = true;
        while (_started.TryDequeue(out var run))
        {
            try
            {
                run.Finish();
            }
            catch
            {
                // The save has failed already, or this run is the one that failed it.
            }

            run.Dispose();
        }
    }

    internal sealed class Run(RowRunsAhead owner, int firstRow, int lastRow, IReadOnlyList<int> rowsWithAttributes) : IDisposable
    {
        private BackgroundWork? _work;
        private Utf8SheetDataWriter? _rows;

        private readonly int _firstRow = firstRow;
        private readonly int _lastRow = lastRow;

        internal int FirstRow => _firstRow;

        internal int LastRow => _lastRow;

        /// <summary>The first row the run does not hold: a row that is not plain, or the one after <see cref="LastRow"/>.</summary>
        internal int EndRow { get; private set; } = firstRow;

        /// <summary>The XML of the rows from <see cref="FirstRow"/> to the one before <see cref="EndRow"/>.</summary>
        internal ReadOnlySpan<byte> Xml => _rows is null ? default : _rows.Written;

        internal void Start() => _work = BackgroundWork.Start(Write);

        internal void Finish() => _work!.Finish();

        public void Dispose()
        {
            _rows?.Dispose();
            _rows = null;
        }

        private void Write()
        {
            if (owner._abandoned)
                return;

            var last = LastRowBeforeAttributes();
            if (last < _firstRow)
                return;

            var w = _rows = owner._writer.ForRows();
            var sheet = owner._sheet;
            var values = sheet.Internals.CellsCollection.ValueSlice;
            var use1904 = sheet.Workbook.Use1904DateSystem;
            var styleIds = new SheetDataWriter.RecentStyleIds(owner._context);
            var cell = new UsedCellCursor(sheet.Internals.CellsCollection, new Area(_firstRow, 1, last, XLHelper.MaxColumnNumber));
            var openRow = 0;
            var openRowStart = 0;
            while (cell.MoveNext())
            {
                var point = cell.Point;
                if (!owner._plainCells.Includes(cell))
                {
                    if (openRow == point.Row)
                        w.Truncate(openRowStart);
                    else if (openRow != 0)
                        w.EndElement(Element.Row);

                    EndRow = point.Row;
                    return;
                }

                if (openRow != point.Row)
                {
                    if (openRow != 0)
                        w.EndElement(Element.Row);

                    openRow = point.Row;
                    openRowStart = w.Written.Length;
                    w.StartRow(openRow, owner._maxColumn);
                }

                var style = cell.Style ?? sheet.GetInheritedStyleValue(point.Row, point.Column);
                SheetDataWriter.WritePlainCell(w, owner._context, values, use1904, cell, styleIds.IdOf(style));
            }

            if (openRow != 0)
                w.EndElement(Element.Row);

            EndRow = last + 1;
        }

        private int LastRowBeforeAttributes()
        {
            var low = 0;
            var high = rowsWithAttributes.Count;
            while (low < high)
            {
                var middle = (low + high) / 2;
                if (rowsWithAttributes[middle] < _firstRow)
                    low = middle + 1;
                else
                    high = middle;
            }

            return low < rowsWithAttributes.Count ? Math.Min(_lastRow, rowsWithAttributes[low] - 1) : _lastRow;
        }
    }
}
