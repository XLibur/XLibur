using System;
using XLibur.Excel.Rows;

namespace XLibur.Excel;

internal sealed class XLWorksheetInternals : IDisposable
{
    public XLWorksheetInternals(
        XLCellsCollection cellsCollection,
        XLColumnsCollection columnsCollection,
        XLRowsCollection rowsCollection,
        XLRanges mergedRanges
    )
    {
        _cellsCollection = cellsCollection;
        _rowsCollection = rowsCollection;
        ColumnsCollection = columnsCollection;
        MergedRanges = mergedRanges;
    }

    private readonly XLCellsCollection _cellsCollection;
    private readonly XLRowsCollection _rowsCollection;

    /// <summary>THROWAWAY H5: the sheet's cells are still bytes; any touch of the cells or rows loads them.</summary>
    internal XLibur.Excel.IO.WorksheetSheetDataReader.LazySheet? PendingCells;

    internal bool HasPendingCells => PendingCells is not null;

    private void MaterialiseIfPending()
    {
        var p = PendingCells;
        if (p is null) return;
        PendingCells = null;
        p.Materialise();
    }

    public XLCellsCollection CellsCollection { get { MaterialiseIfPending(); return _cellsCollection; } }

    public XLColumnsCollection ColumnsCollection { get; }

    public XLRowsCollection RowsCollection { get { MaterialiseIfPending(); return _rowsCollection; } }

    public XLRanges MergedRanges { get; internal set; }

    public void Dispose()
    {
        DropPending();
        CellsCollection.ValueSlice.DereferenceSlice();
        CellsCollection.Clear();
        ReleaseRest();
    }

    /// <summary>
    /// Releases the sheet's storage when its workbook is disposed. Unlike <see cref="Dispose"/>,
    /// which deleting one sheet uses, it does not give back each cell's shared string one by one:
    /// the workbook drops the whole shared-string table next, so that work would be thrown away.
    /// </summary>
    private void DropPending()
    {
        var p = PendingCells;
        PendingCells = null;
        p?.Release();
    }

    public void DisposeWithWorkbook()
    {
        DropPending();
        CellsCollection.Reset();
        ReleaseRest();
    }

    private void ReleaseRest()
    {
        ColumnsCollection.Clear();
        RowsCollection.Clear();
        MergedRanges.RemoveAll();
    }
}
