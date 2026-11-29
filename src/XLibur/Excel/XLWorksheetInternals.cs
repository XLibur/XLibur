using System;
using XLibur.Excel.Rows;

namespace XLibur.Excel;

internal sealed class XLWorksheetInternals : IDisposable
{
    private readonly XLRowsCollection _rawRows;

    public XLWorksheetInternals(
        XLCellsCollection cellsCollection,
        XLColumnsCollection columnsCollection,
        XLRowsCollection rowsCollection,
        XLRanges mergedRanges
    )
    {
        CellsCollection = cellsCollection;
        ColumnsCollection = columnsCollection;
        _rawRows = rowsCollection;
        MergedRanges = mergedRanges;
    }

    public XLCellsCollection CellsCollection { get; }

    public XLColumnsCollection ColumnsCollection { get; }

    /// <summary>
    /// The rows that state something of their own. A file states them in <c>&lt;sheetData&gt;</c>,
    /// among the cells, so they are behind the cells' gate.
    /// </summary>
    public XLRowsCollection RowsCollection
    {
        get
        {
            CellsCollection.EnsureCells();
            return _rawRows;
        }
    }

    /// <summary>The rows without the gate, on the terms of <see cref="XLCellsCollection.RawSlices"/>.</summary>
    internal XLRowsCollection RawRows => _rawRows;

    public XLRanges MergedRanges { get; internal set; }

    public void Dispose()
    {
        CellsCollection.Release();
        ReleaseRest();
    }

    /// <summary>
    /// Releases the sheet's storage when its workbook is disposed. Unlike <see cref="Dispose"/>,
    /// which deleting one sheet uses, it does not give back each cell's shared string one by one:
    /// the workbook drops the whole shared-string table next, so that work would be thrown away.
    /// </summary>
    public void DisposeWithWorkbook()
    {
        CellsCollection.Reset();
        ReleaseRest();
    }

    private void ReleaseRest()
    {
        ColumnsCollection.Clear();
        _rawRows.Clear();
        MergedRanges.RemoveAll();
    }
}
