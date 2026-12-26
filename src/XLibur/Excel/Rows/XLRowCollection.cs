using XLibur.Excel.Coordinates;

namespace XLibur.Excel.Rows;

/// <summary>The materialised rows of a worksheet, keyed by row number.</summary>
internal sealed class XLRowsCollection : XLLineCollection<XLRow, RowAxis>
{
    /// <inheritdoc cref="XLLineCollection{TLine, TAxis}.ShiftLines"/>
    public void ShiftRowsDown(int startingRow, int rowsToShift) => ShiftLines(startingRow, rowsToShift);

    /// <summary>
    /// Removes the rows <paramref name="map"/> deletes and renumbers the rows below them, in one pass
    /// for the whole set. A pass for each deleted row makes a large delete quadratic.
    /// </summary>
    internal void DeleteRows(XLRowDeletionMap map)
        => Renumber(map.FirstDeletedRow, row => map.IsDeleted(row) ? null : map.MapFirst(row));
}
