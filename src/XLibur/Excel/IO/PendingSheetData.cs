using System;
using System.Diagnostics;
using System.Runtime.ExceptionServices;
using System.Threading;

namespace XLibur.Excel.IO;

/// <summary>
/// The rows and cells of a sheet as its file has them, not yet read into the model, with what
/// the load would have read them against. The sheet's <see cref="XLCellsCollection"/> holds it
/// from the load until the cells are read or the sheet is dropped.
/// </summary>
/// <remarks>
/// It is in one of four states. Waiting: the bytes are kept and nothing has asked for a cell.
/// Reading: one thread is filling the model, and its own reads and writes of the sheet pass.
/// Read: the bytes are gone and the collection has let go of this object. Failed: the read threw.
/// The sheet then has no cells to offer, and every later read or write of them throws that same
/// exception, as a load that read the cells would have failed in the constructor.
/// </remarks>
internal sealed class PendingSheetData
{
    private readonly CellDeferral _deferral;
    private readonly string _prefix;
    private readonly InheritedStyles _inherited;

    /// <summary>
    /// A copy of the part from its start to the end of <c>&lt;sheetData&gt;</c>: the package and the
    /// stream it was read from are closed by the time it is read. Null once the sheet is read,
    /// failed or dropped.
    /// </summary>
    private ByteSegments? _part;

    private Thread? _reader;
    private ExceptionDispatchInfo? _failure;

    internal PendingSheetData(CellDeferral deferral, ByteSegments part, string prefix, InheritedStyles inherited)
    {
        _deferral = deferral;
        _part = part;
        _prefix = prefix;
        _inherited = inherited;
    }

    /// <summary>
    /// Reads the cells into <paramref name="cells"/>, once. Returns at once to the thread that is
    /// reading them, and after the read to a thread that asked meanwhile.
    /// </summary>
    internal void Read(XLCellsCollection cells)
    {
        lock (_deferral.Gate)
        {
            if (_reader == Thread.CurrentThread)
                return;

            _failure?.Throw();
            if (_part is not { } part)
                return;

            _reader = Thread.CurrentThread;
            try
            {
                var worksheet = cells.Worksheet;

                // As in the load, a cell the read writes is not an edit.
                using (worksheet.Workbook.CalcEngine.BeginCellRead())
                    ReadRows(part, worksheet);

                worksheet.RecordDeferredCells();
            }
            catch (Exception e)
            {
                _failure = ExceptionDispatchInfo.Capture(e);
                ReleasePart();
                cells.DropPartlyReadCells();
                throw;
            }
            finally
            {
                _reader = null;
            }

            ReleasePart();
            cells.CompleteDeferredRead();
        }
    }

    /// <summary>Forgets the bytes without reading them, for a sheet that is deleted or disposed.</summary>
    internal void Drop()
    {
        lock (_deferral.Gate)
            ReleasePart();
    }

    private void ReleasePart()
    {
        if (_part is not { } part)
            return;

        _part = null;
        _deferral.Release(part.Length);
    }

    private void ReadRows(ByteSegments part, XLWorksheet worksheet)
    {
        using var stream = part.OpenRead();
        using var reader = PartXmlReader.Create(stream);

        // The load found it there in these bytes before it kept them.
        if (!WorksheetSheetDataReader.MoveToLocatedSheetData(reader, _prefix))
            throw new UnreachableException("The kept part has no <sheetData> where the load found one.");

        reader.Read(); // Move into <sheetData> (first <row> or </sheetData>).
        WorksheetSheetDataReader.LoadSheetDataRows(reader, _deferral.Cells, worksheet, _inherited);
    }
}
