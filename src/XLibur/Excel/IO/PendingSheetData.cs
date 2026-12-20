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
    private readonly string _partName;
    private readonly SheetDataLocator.Location _sheetData;
    private readonly InheritedStyles _inherited;

    /// <summary>
    /// The part from its start to the end of <c>&lt;sheetData&gt;</c>, kept in memory: the package and
    /// the stream it was read from are closed by the time it is read. Null once the sheet is read,
    /// failed or dropped.
    /// </summary>
    private IKeptPart? _part;

    private Thread? _reader;
    private ExceptionDispatchInfo? _failure;

    internal PendingSheetData(CellDeferral deferral, IKeptPart part, string partName,
        SheetDataLocator.Location sheetData, InheritedStyles inherited)
    {
        _deferral = deferral;
        _part = part;
        _partName = partName;
        _sheetData = sheetData;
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

    /// <summary>
    /// Forgets the bytes without reading them, for a sheet that is deleted or disposed. Does nothing
    /// on the thread that is reading them, because that read releases them when it ends.
    /// </summary>
    internal void Drop()
    {
        lock (_deferral.Gate)
        {
            if (_reader == Thread.CurrentThread)
                return;

            ReleasePart();
        }
    }

    private void ReleasePart()
    {
        if (_part is not { } part)
            return;

        _part = null;
        _deferral.Release(part.HeldBytes);
        part.Release();
    }

    private void ReadRows(IKeptPart part, XLWorksheet worksheet)
    {
        if (LoadBehaviour.ScansCells)
        {
            using var scan = WorksheetSheetDataReader.TryScanToSheetData(part.OpenRead, _partName, _sheetData.Start)
                             ?? throw new UnreachableException("The kept part has no <sheetData> where the load found one.");
            WorksheetSheetDataReader.ScanSheetDataRows(scan, _deferral.Cells, worksheet, _inherited);
            return;
        }

        using var stream = part.OpenRead();
        using var reader = WorksheetSheetDataReader.CreateReader(stream);
        if (!WorksheetSheetDataReader.MoveToLocatedSheetData(reader, _sheetData.Prefix))
            throw new UnreachableException("The kept part has no <sheetData> where the load found one.");

        reader.Read(); // Move into <sheetData> (first <row> or </sheetData>).
        WorksheetSheetDataReader.LoadSheetDataRows(reader, _deferral.Cells, worksheet, _inherited);
    }
}
