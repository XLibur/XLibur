using System.Collections.Generic;

namespace XLibur.Excel;

/// <summary>
/// The four slices that hold a sheet's cells. Made once per sheet and never replaced: an
/// <see cref="XLCell"/> keeps its <see cref="XLCellsCollection"/>, so cells that arrive after the
/// handle was made must go into these same slices.
/// </summary>
/// <remarks>
/// A struct, held inline by the collection and handed out by reference, so that reaching a slice
/// through it costs the same one read that the collection's own field cost.
/// </remarks>
internal readonly struct CellSlices
{
    internal CellSlices(XLWorksheet ws)
    {
        ValueSlice = new ValueSlice(ws.Workbook.SharedStringTable);
        FormulaSlice = new FormulaSlice(ws);
        All = [ValueSlice, FormulaSlice, StyleSlice, MiscSlice];
    }

    internal ValueSlice ValueSlice { get; }

    internal FormulaSlice FormulaSlice { get; }

    internal Slice<XLStyleValue?> StyleSlice { get; } = new();

    internal Slice<XLMiscSliceContent> MiscSlice { get; } = new();

    internal List<ISlice> All { get; }
}
