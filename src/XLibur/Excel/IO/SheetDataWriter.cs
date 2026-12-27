using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Xml;
using XLibur.Excel.CalcEngine;
using XLibur.Excel.Coordinates;
using XLibur.Excel.Rows;
using XLibur.Extensions;
using static XLibur.Excel.IO.OpenXmlConst;
using static XLibur.Excel.XLWorkbook;
using Element = XLibur.Excel.IO.Utf8SheetDataWriter.Element;

namespace XLibur.Excel.IO;

internal static class SheetDataWriter
{
    internal static void StreamSheetData(XmlWriter xml, Stream output, XLWorksheet xlWorksheet, SaveContext context,
        SaveOptions options)
    {
        var maxColumn = GetMaxColumn(xlWorksheet);

        using var w = new Utf8SheetDataWriter(xml, output);

        // Evaluating a dirty dynamic-array formula spills into its footprint, which both creates the
        // cells the write loop has to visit and sets the Range that identifies them. Left to the
        // per-cell evaluation below, a spill triggered part-way through the pass would land behind
        // the enumerator: the anchor would claim a ref the file has no cells for. Do it up front, so
        // the footprints and the enumerator both see the final grid.
        if (options.EvaluateFormulasBeforeSaving)
            EvaluateDirtyFormulas(xlWorksheet, context);

        var cachedResultFormulas = CollectCachedResultFormulas(xlWorksheet);
        var sharedFormulas = CollectSharedFormulas(xlWorksheet, options);

        var plainCells = new PlainCellRule(cachedResultFormulas,
            FormulasCanBePlain: sharedFormulas is null && !options.EvaluateFormulasBeforeSaving);

        // A rather complicated state machine, so rows and cells can be written in a single loop
        var rowState = new RowWriterState();
        var rows = GetSortedRows(xlWorksheet, context);
        var cellCtx = new CellWriteContext
        {
            CellsCollection = xlWorksheet.Internals.CellsCollection,
            SaveContext = context,
            SaveOptions = options,
            CachedResultFormulas = cachedResultFormulas,
            SharedFormulas = sharedFormulas,
            PlainCells = plainCells,
            Use1904DateSystem = xlWorksheet.Workbook.Use1904DateSystem,
        };
        var styleIds = new RecentStyleIds(context);

        using (var runs = RowRunsAhead.TryStart(w, xlWorksheet, context, options, plainCells, maxColumn))
        {
            if (runs is null)
            {
                WriteRows(w, ref cellCtx, Area.Full, rows, maxColumn, ref styleIds, ref rowState);
            }
            else
            {
                var rowNumbers = rows.ConvertAll(static row => row.Number);
                while (runs.Next(rowNumbers) is { } run)
                {
                    using (run)
                        WriteRun(w, run, xlWorksheet, rows, maxColumn, context, ref rowState);

                    if (run.EndRow <= run.LastRow)
                    {
                        var rest = new Area(run.EndRow, 1, run.LastRow, XLHelper.MaxColumnNumber);
                        WriteRows(w, ref cellCtx, rest, rows, maxColumn, ref styleIds, ref rowState);
                    }
                }
            }
        }

        if (rowState.IsRowOpened)
            w.EndElement(Element.Row);

        WriteTrailingRows(w, xlWorksheet, rows, rowState.RowPropIndex, context);

        w.End();
    }

    private static void WriteRun(Utf8SheetDataWriter w, RowRunsAhead.Run run, XLWorksheet xlWorksheet,
        List<RowToWrite> rows, int maxColumn, SaveContext context, ref RowWriterState rowState)
    {
        if (run.Xml.IsEmpty)
            return;

        WriteIntermediateRows(w, xlWorksheet, rows, run.FirstRow, maxColumn, context, ref rowState);
        if (rowState.IsRowOpened)
            w.EndElement(Element.Row);

        rowState.IsRowOpened = false;
        w.Rows(run.Xml);
    }

    /// <summary>
    /// Writes the rows of <paramref name="range"/> that have a cell to write, and the rows without one
    /// before them that have attributes. The last row is left open.
    /// </summary>
    private static void WriteRows(Utf8SheetDataWriter w, ref CellWriteContext cellCtx, Area range,
        List<RowToWrite> rows, int maxColumn, ref RecentStyleIds styleIds, ref RowWriterState rowState)
    {
        var xlWorksheet = cellCtx.CellsCollection.Worksheet;
        var context = cellCtx.SaveContext;
        var values = cellCtx.CellsCollection.ValueSlice;
        var cell = new UsedCellCursor(cellCtx.CellsCollection, range);
        while (cell.MoveNext())
        {
            var point = cell.Point;
            var currentRowNumber = point.Row;

            WriteIntermediateRows(w, xlWorksheet, rows, currentRowNumber, maxColumn, context, ref rowState);

            if (cell.Value.Type == XLDataType.Blank && cell.Formula is null && IsEmpty(cellCtx.CellsCollection, point))
                continue;

            if (rowState.OpenedRowNumber != currentRowNumber)
            {
                if (rowState.IsRowOpened)
                    w.EndElement(Element.Row);

                var row = TakeRowProps(rows, currentRowNumber, ref rowState.RowPropIndex);
                WriteStartRow(w, xlWorksheet, row, currentRowNumber, maxColumn, context);

                rowState.IsRowOpened = true;
                rowState.OpenedRowNumber = currentRowNumber;
            }

            var cellStyleId = styleIds.IdOf(cell.Style ?? xlWorksheet.GetInheritedStyleValue(point.Row, point.Column));

            if (cellCtx.PlainCells.Includes(cell))
            {
                WritePlainCell(w, context, values, cellCtx.Use1904DateSystem, cell, cellStyleId);
                continue;
            }

            var cellValue = values.GetCellValueAndShareString(point, out var shareString);
            WriteCellAtPoint(w, ref cellCtx, point, cellStyleId, cellValue, shareString);
        }
    }

    /// <summary>
    /// The shared formulas to write back, or <c>null</c> when the save writes none (ADR 0003).
    /// </summary>
    private static SharedFormulaPlan? CollectSharedFormulas(XLWorksheet xlWorksheet, SaveOptions options)
        => options.WriteSharedFormulas ? SharedFormulaPlan.Create(xlWorksheet) : null;

    /// <summary>
    /// Evaluate every dirty formula on the sheet, so the grid the write pass walks is the final one.
    /// </summary>
    /// <remarks>
    /// The formulas are collected before any of them is evaluated: a spill writes into the value
    /// slice and can extend the sheet's used range, which must not happen under an open enumerator.
    /// An array formula is held by every cell of its range, so the same instance is collected more
    /// than once; the second dirty check makes the repeats free, and also skips whatever a fallback
    /// to full recalculation already cleaned.
    /// <para>
    /// A save that can keep the sheet's cells calls this first, to learn whether the calculation
    /// changed a cached value (#720). The call here then finds nothing dirty.
    /// </para>
    /// </remarks>
    internal static void EvaluateDirtyFormulas(XLWorksheet xlWorksheet, SaveContext context)
    {
        List<(Point Point, XLCellFormula Formula)>? dirty = null;
        using (var enumerator = xlWorksheet.Internals.CellsCollection.FormulaSlice.GetForwardEnumerator(Area.Full))
        {
            while (enumerator.MoveNext())
            {
                var formula = enumerator.Current;
                if (formula.IsDirty())
                    (dirty ??= []).Add((enumerator.Point, formula));
            }
        }

        if (dirty is null)
            return;

        foreach (var (point, formula) in dirty)
        {
            if (formula.IsDirty())
                EvaluateFormulaForSave(xlWorksheet, formula, point, context);
        }
    }

    /// <summary>
    /// Every formula on the sheet that stores its results in cells other than the one holding it, or
    /// <c>null</c> when the sheet has none (the common case, so callers pay nothing).
    /// </summary>
    /// <remarks>
    /// A dynamic array and a data table both keep their formula only in the master cell; the rest of
    /// the footprint holds cached results with no <c>&lt;f&gt;</c> of its own. Those cells must still
    /// be written as formula results (<c>t="str"</c> and a <c>&lt;v&gt;</c>), because Excel reads a
    /// shared-string or inline-string cell inside a spill footprint as content occupying the range,
    /// and renders the spill as <c>#VALUE!</c> everywhere below the anchor. Master cells are excluded
    /// implicitly: they hold a formula and so never reach the value-only path. Classic array formulas
    /// need no entry here — the formula slice holds them across the whole range, so every cell of one
    /// already takes the formula path.
    /// <para>
    /// The formulas are held rather than their footprints, so a <see cref="XLCellFormula.Range"/> that
    /// moves after this point is still read correctly. Evaluation is meant to be finished before the
    /// write pass starts, but a footprint snapshotted here would silently go stale if it were not.
    /// </para>
    /// </remarks>
    private static List<XLCellFormula>? CollectCachedResultFormulas(XLWorksheet xlWorksheet)
    {
        var formulaSlice = xlWorksheet.Internals.CellsCollection.FormulaSlice;
        if (!formulaSlice.MayHoldDynamicArray && !formulaSlice.MayHoldDataTable)
            return null;

        List<XLCellFormula>? formulas = null;
        using var enumerator = formulaSlice.GetForwardEnumerator(Area.Full);
        while (enumerator.MoveNext())
        {
            var formula = enumerator.Current;
            if (formula.IsDynamicArray || formula.Type == FormulaType.DataTable)
                (formulas ??= []).Add(formula);
        }

        return formulas;
    }

    private static bool IsCachedResultCell(List<XLCellFormula>? formulas, Point point)
    {
        if (formulas is null)
            return false;

        foreach (var formula in formulas)
        {
            var range = formula.Range;
            if (range != default && range.Contains(point))
                return true;
        }

        return false;
    }

    /// <summary>
    /// The rows that can have attributes, in order: every row of the model, and every row the thick
    /// border flags are set on (<see cref="RowThickBorders"/>), which need not be in the model.
    /// </summary>
    private static List<RowToWrite> GetSortedRows(XLWorksheet xlWorksheet, SaveContext context)
    {
        var thickBorders = RowThickBorders.Of(xlWorksheet, context);
        var rowsCollection = xlWorksheet.Internals.RowsCollection;
        var numbers = new SortedSet<int>(rowsCollection.Keys);
        numbers.UnionWith(thickBorders.RowsWithFlags());

        var rows = new List<RowToWrite>(numbers.Count);
        foreach (var number in numbers)
        {
            var (thickTop, thickBottom) = thickBorders.FlagsOf(number);
            rows.Add(new RowToWrite(number, rowsCollection.TryGetValue(number, out var row) ? row : null,
                thickTop, thickBottom));
        }

        return rows;
    }

    private static void WriteIntermediateRows(
        Utf8SheetDataWriter w, XLWorksheet sheet, List<RowToWrite> rows,
        int currentRowNumber, int maxColumn, SaveContext context,
        ref RowWriterState state)
    {
        while (state.RowPropIndex < rows.Count && rows[state.RowPropIndex].Number < currentRowNumber)
        {
            if (state.IsRowOpened)
            {
                w.EndElement(Element.Row);
                state.IsRowOpened = false;
            }

            var row = rows[state.RowPropIndex];
            if (row.HasCustomProps)
            {
                WriteStartRow(w, sheet, row, row.Number, maxColumn, context);
                state.IsRowOpened = true;
                state.OpenedRowNumber = row.Number;
            }

            state.RowPropIndex++;
        }
    }

    private static bool WritesRowStyle(XLRow xlRow) => xlRow.IsFormatted;

    private static RowToWrite? TakeRowProps(List<RowToWrite> rows, int rowNumber, ref int rowPropIndex)
    {
        if (rowPropIndex >= rows.Count || rows[rowPropIndex].Number != rowNumber)
            return null;

        return rows[rowPropIndex++];
    }

    private static bool IsEmpty(XLCellsCollection cellsCollection, Point point)
    {
        var xlCell = cellsCollection.GetCell(point);
        return xlCell.IsEmpty(XLCellsUsedOptions.All
                              & ~XLCellsUsedOptions.ConditionalFormats
                              & ~XLCellsUsedOptions.DataValidation
                              & ~XLCellsUsedOptions.MergedRanges);
    }

    /// <summary>
    /// Which cells <see cref="WritePlainCell"/> writes whole from what the cell itself stores? A cell
    /// with a number, a date, a duration, a boolean or a shared text, or with an ordinary formula, and
    /// nothing else the file records in its <c>c</c> element: no cached result of another cell's
    /// formula, and no <c>ph</c>, <c>cm</c> or <c>vm</c>. Writing one changes nothing, so any thread
    /// can. Every other cell takes <see cref="WriteCellAtPoint"/>.
    /// </summary>
    /// <param name="CachedResultFormulas">See <see cref="CollectCachedResultFormulas"/>.</param>
    /// <param name="FormulasCanBePlain">
    /// <c>false</c> when the save writes shared formulas, whose markup depends on the other cells, or
    /// calculates formulas as it writes them.
    /// </param>
    internal readonly record struct PlainCellRule(List<XLCellFormula>? CachedResultFormulas, bool FormulasCanBePlain)
    {
        internal bool Includes(UsedCellCursor cell)
        {
            ref readonly var entry = ref cell.Value;
            if (entry.Type == XLDataType.Error)
                return false;

            ref readonly var misc = ref cell.Misc;
            if (misc.HasPhonetic || misc.CellMetaIndex is not null || misc.ValueMetaIndex is not null
                || misc.CellImage is not null)
                return false;

            if (cell.Formula is { } formula)
                return FormulasCanBePlain && formula is { Type: FormulaType.Normal, IsDynamicArray: false };

            return entry.Type != XLDataType.Blank
                   && !(entry.Type == XLDataType.Text && entry.Inline)
                   && !IsCachedResultCell(CachedResultFormulas, cell.Point);
        }
    }

    internal static void WritePlainCell(Utf8SheetDataWriter w, SaveContext context, ValueSlice values,
        bool use1904DateSystem, UsedCellCursor cell, uint cellStyleId)
    {
        var point = cell.Point;
        if (cell.Formula is { } formula)
        {
            WritePlainFormulaCell(w, values, use1904DateSystem, formula, point, cellStyleId);
            return;
        }

        ref readonly var entry = ref cell.Value;
        switch (entry.Type)
        {
            case XLDataType.Text:
                w.SharedStringCell(point, cellStyleId, context.GetSharedStringId((int)entry.Value, point));
                break;
            case XLDataType.Boolean:
                w.BooleanCell(point, cellStyleId, entry.Value != 0);
                break;
            case XLDataType.DateTime:
                w.NumberCell(point, cellStyleId, entry.DateSerial(use1904DateSystem));
                break;
            default:
                w.NumberCell(point, cellStyleId, entry.Value);
                break;
        }
    }

    /// <remarks>As <see cref="WriteFormulaCellDirect"/> writes it: a dirty formula has no cached value.</remarks>
    private static void WritePlainFormulaCell(Utf8SheetDataWriter w, ValueSlice values, bool use1904DateSystem,
        XLCellFormula formula, Point point, uint cellStyleId)
    {
        var value = formula.IsClean() ? values.GetCellValue(point) : Blank.Value;
        var dataType = value.Type != XLDataType.Blank ? CellXmlWriter.GetFormulaCellType(value.Type) : null;

        CellXmlWriter.WriteCellStart(w, point, dataType, cellStyleId);
        w.StartElement(Element.F);
        w.FormulaText(formula.A1);
        w.EndElement(Element.F);
        WriteCachedFormulaValue(w, values, use1904DateSystem, point, value);
        w.EndElement(Element.C);
    }

    private static void WriteCellAtPoint(Utf8SheetDataWriter w, ref CellWriteContext ctx,
        Point point, uint cellStyleId, XLCellValue cellValue, bool shareString)
    {
        var formula = ctx.CellsCollection.FormulaSlice.Get(point);
        if (formula is not null)
        {
            WriteFormulaCellDirect(w, ref ctx, point, formula, cellStyleId);
            return;
        }

        if (cellValue.Type != XLDataType.Blank)
        {
            if (IsCachedResultCell(ctx.CachedResultFormulas, point))
                WriteCachedResultCell(w, ref ctx, point, cellStyleId, cellValue);
            else
                WriteValueOnlyCell(w, ref ctx, point, cellStyleId, cellValue, shareString);
        }
        else if (cellStyleId != MissingCellStyleId(ref ctx, point))
        {
            WriteBlankStyledCell(w, ref ctx, point, cellStyleId);
        }
    }

    private static uint MissingCellStyleId(ref CellWriteContext ctx, Point point)
    {
        var styles = ctx.SaveContext.SharedStyles;
        var ws = ctx.CellsCollection.Worksheet;
        if (ws.Internals.RowsCollection.TryGetValue(point.Row, out var row) && WritesRowStyle(row))
            return styles[row.StyleValue].StyleId;

        if (ws.Internals.ColumnsCollection.TryGetValue(point.Column, out var column))
            return styles[column.StyleValue].StyleId;

        return styles[ws.StyleValue].StyleId;
    }

    /// <summary>
    /// Write a cell that has a formula directly from slice data, without allocating an
    /// <see cref="XLCell"/> wrapper. Mirrors the legacy <c>WriteCellWithFormula</c> +
    /// <c>WriteStartCell</c> path.
    /// </summary>
    private static void WriteFormulaCellDirect(Utf8SheetDataWriter w, ref CellWriteContext ctx,
        Point point, XLCellFormula formula, uint cellStyleId)
    {
        var cellsCollection = ctx.CellsCollection;
        var xlWorksheet = cellsCollection.Worksheet;
        var saveContext = ctx.SaveContext;

        if (ctx.SaveOptions.EvaluateFormulasBeforeSaving && formula.IsDirty())
            EvaluateFormulaForSave(xlWorksheet, formula, point, saveContext);

        // A dirty formula is written with no cached value (ADR 0001). The t attribute describes the
        // value, so it comes from the same value or is left out with it (#962). Spilled (non-master)
        // array-formula cells take this path too, so their cached values round-trip.
        var writtenValue = formula.IsClean() ? cellsCollection.ValueSlice.GetCellValue(point) : Blank.Value;
        var dataType = writtenValue.Type != XLDataType.Blank ? CellXmlWriter.GetFormulaCellType(writtenValue.Type) : null;

        ref readonly var misc = ref cellsCollection.MiscSlice.RefAt(point);

        // Compute "cm" attribute: explicit MiscSlice override, or workbook-wide dynamic-array
        // metadata index for dynamic-array formulas without an explicit override.
        var cmIndex = misc.CellMetaIndex;
        if (cmIndex is null && formula.IsDynamicArray && saveContext.DynamicArrayMetaIndex is not null)
            cmIndex = saveContext.DynamicArrayMetaIndex.Value;

        WriteStartCellDirect(w, point, dataType, cellStyleId,
            Meta(ref ctx, in misc, writtenValue, point, cmIndex));

        WriteFormulaElement(w, formula, point, ctx.SharedFormulas);

        if (writtenValue.Type != XLDataType.Blank)
            WriteCachedFormulaValue(w, cellsCollection.ValueSlice, ctx.Use1904DateSystem, point, writtenValue);

        w.EndElement(Element.C);
    }

    /// <summary>
    /// Write the <c>f</c> element of a formula cell, or nothing for a non-master cell of an array formula.
    /// A cell of a shared formula that a load brought in is written as part of it (ADR 0003).
    /// </summary>
    private static void WriteFormulaElement(Utf8SheetDataWriter w, XLCellFormula formula, Point point, SharedFormulaPlan? sharedFormulas)
    {
        if (formula.Type == FormulaType.DataTable)
        {
            WriteDataTableFormula(w, formula);
        }
        else if (formula.IsDynamicArray)
        {
            // A dynamic-array formula lives only in its anchor cell (spilled cells are
            // formula-less and round-trip as plain cached values). Excel serialises it as an
            // array formula whose ref is the spill footprint, paired with the cm dynamic-array
            // metadata (written above). Before the first spill the footprint is unknown, so use
            // the 1x1 anchor.
            w.StartElement(Element.F);
            w.Attribute("t"u8, "array");
            var spillRange = formula.Range == default ? new Area(point) : formula.Range;
            w.Attribute("ref"u8, ArrayRef(spillRange));
            w.FormulaText(formula.A1);
            w.EndElement(Element.F);
        }
        else if (formula.Type == FormulaType.Array)
        {
            var isMasterCell = formula.Range.FirstPoint == point;
            if (isMasterCell)
            {
                w.StartElement(Element.F);
                w.Attribute("t"u8, "array");
                w.Attribute("ref"u8, ArrayRef(formula.Range));
                w.FormulaText(formula.A1);
                w.EndElement(Element.F);
            }
        }
        else
        {
            var index = string.Empty;
            Area range = default;
            var role = sharedFormulas?.GetRole(formula, point, out index, out range) ?? SharedFormulaRole.None;
            w.StartElement(Element.F);
            if (role != SharedFormulaRole.None)
            {
                w.Attribute("t"u8, "shared");
                if (role == SharedFormulaRole.Master)
                    w.Attribute("ref"u8, range.ToString());

                w.Attribute("si"u8, index);
            }

            // A later cell of a shared formula holds no text: Excel ignores it and reads the master's.
            if (role != SharedFormulaRole.Follower)
                w.FormulaText(formula.A1);

            w.EndElement(Element.F);
        }
    }

    /// <summary>
    /// Calculates a dirty formula so that its cached value can be written.
    /// </summary>
    /// <remarks>
    /// ADR 0001. A circular reference, an unsupported feature or a refused formula leaves the formula
    /// dirty, so the writer leaves out its cached value and Excel recalculates it on open. Anything
    /// else is a defect, and the save throws: swallowing it would write a bug in XLibur to the file
    /// exactly as it writes a formula XLibur cannot evaluate.
    /// <para>
    /// The attempt calculates the precedents the formula reads on demand (spec 04, #841), so it costs
    /// the formulas the cell depends on and no pass over the workbook. A formula that fails with an
    /// expected failure fails once for the whole save, however many formulas read it: the save runs
    /// in a <see cref="XLCalcEngine.RememberFailures"/> scope, so a chain of thousands of formulas
    /// behind one cycle is walked once, not once for each of them.
    /// </para>
    /// <para>
    /// An attempt that has to fall back (a chain deeper than the engine nests, or a data table) runs a
    /// full recalculation of the workbook, and returns <c>false</c> only after it has. That pass
    /// either calculates each formula or leaves it dirty, and nothing edits the workbook during a
    /// save, so once it has run, no later formula of this save needs another one.
    /// </para>
    /// </remarks>
    private static void EvaluateFormulaForSave(XLWorksheet xlWorksheet, XLCellFormula formula, Point point,
        SaveContext context)
    {
        if (context.FormulasRecalculated)
            return;

        try
        {
            var workbook = xlWorksheet.Workbook;
            if (!workbook.CalcEngine.TryEvaluateSingleCell(formula, point, xlWorksheet, EvaluationEntryPoint.Save))
                context.FormulasRecalculated = true;
        }
        catch (Exception ex) when (EvaluationPolicy.For(EvaluationEntryPoint.Save, ex) == EvaluationOutcome.LeaveDirty)
        {
            // The formula is still dirty, so it is written with no cached value.
        }
    }

    /// <summary>
    /// The <c>ph</c>, <c>cm</c> and <c>vm</c> attributes of a cell that holds <paramref name="value"/>. Its
    /// vm index is the one the save's rich value plan gives it, or the one it has when the workbook keeps
    /// its rich data as loaded.
    /// </summary>
    private static CellMetaAttributes Meta(ref CellWriteContext ctx, in XLMiscSliceContent misc, XLCellValue value,
        Point point, uint? cellMetaIndex)
    {
        var valueMetaIndex = ctx.SaveContext.RichValues is { } plan
            ? plan.IndexFor(in misc, value, ctx.CellsCollection, point)
            : misc.ValueMetaIndex;
        return new CellMetaAttributes(misc.HasPhonetic, cellMetaIndex, valueMetaIndex);
    }

    /// <summary>
    /// Write the cached value of a formula cell. Text is emitted inline; formulas can only
    /// store an inline-string text result, never a shared-string reference.
    /// </summary>
    private static void WriteCachedFormulaValue(Utf8SheetDataWriter w, ValueSlice values, bool use1904DateSystem,
        Point point, XLCellValue cellValue)
    {
        switch (cellValue.Type)
        {
            case XLDataType.Blank:
                return;
            case XLDataType.Text:
                CellXmlWriter.WriteStringValue(w, cellValue.GetText());
                break;
            default:
                WriteNonTextValue(w, values, use1904DateSystem, point, cellValue);
                break;
        }
    }

    /// <summary>
    /// Write the <c>v</c> element of the value the cell at <paramref name="point"/> holds, which is
    /// no text. A date is written from the cell's entry, not from <paramref name="cellValue"/>: the
    /// entry holds the serial of a loaded 1904 file to the bit (#1243).
    /// </summary>
    private static void WriteNonTextValue(Utf8SheetDataWriter w, ValueSlice values, bool use1904DateSystem,
        Point point, XLCellValue cellValue)
    {
        if (cellValue.Type == XLDataType.DateTime)
        {
            ref readonly var entry = ref values.GetEntry(point);
            CellXmlWriter.WriteNumberValue(w, entry.DateSerial(use1904DateSystem));
        }
        else
        {
            CellXmlWriter.WriteNonTextValue(w, cellValue, use1904DateSystem);
        }
    }

    /// <summary>
    /// Write a cell that carries only the cached result of a dynamic array spilled into it. It has
    /// no formula of its own, but is typed and serialised like a formula cell so Excel treats it as
    /// part of the spill rather than as content blocking it.
    /// </summary>
    private static void WriteCachedResultCell(Utf8SheetDataWriter w, ref CellWriteContext ctx,
        Point point, uint cellStyleId, XLCellValue cellValue)
    {
        var dataType = CellXmlWriter.GetFormulaCellType(cellValue.Type);
        ref readonly var misc = ref ctx.CellsCollection.MiscSlice.RefAt(point);

        WriteStartCellDirect(w, point, dataType, cellStyleId,
            Meta(ref ctx, in misc, cellValue, point, misc.CellMetaIndex));
        WriteCachedFormulaValue(w, ctx.CellsCollection.ValueSlice, ctx.Use1904DateSystem, point, cellValue);
        w.EndElement(Element.C);
    }

    private static void WriteValueOnlyCell(Utf8SheetDataWriter w, ref CellWriteContext ctx,
        Point point, uint cellStyleId, XLCellValue cellValue, bool shareString)
    {
        var dataType = CellXmlWriter.GetValueCellType(cellValue.Type, shareString);
        ref readonly var misc = ref ctx.CellsCollection.MiscSlice.RefAt(point);

        WriteStartCellDirect(w, point, dataType, cellStyleId,
            Meta(ref ctx, in misc, cellValue, point, misc.CellMetaIndex));
        WriteCellValueDirect(w, ref ctx, cellValue, shareString, point);
        w.EndElement(Element.C);
    }

    private static void WriteBlankStyledCell(Utf8SheetDataWriter w, ref CellWriteContext ctx, Point point,
        uint cellStyleId)
    {
        ref readonly var misc = ref ctx.CellsCollection.MiscSlice.RefAt(point);

        WriteStartCellDirect(w, point, null, cellStyleId,
            Meta(ref ctx, in misc, Blank.Value, point, misc.CellMetaIndex));
        w.EndElement(Element.C);
    }

    private static void WriteTrailingRows(Utf8SheetDataWriter w, XLWorksheet sheet, List<RowToWrite> rows,
        int rowPropIndex, SaveContext context)
    {
        while (rowPropIndex < rows.Count)
        {
            var row = rows[rowPropIndex];
            if (row.HasCustomProps)
            {
                WriteStartRow(w, sheet, row, row.Number, 0, context);
                w.EndElement(Element.Row);
            }

            rowPropIndex++;
        }
    }

    /// <remarks>
    /// A row the sheet has not made is hidden when the sheet hides rows by default and the row has
    /// no value, as <see cref="XLRow.IsHidden"/> would report it.
    /// </remarks>
    private static void WriteStartRow(Utf8SheetDataWriter w, XLWorksheet sheet, RowToWrite? row, int rowNumber,
        int maxColumn, SaveContext context)
    {
        w.StartRow(rowNumber, maxColumn);

        if (row?.Row is { } xlRow)
            WriteRowAttributes(w, xlRow, context);
        else if (sheet.IsRowHiddenByDefault(rowNumber))
            w.Attribute("hidden"u8, TrueValue);

        if (row is not { } props)
            return;

        if (props.ThickTop)
            w.Attribute("thickTop"u8, TrueValue);

        if (props.ThickBottom)
            w.Attribute("thickBot"u8, TrueValue);

        if (props.Row?.DyDescent is { } dyDescent)
            w.X14AcAttribute("dyDescent"u8, dyDescent, XmlWriterExtensions.MeasureNumberFormat);
    }

    /// <summary>
    /// The attributes of a row from the model, but for the thick border flags and <c>dyDescent</c>,
    /// which <see cref="WriteStartRow"/> writes after them.
    /// </summary>
    private static void WriteRowAttributes(Utf8SheetDataWriter w, XLRow xlRow, SaveContext context)
    {
        if (xlRow.HeightChanged)
        {
            w.Attribute("ht"u8, xlRow.Height.SaveRound(), XmlWriterExtensions.MeasureNumberFormat);

            if (!xlRow.HeightIsAuto)
                w.Attribute("customHeight"u8, TrueValue);
        }

        if (xlRow.IsHidden)
            w.Attribute("hidden"u8, TrueValue);

        if (WritesRowStyle(xlRow))
        {
            var styleIndex = context.SharedStyles[xlRow.StyleValue].StyleId;
            w.Attribute("s"u8, styleIndex);
            w.Attribute("customFormat"u8, TrueValue);
        }

        if (xlRow.Collapsed)
            w.Attribute("collapsed"u8, TrueValue);

        if (xlRow.OutlineLevel > 0)
            w.Attribute("outlineLevel"u8, xlRow.OutlineLevel);

        if (xlRow.ShowPhonetic)
            w.Attribute("ph"u8, TrueValue);
    }

    /// <summary>
    /// An array formula's <c>ref</c> as two cell references. <c>ST_Ref</c> has no whole-column or
    /// whole-row form, so a spill down a whole column written as <c>H:H</c> could not be loaded (#1102).
    /// </summary>
    private static string ArrayRef(Area range)
        => string.Concat(range.FirstPoint.ToString(), ":", range.LastPoint.ToString());

    private static void WriteDataTableFormula(Utf8SheetDataWriter w, XLCellFormula xlFormula)
    {
        w.StartElement(Element.F);
        w.Attribute("t"u8, "dataTable");
        w.Attribute("ref"u8, xlFormula.Range.ToString());

        var is2D = xlFormula.Is2DDataTable;
        if (is2D)
            w.Attribute("dt2D"u8, TrueValue);

        if (xlFormula.IsRowDataTable)
            w.Attribute("dtr"u8, TrueValue);

        w.Attribute("r1"u8, xlFormula.Input1.ToString());
        if (xlFormula.Input1Deleted)
            w.Attribute("del1"u8, TrueValue);

        if (is2D)
            w.Attribute("r2"u8, xlFormula.Input2.ToString());

        if (xlFormula.Input2Deleted)
            w.Attribute("del2"u8, TrueValue);

        // Excel doesn't recalculate table formula on a load or on the click of a button or any kind of forced recalculation.
        // It is necessary to mark some precedent formula dirty (e.g., edit cell formula and enter in Excel).
        // By setting the CalculateCell, we ensure that Excel will calculate values of data table formula on load and
        // the user will see correct values.
        w.Attribute("ca"u8, TrueValue);

        w.EndElement(Element.F);
    }

    private static void WriteStartCellDirect(Utf8SheetDataWriter w, Point point, string? dataType,
        uint styleId, in CellMetaAttributes meta)
    {
        CellXmlWriter.WriteCellStart(w, point, dataType, styleId);
        CellXmlWriter.WriteCellMetaAttributes(w, in meta);
    }

    private static void WriteCellValueDirect(Utf8SheetDataWriter w, ref CellWriteContext ctx, XLCellValue cellValue,
        bool shareString, Point point)
    {
        switch (cellValue.Type)
        {
            case XLDataType.Blank:
                return;
            case XLDataType.Text:
                WriteCellValueDirectText(w, cellValue, shareString, point, ctx.CellsCollection, ctx.SaveContext);
                break;
            default:
                WriteNonTextValue(w, ctx.CellsCollection.ValueSlice, ctx.Use1904DateSystem, point, cellValue);
                break;
        }
    }

    private static void WriteCellValueDirectText(Utf8SheetDataWriter w, XLCellValue cellValue, bool shareString,
        Point point, XLCellsCollection cellsCollection, SaveContext context)
    {
        if (shareString)
        {
            var memorySstId = cellsCollection.ValueSlice.GetShareStringId(point);
            var sharedStringId = context.GetSharedStringId(memorySstId, point);
            CellXmlWriter.WriteSharedStringValue(w, sharedStringId);
            return;
        }

        var richText = cellsCollection.ValueSlice.GetRichText(point);
        if (richText is null)
        {
            CellXmlWriter.WriteInlineString(w, cellValue.GetText());
            return;
        }

        w.StartElement(Element.Is);
        w.RichText(richText, context);
        w.EndElement(Element.Is);
    }

    /// <summary>
    /// A row the save may write attributes for: a row of the model, a row with a thick border flag, or
    /// both.
    /// </summary>
    private readonly record struct RowToWrite(int Number, XLRow? Row, bool ThickTop, bool ThickBottom)
    {
        /// <summary>
        /// Is the row written even when it has no cells? A sheet that hides rows by default shows
        /// a row only when it is written. A hidden row it holds is written too, so a file's own
        /// hidden rows stay as the file had them.
        /// </summary>
        public bool HasCustomProps => ThickTop || ThickBottom || Row is { } row
            && (row.HeightChanged || row.IsHidden || row.Worksheet.RowsHiddenByDefault || WritesRowStyle(row)
                || row.Collapsed || row.OutlineLevel > 0);
    }

    /// <summary>
    /// The style ids of the last few styles the sheet's cells had. The rows of a table repeat the
    /// same few styles, so a cell finds its id here by reference, without hashing the style.
    /// </summary>
    internal struct RecentStyleIds(SaveContext context)
    {
        private const int Count = 8;

        private readonly XLStyleValue?[] _styles = new XLStyleValue?[Count];
        private readonly uint[] _ids = new uint[Count];
        private int _next;

        internal uint IdOf(XLStyleValue style)
        {
            var styles = _styles;
            for (var i = 0; i < styles.Length; i++)
            {
                if (ReferenceEquals(styles[i], style))
                    return _ids[i];
            }

            var id = context.SharedStyles[style].StyleId;
            styles[_next] = style;
            _ids[_next] = id;
            _next = (_next + 1) % Count;
            return id;
        }
    }

    private struct RowWriterState
    {
        public bool IsRowOpened;
        public int OpenedRowNumber;
        public int RowPropIndex;
    }

    private ref struct CellWriteContext
    {
        public XLCellsCollection CellsCollection;
        public SaveContext SaveContext;
        public SaveOptions SaveOptions;
        public List<XLCellFormula>? CachedResultFormulas;
        public SharedFormulaPlan? SharedFormulas;
        public PlainCellRule PlainCells;
        public bool Use1904DateSystem;
    }

    internal static int GetMaxColumn(XLWorksheet xlWorksheet)
    {
        var maxColumn = 0;

        if (!xlWorksheet.Internals.CellsCollection.IsEmpty)
        {
            maxColumn = xlWorksheet.Internals.CellsCollection.MaxColumnUsed;
        }

        if (xlWorksheet.Internals.ColumnsCollection.Count <= 0) return maxColumn;
        var maxColCollection = xlWorksheet.Internals.ColumnsCollection.Keys.Max();
        if (maxColCollection > maxColumn)
            maxColumn = maxColCollection;

        return maxColumn;
    }
}
