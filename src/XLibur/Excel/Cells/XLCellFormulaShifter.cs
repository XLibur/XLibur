using System;
using System.Collections.Generic;
using System.Text;
using XLibur.Parser;
using XLibur.Excel.CalcEngine;
using XLibur.Excel.CalcEngine.Visitors;
using XLibur.Extensions;

namespace XLibur.Excel;

/// <summary>
/// Repoints the references inside a formula when rows or columns are inserted or deleted.
/// <para>
/// References are located with <see cref="XLibur.Parser"/> rather than a regex. The parser knows
/// which spans of the formula are references and which are string literals, function names or
/// structured references, and it hands back each reference already decomposed into row/column values
/// and relative/absolute markers. That removes two whole classes of work the regex path needed: the
/// quote-parity scan that decided whether a match sat inside a string literal, and — far more
/// expensive — re-parsing every matched address by materialising a live <c>XLRange</c> through the
/// worksheet's range repository, once per reference, per formula, per shift.
/// </para>
/// <para>
/// Formulas the parser rejects (external workbook references such as <c>'[file.xlsx]Sheet'!A1</c>)
/// fall back to the regex implementation in <c>XLCellFormulaShifter.Legacy.cs</c>, so no formula that
/// shifted before stops shifting now.
/// </para>
/// </summary>
// S4136 wants every overload group adjacent. Members here are ordered by the kind of shift they perform,
// which is the order a reader follows; regrouping by name would break it.
#pragma warning disable S4136
internal static partial class XLCellFormulaShifter
{
    internal static string ShiftFormulaRows(string formulaA1, XLWorksheet worksheetInAction, XLRange shiftedRange,
        int rowsShifted)
        => Shift(formulaA1, worksheetInAction, shiftedRange, rowsShifted, ShiftAxis.Row, out _);

    /// <summary>
    /// Also reports the extent of the formula, measured by the same walk, or <c>(0, 0)</c> when the
    /// shift had no need to walk the formula. A caller that filters on the extent parses once (#1487).
    /// </summary>
    internal static string ShiftFormulaRows(string formulaA1, XLWorksheet worksheetInAction, XLRange shiftedRange,
        int rowsShifted, out FormulaExtent extent)
        => Shift(formulaA1, worksheetInAction, shiftedRange, rowsShifted, ShiftAxis.Row, out extent);

    internal static string ShiftFormulaColumns(string formulaA1, XLWorksheet worksheetInAction, XLRange shiftedRange,
        int columnsShifted)
        => Shift(formulaA1, worksheetInAction, shiftedRange, columnsShifted, ShiftAxis.Column, out _);

    /// <summary>
    /// Also reports the extent, as <see cref="ShiftFormulaRows(string,XLWorksheet,XLRange,int,out FormulaExtent)"/> does.
    /// </summary>
    internal static string ShiftFormulaColumns(string formulaA1, XLWorksheet worksheetInAction, XLRange shiftedRange,
        int columnsShifted, out FormulaExtent extent)
        => Shift(formulaA1, worksheetInAction, shiftedRange, columnsShifted, ShiftAxis.Column, out extent);

    /// <summary>
    /// Re-points a formula for the deletion of a whole set of rows at once, rather than one contiguous
    /// block at a time.
    /// </summary>
    /// <remarks>
    /// The block overload cannot express a scattered deletion, so callers had to run it once per row —
    /// which is a parse of every formula in the workbook per row. Here the whole set is one mapping and
    /// one parse.
    /// <para>
    /// Only whole-row deletions come through here, so the cross-axis containment test the block path
    /// applies is vacuous: a whole-row deletion spans every column and therefore spans every reference.
    /// </para>
    /// </remarks>
    internal static string ShiftFormulaRows(string formulaA1, XLWorksheet worksheetInAction, string shiftedSheetName,
        XLRowDeletionMap map)
        => ShiftFormulaRows(formulaA1, worksheetInAction, shiftedSheetName, map, out _);

    /// <summary>
    /// Also reports the extent, as <see cref="ShiftFormulaRows(string,XLWorksheet,XLRange,int,out FormulaExtent)"/> does.
    /// </summary>
    internal static string ShiftFormulaRows(string formulaA1, XLWorksheet worksheetInAction, string shiftedSheetName,
        XLRowDeletionMap map, out FormulaExtent extent)
    {
        extent = default;
        if (string.IsNullOrWhiteSpace(formulaA1))
            return string.Empty;

        var plan = new ShiftPlan(shiftedSheetName, worksheetInAction.Name, formulaA1, map);

        // Only a refusal reaches the fallback: it exists for formulas the parser cannot read, and
        // nothing else. A bug in ShiftPlan used to be caught here and answered with a plausible-looking
        // result from the other implementation instead of surfacing.
        if (!FormulaText.TryWalk(formulaA1, plan, ShiftCollector.Instance, FormulaNotation.A1, out _, out _))
        {
            extent = FormulaExtent.Unbounded;

            // Not ShiftUnparseable: there is no batch regex shifter, so the map is decomposed into runs
            // and the single-block fallback is applied once per run. That is a different operation, and
            // folding the two together would lose the decomposition.
            //
            // Applying the runs one at a time is what the caller would have done anyway. Correctness
            // first; this is the rare formula, not the common one.
            var shiftedByRuns = formulaA1;
            foreach (var (firstRow, lastRow) in map.GetRunsBottomUp())
            {
                var runRange = (XLRange)worksheetInAction.Workbook.Worksheet(shiftedSheetName)
                    .Range(firstRow, 1, lastRow, XLHelper.MaxColumnNumber);
                shiftedByRuns = ShiftFormulaRowsLegacy(
                    shiftedByRuns, worksheetInAction, runRange, -(lastRow - firstRow + 1));
            }

            return shiftedByRuns;
        }

        extent = plan.Reach;
        if (!plan.HasEdits)
            return formulaA1;

        // Every span the parser reported indexes the formula as written: FormulaText hid each colon in a
        // column name behind a character of the same width. So the edits apply to the formula directly.
        return plan.Apply(formulaA1);
    }

    private static string Shift(string formulaA1, XLWorksheet worksheetInAction, XLRange shiftedRange, int shift,
        ShiftAxis axis, out FormulaExtent extent)
    {
        extent = default;
        if (string.IsNullOrWhiteSpace(formulaA1))
            return string.Empty;

        if (shift == 0 || !shiftedRange.RangeAddress.IsValid)
            return formulaA1;

        // Every worksheet's formulas are visited, not just the shifted sheet's, so that a formula on
        // one sheet referring to the shifted sheet is repointed too. Which references those are depends
        // on both names: a qualified reference names its sheet outright, while an unqualified one means
        // the sheet its formula lives on — and that only matches when the formula is *on* the sheet
        // being shifted.
        var plan = new ShiftPlan(
            shiftedSheetName: shiftedRange.Worksheet.Name,
            formulaSheetName: worksheetInAction.Name,
            formulaA1,
            shiftedRange,
            shift,
            axis);

        // Only a refusal reaches the fallback: it exists for formulas the parser cannot read, and
        // nothing else. A bug in ShiftPlan used to be caught here and answered with a plausible-looking
        // result from the other implementation instead of surfacing.
        if (!FormulaText.TryWalk(formulaA1, plan, ShiftCollector.Instance, FormulaNotation.A1, out _, out _))
        {
            extent = FormulaExtent.Unbounded;
            return ShiftUnparseable(formulaA1, worksheetInAction, shiftedRange, shift, axis);
        }

        extent = plan.Reach;

        // The common case by a wide margin: the shift cannot reach anything this formula refers to.
        // Returning the original instance means an unaffected formula costs a parse and nothing else.
        if (!plan.HasEdits)
            return formulaA1;

        // Every span the parser reported indexes the formula as written: FormulaText hid each colon in a
        // column name behind a character of the same width. So the edits apply to the formula directly.
        return plan.Apply(formulaA1);
    }

    /// <summary>
    /// Shifts a formula the parser cannot read, using the regex implementation in
    /// <c>XLCellFormulaShifter.Legacy.cs</c>.
    /// </summary>
    /// <remarks>
    /// This is the other side of the shifter's one seam. It is reached only for formulas
    /// <see cref="XLibur.Parser"/> rejects — external workbook references such as
    /// <c>'[file.xlsx]Sheet'!A1</c>. The two implementations disagree on 9 of the 2,072 rows in
    /// <c>FormulaShifterCorpus.tsv</c>, all of them the tail-deletion clamp; the corpus pins both
    /// columns so neither can drift.
    /// <para>
    /// Internal rather than private so a test can exercise this adapter directly, instead of having to
    /// provoke a parse failure to reach it.
    /// </para>
    /// </remarks>
    internal static string ShiftUnparseable(string formulaA1, XLWorksheet worksheetInAction,
        XLRange shiftedRange, int shift, ShiftAxis axis)
        => axis == ShiftAxis.Row
            ? ShiftFormulaRowsLegacy(formulaA1, worksheetInAction, shiftedRange, shift)
            : ShiftFormulaColumnsLegacy(formulaA1, worksheetInAction, shiftedRange, shift);

    internal enum ShiftAxis
    {
        Row,
        Column,
    }

    /// <summary>
    /// Collects the reference spans a shift has to rewrite. Only plain and single-sheet references are
    /// considered, matching what the regex path matched: a 3D reference (<c>Sheet1:Sheet3!A1</c>), a
    /// workbook-scoped <c>!A1</c> and any external-workbook reference are all left alone.
    /// </summary>
    private sealed class ShiftCollector : CollectVisitor<ShiftPlan>
    {
        internal static readonly ShiftCollector Instance = new();

        public override object? Reference(ShiftPlan plan, SymbolRange range, ReferenceArea reference)
        {
            plan.Visit(range, reference, sheet: null);
            return null;
        }

        public override object? SheetReference(ShiftPlan plan, SymbolRange range, string sheet, ReferenceArea reference)
        {
            plan.Visit(range, reference, sheet);
            return null;
        }
    }

    /// <summary>
    /// The shift being applied, plus the replacement spans collected for it.
    /// </summary>
    private sealed class ShiftPlan
    {
        private const string RefErrorText = "#REF!";

        private readonly string _shiftedSheetName;
        private readonly string _formulaSheetName;
        private readonly string _formula;
        private readonly int _shift;
        private readonly ShiftAxis _axis;

        private readonly int _shiftFirstRow;
        private readonly int _shiftLastRow;
        private readonly int _shiftFirstColumn;
        private readonly int _shiftLastColumn;

        /// <summary>
        /// Set for a scattered whole-row deletion, in which case it — not
        /// <see cref="_shift"/> — decides where each reference edge lands.
        /// </summary>
        private readonly XLRowDeletionMap? _rowMap;

        private List<Edit>? _edits;

        internal ShiftPlan(
            string shiftedSheetName,
            string formulaSheetName,
            string formula,
            XLRange shiftedRange,
            int shift,
            ShiftAxis axis)
        {
            _shiftedSheetName = shiftedSheetName;
            _formulaSheetName = formulaSheetName;
            _formula = formula;
            _shift = shift;
            _axis = axis;
            _shiftFirstRow = shiftedRange.RangeAddress.FirstAddress.RowNumber;
            _shiftLastRow = shiftedRange.RangeAddress.LastAddress.RowNumber;
            _shiftFirstColumn = shiftedRange.RangeAddress.FirstAddress.ColumnNumber;
            _shiftLastColumn = shiftedRange.RangeAddress.LastAddress.ColumnNumber;
        }

        /// <summary>
        /// A whole-row deletion of an arbitrary set of rows. The shifted region spans every column, so
        /// the cross-axis bounds are the whole sheet.
        /// </summary>
        internal ShiftPlan(string shiftedSheetName, string formulaSheetName, string formula, XLRowDeletionMap map)
        {
            _shiftedSheetName = shiftedSheetName;
            _formulaSheetName = formulaSheetName;
            _formula = formula;
            _axis = ShiftAxis.Row;
            _rowMap = map;
            _shiftFirstRow = map.FirstDeletedRow;
            _shiftLastRow = XLHelper.MaxRowNumber;
            _shiftFirstColumn = 1;
            _shiftLastColumn = XLHelper.MaxColumnNumber;
        }

        internal bool HasEdits => _edits is { Count: > 0 };

        /// <summary>
        /// The extent of every reference visited, on any sheet.
        /// </summary>
        internal FormulaExtent Reach { get; private set; }

        internal void Visit(SymbolRange range, ReferenceArea reference, string? sheet)
        {
            Reach = Reach.Widen(reference);

            // An unqualified reference resolves against the sheet its formula sits on.
            var referencedSheet = sheet ?? _formulaSheetName;
            if (!XLHelper.SheetComparer.Equals(referencedSheet, _shiftedSheetName))
                return;

            if (!TryShiftReference(reference, out var shifted, out var destroyed))
                return;

            _edits ??= [];
            _edits.Add(new Edit(range.Start, range.Length, Render(range, shifted, sheet, destroyed)));
        }

        /// <summary>
        /// Applies the collected replacements to <paramref name="formula"/>. The parser reports spans in
        /// source order and reference spans never nest, so a single forward pass suffices.
        /// </summary>
        internal string Apply(string formula)
        {
            var edits = _edits!;
            if (edits.Count == 1)
            {
                var only = edits[0];
                return string.Concat(formula.AsSpan(0, only.Start), only.Replacement,
                    formula.AsSpan(only.Start + only.Length));
            }

            var builder = new StringBuilder(formula.Length + 8);
            var copiedTo = 0;

            foreach (var edit in edits)
            {
                builder.Append(formula, copiedTo, edit.Start - copiedTo);
                builder.Append(edit.Replacement);
                copiedTo = edit.Start + edit.Length;
            }

            builder.Append(formula, copiedTo, formula.Length - copiedTo);
            return builder.ToString();
        }

        /// <summary>
        /// Computes the reference's new extent on the shift axis.
        /// </summary>
        /// <returns><c>false</c> when the shift leaves the reference untouched, in which case the
        /// original text is kept verbatim rather than re-rendered.</returns>
        private bool TryShiftReference(ReferenceArea reference, out ReferenceArea shifted, out bool destroyed)
        {
            shifted = reference;
            destroyed = false;

            var first = reference.First;
            var second = reference.Second;

            // A reference confined to the other axis (3:5 for a column shift, B:D for a row shift) has
            // no extent to move. Excel leaves those alone and so did the regex path.
            if (IsConfinedToOtherAxis(first, second))
                return false;

            var (refFirst, refLast) = Extent(first, second, _axis);
            var (crossFirst, crossLast) = Extent(first, second, Other(_axis));
            var (shiftCrossFirst, shiftCrossLast) = _axis == ShiftAxis.Row
                ? (_shiftFirstColumn, _shiftLastColumn)
                : (_shiftFirstRow, _shiftLastRow);

            // The shifted range must span the reference on the *other* axis, otherwise the insert or
            // delete cuts across it rather than moving it, and Excel leaves the reference where it is.
            if (crossFirst < shiftCrossFirst || crossLast > shiftCrossLast)
                return false;

            var shiftStart = _axis == ShiftAxis.Row ? _shiftFirstRow : _shiftFirstColumn;
            if (refLast < shiftStart)
                return false;

            if (!TryMoveExtent(refFirst, refLast, shiftStart, out var newFirst, out var newLast))
            {
                destroyed = true;
                return true;
            }

            var max = _axis == ShiftAxis.Row ? XLHelper.MaxRowNumber : XLHelper.MaxColumnNumber;
            newFirst = Math.Clamp(newFirst, 1, max);
            newLast = Math.Clamp(newLast, 1, max);

            if (newFirst == refFirst && newLast == refLast)
                return false;

            shifted = new ReferenceArea(
                WithExtent(first, newFirst, _axis),
                WithExtent(second, newLast, _axis));
            return true;
        }

        /// <summary>
        /// Moves the reference's extent on the shift axis, before clamping to the sheet.
        /// </summary>
        /// <returns><c>false</c> when a deletion swallows the reference whole.</returns>
        private bool TryMoveExtent(int refFirst, int refLast, int shiftStart, out int newFirst, out int newLast)
        {
            if (_rowMap is not null)
            {
                // The top slides up by the rows deleted above it; the bottom also loses the rows
                // deleted inside the reference. An inverted result means the deletion swallowed it.
                newFirst = _rowMap.MapFirst(refFirst);
                newLast = _rowMap.MapLast(refLast);
                return newLast >= newFirst;
            }

            if (_shift > 0)
            {
                newFirst = refFirst >= shiftStart ? refFirst + _shift : refFirst;
                newLast = refLast + _shift;
                return true;
            }

            var deleted = -_shift;
            var shiftEnd = shiftStart + deleted - 1;

            // Rows above the deletion keep their number, rows below move up by the deleted count,
            // and rows inside it are gone. A boundary that lands inside the deleted block collapses
            // onto the edge of the block rather than being moved by the full count — clamping the
            // bottom is what stops a deletion that swallows a reference's tail from producing an
            // inverted range such as A2:A8 -> A2:A3 (row 4 survives, so the answer is A2:A4).
            newFirst = refFirst < shiftStart ? refFirst : Math.Max(shiftStart, refFirst - deleted);
            newLast = refLast <= shiftEnd ? Math.Min(refLast, shiftStart - 1) : refLast - deleted;
            return newLast >= newFirst;
        }

        /// <summary>
        /// A reference that names only the axis we are not shifting: <c>3:5</c> during a column shift,
        /// <c>B:D</c> during a row shift. Its extent on the shift axis is the whole sheet, so it neither
        /// moves nor collapses.
        /// </summary>
        private bool IsConfinedToOtherAxis(RowCol first, RowCol second)
        {
            return _axis == ShiftAxis.Row
                ? first.RowType == ReferenceAxisType.None && second.RowType == ReferenceAxisType.None
                : first.ColumnType == ReferenceAxisType.None && second.ColumnType == ReferenceAxisType.None;
        }

        /// <summary>
        /// The reference's span on <paramref name="on"/>. An axis the reference does not name (the rows
        /// of <c>B:D</c>) spans the whole sheet, which is what makes a whole-row insert reach it.
        /// </summary>
        private static (int First, int Last) Extent(RowCol first, RowCol second, ShiftAxis on)
        {
            if (on == ShiftAxis.Row)
            {
                return first.RowType == ReferenceAxisType.None
                    ? (1, XLHelper.MaxRowNumber)
                    : (first.RowValue, second.RowValue);
            }

            return first.ColumnType == ReferenceAxisType.None
                ? (1, XLHelper.MaxColumnNumber)
                : (first.ColumnValue, second.ColumnValue);
        }

        private static RowCol WithExtent(RowCol source, int value, ShiftAxis on)
        {
            return on == ShiftAxis.Row
                ? new RowCol(source.RowType, value, source.ColumnType, source.ColumnValue, source.Style)
                : new RowCol(source.RowType, source.RowValue, source.ColumnType, value, source.Style);
        }

        private static ShiftAxis Other(ShiftAxis value) => value == ShiftAxis.Row ? ShiftAxis.Column : ShiftAxis.Row;

        /// <summary>
        /// Re-renders a reference, restoring the sheet prefix the span covered and keeping the source's
        /// own shape.
        /// </summary>
        /// <remarks>
        /// The endpoints are joined by hand rather than through <see cref="ReferenceArea.GetDisplayStringA1"/>,
        /// which collapses a degenerate area to a single address: a range that a deletion narrows to one
        /// cell would come back as <c>A5</c> where the author wrote <c>A5:A10</c>, silently rewriting a
        /// range reference into a cell reference.
        /// </remarks>
        private string Render(SymbolRange range, ReferenceArea shifted, string? sheet, bool destroyed)
        {
            var reference = SourceIsRange(range)
                ? string.Concat(shifted.First.GetDisplayStringA1(), ":", shifted.Second.GetDisplayStringA1())
                : shifted.First.GetDisplayStringA1();
            var body = destroyed ? RefErrorText : reference;

            if (sheet is null)
                return body;

            var builder = new StringBuilder(sheet.Length + body.Length + 3);
            builder.Append(sheet.EscapeSheetName());
            builder.Append('!');
            builder.Append(body);
            return builder.ToString();
        }

        /// <summary>
        /// Whether the source text wrote two addresses rather than one. Equal endpoints do not settle it
        /// — <c>A5:A5</c> is a legal one-cell range and round-trips as written — so only the presence of
        /// a range operator does. The scan starts past the sheet separator, since a quoted sheet name is
        /// allowed to contain a colon (<c>'a:b'!A5</c>).
        /// </summary>
        private bool SourceIsRange(SymbolRange range)
        {
            var text = _formula.AsSpan(range.Start, range.Length);
            var separator = text.LastIndexOf('!');
            if (separator >= 0)
                text = text[(separator + 1)..];

            return text.Contains(':');
        }

        private readonly record struct Edit(int Start, int Length, string Replacement);
    }
}
