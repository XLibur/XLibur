using XLibur.Parser;

namespace XLibur.Excel.CalcEngine.Visitors;

/// <summary>
/// How far down and to the right a formula's <em>shiftable</em> references reach.
/// <para>
/// A row or column shift can only rewrite a reference whose extent reaches into the shifted region,
/// so a formula whose furthest reference stops short of the shift start cannot be edited by it. That
/// makes this extent a sound pre-filter for the shift pass, which otherwise parses every formula in
/// the workbook on every structural edit just to discover it had nothing to do.
/// </para>
/// </summary>
/// <remarks>
/// <c>XLCellFormulaShifter</c> measures it in the same walk that collects its edits, so a shift never
/// parses a formula a second time to learn its extent (#1487). Only the reference kinds the shifter
/// rewrites are measured: plain <c>A1</c> and single-sheet <c>Sheet1!A1</c>. 3D, bang, external,
/// defined-name and structured references are never rewritten, so they widen nothing.
/// <para>
/// The extent deliberately ignores which sheet a reference names. A formula on one sheet can refer to
/// the sheet being shifted, and resolving that here would mean caching a per-sheet answer that a sheet
/// rename invalidates. Taking the maximum across all sheets over-approximates, which only ever costs a
/// parse that turns out to be unnecessary. It can never skip a formula that needed shifting.
/// </para>
/// <para>
/// A formula with no shiftable reference, and a formula the shifter did not walk, measure
/// <c>(0, 0)</c>. A formula the parser rejects measures <see cref="Unbounded"/>, so it always reaches
/// the shifter and its legacy fallback.
/// </para>
/// </remarks>
/// <param name="MaxRow">The largest row any shiftable reference reaches.</param>
/// <param name="MaxColumn">The largest column any shiftable reference reaches.</param>
internal readonly record struct FormulaExtent(int MaxRow, int MaxColumn)
{
    internal static FormulaExtent Unbounded => new(XLHelper.MaxRowNumber, XLHelper.MaxColumnNumber);

    /// <summary>
    /// This extent, widened to cover <paramref name="reference"/>.
    /// </summary>
    internal FormulaExtent Widen(ReferenceArea reference)
    {
        var first = reference.First;
        var second = reference.Second;

        // An axis the reference does not name spans the whole sheet: the rows of B:D are every
        // row, which is exactly why a whole-row shift reaches it.
        var maxRow = first.RowType == ReferenceAxisType.None
            ? XLHelper.MaxRowNumber
            : Max(MaxRow, first.RowValue, second.RowValue);

        var maxColumn = first.ColumnType == ReferenceAxisType.None
            ? XLHelper.MaxColumnNumber
            : Max(MaxColumn, first.ColumnValue, second.ColumnValue);

        return new FormulaExtent(maxRow, maxColumn);
    }

    private static int Max(int current, int a, int b)
    {
        if (a > current)
            current = a;

        return b > current ? b : current;
    }
}
