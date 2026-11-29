using System;
using System.Collections.Generic;

namespace XLibur.Excel.IO;

/// <summary>
/// What a row or a cell that states nothing of its own takes from its sheet and its column: the
/// sheet's style and row height and the styles of its columns, as they were when taken.
/// </summary>
/// <remarks>
/// A file writes a cell's style in full, and the model keeps a record of it only where it differs
/// from what the cell inherits. Reading the cells against this copy and not against the sheet makes
/// the result depend on the file alone, whatever the caller has done to the sheet since.
/// </remarks>
internal sealed class InheritedStyles
{
    /// <summary>Indexed by column number. Null where the column has the sheet's style.</summary>
    private readonly XLStyleValue?[] _columnStyles;

    private InheritedStyles(XLStyleValue sheetStyle, double rowHeight, XLStyleValue?[] columnStyles)
    {
        SheetStyle = sheetStyle;
        RowHeight = rowHeight;
        _columnStyles = columnStyles;
    }

    internal XLStyleValue SheetStyle { get; }

    /// <summary>The height of a row that states none.</summary>
    internal double RowHeight { get; }

    /// <summary>
    /// False for most data sheets. Every cell of a row then inherits the same style, and the read
    /// asks for no column.
    /// </summary>
    internal bool HasColumnStyles => _columnStyles.Length > 0;

    internal XLStyleValue OfColumn(int column) =>
        (uint)column < (uint)_columnStyles.Length && _columnStyles[column] is { } style ? style : SheetStyle;

    /// <summary>The number of each column whose style is not the sheet's, in order.</summary>
    internal IEnumerable<int> StyledColumns
    {
        get
        {
            for (var column = 1; column < _columnStyles.Length; column++)
            {
                if (_columnStyles[column] is not null)
                    yield return column;
            }
        }
    }

    /// <summary>Takes the copy. The sheet's <c>&lt;cols&gt;</c> must be loaded already.</summary>
    internal static InheritedStyles Capture(XLWorksheet ws)
    {
        var sheetStyle = ws.StyleValue;
        var lastStyledColumn = 0;
        foreach (var (number, column) in ws.Internals.ColumnsCollection)
        {
            if (!ReferenceEquals(column.StyleValue, sheetStyle))
                lastStyledColumn = Math.Max(lastStyledColumn, number);
        }

        if (lastStyledColumn == 0)
            return new InheritedStyles(sheetStyle, ws.RowHeight, []);

        var columnStyles = new XLStyleValue?[lastStyledColumn + 1];
        foreach (var (number, column) in ws.Internals.ColumnsCollection)
        {
            if (!ReferenceEquals(column.StyleValue, sheetStyle))
                columnStyles[number] = column.StyleValue;
        }

        return new InheritedStyles(sheetStyle, ws.RowHeight, columnStyles);
    }
}
