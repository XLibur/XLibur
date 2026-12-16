using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using XLibur.Excel.Coordinates;
using XLibur.Extensions;
using static XLibur.Excel.CalcEngine.Functions.SignatureAdapter;

namespace XLibur.Excel.CalcEngine.Functions;

/// <summary>
/// <c>CELL(info_type, [reference])</c>, as Excel 16 answers it (#1372).
/// </summary>
internal static class CellInfo
{
    /// <summary>
    /// The workbook name Excel gives a cell on another sheet of a workbook that has no file. Excel
    /// numbers its new workbooks Book1, Book2 and so on, and XLibur has only one.
    /// </summary>
    private const string UnsavedBookName = "Book1";

    /// <summary>
    /// What each info type reads. Excel matches the name in any case, and names it in the language
    /// of its user interface; these are the names of English (United States).
    /// </summary>
    private static readonly Dictionary<string, Func<CalcContext, Target, AnyValue>> InfoTypes = new(StringComparer.OrdinalIgnoreCase)
    {
        ["address"] = static (ctx, t) => Address(ctx, t.Reference),
        ["col"] = static (_, t) => t.Point.Column,
        ["color"] = static (_, t) => CellFormatCode.Of(t.Style.NumberFormat).Contains('-') ? 1 : 0,
        ["contents"] = Contents,
        ["filename"] = static (ctx, t) => FileName(ctx.Workbook, t.Sheet),
        ["format"] = static (_, t) => CellFormatCode.Of(t.Style.NumberFormat),
        ["parentheses"] = static (_, t) => CellFormatCode.Of(t.Style.NumberFormat).EndsWith("()", StringComparison.Ordinal) ? 1 : 0,
        ["prefix"] = Prefix,
        ["protect"] = static (_, t) => t.Style.Protection.Locked ? 1 : 0,
        ["row"] = static (_, t) => t.Point.Row,
        ["type"] = Type,
        ["width"] = static (_, t) => Width(t),
    };

    /// <summary>
    /// An error in the info type comes first, then an error in the reference, then an unknown info
    /// type, as Excel orders them: <c>CELL("xyz",INDIRECT("zz"))</c> is <c>#REF!</c>.
    /// </summary>
    internal static AnyValue Cell(CalcContext ctx, Span<AnyValue> p)
    {
        if (!ToText(p[0], ctx).TryPickT0(out var infoType, out var error))
            return error;

        Reference? reference = null;
        if (p.Length > 1 && !p[1].TryPickReference(out reference, out error))
            return error;

        if (!InfoTypes.TryGetValue(infoType, out var read))
            return XLError.IncompatibleValue;

        return read(ctx, Target.Of(ctx, reference ?? ActiveCell(ctx.Workbook)));
    }

    /// <summary>
    /// The top-left cell of the first area of the reference, which every info type but
    /// <c>address</c> reads.
    /// </summary>
    private readonly record struct Target(Reference Reference, XLWorksheet Sheet, Point Point)
    {
        public XLStyleValue Style => Sheet.GetStyleValue(Point);

        public static Target Of(CalcContext ctx, Reference reference)
        {
            var area = reference[0];
            return new Target(reference, area.Sheet ?? ctx.Worksheet, new Point(area.FirstAddress.RowNumber, area.FirstAddress.ColumnNumber));
        }
    }

    /// <summary>
    /// With no reference Excel reads the active cell of the active sheet when it calculates, not
    /// the cell changed last.
    /// </summary>
    private static Reference ActiveCell(XLWorkbook workbook)
    {
        IEnumerable<XLWorksheet> sheets = workbook.WorksheetsInternal;
        var sheet = sheets.FirstOrDefault(x => x.TabActive)
                    ?? sheets.First(x => x.Visibility == XLWorksheetVisibility.Visible);
        var point = sheet.ActiveCell ?? new Point(1, 1);
        var address = new XLAddress(sheet, point.Row, point.Column, true, true);
        return new Reference(new XLRangeAddress(address, address));
    }

    /// <summary>
    /// The top-left cell of each area, such as <c>$A$1,$B$1</c>. A cell on another sheet than the
    /// formula's is named with its workbook and sheet: <c>'[Book1]My Sheet'!$B$2</c>.
    /// </summary>
    private static AnyValue Address(CalcContext ctx, Reference reference)
    {
        var text = new StringBuilder();
        foreach (var area in reference)
        {
            if (text.Length > 0)
                text.Append(',');

            var sheet = area.Sheet;
            if (text.Length == 0 && sheet is not null && sheet != ctx.Worksheet)
                text.Append(QualifiedSheet(ctx.Workbook, sheet)).Append('!');

            text.Append('$').Append(XLHelper.GetColumnLetterFromNumber(area.FirstAddress.ColumnNumber))
                .Append('$').Append(area.FirstAddress.RowNumber);
        }

        return text.ToString();
    }

    private static string QualifiedSheet(XLWorkbook workbook, XLWorksheet sheet)
    {
        var book = BookName(workbook);
        var name = $"[{book}]{sheet.Name}";
        return book.EscapeSheetName() != book || sheet.Name.EscapeSheetName() != sheet.Name
            ? $"'{name.Replace("'", "''")}'"
            : name;
    }

    private static string BookName(XLWorkbook workbook)
        => workbook.FilePath is { } path ? Path.GetFileName(path) : UnsavedBookName;

    /// <summary>The folder, the workbook and the sheet, empty for a workbook that has no file.</summary>
    private static AnyValue FileName(XLWorkbook workbook, XLWorksheet sheet)
    {
        if (workbook.FilePath is not { } path)
            return string.Empty;

        return $"{Path.GetDirectoryName(path)}{Path.DirectorySeparatorChar}[{Path.GetFileName(path)}]{sheet.Name}";
    }

    private static AnyValue Contents(CalcContext ctx, Target target)
    {
        var value = ctx.GetCellValue(target.Sheet, target.Point.Row, target.Point.Column);
        return value.IsBlank ? 0 : value.ToAnyValue();
    }

    /// <summary><c>b</c> for an empty cell, <c>l</c> (label) for text, <c>v</c> for any other value.</summary>
    private static AnyValue Type(CalcContext ctx, Target target)
    {
        var value = ctx.GetCellValue(target.Sheet, target.Point.Row, target.Point.Column);
        if (value.IsBlank)
            return "b";

        return value.IsText ? "l" : "v";
    }

    /// <summary>
    /// The alignment of text typed into the cell. A formula, even one that gives text, and any other
    /// value have none.
    /// </summary>
    private static AnyValue Prefix(CalcContext ctx, Target target)
    {
        var hasFormula = target.Sheet.Internals.CellsCollection.FormulaSlice.Get(target.Point) is not null;
        if (hasFormula || !ctx.GetCellValue(target.Sheet, target.Point.Row, target.Point.Column).IsText)
            return string.Empty;

        return target.Style.Alignment.Horizontal switch
        {
            XLAlignmentHorizontalValues.Right => "\"",
            XLAlignmentHorizontalValues.Center or XLAlignmentHorizontalValues.CenterContinuous => "^",
            XLAlignmentHorizontalValues.Fill => "\\",
            _ => "'",
        };
    }

    /// <summary>
    /// The width of the column in characters, rounded, 0 for a hidden column, and whether it is
    /// the sheet's width.
    /// </summary>
    private static AnyValue Width(Target target)
    {
        var sheet = target.Sheet;
        var width = sheet.ColumnWidth;
        var hidden = false;
        if (sheet.Internals.ColumnsCollection.TryGetValue(target.Point.Column, out var column))
            (width, hidden) = (column.Width, column.IsHidden);

        var shown = hidden ? 0 : Math.Round(width, MidpointRounding.AwayFromZero);
        var isSheetWidth = Math.Abs(width - sheet.ColumnWidth) < XLHelper.Epsilon;
        return new ConstArray(new ScalarValue[,] { { shown, isSheetWidth } });
    }
}
