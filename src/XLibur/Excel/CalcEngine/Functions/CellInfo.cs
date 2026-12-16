using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using XLibur.Excel.Coordinates;
using XLibur.Extensions;
using static XLibur.Excel.CalcEngine.Functions.SignatureAdapter;

namespace XLibur.Excel.CalcEngine.Functions;

internal static class CellInfo
{
    /// <summary>
    /// The workbook name Excel gives a cell on another sheet of a workbook that has no file. Excel
    /// numbers its new workbooks Book1, Book2 and so on, and XLibur has only one.
    /// </summary>
    private const string UnsavedBookName = "Book1";

    /// <summary>
    /// Excel names info types in the language of its user interface; these are the names of
    /// English (United States).
    /// </summary>
    private static readonly Dictionary<string, Func<CalcContext, FirstCell, AnyValue>> InfoTypes = new(StringComparer.OrdinalIgnoreCase)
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

        return read(ctx, FirstCell.Of(ctx, reference ?? ActiveCell(ctx.Workbook)));
    }

    private readonly record struct FirstCell(Reference Reference, XLWorksheet Sheet, Point Point)
    {
        public XLStyleValue Style => Sheet.GetStyleValue(Point);

        public static FirstCell Of(CalcContext ctx, Reference reference)
        {
            var area = reference[0];
            return new FirstCell(reference, area.Sheet ?? ctx.Worksheet, new Point(area.FirstAddress.RowNumber, area.FirstAddress.ColumnNumber));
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
    /// The top-left cell of each area, such as <c>$A$1,$B$1</c>. When the first area is on another
    /// sheet than the formula's, Excel names its workbook and sheet before it, and only before it:
    /// <c>'[Book1]My Sheet'!$B$2,$C$3</c>.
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

    private static AnyValue FileName(XLWorkbook workbook, XLWorksheet sheet)
    {
        if (workbook.FilePath is not { } path)
            return string.Empty;

        return $"{Path.GetDirectoryName(path)}{Path.DirectorySeparatorChar}[{Path.GetFileName(path)}]{sheet.Name}";
    }

    private static AnyValue Contents(CalcContext ctx, FirstCell target)
    {
        var value = ctx.GetCellValue(target.Sheet, target.Point.Row, target.Point.Column);
        return value.IsBlank ? 0 : value.ToAnyValue();
    }

    private static AnyValue Type(CalcContext ctx, FirstCell target)
    {
        var value = ctx.GetCellValue(target.Sheet, target.Point.Row, target.Point.Column);
        if (value.IsBlank)
            return "b";

        return value.IsText ? "l" : "v";
    }

    private static AnyValue Prefix(CalcContext ctx, FirstCell target)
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

    private static AnyValue Width(FirstCell target)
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
