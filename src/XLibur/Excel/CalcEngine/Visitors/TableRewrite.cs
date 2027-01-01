using System;
using System.Collections.Generic;
using System.Linq;
using XLibur.Excel.Coordinates;
using XLibur.Parser;

namespace XLibur.Excel.CalcEngine.Visitors;

/// <summary>
/// What a rename or delete of a table or of its columns does to formula text that names them (#1587,
/// #1594). It does what Excel does:
/// <list type="bullet">
/// <item>A renamed table or column gets its new name wherever a formula names it.</item>
/// <item>A reference that names a deleted column becomes <c>#REF!</c>, also when the column is only one
/// end of a range of columns. The range does not narrow, as a 3D reference does.</item>
/// <item>Every reference to a deleted table becomes <c>#REF!</c>. When only the table goes and its cells
/// stay, a reference becomes the cells it covered.</item>
/// </list>
/// </summary>
internal sealed class TableRewrite : FormulaRewrite
{
    private static readonly IReadOnlyDictionary<string, string?> NoColumns = new Dictionary<string, string?>();

    private readonly string? _name;
    private readonly string? _newName;
    private readonly string _sheetName;
    private readonly Area? _area;
    private readonly IReadOnlyDictionary<string, string?> _columns;
    private readonly WriteReference? _write;

    private TableRewrite(string? name, string? newName, string sheetName, Area? area,
        IReadOnlyDictionary<string, string?> columns, WriteReference? write = null)
    {
        _name = name;
        _newName = newName;
        _sheetName = sheetName;
        _area = area;
        _columns = columns;
        _write = write;
    }

    /// <summary>The text that replaces a reference to a table that is gone.</summary>
    /// <param name="origin">The cell the formula is in, or <c>null</c> for the formula of a defined name.</param>
    /// <param name="area">The part of the table.</param>
    /// <param name="first">The first column, or <c>null</c> for every column.</param>
    /// <param name="last">The last column, or <c>null</c> for every column.</param>
    internal delegate string WriteReference(Point? origin, StructuredReferenceArea area, string? first, string? last);

    private bool IsTableRenamed => _newName != _name;

    /// <summary>The rewrite for a rename of a table.</summary>
    internal static TableRewrite RenameTable(string oldName, string newName)
        => new(oldName, newName, string.Empty, null, NoColumns);

    /// <summary>The rewrite for a rename or a delete of columns of a table.</summary>
    /// <param name="table">
    /// The name of the table, or <c>null</c> when a formula that gives the name means another table. Only
    /// the references without a table name are then rewritten.
    /// </param>
    /// <param name="sheetName">The sheet the table is on.</param>
    /// <param name="area">The cells in which a reference without a table name means the table.</param>
    /// <param name="columns">The new name of each column by its old one, <c>null</c> for a deleted column.</param>
    internal static TableRewrite ChangeColumns(string? table, string sheetName, Area area,
        IReadOnlyDictionary<string, string?> columns)
        => new(table, table, sheetName, area, new Dictionary<string, string?>(columns, XLHelper.NameComparer));

    /// <summary>The rewrite for the delete of a table with its cells.</summary>
    internal static TableRewrite DeleteTable(string name)
        => new(name, null, string.Empty, null, NoColumns, static (_, _, _, _) => "#REF!");

    /// <summary>The rewrite for the delete of a table whose cells stay.</summary>
    /// <param name="table">As in <see cref="ChangeColumns"/>.</param>
    /// <param name="sheetName">The sheet the table was on.</param>
    /// <param name="area">The cells in which a reference without a table name meant the table.</param>
    /// <param name="write">Writes the cells of a reference.</param>
    internal static TableRewrite ConvertToCells(string? table, string sheetName, Area area, WriteReference write)
        => new(table, null, sheetName, area, NoColumns, write);

    /// <summary>Puts a tick before each character of a column name that needs one in a formula.</summary>
    internal static string EscapeColumn(string name)
    {
        if (name.AsSpan().IndexOfAny("'[]#") < 0)
            return name;

        return name.Replace("'", "''").Replace("[", "'[").Replace("]", "']").Replace("#", "'#");
    }

    internal override bool TryRewrite(string text, string formulaSheetName, Point origin, out string rewritten)
    {
        rewritten = text;

        // Most formulas name no table, and need no parse.
        if (_write is null && !IsTableRenamed && !text.Contains('['))
            return true;

        var isInTable = _area is { } area && area.Contains(origin) &&
                        XLHelper.SheetComparer.Equals(formulaSheetName, _sheetName);
        if (!isInTable && (_name is null || !text.Contains(_name, StringComparison.OrdinalIgnoreCase)))
            return true;

        var context = new References(this, text, isInTable, formulaSheetName.Length > 0 ? origin : null);
        if (!FormulaText.TryWalk(text, context, ReferenceFinder.Instance, FormulaNotation.A1, out _, out _))
            return false;

        rewritten = Splice(text, context.Replacements);
        return true;
    }

    private bool IsNamed(string name) => _name is not null && XLHelper.NameComparer.Equals(name, _name);

    /// <summary>The new text of a reference to the table, or <c>null</c> when it does not change.</summary>
    private string? Rewrite(string text, bool hasTable, StructuredReferenceArea area, string? first, string? last)
    {
        var isFirstChanged = TryGetNewColumn(first, out var newFirst);
        var isLastChanged = TryGetNewColumn(last, out var newLast);
        if ((isFirstChanged && newFirst is null) || (isLastChanged && newLast is null))
            return "#REF!";

        if (!isFirstChanged && !isLastChanged && !(hasTable && IsTableRenamed))
            return null;

        // Excel reads some names, such as one with a space, only after the name of the table.
        var columns = newFirst is null ? string.Empty : WriteColumns(text, area, newFirst, newLast ?? newFirst);
        var needsTable = newFirst is not null && !(IsSimple(newFirst) && IsSimple(newLast ?? newFirst));
        return (hasTable || needsTable ? _newName : null) + (columns.Length > 0 ? columns : text[text.IndexOf('[')..]);
    }

    private bool TryGetNewColumn(string? column, out string? newColumn)
    {
        newColumn = column;
        if (column is null || !_columns.TryGetValue(column, out var changed) || changed == column)
            return false;

        newColumn = changed;
        return true;
    }

    private static bool IsSimple(string column) => column.All(c => char.IsLetterOrDigit(c) || c == '_');

    private static string WriteColumns(string text, StructuredReferenceArea area, string first, string last)
    {
        var keywords = area switch
        {
            StructuredReferenceArea.None => string.Empty,
            StructuredReferenceArea.Headers => "[#Headers],",
            StructuredReferenceArea.Data => "[#Data],",
            StructuredReferenceArea.Totals => "[#Totals],",
            StructuredReferenceArea.All => "[#All],",
            StructuredReferenceArea.ThisRow => "[#This Row],",
            StructuredReferenceArea.Headers | StructuredReferenceArea.Data => "[#Headers],[#Data],",
            StructuredReferenceArea.Data | StructuredReferenceArea.Totals => "[#Data],[#Totals],",
            _ => throw new NotSupportedException($"Unexpected value {area}."),
        };

        // T[[a]:[a]] is one column too. Excel keeps the two ends, because such a reference does not move
        // when it is filled to the right.
        var isRange = first != last || text.Contains("]:[", StringComparison.Ordinal);
        if (isRange)
            return $"[{keywords}[{EscapeColumn(first)}]:[{EscapeColumn(last)}]]";

        // A space at an end of the name counts only inside brackets of its own.
        var needsBrackets = keywords.Length > 0 || first.Length != first.AsSpan().Trim(' ').Length;
        return needsBrackets ? $"[{keywords}[{EscapeColumn(first)}]]" : $"[{EscapeColumn(first)}]";
    }

    /// <summary>A formula, and the new text of each reference in it that changes.</summary>
    private sealed class References(TableRewrite rewrite, string text, bool isInTable, Point? origin)
    {
        internal List<(SymbolRange Range, string Text)> Replacements { get; } = [];

        internal void Add(SymbolRange range, string? table, StructuredReferenceArea area, string? first, string? last)
        {
            if (table is null ? !isInTable : !rewrite.IsNamed(table))
                return;

            // The range of a reference has the space after it, which can be the intersection operator.
            var end = range.Start + text.AsSpan()[range.Start..Math.Min(range.End, text.Length)].TrimEnd().Length;
            range = new SymbolRange(range.Start, end);
            if (rewrite._write is { } write)
            {
                Replacements.Add((range, write(origin, area, first, last)));
                return;
            }

            var reference = text[range.Start..end];
            if (rewrite.Rewrite(reference, table is not null, area, first, last) is { } replacement)
                Replacements.Add((range, replacement));
        }

        internal void AddName(SymbolRange range, string name)
        {
            if (!rewrite.IsNamed(name))
                return;

            if (rewrite._write is { } write)
                Replacements.Add((range, write(origin, StructuredReferenceArea.Data, null, null)));
            else if (rewrite.IsTableRenamed)
                Replacements.Add((range, rewrite._newName!));
        }
    }

    private sealed class ReferenceFinder : CollectVisitor<References>
    {
        internal static readonly ReferenceFinder Instance = new();

        public override object? StructureReference(References context, SymbolRange range, StructuredReferenceArea area,
            string? firstColumn, string? lastColumn)
        {
            context.Add(range, null, area, firstColumn, lastColumn);
            return null;
        }

        public override object? StructureReference(References context, SymbolRange range, string table,
            StructuredReferenceArea area, string? firstColumn, string? lastColumn)
        {
            context.Add(range, table, area, firstColumn, lastColumn);
            return null;
        }

        /// <summary>A table named without brackets, as in <c>ROWS(T)</c>.</summary>
        public override object? Name(References context, SymbolRange range, string name)
        {
            context.AddName(range, name);
            return null;
        }
    }
}
