using System.Collections.Generic;
using XLibur.Parser;

namespace XLibur.Excel.CalcEngine.Visitors;

/// <summary>
/// Collects the names of the columns that the structured references of a formula in a table give for that
/// table: <c>Table[Column]</c>, and <c>[Column]</c> without the name of a table.
/// </summary>
internal sealed class TableColumnsVisitor : CollectVisitor<TableColumnsVisitor.Columns>
{
    private static readonly TableColumnsVisitor Instance = new();

    internal readonly record struct Columns(string Table, HashSet<string> Names);

    /// <returns>The names, or none when the parser refuses the formula.</returns>
    internal static HashSet<string> Collect(string formulaA1, string table)
    {
        var names = new HashSet<string>(XLHelper.NameComparer);
        return FormulaText.TryWalk(formulaA1, new Columns(table, names), Instance, FormulaNotation.A1, out _, out _)
            ? names
            : [];
    }

    public override object? StructureReference(Columns context, SymbolRange range, StructuredReferenceArea area,
        string? firstColumn, string? lastColumn)
    {
        if (firstColumn is not null)
            context.Names.Add(firstColumn);

        if (lastColumn is not null)
            context.Names.Add(lastColumn);

        return null;
    }

    public override object? StructureReference(Columns context, SymbolRange range, string table,
        StructuredReferenceArea area, string? firstColumn, string? lastColumn)
        => XLHelper.NameComparer.Equals(table, context.Table)
            ? StructureReference(context, range, area, firstColumn, lastColumn)
            : null;
}
