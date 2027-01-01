using System;
using System.Collections;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Linq;
using XLibur.Excel.CalcEngine.Visitors;
using XLibur.Excel.Coordinates;
using XLibur.Excel.Tables;
using XLibur.Extensions;

namespace XLibur.Excel;

internal sealed class XLTables : IXLTables, IEnumerable<XLTable>
{
    private readonly Dictionary<string, XLTable> _tables;

    public XLTables()
    {
        _tables = new Dictionary<string, XLTable>(StringComparer.OrdinalIgnoreCase);
        Deleted = new HashSet<string>();
    }

    internal int Count => _tables.Count;

    internal ICollection<string> Deleted { get; }

    #region IXLTables Members

    bool IXLTables.TryGetTable(string tableName, out IXLTable? table)
    {
        if (TryGetTable(tableName, out var foundTable))
        {
            table = foundTable;
            return true;
        }

        table = default;
        return false;
    }

    public void Add(IXLTable table)
    {
        var xlTable = (XLTable)table;
        _tables.Add(table.Name, xlTable);
        xlTable.OnAddedToTables();
        xlTable.Worksheet.Workbook.CalcEngine.OnTableChanged(xlTable, xlTable.Name);
    }

    /// <summary>
    /// Rewrites the formulas of totals that are off. See <see cref="XLTableField.RewriteHiddenTotalsFormula"/>.
    /// </summary>
    internal void RewriteHiddenTotalsFormulas(Func<string, string> rewrite)
    {
        foreach (var table in _tables.Values)
            table.RewriteHiddenTotalsFormulas(rewrite);
    }

    /// <summary>
    /// As <see cref="XLCellsCollection.CollectReferencesToNames"/>, for the formulas of totals that are off.
    /// </summary>
    internal void CollectReferencesToNames(string sheetName, IReadOnlySet<string> names, ISet<string> found)
    {
        foreach (var formula in _tables.Values.SelectMany(t => t.HiddenTotalsFormulas))
            SheetRewrite.CollectNamesReferredTo(formula, sheetName, names, found);
    }

    /// <summary>
    /// Rewrites the formulas of totals that are off as <paramref name="rewrite"/> says. One the parser
    /// refuses keeps its text (ADR 0002).
    /// </summary>
    internal void RewriteHiddenTotals(FormulaRewrite rewrite, string formulaSheetName)
    {
        foreach (var table in _tables.Values)
            table.RewriteHiddenTotals(rewrite, formulaSheetName);
    }

    /// <summary>
    /// The cells <paramref name="deleted"/> are about to be deleted, and the ones to their right move left.
    /// The formulas that name a column the delete takes out of a table change first, while the headers
    /// can still be read (#1587).
    /// </summary>
    internal void OnColumnsDeleting(Area deleted)
    {
        foreach (var table in _tables.Values)
            table.OnColumnsDeleting(deleted);
    }

    public IXLTables Clear(XLClearOptions clearOptions = XLClearOptions.All)
    {
        _tables.Values.ForEach(t => t.Clear(clearOptions));
        return this;
    }

    public bool Contains(string name)
    {
        return _tables.ContainsKey(name);
    }

    public Dictionary<string, XLTable>.ValueCollection.Enumerator GetEnumerator()
    {
        return _tables.Values.GetEnumerator();
    }

    IEnumerator<XLTable> IEnumerable<XLTable>.GetEnumerator() => GetEnumerator();

    IEnumerator<IXLTable> IEnumerable<IXLTable>.GetEnumerator() => GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

    public void Remove(int index)
    {
        Remove(_tables.ElementAt(index).Key);
    }

    public void Remove(string name)
    {
        if (!_tables.Remove(name, out var table))
            throw new ArgumentOutOfRangeException(nameof(name), $"Unable to delete table because the table name {name} could not be found.");

        var relId = table.RelId;

        if (relId is not null)
            Deleted.Add(relId);

        // The name the table had here, which is the old one when it is being renamed.
        table.Worksheet.Workbook.CalcEngine.OnTableChanged(table, name);
    }

    /// <summary>
    /// Removes the tables whose cells were all deleted. The calc engine is not told: a delete of cells
    /// makes it start again.
    /// </summary>
    internal void RemoveTablesWithoutCells()
    {
        foreach (var table in _tables.Values)
        {
            if (!table.RangeAddress.IsValid)
                RemoveWithCells(table);
        }
    }

    /// <summary>
    /// Removes every table, because every cell of the sheet was deleted. See
    /// <see cref="RemoveTablesWithoutCells"/>.
    /// </summary>
    internal void RemoveAllWithCells()
    {
        foreach (var table in _tables.Values)
            RemoveWithCells(table);
    }

    private void RemoveWithCells(XLTable table)
    {
        _tables.Remove(table.Name);
        if (table.RelId is { } relId)
            Deleted.Add(relId);
    }

    public IXLTable Table(int index)
    {
        return _tables.ElementAt(index).Value;
    }

    public IXLTable Table(string name)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        if (TryGetTable(name, out var table))
            return table;

        throw new ArgumentOutOfRangeException(nameof(name), $"Table {name} was not found.");
    }

    internal bool TryGetTable(string tableName, [MaybeNullWhen(false)] out XLTable table)
    {
        ArgumentNullException.ThrowIfNull(tableName);
        return _tables.TryGetValue(tableName, out table);
    }

    #endregion IXLTables Members
}
