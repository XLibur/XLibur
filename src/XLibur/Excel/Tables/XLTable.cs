using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics;
using System.Diagnostics.CodeAnalysis;
using System.Dynamic;
using System.Globalization;
using System.Linq;
using System.Text;
using XLibur.Excel.CalcEngine;
using XLibur.Excel.CalcEngine.Visitors;
using XLibur.Excel.Coordinates;
using XLibur.Extensions;
using XLibur.Parser;

namespace XLibur.Excel.Tables;

[DebuggerDisplay("{Name}")]
internal sealed class XLTable : XLRange, IXLTable
{
    private const string DefaultColumnPrefix = "Column";

    private bool _showTotalsRow;
    private HashSet<string>? _uniqueNames;

    /// <summary>
    /// The direct constructor should only be used in <see cref="XLWorksheet.RangeFactory"/>.
    /// </summary>
    public XLTable(in XLRangeParameters xlRangeParameters)
        : base(in xlRangeParameters)
    {
        InitializeValues(false);
    }

    public override XLRangeType RangeType => XLRangeType.Table;

    private XLRangeAddress? _lastRangeAddress;
    private Dictionary<string, IXLTableField>? _fieldNames;

    public Dictionary<string, IXLTableField> FieldNames
    {
        get
        {
            if (_fieldNames != null && _lastRangeAddress.HasValue && _lastRangeAddress.Value.Equals(RangeAddress))
                return _fieldNames;

            _lastRangeAddress = RangeAddress;

            var oldNames = _fieldNames?.Keys.ToList() ?? [];
            RescanFieldNames();

            // Only the totals that are off, because reading the names must not change a cell. The changes
            // that take a column away have rewritten all the formulas already.
            var gone = ToColumns(oldNames.Where(n => !_fieldNames.ContainsKey(n)));
            if (gone.Count > 0)
                RewriteHiddenTotals(TableRewrite.ChangeColumns(Name, Worksheet.Name, Area, gone), Worksheet.Name);

            return _fieldNames;
        }
    }

    /// <summary>
    /// Area of the range, including headings and totals, if the table has them.
    /// </summary>
    internal Area Area => Area.FromRangeAddress(RangeAddress);

    [MemberNotNull(nameof(_fieldNames))]
    private void RescanFieldNames()
    {
        if (ShowHeaderRow)
            RescanFieldNamesFromHeaderRow();
        else
            RescanSyntheticFieldNames();
    }

    [MemberNotNull(nameof(_fieldNames))]
    private void RescanFieldNamesFromHeaderRow()
    {
        var oldFieldNames = _fieldNames ?? CreateFieldNames();
        _fieldNames = CreateFieldNames();
        var cellPos = 0;
        foreach (var xlCell in HeadersRow(false)!.Cells())
            ProcessHeaderCell((XLCell)xlCell, cellPos++, oldFieldNames, _fieldNames);
    }

    /// <summary>
    /// Maps a single header cell to a table field, reusing existing fields by name when possible.
    /// Generates a unique name for empty cells and fixes cell values that differ from the field name.
    /// </summary>
    private void ProcessHeaderCell(XLCell cell, int cellPos, Dictionary<string, IXLTableField> oldFieldNames,
        Dictionary<string, IXLTableField> fieldNames)
    {
        var cellValue = cell.CachedValue;
        var name = cellValue.ToString(CultureInfo.CurrentCulture);

        if (oldFieldNames.TryGetValue(name, out var tableField))
        {
            ((XLTableField)tableField).Index = cellPos;
            fieldNames.Add(name, tableField);
            return;
        }

        // Be careful here. Fields names may actually be whitespace, but not empty
        if (string.IsNullOrEmpty(name))
            name = GetUniqueName(DefaultColumnPrefix, cellPos + 1, true);

        if (fieldNames.ContainsKey(name))
            throw new ArgumentException("The header row contains more than one field name '" + name + "'.");

        fieldNames.Add(name, new XLTableField(this, name) { Index = cellPos });

        // Field names are the source of the truth that is projected
        // to the cells, and field names can be only text. Fix the cell,
        // so the cell fulfills its job of being dependent on the field name.
        // A cell of a larger array formula can't change on its own, and keeps its value.
        if (!cellValue.Equals(name) && cell.Formula is not { IsMultiCellArray: true })
            cell.SetValue(name, false, false);
    }

    /// <summary>
    /// Without a header row no cell names a field, so the fields are kept as they are and only a
    /// column with no field gets a new one. <see cref="WorksheetRangeShiftedColumns"/> moves the
    /// fields when columns are inserted or deleted inside the table.
    /// </summary>
    [MemberNotNull(nameof(_fieldNames))]
    private void RescanSyntheticFieldNames()
    {
        _fieldNames ??= CreateFieldNames();
        var colCount = ColumnCount();
        for (var i = 1; i <= colCount; i++)
        {
            if (_fieldNames.Values.All(f => f.Index != i - 1))
            {
                var name = DefaultColumnPrefix + i;
                var suffix = i + 1;
                while (_fieldNames.ContainsKey(name))
                    name = DefaultColumnPrefix + suffix++;

                _fieldNames.Add(name, new XLTableField(this, name) { Index = i - 1 });
            }
        }
    }

    /// <summary>
    /// With a header row the rescan finds each field by its header cell, so a deleted column's field
    /// drops out and the others follow their columns. Without one nothing in the cells names a
    /// field, so the fields are moved here, before the table's address changes (#1013).
    /// </summary>
    internal override void WorksheetRangeShiftedColumns(XLRange range, int columnsShifted)
    {
        if (!ShowHeaderRow && _fieldNames is not null)
            ShiftSyntheticFields(range.RangeAddress, columnsShifted);

        base.WorksheetRangeShiftedColumns(range, columnsShifted);
    }

    /// <summary>
    /// The new leading columns take indexes 0 onwards, so the header-less fields move past them and
    /// the next rescan gives each new column a field (#1017). With a header row the rescan finds the
    /// fields by their header cells.
    /// </summary>
    internal override void OnExpandingLeadingColumns(int count)
    {
        if (ShowHeaderRow || _fieldNames is null)
            return;

        foreach (var field in _fieldNames.Values.Cast<XLTableField>())
            field.Index += count;
    }

    private void ShiftSyntheticFields(XLRangeAddress shifted, int columnsShifted)
    {
        var fields = FieldNames.Values.Cast<XLTableField>().ToList();
        var first = RangeAddress.FirstAddress;
        var last = RangeAddress.LastAddress;

        // A column shift moves only the ranges whose rows it spans.
        if (shifted.FirstAddress.RowNumber > first.RowNumber || shifted.LastAddress.RowNumber < last.RowNumber)
            return;

        var editStart = shifted.FirstAddress.ColumnNumber - first.ColumnNumber;
        if (columnsShifted < 0)
        {
            var editEnd = editStart - columnsShifted;
            foreach (var field in fields.Where(f => f.Index >= editStart && f.Index < editEnd))
                _fieldNames!.Remove(field.Name);

            var index = 0;
            foreach (var field in _fieldNames!.Values.Cast<XLTableField>().OrderBy(f => f.Index))
                field.Index = index++;
        }
        else if (editStart > 0 && editStart < ColumnCount())
        {
            // An insert at the first column or past the last one moves the table, or misses it.
            foreach (var field in fields.Where(f => f.Index >= editStart))
                field.Index += columnsShifted;
        }
    }

    internal void AddFields(IEnumerable<string> fieldNames)
    {
        _fieldNames = CreateFieldNames();

        var cellPos = 0;
        foreach (var name in fieldNames)
        {
            _fieldNames.Add(name, new XLTableField(this, name) { Index = cellPos++ });
        }
    }

    internal void RenameField(string oldName, string newName)
    {
        if (!LastReadFieldNames.Remove(oldName, out var field))
            throw new ArgumentException("The field does not exist in this table", nameof(oldName));

        LastReadFieldNames.Add(newName, field);
    }

    /// <summary>
    /// A column got a new name. The formulas that name it follow, as in Excel (#1586, #1587).
    /// </summary>
    internal void OnFieldRenamed(string oldName, string newName)
        => ChangeColumnsInFormulas(new Dictionary<string, string?> { { oldName, newName } }, Area);

    /// <inheritdoc cref="XLTables.OnColumnsDeleting"/>
    internal void OnColumnsDeleting(Area deleted)
    {
        // A table whose cells were deleted has no area. A delete that does not span its rows, or that
        // takes all its columns, leaves no table with fewer columns.
        if (!RangeAddress.IsValid)
            return;

        var area = Area;
        if (deleted.TopRow > area.TopRow || deleted.BottomRow < area.BottomRow)
            return;

        var first = Math.Max(deleted.LeftColumn, area.LeftColumn);
        var last = Math.Min(deleted.RightColumn, area.RightColumn);
        if (first > last || last - first + 1 == area.Width)
            return;

        // Not through FieldNames, which refuses a header that two columns have.
        var kept = new HashSet<string>(XLHelper.NameComparer);
        var gone = new List<string>();
        for (var column = area.LeftColumn; column <= area.RightColumn; column++)
        {
            if (GetColumnName(area, column) is not { Length: > 0 } name)
                continue;

            if (column >= first && column <= last)
                gone.Add(name);
            else
                kept.Add(name);
        }

        ChangeColumnsInFormulas(ToColumns(gone.Where(n => !kept.Contains(n))), area);
    }

    private string? GetColumnName(Area area, int column)
        => ShowHeaderRow
            ? Worksheet.Internals.CellsCollection.ValueSlice.GetCellValue(new Point(area.TopRow, column))
                .ToString(CultureInfo.CurrentCulture)
            : FieldNames.Values.FirstOrDefault(f => f.Index == column - area.LeftColumn)?.Name;

    /// <summary>
    /// Rewrites every formula of the workbook that names one of <paramref name="columns"/>, and marks it and
    /// what depends on it dirty.
    /// </summary>
    /// <param name="columns">The new name of each column by its old one, <c>null</c> for a deleted column.</param>
    /// <param name="area">The cells in which a reference without a table name means this table.</param>
    private void ChangeColumnsInFormulas(Dictionary<string, string?> columns, Area area)
    {
        if (columns.Count == 0 || Worksheet.Workbook.CalcEngine.IsLoading)
            return;

        // No formula can refer to a table made with AsTable, apart from its own totals.
        if (!IsOnSheet)
        {
            RewriteHiddenTotals(TableRewrite.ChangeColumns(Name, Worksheet.Name, area, columns), Worksheet.Name);
            return;
        }

        // The engine finds the formulas by the table they name. So it marks them before the rewrite, which
        // can take the name out of them, and reads their new text after it.
        OnReferencesChanged();
        RewriteFormulas(TableRewrite.ChangeColumns(IsMeantBy(Name) ? Name : null, Worksheet.Name, area, columns));
        OnReferencesChanged();
    }

    /// <summary>Whether the table is one of its sheet, and not one made with <c>AsTable</c>.</summary>
    private bool IsOnSheet => Worksheet.Tables.TryGetTable(Name, out var table) && ReferenceEquals(table, this);

    /// <summary>
    /// Whether a formula that gives <paramref name="name"/> means this table. Tables of two sheets can have
    /// one name here, and a formula then means the first of them.
    /// </summary>
    internal bool IsMeantBy(string name)
        => Worksheet.Workbook.TryGetTable(name, out var table) && ReferenceEquals(table, this);

    /// <summary>
    /// The table is deleted with its cells. Every reference to it becomes <c>#REF!</c>, as in Excel, so
    /// that no formula means a table added later under the same name (#1594).
    /// </summary>
    internal void BreakReferences() => RewriteFormulas(TableRewrite.DeleteTable(Name));

    /// <summary>
    /// The table is removed and its cells stay, which Excel calls "Convert to Range". Every reference to it
    /// becomes the cells it covered, and so does a pivot source (#1594).
    /// </summary>
    /// <param name="isMeantByName">Whether a formula that gives the name of the table meant this one.</param>
    internal void WriteCellsInFormulas(bool isMeantByName)
    {
        // A table whose cells were deleted has no area, and no references are left.
        if (Worksheet.Workbook.CalcEngine.IsLoading || !RangeAddress.IsValid)
            return;

        var area = Area;
        Dictionary<string, int>? columns = null;
        RewriteFormulas(TableRewrite.ConvertToCells(isMeantByName ? Name : null, Worksheet.Name, area,
            (origin, part, first, last) => WriteCells(origin, part, first, last, columns ??= ReadColumns(area))));
        if (isMeantByName)
            Worksheet.Workbook.PivotCachesInternal.ConvertTableToCells(Name, new SheetArea(Worksheet.Name, area));
    }

    /// <summary>
    /// The column number of each column by its name. Not through <see cref="FieldNames"/>, which refuses a
    /// header that two columns have, and writes header cells.
    /// </summary>
    private Dictionary<string, int> ReadColumns(Area area)
    {
        var columns = new Dictionary<string, int>(XLHelper.NameComparer);
        for (var column = area.LeftColumn; column <= area.RightColumn; column++)
        {
            if (GetColumnName(area, column) is { Length: > 0 } name)
                columns.TryAdd(name, column);
        }

        return columns;
    }

    /// <summary>
    /// The cells that a reference to the table covers, or the error that it is. The columns are fixed, and
    /// the rows too, apart from the one of a reference to the row of the formula.
    /// </summary>
    private string WriteCells(Point? origin, StructuredReferenceArea part, string? first, string? last,
        Dictionary<string, int> columns)
    {
        var area = Area;
        var left = area.LeftColumn;
        var right = area.RightColumn;
        if ((first is not null && !columns.TryGetValue(first, out left)) ||
            (last is not null && !columns.TryGetValue(last, out right)))
            return "#REF!";

        if (left > right)
            (left, right) = (right, left);

        int top, bottom;
        if (part == StructuredReferenceArea.ThisRow && origin is null)
        {
            // A name is written as if it were in A1, and its relative row follows the cell that uses it.
            top = bottom = 1;
        }
        else if (!StructuredReferenceResolver.TryGetRows(this, part, origin?.Row ?? 0, out top, out bottom, out var error))
        {
            return error.ToDisplayString();
        }

        var row = part == StructuredReferenceArea.ThisRow ? string.Empty : "$";
        var firstCell = $"${XLHelper.GetColumnLetterFromNumber(left)}{row}{top}";
        var cells = left == right && top == bottom
            ? firstCell
            : $"{firstCell}:${XLHelper.GetColumnLetterFromNumber(right)}{row}{bottom}";
        return $"{Worksheet.Name.EscapeSheetName()}!{cells}";
    }

    private void RewriteFormulas(TableRewrite rewrite)
    {
        var workbook = Worksheet.Workbook;
        foreach (var name in workbook.DefinedNamesInternal)
            name.RewriteFormula(rewrite, string.Empty);

        foreach (var sheet in workbook.WorksheetsInternal)
        {
            sheet.Internals.CellsCollection.RewriteFormulas(rewrite, sheet.Name);
            foreach (var name in sheet.DefinedNames)
                name.RewriteFormula(rewrite, string.Empty);
        }
    }

    private static Dictionary<string, string?> ToColumns(IEnumerable<string> deleted)
        => deleted.Distinct(XLHelper.NameComparer).ToDictionary(n => n, _ => (string?)null, XLHelper.NameComparer);

    /// <summary>The formulas of custom totals that are off. No cell has them.</summary>
    internal IEnumerable<string> HiddenTotalsFormulas
        => _fieldNames?.Values.Select(f => ((XLTableField)f).HiddenCustomFormula).OfType<string>() ?? [];

    /// <summary>
    /// Rewrites the formulas of totals that are off. See <see cref="XLTableField.RewriteHiddenTotalsFormula"/>.
    /// </summary>
    internal void RewriteHiddenTotals(FormulaRewrite rewrite, string formulaSheetName)
    {
        if (_fieldNames is null)
            return;

        // The rewrite moves no reference, so any cell of the table reads the formula the same way.
        var origin = RangeAddress.IsValid ? Area.FirstPoint : new Point(1, 1);
        RewriteHiddenTotalsFormulas(formula =>
            rewrite.TryRewrite(formula, formulaSheetName, origin, out var rewritten) ? rewritten : formula);
    }

    /// <summary>
    /// Rewrites the formulas of totals that are off. See <see cref="XLTableField.RewriteHiddenTotalsFormula"/>.
    /// </summary>
    internal void RewriteHiddenTotalsFormulas(Func<string, string> rewrite)
    {
        if (_fieldNames is null)
            return;

        foreach (var field in _fieldNames.Values)
            ((XLTableField)field).RewriteHiddenTotalsFormula(rewrite);
    }

    /// <summary>
    /// The fields as last read, for the operations that only run once <see cref="FieldNames"/> has
    /// built them. Reaching one before then is a defect, and is reported as one rather than as a
    /// <see cref="NullReferenceException"/>.
    /// </summary>
    private Dictionary<string, IXLTableField> LastReadFieldNames =>
        _fieldNames ?? throw new InvalidOperationException("The table's fields have not been read yet.");

    internal string? RelId { get; set; }

    /// <summary>
    /// The <c>table/@id</c> the table was loaded or last saved with, unique in the workbook. A
    /// table slicer's cache names its table by it (#903).
    /// </summary>
    internal uint? Id { get; set; }

    /// <summary>
    /// Whether a sort through the model moved cells of the table, so the sort state its loaded part
    /// remembers no longer describes the order of its rows.
    /// </summary>
    internal bool SortedByModel { get; set; }

    public IXLTableRange? DataRange
    {
        get
        {
            var dataRowCount = DataRowCount;
            if (dataRowCount == 0)
                return null;

            var firstDataRowNumber = _showHeaderRow ? 2 : 1;
            var range = Range(firstDataRowNumber, 1, firstDataRowNumber + dataRowCount - 1, ColumnCount());

            return new XLTableRange(range, this);
        }
    }

    public int DataRowCount
    {
        get
        {
            var count = RowCount();

            if (_showHeaderRow)
                count--;

            if (_showTotalsRow)
                count--;

            return Math.Max(count, 0);
        }
    }

    public XLAutoFilter AutoFilter
    {
        get
        {
            field ??= new XLAutoFilter { IsTableAutoFilter = true };

            // A table's filter is on exactly when it shows the filter buttons (#972).
            field.IsEnabled = ShowAutoFilter;
            field.Range = ShowTotalsRow ? Range(1, 1, RowCount() - 1, ColumnCount()) : AsRange();
            return field;
        }
    }

    public override IXLAutoFilter SetAutoFilter()
    {
        return AutoFilter;
    }

    /// <summary>
    /// For tables, the range address is not allowed to change as a result of structural changes to the range (e.g., inserting rows or columns),
    /// because the table definition must always refer to the entire table area. Therefore, ignore any attempts to change the range address
    /// </summary>
    /// <param name="oldAddress"></param>
    /// <param name="newAddress"></param>
    protected override void OnRangeAddressChanged(XLRangeAddress oldAddress, XLRangeAddress newAddress)
    {
        // Do nothing for table
    }

    #region IXLTable Members

    public bool EmphasizeFirstColumn { get; set; }

    public bool EmphasizeLastColumn { get; set; }

    public bool ShowRowStripes { get; set; }

    public bool ShowColumnStripes { get; set; }

    public bool ShowAutoFilter
    {
        get => _showHeaderRow && field;
        set;
    }

    public XLTableTheme Theme { get; set; }

    public string Name
    {
        get;
        set
        {
            if (field == value) return;

            // Allow casing-only changes (e.g. "Table1" -> "TABLE1") without conflict check
            var oldname = field;
            var casingOnlyChange = !string.IsNullOrWhiteSpace(oldname) &&
                                   string.Equals(oldname, value, StringComparison.OrdinalIgnoreCase);

            if (!casingOnlyChange && !TableNameValidator.IsValidTableName(value, Worksheet, out var message))
                throw new ArgumentException(message);

            var isMeantByName = !string.IsNullOrWhiteSpace(oldname) && IsMeantBy(oldname);
            field = value;

            // Some totals' row formula depends on the table name. Update them.
            if (_fieldNames?.Count > 0)
                Fields.ForEach(f => ((XLTableField)f).UpdateTableFieldTotalsRowFormula());

            // A table whose cells were deleted is gone from the sheet, and stays gone.
            if (RangeAddress.IsValid && !string.IsNullOrWhiteSpace(oldname) &&
                !string.Equals(oldname, field, StringComparison.OrdinalIgnoreCase))
            {
                Worksheet.Tables.Add(this);
                if (isMeantByName)
                    RenameInFormulas(oldname, value);

                Worksheet.Tables.RemoveOldName(oldname);
            }
        }
    } = string.Empty;

    private void RenameInFormulas(string oldName, string newName)
    {
        RewriteFormulas(TableRewrite.RenameTable(oldName, newName));
        Worksheet.Workbook.PivotCachesInternal.RenameTable(oldName, newName);
    }

    public bool ShowTotalsRow
    {
        get => _showTotalsRow;
        set
        {
            // Read before the cells move. That the row comes or goes does not change the custom formulas of
            // its own cells: one can refer to another cell of the row.
            var isChanged = value != _showTotalsRow;
            var totals = isChanged
                ? Fields.Cast<XLTableField>().Select(f => (Column: f, Custom: f.GetCustomTotal())).ToList()
                : [];

            if (value && !_showTotalsRow)
                InsertRowsBelow(1);
            else if (!value && _showTotalsRow)
                TotalsRow()!.Delete();

            _showTotalsRow = value;

            // Invalidate fields' columns
            Fields.Cast<XLTableField>().ForEach(f => f.Column = null!);

            foreach (var (column, custom) in totals)
            {
                if (value)
                    column.ShowTotals(custom);
                else
                    column.HideTotals(custom);
            }

            if (_showTotalsRow)
            {
                AutoFilter.Range = Worksheet.Range(
                    RangeAddress.FirstAddress.RowNumber, RangeAddress.FirstAddress.ColumnNumber,
                    RangeAddress.LastAddress.RowNumber - 1, RangeAddress.LastAddress.ColumnNumber);
            }
            else
                AutoFilter.Range = Worksheet.Range(RangeAddress);
        }
    }

    public IXLRangeRow? HeadersRow()
    {
        return HeadersRow(true);
    }

    internal XLRangeRow? HeadersRow(bool scanForNewFieldsNames)
    {
        if (!ShowHeaderRow) return null;

        if (scanForNewFieldsNames)
        {
            _ = FieldNames;
        }

        return FirstRow();
    }

    public IXLRangeRow? TotalsRow()
    {
        return ShowTotalsRow ? LastRow() : null;
    }

    public IXLTableField Field(string fieldName)
    {
        return Field(GetFieldIndex(fieldName));
    }

    public IXLTableField Field(int fieldIndex)
    {
        return FieldNames.Values.First(f => f.Index == fieldIndex);
    }

    public IEnumerable<IXLTableField> Fields
    {
        get
        {
            var columnCount = ColumnCount();
            for (var co = 0; co < columnCount; co++)
                yield return Field(co);
        }
    }

    public IXLTable Resize(IXLRangeAddress rangeAddress)
    {
        return Resize(Worksheet.Range(rangeAddress));
    }

    public IXLTable Resize(string rangeAddress)
    {
        return Resize(Worksheet.Range(rangeAddress)!);
    }

    public IXLTable Resize(IXLCell firstCell, IXLCell lastCell)
    {
        return Resize(Worksheet.Range(firstCell, lastCell));
    }

    public IXLTable Resize(string firstCellAddress, string lastCellAddress)
    {
        return Resize(Worksheet.Range(firstCellAddress, lastCellAddress));
    }

    public IXLTable Resize(IXLAddress firstCellAddress, IXLAddress lastCellAddress)
    {
        return Resize(Worksheet.Range(firstCellAddress, lastCellAddress));
    }

    public IXLTable Resize(int firstCellRow, int firstCellColumn, int lastCellRow, int lastCellColumn)
    {
        return Resize(Worksheet.Range(firstCellRow, firstCellColumn, lastCellRow, lastCellColumn));
    }

    public IXLTable Resize(IXLRange range)
    {
        if (!ShowHeaderRow)
            throw new NotImplementedException("Resizing of tables with no headers not supported yet.");

        if (Worksheet != range.Worksheet)
            throw new InvalidOperationException("You cannot resize a table to a range on a different sheet.");

        var totalsRowChanged = ShowTotalsRow ? range.LastRow()!.RowNumber() - TotalsRow()!.RowNumber() : 0;
        var oldTotalsRowNumber = ShowTotalsRow ? TotalsRow()!.RowNumber() : -1;

        // Force evaluation of the `f.Column` field
        _ = Fields.Select(f => f.Column).ToArray();

        var newHeaders = CollectNewHeaders(range);
        range = AdjustTotalsRowPosition(range, totalsRowChanged, ref oldTotalsRowNumber);

        var oldArea = Area;
        var oldColumns = Fields.ToDictionary(f => f.Name, f => oldArea.LeftColumn + f.Index, XLHelper.NameComparer);
        RangeAddress = range.RangeAddress;
        RescanFieldNames();
        ChangeColumnsInFormulas(GetChangedColumns(oldColumns), oldArea);

        if (ShowTotalsRow)
            UpdateTotalsRowLabels(newHeaders, totalsRowChanged, oldTotalsRowNumber);

        OnReferencesChanged();
        return this;
    }

    /// <summary>
    /// The columns a resize takes out of the table. One whose place now has a header that is new to the
    /// table is renamed, and any other is deleted.
    /// </summary>
    private Dictionary<string, string?> GetChangedColumns(Dictionary<string, int> oldColumns)
    {
        var names = LastReadFieldNames;
        var left = Area.LeftColumn;
        var newColumns = names.Values.Where(f => !oldColumns.ContainsKey(f.Name))
            .ToDictionary(f => left + f.Index, f => f.Name);
        return oldColumns.Where(c => !names.ContainsKey(c.Key))
            .ToDictionary(c => c.Key, c => newColumns.GetValueOrDefault(c.Value), XLHelper.NameComparer);
    }

    /// <summary>
    /// The cells that a structured reference to the table covers have changed, other than by an insert
    /// or a delete of cells. Tells the calc engine, if the table is one of its sheet: no formula can
    /// refer to one that was made with <c>AsTable</c>.
    /// </summary>
    internal void OnReferencesChanged()
    {
        if (IsOnSheet)
            Worksheet.Workbook.CalcEngine.OnTableChanged(this, Name);
    }

    /// <summary>
    /// Scans the first row of <paramref name="range"/> for headers that differ from the current
    /// header row, assigns unique names to empty cells, and returns the set of brand-new header names.
    /// </summary>
    private HashSet<string> CollectNewHeaders(IXLRange range)
    {
        var newHeaders = new HashSet<string>();
        var firstRow = range.Row(1);

        if (firstRow.FirstCell().Address.Equals(HeadersRow()!.FirstCell().Address)
            && firstRow.LastCell().Address.Equals(HeadersRow()!.LastCell().Address))
            return newHeaders;

        var existingHeaders = FieldNames.Keys;
        _uniqueNames ??= [];
        _uniqueNames.Clear();
        var co = 1;
        foreach (var c in firstRow.Cells())
        {
            if (c.IsEmpty(XLCellsUsedOptions.Contents))
                c.Value = GetUniqueName(DefaultColumnPrefix, co, true);

            var header = c.GetString();
            _uniqueNames.Add(header);

            if (!existingHeaders.Contains(header))
                newHeaders.Add(header);

            co++;
        }

        return newHeaders;
    }

    /// <summary>
    /// Inserts or removes rows to align the totals row with the new range boundary.
    /// Returns the (possibly adjusted) range and updates <paramref name="oldTotalsRowNumber"/>.
    /// </summary>
    private IXLRange AdjustTotalsRowPosition(IXLRange range, int totalsRowChanged, ref int oldTotalsRowNumber)
    {
        if (totalsRowChanged < 0)
        {
            range.Rows(r => r.RowNumber().Equals(TotalsRow()!.RowNumber() + totalsRowChanged)).Single()
                .InsertRowsAbove(1);
            range = Worksheet.Range(range.FirstCell(), range.LastCell().CellAbove());
            oldTotalsRowNumber++;
        }
        else if (totalsRowChanged > 0)
        {
            TotalsRow()!.RowBelow(totalsRowChanged + 1).InsertRowsAbove(1);
            TotalsRow()!.AsRange().Delete(XLShiftDeletedCells.ShiftCellsUp);
        }

        return range;
    }

    /// <summary>
    /// Reads totals row label values for newly added headers and, when the totals row moved,
    /// relocates existing label text from the old row to the new one.
    /// </summary>
    private void UpdateTotalsRowLabels(HashSet<string> newHeaders, int totalsRowChanged, int oldTotalsRowNumber)
    {
        foreach (var f in LastReadFieldNames.Values)
        {
            var c = TotalsRow()!.Cell(f.Index + 1);
            if (!c.IsEmpty() && newHeaders.Contains(f.Name))
                f.TotalsRowLabel = c.GetFormattedString();
        }

        if (totalsRowChanged != 0)
            RelocateTotalsRowLabels(oldTotalsRowNumber);
    }

    /// <summary>
    /// After the totals row position has changed, updates each field's formula and moves
    /// label text from the old totals row to the new one.
    /// </summary>
    private void RelocateTotalsRowLabels(int oldTotalsRowNumber)
    {
        foreach (var f in LastReadFieldNames.Values.Cast<XLTableField>())
        {
            f.UpdateTableFieldTotalsRowFormula();
            var c = TotalsRow()!.Cell(f.Index + 1);

            if (!string.IsNullOrWhiteSpace(f.TotalsRowLabel))
            {
                // Remove the label from the previous totals row
                var oldTotalsCell = Worksheet.Cell(oldTotalsRowNumber, f.Column.ColumnNumber());
                if (oldTotalsCell.Value.Equals(f.TotalsRowLabel))
                    oldTotalsCell.Value = Blank.Value;
            }

            if (!string.IsNullOrEmpty(f.TotalsRowLabel))
                c.SetValue(f.TotalsRowLabel);
        }
    }

    public IXLTable SetEmphasizeFirstColumn()
    {
        EmphasizeFirstColumn = true;
        return this;
    }

    public IXLTable SetEmphasizeFirstColumn(bool value)
    {
        EmphasizeFirstColumn = value;
        return this;
    }

    public IXLTable SetEmphasizeLastColumn()
    {
        EmphasizeLastColumn = true;
        return this;
    }

    public IXLTable SetEmphasizeLastColumn(bool value)
    {
        EmphasizeLastColumn = value;
        return this;
    }

    public IXLTable SetShowRowStripes()
    {
        ShowRowStripes = true;
        return this;
    }

    public IXLTable SetShowRowStripes(bool value)
    {
        ShowRowStripes = value;
        return this;
    }

    public IXLTable SetShowColumnStripes()
    {
        ShowColumnStripes = true;
        return this;
    }

    public IXLTable SetShowColumnStripes(bool value)
    {
        ShowColumnStripes = value;
        return this;
    }

    public IXLTable SetShowTotalsRow()
    {
        ShowTotalsRow = true;
        return this;
    }

    public IXLTable SetShowTotalsRow(bool value)
    {
        ShowTotalsRow = value;
        return this;
    }

    public IXLTable SetShowAutoFilter()
    {
        ShowAutoFilter = true;
        return this;
    }

    public IXLTable SetShowAutoFilter(bool value)
    {
        ShowAutoFilter = value;
        return this;
    }

    public new IXLRange Sort(string columnsToSortBy, XLSortOrder sortOrder = XLSortOrder.Ascending,
        bool matchCase = false, bool ignoreBlanks = true)
    {
        var toSortBy = new StringBuilder();
        foreach (var coPairTrimmed in columnsToSortBy.Split(',').Select(coPair => coPair.Trim()))
        {
            SplitSortPair(coPairTrimmed, sortOrder, out var coString, out var order);

            if (!int.TryParse(coString, out var co))
                co = Field(coString).Index + 1;

            if (toSortBy.Length > 0)
                toSortBy.Append(',');

            toSortBy.Append(co);
            toSortBy.Append(' ');
            toSortBy.Append(order);
        }

        return DataRange!.Sort(toSortBy.ToString(), sortOrder, matchCase, ignoreBlanks);
    }

    /// <summary>
    /// Split one "column order" entry of a sort specification; an entry without an order takes
    /// <paramref name="sortOrder"/>.
    /// </summary>
    private static void SplitSortPair(string coPairTrimmed, XLSortOrder sortOrder, out string coString,
        out string order)
    {
        if (coPairTrimmed.Contains(' '))
        {
            var pair = coPairTrimmed.Split(' ');
            coString = pair[0];
            order = pair[1];
        }
        else
        {
            coString = coPairTrimmed;
            order = sortOrder == XLSortOrder.Ascending ? "ASC" : "DESC";
        }
    }

    public new IXLTable Clear(XLClearOptions clearOptions = XLClearOptions.All)
    {
        base.Clear(clearOptions);
        return this;
    }

    IXLAutoFilter IXLTable.AutoFilter => AutoFilter;

    #endregion IXLTable Members

    [MemberNotNull(nameof(Theme))]
    private void InitializeValues(bool setAutofilter)
    {
        ShowRowStripes = true;
        _showHeaderRow = true;
        Theme = XLTableTheme.TableStyleMedium2;
        if (setAutofilter)
            InitializeAutoFilter();

        // No row is inserted for a table of one row: Table(XLRange, ...) has already made room for
        // the data row below a header, and a table loaded without a header row is one row of data.
    }

    public void InitializeAutoFilter()
    {
        ShowAutoFilter = true;
    }

    internal void OnAddedToTables()
    {
        _uniqueNames = [];

        // The first row of a table without a header row holds data, and its empty cells stay empty.
        if (!_showHeaderRow)
            return;

        var co = 1;
        foreach (var c in Row(1).Cells())
        {
            // Be careful here. Fields names may actually be whitespace, but not empty
            if (c.IsEmpty(XLCellsUsedOptions.Contents))
                ((XLCell)c).SetValue(GetUniqueName(DefaultColumnPrefix, co, true), false, false);
            _uniqueNames.Add(c.GetString());
            co++;
        }
    }

    private static Dictionary<string, IXLTableField> CreateFieldNames()
    {
        return new Dictionary<string, IXLTableField>(StringComparer.CurrentCultureIgnoreCase);
    }

    private string GetUniqueName(string originalName, int initialOffset, bool enforceOffset)
    {
        var name = string.Concat(originalName, enforceOffset ? initialOffset.ToInvariantString() : string.Empty);
        if (_uniqueNames?.Contains(name) ?? false)
        {
            var i = initialOffset;
            name = originalName + i.ToInvariantString();
            while (_uniqueNames.Contains(name))
            {
                i++;
                name = originalName + i.ToInvariantString();
            }
        }

        return name;
    }

    /// <summary>The name of a column whose header was emptied. A column always has one, as in Excel.</summary>
    private string GetUnusedFieldName(int index)
    {
        var number = index + 1;
        while (LastReadFieldNames.ContainsKey(DefaultColumnPrefix + number.ToInvariantString()))
            number++;

        return DefaultColumnPrefix + number.ToInvariantString();
    }

    public int GetFieldIndex(string name)
    {
        // There is a discrepancy in the way headers with line breaks are stored.
        // The entry in the table definition will contain \r\n,
        // but the shared string value of the actual cell will contain only \n
        name = name.Replace("\r\n", "\n");
        return FieldNames.TryGetValue(name, out var tableField)
            ? tableField.Index
            : throw new ArgumentOutOfRangeException("The header row doesn't contain field name '" + name + "'.");
    }

    private bool _showHeaderRow;

    /// <summary>
    /// Sets <see cref="ShowHeaderRow"/> without performing structural row operations.
    /// Use during load or copy where the table range already has the correct shape.
    /// </summary>
    internal void HydrateShowHeaderRow(bool value) => _showHeaderRow = value;

    /// <summary>
    /// Sets <see cref="ShowTotalsRow"/> without performing structural row operations.
    /// Use during load or copy where the table range already has the correct shape.
    /// </summary>
    internal void HydrateShowTotalsRow(bool value) => _showTotalsRow = value;

    public bool ShowHeaderRow
    {
        get => _showHeaderRow;
        set
        {
            if (_showHeaderRow == value) return;

            if (_showHeaderRow)
                HideHeaderRow();
            else
                ShowHeaderRowAndExpand();

            _showHeaderRow = value;

            // Invalidate fields' columns
            Fields.Cast<XLTableField>().ForEach(f => f.Column = null!);

            OnReferencesChanged();
        }
    }

    /// <summary>
    /// Saves current header cell values to <see cref="_uniqueNames"/>, clears the header row,
    /// and shrinks the table range by one row from the top.
    /// </summary>
    private void HideHeaderRow()
    {
        var headersRow = HeadersRow()!;
        _uniqueNames = [];
        var co = 1;
        foreach (var c in headersRow.Cells())
        {
            if (string.IsNullOrWhiteSpace(c.GetString()))
                c.Value = GetUniqueName(DefaultColumnPrefix, co, true);
            _uniqueNames.Add(c.GetString());
            co++;
        }

        headersRow.Clear();
        RangeAddress = new XLRangeAddress(
            new XLAddress(Worksheet, RangeAddress.FirstAddress.RowNumber + 1,
                RangeAddress.FirstAddress.ColumnNumber,
                RangeAddress.FirstAddress.FixedRow,
                RangeAddress.FirstAddress.FixedColumn),
            RangeAddress.LastAddress);
    }

    /// <summary>
    /// Expands the table range by one row at the top (reusing an empty row or inserting a new one)
    /// and writes the current field names into the new header row.
    /// </summary>
    private void ShowHeaderRowAndExpand()
    {
        var asRange = Worksheet.Range(
            RangeAddress.FirstAddress.RowNumber - 1,
            RangeAddress.FirstAddress.ColumnNumber,
            RangeAddress.LastAddress.RowNumber,
            RangeAddress.LastAddress.ColumnNumber);
        var firstRow = asRange.FirstRow()!;
        IXLRangeRow rangeRow;

        if (firstRow.IsEmpty(XLCellsUsedOptions.All))
        {
            rangeRow = firstRow;
            RangeAddress = new XLRangeAddress(
                new XLAddress(Worksheet,
                    RangeAddress.FirstAddress.RowNumber - 1,
                    RangeAddress.FirstAddress.ColumnNumber,
                    RangeAddress.FirstAddress.FixedRow,
                    RangeAddress.FirstAddress.FixedColumn),
                RangeAddress.LastAddress);
        }
        else
        {
            var fAddress = RangeAddress.FirstAddress;
            rangeRow = firstRow.InsertRowsBelow(1, false).First();
            RangeAddress = new XLRangeAddress(fAddress, RangeAddress.LastAddress);
        }

        var co = 1;
        foreach (var name in Fields.Select(f => f.Name))
        {
            rangeRow.Cell(co).SetValue(name);
            co++;
        }
    }

    public IXLTable SetShowHeaderRow()
    {
        return SetShowHeaderRow(true);
    }

    public IXLTable SetShowHeaderRow(bool value)
    {
        ShowHeaderRow = value;
        return this;
    }

    /// <summary>
    /// Moves the table's first row up to <paramref name="firstRow"/> when that row lies above the
    /// table, and its last row down to <paramref name="lastRow"/> when that row lies below it.
    /// Rows already inside the table leave the table as it is.
    /// </summary>
    internal void ExpandToCoverRows(int firstRow, int lastRow)
    {
        var first = RangeAddress.FirstAddress;
        var last = RangeAddress.LastAddress;
        if (firstRow >= first.RowNumber && lastRow <= last.RowNumber)
            return;

        RangeAddress = new XLRangeAddress(
            new XLAddress(Worksheet, Math.Min(firstRow, first.RowNumber),
                first.ColumnNumber,
                first.FixedRow,
                first.FixedColumn),
            new XLAddress(Worksheet, Math.Max(lastRow, last.RowNumber),
                last.ColumnNumber,
                last.FixedRow,
                last.FixedColumn));
    }

    public override XLRangeColumn Column(int columnNumber)
    {
        var column = base.Column(columnNumber);
        column.Table = this;
        return column;
    }

    public override XLRangeColumn Column(string columnLetter)
    {
        var column = base.Column(columnLetter);
        column.Table = this;
        return column;
    }

    public override IXLRangeColumns Columns(int firstColumn, int lastColumn)
    {
        var columns = base.Columns(firstColumn, lastColumn);
        columns.Cast<XLRangeColumn>().ForEach(column => column.Table = this);
        return columns;
    }

    public override IXLRangeColumns Columns(Func<IXLRangeColumn, bool>? predicate = null)
    {
        var columns = base.Columns(predicate);
        columns.Cast<XLRangeColumn>().ForEach(column => column.Table = this);
        return columns;
    }

    public override IXLRangeColumns Columns(string columns)
    {
        var cols = base.Columns(columns);
        cols.Cast<XLRangeColumn>().ForEach(column => column.Table = this);
        return cols;
    }

    public override IXLRangeColumns Columns(string firstColumn, string lastColumn)
    {
        var columns = base.Columns(firstColumn, lastColumn);
        columns.Cast<XLRangeColumn>().ForEach(column => column.Table = this);
        return columns;
    }

    internal override XLRangeColumns ColumnsUsed(XLCellsUsedOptions options,
        Func<IXLRangeColumn, bool>? predicate = null)
    {
        var columns = base.ColumnsUsed(options, predicate);
        columns.Cast<XLRangeColumn>().ForEach(column => column.Table = this);
        return columns;
    }

    internal override XLRangeColumns ColumnsUsed(Func<IXLRangeColumn, bool>? predicate = null)
    {
        var columns = base.ColumnsUsed(predicate);
        columns.Cast<XLRangeColumn>().ForEach(column => column.Table = this);
        return columns;
    }

    IXLPivotTable IXLRangeBase.CreatePivotTable(IXLCell targetCell, string name)
    {
        return CreatePivotTable(targetCell, name);
    }

    private new XLPivotTable CreatePivotTable(IXLCell targetCell, string name)
    {
        return (XLPivotTable)targetCell.Worksheet.PivotTables.Add(name, targetCell, this);
    }

    public IEnumerable<dynamic> AsDynamicEnumerable()
    {
        foreach (var row in DataRange!.Rows())
        {
            dynamic expando = new ExpandoObject();
            foreach (var f in Fields)
            {
                var value = row.Cell(f.Index + 1).Value;
                // ExpandoObject supports IDictionary so we can extend it like this
                var expandoDict = (IDictionary<string, object>)expando;
                expandoDict[f.Name] = value;
            }

            yield return expando;
        }
    }

    public DataTable AsNativeDataTable()
    {
        var table = new DataTable(Name);

        foreach (var f in Fields.Cast<XLTableField>())
            table.Columns.Add(f.Name, NativeColumnType(f));

        foreach (var row in DataRange!.Rows())
        {
            var dr = table.NewRow();

            foreach (var f in Fields)
            {
                dr[f.Name] = row.Cell(f.Index + 1).Value.ToObject();
            }

            table.Rows.Add(dr);
        }

        return table;
    }

    /// <summary>
    /// The <see cref="DataTable"/> column type for <paramref name="f"/>: the type of its first data
    /// cell when every cell has the same type, otherwise <see cref="object"/>.
    /// </summary>
    [return: DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicFields | DynamicallyAccessedMemberTypes.PublicProperties)]
    private Type NativeColumnType(XLTableField f)
    {
        var type = typeof(object);
        if (!f.IsConsistentDataType())
            return type;

        var c = f.Column.Cells().Skip(ShowHeaderRow ? 1 : 0).First();
        return c.DataType switch
        {
            XLDataType.Text => typeof(string),
            XLDataType.Boolean => typeof(bool),
            XLDataType.DateTime => typeof(DateTime),
            XLDataType.TimeSpan => typeof(TimeSpan),
            XLDataType.Number => typeof(double),
            _ => type
        };
    }

    public IXLTable CopyTo(IXLWorksheet targetSheet)
    {
        return CopyTo((XLWorksheet)targetSheet);
    }

    internal IXLTable CopyTo(XLWorksheet targetSheet, bool copyData = true)
    {
        if (targetSheet == Worksheet)
            throw new InvalidOperationException("Cannot copy table to the worksheet it already belongs to.");

        var targetRange = targetSheet.Range(RangeAddress.WithoutWorksheet());

        // Before any cell is written, so a copy that is refused leaves the target as it was.
        targetSheet.CheckRangeNotOverlappingOtherEntities(targetRange);

        // The whole table, not its used range: the copy clears the target first, and the first row
        // or column of a table without a header row can be empty (#756).
        if (copyData)
            AsRange().CopyTo(targetRange);
        else if (ShowHeaderRow)
            HeadersRow()!.CopyTo(targetRange.FirstRow()!);

        XLTable newTable;
        if (ShowHeaderRow)
            newTable = (XLTable)targetSheet.Table(targetRange, Name, true, validateOverlap: false);
        else
        {
            // Not through Table, which makes the first row a header: it names the row's empty cells
            // after the fields, and puts a row below a table of one row (#756).
            newTable = targetSheet.LoadTableWithoutHeaderRow(targetRange, Name);
            newTable.AddFields(Fields.Select(f => f.Name));
        }

        newTable.RelId = null;
        newTable.EmphasizeFirstColumn = EmphasizeFirstColumn;
        newTable.EmphasizeLastColumn = EmphasizeLastColumn;
        newTable.ShowRowStripes = ShowRowStripes;
        newTable.ShowColumnStripes = ShowColumnStripes;
        newTable.ShowAutoFilter = ShowAutoFilter;
        newTable.Theme = Theme;
        newTable.HydrateShowTotalsRow(ShowTotalsRow);

        var fieldCount = ColumnCount();
        for (var f = 0; f < fieldCount; f++)
        {
            var tableField = (XLTableField)newTable.Field(f);
            var tField = (XLTableField)Field(f);
            tableField.Index = tField.Index;
            tableField.Name = tField.Name;
            tableField.CopyTotalsFrom(tField);
        }

        // The table joined its sheet before it had its totals row and its fields.
        newTable.OnReferencesChanged();
        return newTable;
    }

    #region Append and replace data

    [RequiresUnreferencedCode("Reads the public fields and properties of the item type by reflection, which trimming can remove.")]
    [RequiresDynamicCode("Builds arrays of the items' runtime types, which native AOT cannot always precompile.")]
    public IXLRange? AppendData(IEnumerable data, bool propagateExtraColumns = false)
    {
        return AppendData(data, transpose: false, propagateExtraColumns: propagateExtraColumns);
    }

    [RequiresUnreferencedCode("Reads the public fields and properties of the item type by reflection, which trimming can remove.")]
    [RequiresDynamicCode("Builds arrays of the items' runtime types, which native AOT cannot always precompile.")]
    public IXLRange? AppendData(IEnumerable data, bool transpose, bool propagateExtraColumns)
    {
        ArgumentNullException.ThrowIfNull(data);
        var castedData = data.Cast<object>().ToArray();
        if (castedData.Length == 0 || data is string)
            return null;

        var numberOfNewRows = castedData.Length;

        var lastRowOfOldRange = DataRange!.LastRow()!;
        lastRowOfOldRange.InsertRowsBelow(numberOfNewRows);
        Fields.Cast<XLTableField>().ForEach(f => f.Column = null!);

        var insertedRange = lastRowOfOldRange.RowBelow().FirstCell().InsertData(castedData, transpose)!;

        PropagateExtraColumns(insertedRange.ColumnCount(), lastRowOfOldRange.RowNumber());

        return insertedRange;
    }

    [UnconditionalSuppressMessage("Trimming", "IL2026", Justification = "Every item is a DataRow, which is read through DataTableReader and never reaches the reflection-based readers.")]
    [UnconditionalSuppressMessage("AOT", "IL3050", Justification = "Every item is a DataRow, which is read through DataTableReader and never reaches the reflection-based readers.")]
    public IXLRange? AppendData(DataTable dataTable, bool propagateExtraColumns = false)
    {
        return AppendData(dataTable.Rows.Cast<DataRow>());
    }

    [RequiresUnreferencedCode("Reads the public fields and properties of the item type by reflection, which trimming can remove.")]
    [RequiresDynamicCode("Builds arrays of the items' runtime types, which native AOT cannot always precompile.")]
    public IXLRange? AppendData<T>(IEnumerable<T> data)
    {
        ArgumentNullException.ThrowIfNull(data);
        var materializedData = data.ToArray();
        if (materializedData.Length == 0)
            return null;

        var lastRowOfOldRange = DataRange!.LastRow()!;
        lastRowOfOldRange.InsertRowsBelow(materializedData.Length);
        Fields.Cast<XLTableField>().ForEach(f => f.Column = null!);

        var insertedRange = lastRowOfOldRange.RowBelow().FirstCell().InsertData(materializedData)!;

        PropagateExtraColumns(insertedRange.ColumnCount(), lastRowOfOldRange.RowNumber());

        return insertedRange;
    }

    [RequiresUnreferencedCode("Reads the public fields and properties of the item type by reflection, which trimming can remove.")]
    [RequiresDynamicCode("Builds arrays of the items' runtime types, which native AOT cannot always precompile.")]
    public IXLRange ReplaceData(IEnumerable data, bool propagateExtraColumns = false)
    {
        return ReplaceData(data, transpose: false, propagateExtraColumns: propagateExtraColumns);
    }

    [RequiresUnreferencedCode("Reads the public fields and properties of the item type by reflection, which trimming can remove.")]
    [RequiresDynamicCode("Builds arrays of the items' runtime types, which native AOT cannot always precompile.")]
    public IXLRange ReplaceData(IEnumerable data, bool transpose, bool propagateExtraColumns)
    {
        ArgumentNullException.ThrowIfNull(data);
        var castedData = data.Cast<object>().ToArray();
        if (castedData.Length == 0 || data is string)
            throw new InvalidOperationException("Cannot replace table data with empty enumerable.");

        var firstDataRowNumber = DataRange!.FirstRow()!.RowNumber();
        var lastDataRowNumber = DataRange.LastRow()!.RowNumber();

        // Resize table
        var sizeDifference = castedData.Length - DataRange.RowCount();
        switch (sizeDifference)
        {
            case > 0:
                DataRange.LastRow()!.InsertRowsBelow(sizeDifference);
                break;
            case < 0:
                DataRange.Rows
                    (
                        lastDataRowNumber + sizeDifference + 1 - firstDataRowNumber + 1,
                        lastDataRowNumber - firstDataRowNumber + 1
                    )
                    .Delete();

                // No propagation needed when reducing the number of rows
                propagateExtraColumns = false;
                break;
        }

        if (sizeDifference != 0)
            // Invalidate table fields' columns
            Fields.Cast<XLTableField>().ForEach(f => f.Column = null!);

        var replacedRange = DataRange.FirstCell().InsertData(castedData, transpose)!;

        if (propagateExtraColumns)
            PropagateExtraColumns(replacedRange.ColumnCount(), lastDataRowNumber);

        return replacedRange;
    }

    [UnconditionalSuppressMessage("Trimming", "IL2026", Justification = "Every item is a DataRow, which is read through DataTableReader and never reaches the reflection-based readers.")]
    [UnconditionalSuppressMessage("AOT", "IL3050", Justification = "Every item is a DataRow, which is read through DataTableReader and never reaches the reflection-based readers.")]
    public IXLRange ReplaceData(DataTable dataTable, bool propagateExtraColumns = false)
    {
        return ReplaceData(dataTable.Rows.Cast<DataRow>(), propagateExtraColumns: propagateExtraColumns);
    }

    [RequiresUnreferencedCode("Reads the public fields and properties of the item type by reflection, which trimming can remove.")]
    [RequiresDynamicCode("Builds arrays of the items' runtime types, which native AOT cannot always precompile.")]
    public IXLRange ReplaceData<T>(IEnumerable<T> data, bool propagateExtraColumns = false)
    {
        ArgumentNullException.ThrowIfNull(data);
        var materializedData = data.ToArray();
        if (materializedData.Length == 0 || data is string)
            throw new InvalidOperationException("Cannot replace table data with empty enumerable.");

        var firstDataRowNumber = DataRange!.FirstRow()!.RowNumber();
        var lastDataRowNumber = DataRange.LastRow()!.RowNumber();

        // Resize table
        var sizeDifference = materializedData.Length - DataRange.RowCount();
        switch (sizeDifference)
        {
            case > 0:
                DataRange.LastRow()!.InsertRowsBelow(sizeDifference);
                break;
            case < 0:
                DataRange.Rows
                    (
                        lastDataRowNumber + sizeDifference + 1 - firstDataRowNumber + 1,
                        lastDataRowNumber - firstDataRowNumber + 1
                    )
                    .Delete();

                // No propagation needed when reducing the number of rows
                propagateExtraColumns = false;
                break;
        }

        if (sizeDifference != 0)
            // Invalidate table fields' columns
            Fields.Cast<XLTableField>().ForEach(f => f.Column = null!);

        var replacedRange = DataRange.FirstCell().InsertData(materializedData)!;

        if (propagateExtraColumns)
            PropagateExtraColumns(replacedRange.ColumnCount(), lastDataRowNumber);

        return replacedRange;
    }

    private void PropagateExtraColumns(int numberOfNonExtraColumns, int previousLastDataRow)
    {
        for (var i = numberOfNonExtraColumns; i < Fields.Count(); i++)
        {
            var field = Field(i);

            var cell = Worksheet.Cell(previousLastDataRow, field.Column.ColumnNumber());
            field.Column.Cells(c => c.Address.RowNumber > previousLastDataRow)
                .ForEach(c =>
                {
                    if (cell.HasFormula)
                        c.FormulaR1C1 = cell.FormulaR1C1;
                    else
                        c.Value = cell.Value;
                });
        }
    }

    /// <summary>
    /// Update headers fields and totals fields by data from the cells. Do not add new fields or names.
    /// </summary>
    /// <param name="refreshArea">Area that contains cells with changed values that might affect header and totals fields.</param>
    internal void RefreshFieldsFromCells(Area refreshArea)
    {
        var tableArea = Area;

        if (ShowTotalsRow)
            RefreshFieldsInRow(tableArea.SliceFromBottom(1), refreshArea,
                (field, text) => field.TotalsRowLabel = text);

        if (ShowHeaderRow)
            RefreshFieldsInRow(tableArea.SliceFromTop(1), refreshArea,
                (field, text) => field.Name = text.Length > 0 ? text : GetUnusedFieldName(field.Index));
    }

    /// <summary>
    /// For each column in the intersection of <paramref name="row"/> and <paramref name="refreshArea"/>,
    /// reads the cell value and applies it as text to the corresponding field via <paramref name="applyValue"/>.
    /// Excel always stores header and totals row values as text, so the string conversion is intentional.
    /// </summary>
    private void RefreshFieldsInRow(Area row, Area refreshArea,
        Action<IXLTableField, string> applyValue)
    {
        var intersection = row.Intersect(refreshArea);
        if (intersection is null) return;

        var rowNumber = row.TopRow;
        var valueSlice = Worksheet.Internals.CellsCollection.ValueSlice;
        for (var column = intersection.Value.LeftColumn; column <= intersection.Value.RightColumn; ++column)
        {
            var fieldIndex = column - row.LeftColumn;
            var field = Field(fieldIndex);
            var value = valueSlice.GetCellValue(new Point(rowNumber, column));
            applyValue(field, value.ToString(CultureInfo.CurrentCulture));
        }
    }

    #endregion Append and replace data
}
