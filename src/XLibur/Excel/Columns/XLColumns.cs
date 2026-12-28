using System.Collections;
using System.Collections.Generic;
using System.Linq;
using XLibur.Excel.Coordinates;
using XLibur.Extensions;

namespace XLibur.Excel;

internal sealed class XLColumns : XLStyleHolderBase, IXLColumns, IXLStylized
{
    private readonly List<XLColumn> _columnsCollection = [];
    private readonly XLWorksheet? _worksheet;

    private bool IsMaterialized => _lazyEnumerable == null;

    private IEnumerable<XLColumn>? _lazyEnumerable;

    private IEnumerable<XLColumn> Columns => _lazyEnumerable ?? _columnsCollection.AsEnumerable();

    /// <summary>
    /// Create a new instance of <see cref="XLColumns"/>.
    /// </summary>
    /// <param name="worksheet">If worksheet is specified it means that the created instance represents
    /// all columns on a worksheet, so changing its width will affect all columns.</param>
    /// <param name="defaultStyle">Default style to use when initializing child entries.</param>
    /// <param name="lazyEnumerable">A predefined enumerator of <see cref="XLColumn"/> to support lazy initialization.</param>
    public XLColumns(XLWorksheet? worksheet, XLStyleValue? defaultStyle = null,
        IEnumerable<XLColumn>? lazyEnumerable = null)
        : base(defaultStyle)
    {
        _worksheet = worksheet;
        _lazyEnumerable = lazyEnumerable;
    }

    #region IXLColumns Members

    public IEnumerator<IXLColumn> GetEnumerator()
    {
        return Columns.Cast<IXLColumn>().OrderBy(r => r.ColumnNumber()).GetEnumerator();
    }

    IEnumerator IEnumerable.GetEnumerator()
    {
        return GetEnumerator();
    }

#pragma warning disable S2376 // Write-only properties: intentional batch-set on collection items
    public double Width
    {
        set
        {
            Columns.ForEach(c => c.Width = value);

            if (_worksheet == null) return;

            _worksheet.ColumnWidth = value;
            _worksheet.Internals.ColumnsCollection.ForEach(c => c.Value.Width = value);
        }
    }
#pragma warning restore S2376

    public void Delete()
    {
        if (_worksheet != null)
        {
            _worksheet.Internals.ColumnsCollection.Clear();
            _worksheet.Internals.CellsCollection.Clear();
            _worksheet.Tables.RemoveAllWithCells();
            _worksheet.Workbook.CalcEngine.OnAllCellsCleared(_worksheet);
            return;
        }

        var runsBySheet = GroupColumnNumbersBySheet()
            .Select(kp => ((XLWorksheet)kp.Key, RunsRightToLeft(kp.Value)))
            .ToList();

        // Every run is checked before the first is deleted, so a run that would split an array
        // formula refuses the whole deletion rather than leaving the runs to its right deleted.
        foreach (var (worksheet, runs) in runsBySheet)
        {
            foreach (var (first, last) in runs)
                XLArrayFormulaSplitGuard.EnsureNotSplit(worksheet,
                    new Area(1, first, XLHelper.MaxRowNumber, last), shiftsRows: false, deletes: true);
        }

        foreach (var (worksheet, runs) in runsBySheet)
        {
            foreach (var (first, last) in runs)
            {
                // One delete per run of adjacent columns, so an array formula the run removes whole
                // is not first split by the delete of one of its columns (#1101).
                worksheet.Range(1, first, XLHelper.MaxRowNumber, last).Delete(XLShiftDeletedCells.ShiftCellsLeft);
                for (var c = last; c >= first; c--)
                    worksheet.DeleteColumn(c);
            }
        }
    }

    private static List<(int First, int Last)> RunsRightToLeft(List<int> columnNumbers)
    {
        var columns = columnNumbers.OrderByDescending(c => c).ToList();
        var runs = new List<(int, int)>();
        var i = 0;
        while (i < columns.Count)
        {
            var last = columns[i];
            while (i + 1 < columns.Count && columns[i + 1] == columns[i] - 1)
                i++;

            runs.Add((columns[i], last));
            i++;
        }

        return runs;
    }

    private Dictionary<IXLWorksheet, List<int>> GroupColumnNumbersBySheet()
    {
        var columnsBySheet = new Dictionary<IXLWorksheet, List<int>>();
        foreach (var c in Columns)
        {
            if (!columnsBySheet.TryGetValue(c.Worksheet, out var list))
            {
                list = [];
                columnsBySheet.Add(c.Worksheet, list);
            }

            list.Add(c.ColumnNumber());
        }

        return columnsBySheet;
    }

    public IXLColumns AdjustToContents()
    {
        Columns.ForEach(c => c.AdjustToContents());
        return this;
    }

    public IXLColumns AdjustToContents(int startRow)
    {
        Columns.ForEach(c => c.AdjustToContents(startRow));
        return this;
    }

    public IXLColumns AdjustToContents(int startRow, int endRow)
    {
        Columns.ForEach(c => c.AdjustToContents(startRow, endRow));
        return this;
    }

    public IXLColumns AdjustToContents(double minWidth, double maxWidth)
    {
        Columns.ForEach(c => c.AdjustToContents(minWidth, maxWidth));
        return this;
    }

    public IXLColumns AdjustToContents(int startRow, double minWidth, double maxWidth)
    {
        Columns.ForEach(c => c.AdjustToContents(startRow, minWidth, maxWidth));
        return this;
    }

    public IXLColumns AdjustToContents(int startRow, int endRow, double minWidth, double maxWidth)
    {
        Columns.ForEach(c => c.AdjustToContents(startRow, endRow, minWidth, maxWidth));
        return this;
    }

    public void Hide()
    {
        Columns.ForEach(c => c.Hide());
    }

    public void Unhide()
    {
        Columns.ForEach(c => c.Unhide());
    }

    public void Group()
    {
        Group(false);
    }

    public void Group(int outlineLevel)
    {
        Group(outlineLevel, false);
    }

    public void Group(bool collapse)
    {
        Columns.ForEach(c => c.Group(collapse));
    }

    public void Group(int outlineLevel, bool collapse)
    {
        Columns.ForEach(c => c.Group(outlineLevel, collapse));
    }

    public void Ungroup()
    {
        Ungroup(false);
    }

    public void Ungroup(bool fromAll)
    {
        Columns.ForEach(c => c.Ungroup(fromAll));
    }

    public void Collapse()
    {
        Columns.ForEach(c => c.Collapse());
    }

    public void Expand()
    {
        Columns.ForEach(c => c.Expand());
    }

    public IXLCells Cells() => XLCells.FromRanges(Columns, false, XLCellsUsedOptions.AllContents);

    public IXLCells CellsUsed() => CellsUsed(XLCellsUsedOptions.AllContents);

    public IXLCells CellsUsed(bool includeFormats)
    {
        return CellsUsed(includeFormats
            ? XLCellsUsedOptions.All
            : XLCellsUsedOptions.AllContents);
    }

    public IXLCells CellsUsed(XLCellsUsedOptions options) => XLCells.FromRanges(Columns, true, options);

    /// <summary>
    ///   Adds a vertical page break after this column.
    /// </summary>
    public IXLColumns AddVerticalPageBreaks()
    {
        foreach (var col in Columns)
            col.Worksheet.PageSetup.AddVerticalPageBreak(col.ColumnNumber());
        return this;
    }

    #endregion IXLColumns Members

    #region IXLStylized Members

    protected override IEnumerable<XLStylizedBase> Children
    {
        get
        {
            if (_worksheet != null)
                yield return _worksheet;
            else
            {
                foreach (XLColumn column in Columns)
                    yield return column;
            }
        }
    }

    public override IXLRanges RangesUsed
    {
        get
        {
            var retVal = new XLRanges();
            this.ForEach(c => retVal.Add(c.AsRange()));
            return retVal;
        }
    }

    #endregion IXLStylized Members

    public void Add(XLColumn column)
    {
        Materialize();
        _columnsCollection.Add(column);
    }

    public void CollapseOnly()
    {
        Columns.ForEach(c => c.Collapsed = true);
    }

    public IXLColumns Clear(XLClearOptions clearOptions = XLClearOptions.All)
    {
        if (clearOptions.HasFlag(XLClearOptions.Contents))
            XLArrayFormulaPartGuard.RemoveWholeArrays(Columns);

        Columns.ForEach(c => c.Clear(clearOptions));
        return this;
    }

    public void Select()
    {
        foreach (var range in this)
            range.Select();
    }

    private void Materialize()
    {
        if (IsMaterialized)
            return;

        _columnsCollection.AddRange(Columns);
        _lazyEnumerable = null;
    }
}
