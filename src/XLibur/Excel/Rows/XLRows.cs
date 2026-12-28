using System.Collections;
using System.Collections.Generic;
using System.Linq;
using XLibur.Extensions;

namespace XLibur.Excel.Rows;

internal sealed class XLRows : XLStyleHolderBase, IXLRows, IXLStylized
{
    private readonly List<XLRow> _rowsCollection = [];
    private readonly XLWorksheet? _worksheet;

    private bool IsMaterialized => _lazyEnumerable == null;

    private IEnumerable<XLRow>? _lazyEnumerable;

    private IEnumerable<XLRow> Rows => _lazyEnumerable ?? _rowsCollection.AsEnumerable();

    /// <summary>
    /// Create a new instance of <see cref="XLRows"/>.
    /// </summary>
    /// <param name="worksheet">If worksheet is specified it means that the created instance represents
    /// all rows on a worksheet, so changing its height will affect all rows.</param>
    /// <param name="defaultStyle">Default style to use when initializing child entries.</param>
    /// <param name="lazyEnumerable">A predefined enumerator of <see cref="XLRow"/> to support lazy initialization.</param>
    public XLRows(XLWorksheet? worksheet, XLStyleValue? defaultStyle = null, IEnumerable<XLRow>? lazyEnumerable = null)
        : base(defaultStyle)
    {
        _worksheet = worksheet;
        _lazyEnumerable = lazyEnumerable;
    }

    /// <summary>
    /// The rows from <see cref="ToLastRow"/>, while they are still those rows: the sheet and the first row.
    /// </summary>
    private (XLWorksheet Sheet, int FirstRow)? _toLastRow;

    /// <summary>
    /// The rows from <paramref name="firstRow"/> to the last row of the sheet, made on first use.
    /// </summary>
    internal static XLRows ToLastRow(XLWorksheet sheet, int firstRow) =>
        new(null, sheet.StyleValue,
            Enumerable.Range(firstRow, XLHelper.MaxRowNumber - firstRow + 1).Select(sheet.Row))
        {
            _toLastRow = (sheet, firstRow),
        };

    #region IXLRows Members

    public IEnumerator<IXLRow> GetEnumerator()
    {
        return Rows.Cast<IXLRow>().OrderBy(r => r.RowNumber()).GetEnumerator();
    }

    IEnumerator IEnumerable.GetEnumerator()
    {
        return GetEnumerator();
    }

#pragma warning disable S2376 // Write-only properties: intentional batch-set on collection items
    public double Height
    {
        set
        {
            Rows.ForEach(c => c.Height = value);
            if (_worksheet == null) return;
            _worksheet.RowHeight = value;
            _worksheet.Internals.RowsCollection.ForEach(r => r.Value.Height = value);
        }
    }
#pragma warning restore S2376

    public void Delete()
    {
        if (_worksheet != null)
        {
            _worksheet.Internals.RowsCollection.Clear();
            _worksheet.Internals.CellsCollection.Clear();
            _worksheet.Tables.RemoveAllWithCells();
            _worksheet.Workbook.CalcEngine.OnAllCellsCleared(_worksheet);
        }
        else
        {
            var toDelete = new Dictionary<IXLWorksheet, List<int>>();
            foreach (var r in Rows)
            {
                if (!toDelete.TryGetValue(r.Worksheet, out var list))
                {
                    list = [];
                    toDelete.Add(r.Worksheet, list);
                }

                list.Add(r.RowNumber());
            }

            // One batched delete per sheet rather than one delete per row. The rows need not be
            // contiguous: XLRowBatchDelete folds the whole set into a single row map so the formula
            // pass, which visits every formula in the workbook, runs once instead of once per row.
            foreach (var kp in toDelete)
                XLRowBatchDelete.Delete((XLWorksheet)kp.Key, kp.Value);
        }
    }

    public IXLRows AdjustToContents()
    {
        Rows.ForEach(r => r.AdjustToContents());
        return this;
    }

    public IXLRows AdjustToContents(int startColumn)
    {
        Rows.ForEach(r => r.AdjustToContents(startColumn));
        return this;
    }

    public IXLRows AdjustToContents(int startColumn, int endColumn)
    {
        Rows.ForEach(r => r.AdjustToContents(startColumn, endColumn));
        return this;
    }

    public IXLRows AdjustToContents(double minHeight, double maxHeight)
    {
        Rows.ForEach(r => r.AdjustToContents(minHeight, maxHeight));
        return this;
    }

    public IXLRows AdjustToContents(int startColumn, double minHeight, double maxHeight)
    {
        Rows.ForEach(r => r.AdjustToContents(startColumn, minHeight, maxHeight));
        return this;
    }

    public IXLRows AdjustToContents(int startColumn, int endColumn, double minHeight, double maxHeight)
    {
        Rows.ForEach(r => r.AdjustToContents(startColumn, endColumn, minHeight, maxHeight));
        return this;
    }

    public void Hide() => SetHidden(true);

    public void Unhide() => SetHidden(false);

    private void SetHidden(bool hidden)
    {
        if (_toLastRow is var (sheet, firstRow) && sheet.TrySetHiddenToLastRow(firstRow, hidden))
            return;

        Rows.ForEach(r => r.IsHidden = hidden);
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
        Rows.ForEach(r => r.Group(collapse));
    }

    public void Group(int outlineLevel, bool collapse)
    {
        Rows.ForEach(r => r.Group(outlineLevel, collapse));
    }

    public void Ungroup()
    {
        Ungroup(false);
    }

    public void Ungroup(bool fromAll)
    {
        Rows.ForEach(r => r.Ungroup(fromAll));
    }

    public void Collapse()
    {
        Rows.ForEach(r => r.Collapse());
    }

    public void Expand()
    {
        Rows.ForEach(r => r.Expand());
    }

    public IXLCells Cells() => XLCells.FromRanges(Rows, false, XLCellsUsedOptions.AllContents);

    public IXLCells CellsUsed() => CellsUsed(XLCellsUsedOptions.AllContents);

    public IXLCells CellsUsed(XLCellsUsedOptions options) => XLCells.FromRanges(Rows, true, options);

    public IXLRows AddHorizontalPageBreaks()
    {
        foreach (var row in Rows)
            row.Worksheet.PageSetup.AddHorizontalPageBreak(row.RowNumber());
        return this;
    }

    #endregion IXLRows Members

    #region IXLStylized Members

    protected override IEnumerable<XLStylizedBase> Children
    {
        get
        {
            if (_worksheet != null)
                yield return _worksheet;
            else
            {
                foreach (var row in Rows)
                    yield return row;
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

    public void Add(XLRow row)
    {
        Materialize();
        _rowsCollection.Add(row);
    }

    public IXLRows Clear(XLClearOptions clearOptions = XLClearOptions.All)
    {
        if (clearOptions.HasFlag(XLClearOptions.Contents))
            XLArrayFormulaPartGuard.RemoveWholeArrays(Rows);

        Rows.ForEach(c => c.Clear(clearOptions));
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

        _rowsCollection.AddRange(Rows);
        _lazyEnumerable = null;
        _toLastRow = null;
    }
}
