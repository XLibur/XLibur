using System;
using System.Buffers;
using System.Collections;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Linq;
using XLibur.Excel.Coordinates;

namespace XLibur.Excel;

internal sealed class XLHyperlinks : IXLHyperlinks, ISheetListener
{
    private readonly XLWorksheet _worksheet;
    private readonly Dictionary<Area, XLHyperlink> _hyperlinks = new();

    private delegate (bool Success, Area? RepositionedArea) RepositionFunc(Area hyperlinkArea);

    internal XLHyperlinks(XLWorksheet worksheet)
    {
        _worksheet = worksheet;
    }

    internal string WorksheetName => _worksheet.Name;

    #region ISheetListener

    // The edit arrives as an `in` parameter, which a lambda cannot capture, so each handler copies
    // the one field it needs to a local first. The bodies are otherwise unchanged.
    void ISheetListener.OnInsertAreaAndShiftDown(in SheetEdit edit)
    {
        var area = edit.Area;
        RepositionOnChange(edit.Sheet, hyperlinkArea =>
        {
            var success = hyperlinkArea.TryInsertAreaAndShiftDown(area, out var newHlArea);
            return (success, newHlArea);
        });
    }

    void ISheetListener.OnInsertAreaAndShiftRight(in SheetEdit edit)
    {
        var area = edit.Area;
        RepositionOnChange(edit.Sheet, hyperlinkArea =>
        {
            var success = hyperlinkArea.TryInsertAreaAndShiftRight(area, out var newHlArea);
            return (success, newHlArea);
        });
    }

    void ISheetListener.OnDeleteAreaAndShiftLeft(in SheetEdit edit)
    {
        var deletedRange = edit.Area;
        RepositionOnChange(edit.Sheet, hyperlinkArea =>
        {
            var success = hyperlinkArea.TryDeleteAreaAndShiftLeft(deletedRange, out var newHlArea);
            return (success, newHlArea);
        });
    }

    void ISheetListener.OnDeleteAreaAndShiftUp(in SheetEdit edit)
    {
        var deletedRange = edit.Area;
        RepositionOnChange(edit.Sheet, hyperlinkArea =>
        {
            var success = hyperlinkArea.TryDeleteAreaAndShiftUp(deletedRange, out var newHlArea);
            return (success, newHlArea);
        });
    }

    private void RepositionOnChange(XLWorksheet sheet, RepositionFunc reposition)
    {
        if (sheet == _worksheet)
            Reposition(reposition);
    }

    #endregion ISheetListener

    /// <summary>
    /// A sort moves cell contents without a sheet edit, so it moves the links of the sorted area
    /// itself. <paramref name="newPosition"/> maps a row (or column) of the area before the sort to
    /// where its contents are after it.
    /// </summary>
    internal void RepositionSorted(Area sortRange, bool sortsRows, Func<int, int> newPosition)
    {
        Reposition(hyperlinkArea =>
        {
            var point = hyperlinkArea.FirstPoint;
            if (!sortRange.Contains(point))
                return (false, null);

            var moved = sortsRows
                ? new Point(newPosition(point.Row), point.Column)
                : new Point(point.Row, newPosition(point.Column));
            return (true, new Area(moved));
        });
    }

    private void Reposition(RepositionFunc reposition)
    {
        if (_hyperlinks.Count == 0)
            return;

        var moves = ArrayPool<(Area From, Area? To, XLHyperlink Hyperlink)>.Shared.Rent(_hyperlinks.Count);
        try
        {
            var count = 0;
            foreach (var (hyperlinkArea, hyperlink) in _hyperlinks)
            {
                var (success, newHlArea) = reposition(hyperlinkArea);
                if (success && hyperlinkArea != newHlArea)
                    moves[count++] = (hyperlinkArea, newHlArea, hyperlink);
            }

            // A link can land on a cell whose own link is moving away, so every moved link leaves
            // before any arrives.
            for (var i = 0; i < count; i++)
                _hyperlinks.Remove(moves[i].From);

            for (var i = 0; i < count; i++)
            {
                if (moves[i].To is { } to)
                    _hyperlinks.Add(to, moves[i].Hyperlink);
                else
                    moves[i].Hyperlink.Container = null;
            }
        }
        finally
        {
            ArrayPool<(Area From, Area? To, XLHyperlink Hyperlink)>.Shared.Return(moves, clearArray: true);
        }
    }

    public IEnumerator<XLHyperlink> GetEnumerator()
    {
        return _hyperlinks.Values.GetEnumerator();
    }

    IEnumerator IEnumerable.GetEnumerator()
    {
        return GetEnumerator();
    }

    /// <inheritdoc />
    public bool Delete(XLHyperlink hyperlink)
    {
        if (!TryGet(hyperlink, out var range))
            return false;

        Clear(range.Value);
        ClearHyperlinkStyle(range.Value);
        return true;
    }

    /// <inheritdoc />
    public bool Delete(IXLAddress address)
    {
        var point = Point.FromAddress(address);
        if (Clear(point))
        {
            ClearHyperlinkStyle(point);
            return true;
        }

        return false;
    }

    /// <inheritdoc />
    public XLHyperlink Get(IXLAddress address)
    {
        return _hyperlinks[Point.FromAddress(address)];
    }

    /// <inheritdoc />
    public bool TryGet(IXLAddress address, out XLHyperlink hyperlink)
    {
        return _hyperlinks.TryGetValue(Point.FromAddress(address), out hyperlink!);
    }

    /// <summary>
    /// Add a hyperlink. Doesn't modify style, unlike public API.
    /// </summary>
    internal void Add(Area range, XLHyperlink hyperlink)
    {
        ThrowIfAttached(hyperlink);
        _hyperlinks.Remove(range);
        _hyperlinks.Add(range, hyperlink);
        hyperlink.Container = this;
    }

    /// <summary>
    /// A hyperlink belongs to at most one cell, because <see cref="XLHyperlink.Cell"/> and
    /// <see cref="Delete(XLHyperlink)"/> look up a single cell.
    /// </summary>
    internal void ThrowIfAttached(XLHyperlink hyperlink)
    {
        if (hyperlink.Container is null)
            return;

        throw new InvalidOperationException(hyperlink.Container == this
            ? "Hyperlink is attached to another cell. Either remove it from the original cell or create a new hyperlink."
            : "Hyperlink is attached to a different worksheet. Either remove it from the original worksheet or create a new hyperlink.");
    }

    internal bool TryGet(Area range, [NotNullWhen(true)] out XLHyperlink? hyperlink)
    {
        return _hyperlinks.TryGetValue(range, out hyperlink);
    }

    /// <summary>
    /// Remove a hyperlink. Doesn't modify style, unlike public API.
    /// </summary>
    internal bool Clear(Area range)
    {
        if (_hyperlinks.Remove(range, out var hyperlink))
        {
            hyperlink.Container = null;
            return true;
        }

        return false;
    }

    internal XLCell? GetCell(XLHyperlink hyperlink)
    {
        if (!TryGet(hyperlink, out var range))
            return null;

        return new XLCell(_worksheet, range.Value.FirstPoint);
    }

    private bool TryGet(XLHyperlink hyperlink, [NotNullWhen(true)] out Area? range)
    {
        var ranges = _hyperlinks
            .Where(x => x.Value == hyperlink)
            .Select(x => x.Key)
            .ToList();
        if (ranges.Count == 0)
        {
            range = null;
            return false;
        }

        range = ranges.Single();
        return true;
    }

    private void ClearHyperlinkStyle(Area range)
    {
        var sheetColor = _worksheet.StyleValue.Font.FontColor;
        var sheetUnderline = _worksheet.StyleValue.Font.Underline;
        foreach (var point in range)
        {
            var cell = _worksheet.GetCell(point);
            if (cell is null)
                continue;

            if (cell.Style.Font.FontColor.Equals(XLColor.FromTheme(XLThemeColor.Hyperlink)))
                cell.Style.Font.FontColor = sheetColor;

            cell.Style.Font.Underline = sheetUnderline;
        }
    }
}
