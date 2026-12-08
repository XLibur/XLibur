using System;
using System.Collections.Generic;
using System.Xml;
using XLibur.Excel.Coordinates;
using XLibur.Excel.IO;
using XLibur.Extensions;
using static XLibur.Excel.IO.OpenXmlConst;
using Element = XLibur.Excel.IO.Utf8SheetDataWriter.Element;

namespace XLibur.Excel.Streaming;

/// <summary>
/// A worksheet being written by an <see cref="XLStreamingWorkbook"/>. Rows are appended in
/// ascending order and serialised immediately; nothing already written can be revisited.
/// </summary>
public sealed class XLStreamingWorksheet
{
    /// <summary>
    /// The digit width a streamed column width is padded for: Calibri 11, the font the streamed
    /// styles start with, at 96 DPI. The streaming writer measures no font and has no DPI (#803).
    /// </summary>
    private const int StreamingDigitWidth = 7;

    private readonly XLStreamingWorkbook _workbook;
    private readonly Dictionary<(int First, int Last), XLStreamingColumn> _columns = [];

    private XmlWriter? _xml;
    private Utf8SheetDataWriter? _cells;
    private bool _started;
    private bool _completed;

    /// <summary>
    /// Set when a write emits its first byte and cleared when the element it writes is whole, so
    /// a write that threw partway leaves it set and the part, no longer well-formed, can never be
    /// continued or completed.
    /// </summary>
    private bool _writeUnfinished;

    private int _nextRowNumber = 1;
    private int _openRowNumber;
    private uint _openRowStyleId;
    private XLStyleValue _openRowStyleValue = XLStyleValue.Default;
    private int _nextColumnNumber = 1;

    private int _freezeRows;
    private int _freezeColumns;

    internal XLStreamingWorksheet(XLStreamingWorkbook workbook, string name, int index)
    {
        _workbook = workbook;
        Name = name;
        Index = index;
    }

    /// <summary>
    /// The zip entry a worksheet's XML lives in. Sheets are numbered from 1 in the order they
    /// were added, which is also their <c>sheetId</c> and the ordinal in their relationship id.
    /// </summary>
    internal static string EntryName(int index) => $"xl/worksheets/sheet{index}.xml";

    /// <summary>The sheet name, as it appears on the tab.</summary>
    public string Name { get; }

    /// <summary>
    /// Range the autofilter dropdowns cover, e.g. <c>"A1:D1"</c>, or <c>null</c> for none.
    /// Written after the rows, so it may be set at any point before <see cref="Complete"/>.
    /// </summary>
    public string? AutoFilterRange { get; set; }

    /// <summary>
    /// Number of the row that will be written by the next <see cref="AddRow()"/> or
    /// <see cref="AppendRow(XLCellValue[])"/>, 1-based.
    /// </summary>
    public int NextRowNumber => _nextRowNumber;

    /// <summary>1-based position of the sheet, used for its part name, id and relationship.</summary>
    internal int Index { get; }

    #region Layout - must be set before the first row

    /// <summary>
    /// Presentation settings for a single column, 1-based. Must be called before the first row
    /// is appended, because columns are written ahead of the rows.
    /// </summary>
    public XLStreamingColumn Column(int columnNumber) => Columns(columnNumber, columnNumber);

    /// <summary>
    /// Presentation settings for an inclusive range of columns, 1-based. Ranges must not
    /// overlap. Must be called before the first row is appended.
    /// </summary>
    public XLStreamingColumn Columns(int firstColumn, int lastColumn)
    {
        ThrowIfStarted(nameof(Columns));
        if (firstColumn < 1 || firstColumn > XLHelper.MaxColumnNumber)
            throw new ArgumentOutOfRangeException(nameof(firstColumn));
        if (lastColumn < firstColumn || lastColumn > XLHelper.MaxColumnNumber)
            throw new ArgumentOutOfRangeException(nameof(lastColumn));

        var key = (firstColumn, lastColumn);
        if (!_columns.TryGetValue(key, out var column))
        {
            column = new XLStreamingColumn(firstColumn, lastColumn);
            _columns.Add(key, column);
        }

        return column;
    }

    /// <summary>
    /// Freeze the top <paramref name="rowCount"/> rows so they stay visible while scrolling.
    /// Must be called before the first row is appended.
    /// </summary>
    public void FreezeRows(int rowCount) => FreezePanes(rowCount, _freezeColumns);

    /// <summary>
    /// Freeze the leftmost <paramref name="columnCount"/> columns. Must be called before the
    /// first row is appended.
    /// </summary>
    public void FreezeColumns(int columnCount) => FreezePanes(_freezeRows, columnCount);

    /// <summary>
    /// Freeze the top <paramref name="rowCount"/> rows and leftmost
    /// <paramref name="columnCount"/> columns. Must be called before the first row is appended.
    /// </summary>
    public void FreezePanes(int rowCount, int columnCount)
    {
        ThrowIfStarted(nameof(FreezePanes));
        ArgumentOutOfRangeException.ThrowIfNegative(rowCount);
        ArgumentOutOfRangeException.ThrowIfNegative(columnCount);

        _freezeRows = rowCount;
        _freezeColumns = columnCount;
    }

    #endregion Layout

    #region Rows

    /// <summary>
    /// Open a row for cell-by-cell writing. The row is closed by disposing the returned value,
    /// or implicitly when the next row starts or the sheet completes.
    /// </summary>
    public XLStreamingRow AddRow() => AddRow(null);

    /// <summary>
    /// Open a row for cell-by-cell writing, with row-level formatting. <paramref name="style"/>
    /// applies to cells in the row that carry no style of their own.
    /// </summary>
    /// <exception cref="InvalidOperationException">The last row of the sheet is written.</exception>
    public XLStreamingRow AddRow(IXLStyle? style, double? height = null, bool hidden = false)
    {
        ThrowIfCompleted();
        if (_nextRowNumber > XLHelper.MaxRowNumber)
            throw new InvalidOperationException($"The worksheet has no row after row {XLHelper.MaxRowNumber}.");

        EnsureStarted();
        CloseRow();

        var cells = _cells!;
        var rowNumber = _nextRowNumber;

        if (style is null)
        {
            _openRowStyleValue = XLStyleValue.Default;
            _openRowStyleId = 0;
        }
        else
        {
            var key = XLStyle.GenerateKey(style);
            _openRowStyleValue = XLStyleValue.FromKey(ref key);
            _openRowStyleId = _workbook.Styles.GetOrAdd(_openRowStyleValue);
        }

        BeginWrite();
        cells.StartRow(rowNumber, 0);

        if (height is not null)
        {
            cells.Attribute("ht"u8, height.Value.SaveRound(), XmlWriterExtensions.MeasureNumberFormat);
            cells.Attribute("customHeight"u8, TrueValue);
        }

        if (hidden)
            cells.Attribute("hidden"u8, TrueValue);

        if (_openRowStyleId != 0)
        {
            cells.Attribute("s"u8, _openRowStyleId);
            cells.Attribute("customFormat"u8, TrueValue);
        }

        _openRowNumber = rowNumber;
        _nextRowNumber = rowNumber + 1;
        _nextColumnNumber = 1;
        _writeUnfinished = false;

        return new XLStreamingRow(this, rowNumber);
    }

    /// <summary>
    /// Append a row of values, starting at column A.
    /// </summary>
    public void AppendRow(params XLCellValue[] values)
    {
        ArgumentNullException.ThrowIfNull(values);
        AppendRow(values.AsSpan(), null);
    }

    /// <summary>
    /// Append a row of values, starting at column A, with an optional row-level style.
    /// </summary>
    public void AppendRow(ReadOnlySpan<XLCellValue> values, IXLStyle? style = null)
    {
        var row = AddRow(style);
        foreach (var value in values)
            row.Cell(value);

        CloseRow();
    }

    /// <summary>
    /// Leave <paramref name="count"/> rows empty. Skipped rows take no space in the file.
    /// </summary>
    /// <exception cref="ArgumentOutOfRangeException">
    /// <paramref name="count"/> is negative, or skips past row <see cref="XLHelper.MaxRowNumber"/>.
    /// </exception>
    public void SkipRows(int count)
    {
        ThrowIfCompleted();
        ArgumentOutOfRangeException.ThrowIfNegative(count);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(count, XLHelper.MaxRowNumber + 1 - _nextRowNumber);

        CloseRow();
        _nextRowNumber += count;
    }

    /// <summary>
    /// Finish the worksheet and close its part. Repeat calls do nothing. Called automatically
    /// when another worksheet is added or the workbook is finished.
    /// </summary>
    public void Complete()
    {
        if (_completed)
            return;

        EnsureStarted();
        BeginWrite();
        EndOpenRow();

        _cells!.End();
        _cells.Dispose();
        _cells = null;

        if (!string.IsNullOrEmpty(AutoFilterRange))
        {
            _xml!.WriteStartElement("autoFilter", Main2006SsNs);
            _xml.WriteAttributeString("ref", AutoFilterRange);
            _xml.WriteEndElement();
        }

        _xml!.WriteEndElement(); // worksheet
        _xml.WriteEndDocument();
        _xml.Dispose();
        _xml = null;
        _writeUnfinished = false;
        _completed = true;
    }

    #endregion Rows

    #region Cell writing, driven by XLStreamingRow

    internal void WriteValueCell(int rowNumber, XLCellValue value, IXLStyle? style)
    {
        var cells = RequireOpenRow(rowNumber);
        var column = _nextColumnNumber++;

        // A date, a duration and a number are all stored as a serial number, so only the number
        // format distinguishes them on the way back in; likewise a leading apostrophe and a line
        // break are carried by the style, not the value. Same rules the cell setter applies.
        var styleValue = ResolveStyleValue(style);
        var adjusted = AdjustStyleForValue(styleValue, ref value);
        var styleId = ReferenceEquals(adjusted, styleValue) && style is null
            ? _openRowStyleId
            : _workbook.Styles.GetOrAdd(adjusted);

        if (value.Type == XLDataType.Blank)
        {
            // A blank cell is only worth writing when it carries formatting the row does not.
            if (styleId == _openRowStyleId)
                return;

            WriteCellStart(cells, rowNumber, column, null, styleId);
            cells.EndElement(Element.C);
            _writeUnfinished = false;
            return;
        }

        var shareStrings = _workbook.Options.StringStorage == XLStreamingStringStorage.SharedStrings;
        WriteCellStart(cells, rowNumber, column, CellXmlWriter.GetValueCellType(value.Type, shareStrings), styleId);

        if (value.Type == XLDataType.Text)
        {
            var text = value.GetText();
            if (shareStrings)
                CellXmlWriter.WriteSharedStringValue(cells, _workbook.SharedStrings.GetOrAdd(text));
            else
                CellXmlWriter.WriteInlineString(cells, text);
        }
        else
        {
            CellXmlWriter.WriteNonTextValue(cells, value, _workbook.Options.Use1904DateSystem);
        }

        cells.EndElement(Element.C);
        _writeUnfinished = false;
    }

    internal void WriteFormulaCell(int rowNumber, string formula, XLCellValue cachedValue, IXLStyle? style)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(formula);

        var cells = RequireOpenRow(rowNumber);
        var column = _nextColumnNumber++;

        // A cached date or duration needs the same number format a literal one would, or it
        // reads back as a plain number. Only that rule applies here: the text adjustments are
        // about how a user typed a literal, and stripping a leading apostrophe from a formula's
        // computed result would corrupt the cached value.
        var styleValue = ResolveStyleValue(style);
        var adjusted = AdjustStyleForNumberFormat(styleValue, cachedValue);
        var styleId = ReferenceEquals(adjusted, styleValue) && style is null
            ? _openRowStyleId
            : _workbook.Styles.GetOrAdd(adjusted);

        // Formulas are stored without the leading '=' that a user typically writes.
        if (formula[0] == '=')
            formula = formula[1..];

        var dataType = cachedValue.Type != XLDataType.Blank
            ? CellXmlWriter.GetFormulaCellType(cachedValue.Type)
            : null;

        WriteCellStart(cells, rowNumber, column, dataType, styleId);

        cells.StartElement(Element.F);
        cells.Text(formula);
        cells.EndElement(Element.F);

        switch (cachedValue.Type)
        {
            case XLDataType.Blank:
                break;
            case XLDataType.Text:
                CellXmlWriter.WriteStringValue(cells, cachedValue.GetText());
                break;
            default:
                CellXmlWriter.WriteNonTextValue(cells, cachedValue, _workbook.Options.Use1904DateSystem);
                break;
        }

        cells.EndElement(Element.C);
        _writeUnfinished = false;
    }

    internal void SkipCells(int rowNumber, int count)
    {
        RequireOpenRow(rowNumber);
        ArgumentOutOfRangeException.ThrowIfNegative(count);
        _nextColumnNumber += count;
    }

    internal void MoveToColumn(int rowNumber, int columnNumber)
    {
        RequireOpenRow(rowNumber);
        if (columnNumber < _nextColumnNumber)
        {
            throw new ArgumentOutOfRangeException(nameof(columnNumber),
                $"Cells are written left to right; column {columnNumber} is before the next free column " +
                $"{_nextColumnNumber} of row {rowNumber}.");
        }

        _nextColumnNumber = columnNumber;
    }

    internal void EndRow(int rowNumber)
    {
        if (_openRowNumber == rowNumber)
            CloseRow();
    }

    /// <summary>
    /// The interned value of an explicit cell style, or the open row's style when there is none.
    /// </summary>
    /// <remarks>
    /// Not cached against the last <see cref="IXLStyle"/> instance seen: a style handed out by
    /// <see cref="XLStreamingWorkbook.CreateStyle"/> is documented as reusable, so the same
    /// instance legitimately carries different values from one cell to the next.
    /// </remarks>
    private XLStyleValue ResolveStyleValue(IXLStyle? style)
    {
        if (style is null)
            return _openRowStyleValue;

        var key = XLStyle.GenerateKey(style);
        return XLStyleValue.FromKey(ref key);
    }

    /// <summary>
    /// Apply the value-driven style adjustments, and strip the quote prefix from text once it
    /// has been captured in the style. Returns <paramref name="styleValue"/> unchanged when the
    /// value needs nothing.
    /// </summary>
    private static XLStyleValue AdjustStyleForValue(XLStyleValue styleValue, ref XLCellValue value)
    {
        switch (value.Type)
        {
            case XLDataType.DateTime:
            case XLDataType.TimeSpan:
                return AdjustStyleForNumberFormat(styleValue, value);

            case XLDataType.Text:
                {
                    var text = value.GetText();
                    var adjusted = XLValueStyleRules.AdjustForText(styleValue, text);
                    if (text.Length > 0 && text[0] == '\'')
                        value = text[1..];

                    return adjusted ?? styleValue;
                }

            default:
                return styleValue;
        }
    }

    /// <summary>
    /// Give a date or duration the number format that identifies it as one, when the style
    /// leaves the format at General. Everything else is returned untouched.
    /// </summary>
    private static XLStyleValue AdjustStyleForNumberFormat(XLStyleValue styleValue, XLCellValue value)
    {
        if (!XLValueStyleRules.HasGeneralNumberFormat(styleValue))
            return styleValue;

        return value.Type switch
        {
            XLDataType.DateTime => XLValueStyleRules.WithDateTimeFormat(
                styleValue, value.GetUnifiedNumber() % 1 == 0),
            XLDataType.TimeSpan => XLValueStyleRules.WithDurationFormat(styleValue),
            _ => styleValue
        };
    }

    private void WriteCellStart(Utf8SheetDataWriter cells, int rowNumber, int columnNumber, string? dataType,
        uint styleId)
    {
        if (columnNumber > XLHelper.MaxColumnNumber)
        {
            throw new InvalidOperationException(
                $"Row {rowNumber} of '{Name}' exceeds the {XLHelper.MaxColumnNumber} column limit.");
        }

        BeginWrite();
        CellXmlWriter.WriteCellStart(cells, new Point(rowNumber, columnNumber), dataType, styleId);
    }

    private Utf8SheetDataWriter RequireOpenRow(int rowNumber)
    {
        ThrowIfWriteUnfinished();
        if (_openRowNumber != rowNumber || _cells is null)
        {
            throw new InvalidOperationException(
                $"Row {rowNumber} of '{Name}' is no longer being written. A row can only be written to until " +
                "the next row starts or the worksheet completes.");
        }

        return _cells;
    }

    private void BeginWrite()
    {
        ThrowIfWriteUnfinished();
        _writeUnfinished = true;
    }

    private void ThrowIfWriteUnfinished()
    {
        if (_writeUnfinished)
        {
            throw new InvalidOperationException(
                $"An earlier write to '{Name}' failed partway, so its XML is incomplete. The worksheet " +
                "cannot be written to or completed.");
        }
    }

    private void CloseRow()
    {
        BeginWrite();
        EndOpenRow();
        _writeUnfinished = false;
    }

    private void EndOpenRow()
    {
        if (_openRowNumber == 0)
            return;

        _cells!.EndElement(Element.Row);
        _openRowNumber = 0;
        _openRowStyleId = 0;
        _openRowStyleValue = XLStyleValue.Default;
    }

    #endregion Cell writing

    #region Part header

    /// <summary>
    /// Open the part and write everything that precedes <c>sheetData</c>. Deferred to the first
    /// row so the caller can still configure columns and panes after <c>AddWorksheet</c>.
    /// </summary>
    private void EnsureStarted()
    {
        if (_started)
            return;

        _started = true;
        var part = _workbook.OpenPart(EntryName(Index));
        _xml = PartXmlWriter.Create(part, closeOutput: true);

        _xml.WriteStartDocument(true);
        _xml.WriteStartElement("worksheet", Main2006SsNs);

        WriteSheetViews(_xml);
        WriteColumns(_xml);

        _cells = new Utf8SheetDataWriter(_xml, part);
    }

    private void WriteSheetViews(XmlWriter xml)
    {
        xml.WriteStartElement("sheetViews", Main2006SsNs);
        xml.WriteStartElement("sheetView", Main2006SsNs);
        xml.WriteAttribute("workbookViewId", 0u);

        // The streaming API exposes neither a pane scroll position nor an active cell, so both
        // resolver inputs are null here, and its only pane API is FreezePanes, so the pane is
        // always frozen. Everything else is decided in exactly one place, shared with
        // SheetViewWriter.SetupPane.
        var settings = XLPaneSettings.Resolve(_freezeColumns, _freezeRows, frozen: true, null, null);

        if (settings.HasPane)
        {
            xml.WriteStartElement("pane", Main2006SsNs);

            if (settings.SplitColumn is { } xSplit)
                xml.WriteAttribute("xSplit", xSplit);

            if (settings.SplitRow is { } ySplit)
                xml.WriteAttribute("ySplit", ySplit);

            xml.WriteAttributeString("topLeftCell", settings.TopLeftCell);
            xml.WriteAttributeString("activePane", ToAttribute(settings.ActivePane));
            xml.WriteAttributeString("state", ToAttribute(settings.State));

            xml.WriteEndElement(); // pane
        }

        xml.WriteEndElement(); // sheetView
        xml.WriteEndElement(); // sheetViews
    }

    private static string ToAttribute(XLPaneCorner corner) => corner switch
    {
        XLPaneCorner.TopRight => "topRight",
        XLPaneCorner.BottomLeft => "bottomLeft",
        XLPaneCorner.BottomRight => "bottomRight",
        _ => "topLeft",
    };

    /// <remarks>
    /// Total, but only <see cref="XLPaneState.Frozen"/> is reachable from this path, which freezes
    /// or does nothing — see the note on <c>SheetViewWriter.ToOpenXml</c>.
    /// </remarks>
    private static string ToAttribute(XLPaneState state) => state switch
    {
        XLPaneState.FrozenSplit => "frozenSplit",
        XLPaneState.Split => "split",
        _ => "frozen",
    };

    private void WriteColumns(XmlWriter xml)
    {
        if (_columns.Count == 0)
            return;

        var ordered = new List<XLStreamingColumn>(_columns.Values);
        ordered.Sort(static (a, b) => a.FirstColumn.CompareTo(b.FirstColumn));

        xml.WriteStartElement("cols", Main2006SsNs);
        foreach (var column in ordered)
        {
            // Same decision as ColumnWriter.BuildColumnElement; only the emission differs.
            // GetOrAdd mutates the style table, and it still runs exactly once per column in this
            // same order - only its position relative to the width computation moved, and the
            // width rule does not touch the style table.
            var settings = XLColumnSettings.Resolve(
                ((uint)column.FirstColumn, (uint)column.LastColumn),
                column.Style is null ? null : _workbook.Styles.GetOrAdd(column.Style),
                column.Width, column.Hidden, column.Collapsed, column.OutlineLevel, StreamingDigitWidth);

            WriteColumn(xml, in settings);
        }

        xml.WriteEndElement(); // cols
    }

    private static void WriteColumn(XmlWriter xml, in XLColumnSettings settings)
    {
        xml.WriteStartElement("col", Main2006SsNs);
        xml.WriteAttribute("min", settings.Min);
        xml.WriteAttribute("max", settings.Max);

        if (settings.Width is { } width)
            xml.WriteAttribute("width", width);

        if (settings.CustomWidth)
            xml.WriteAttributeString("customWidth", TrueValue);

        if (settings.StyleId is { } styleId)
            xml.WriteAttribute("style", styleId);

        if (settings.Hidden)
            xml.WriteAttributeString("hidden", TrueValue);

        if (settings.OutlineLevel > 0)
            xml.WriteAttribute("outlineLevel", settings.OutlineLevel);

        if (settings.Collapsed)
            xml.WriteAttributeString("collapsed", TrueValue);

        xml.WriteEndElement(); // col
    }

    private void ThrowIfStarted(string member)
    {
        if (_started)
        {
            throw new InvalidOperationException(
                $"{member} affects XML written before the rows, so it must be set before the first row is " +
                $"appended to '{Name}'.");
        }
    }

    private void ThrowIfCompleted()
    {
        if (_completed)
            throw new InvalidOperationException($"Worksheet '{Name}' has been completed.");
    }

    #endregion Part header
}
