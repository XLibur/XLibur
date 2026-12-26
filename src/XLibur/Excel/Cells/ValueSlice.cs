using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Runtime.InteropServices;
using XLibur.Excel.CalcEngine;
using XLibur.Excel.Coordinates;
using XLibur.Excel.IO;
using XLibur.Excel.RichText;

#pragma warning disable S1244 // Intentional exact float comparison for Excel formula compatibility

namespace XLibur.Excel;

/// <summary>
/// A slice of a single worksheet for values of a cell.
/// </summary>
internal sealed class ValueSlice : ISlice
{
    private readonly Slice<XLValueSliceContent> _values = new();
    private readonly SharedStringTable _sst;

    internal ValueSlice(SharedStringTable sst)
    {
        _sst = sst;
    }

    public bool IsEmpty => _values.IsEmpty;

    public int Version => _values.Version;

    public int MaxColumn => _values.MaxColumn;

    public int MaxRow => _values.MaxRow;

    public Dictionary<int, int>.KeyCollection UsedColumns => _values.UsedColumns;

    public IEnumerable<int> UsedRows => _values.UsedRows;

    internal bool IsRowUsed(int row) => _values.IsRowUsed(row);

    public void Clear(Area range)
    {
        DereferenceTextInRange(range);
        _values.Clear(range);
    }

    /// <inheritdoc />
    public void Reset() => _values.Reset();

    public void DeleteAreaAndShiftLeft(Area rangeToDelete)
    {
        DereferenceTextInRange(rangeToDelete);
        _values.DeleteAreaAndShiftLeft(rangeToDelete);
    }

    public void DeleteAreaAndShiftUp(Area rangeToDelete)
    {
        DereferenceTextInRange(rangeToDelete);
        _values.DeleteAreaAndShiftUp(rangeToDelete);
    }

    public void DeleteRowsAndCompact(XLRowDeletionMap map)
    {
        // Text in the departing rows releases its shared-string references; text in the rows that
        // survive keeps them, since those cells move rather than disappear.
        foreach (var (firstRow, lastRow) in map.GetRunsBottomUp())
            DereferenceTextInRange(new Area(firstRow, 1, lastRow, XLHelper.MaxColumnNumber));

        _values.DeleteRowsAndCompact(map);
    }

    public IEnumerator<Point> GetEnumerator(Area range, bool reverse = false) => _values.GetEnumerator(range, reverse);

    public void InsertAreaAndShiftDown(Area range)
    {
        // Only pushed out references have to be dereferenced, other text references just move.
        if (range.BottomRow < XLHelper.MaxRowNumber)
        {
            var belowRange = range.BelowRange();
            var pushedOutRows = Math.Min(range.Height, belowRange.Height);
            var pushedOutRange = belowRange.SliceFromBottom(pushedOutRows);
            DereferenceTextInRange(pushedOutRange);
        }

        _values.InsertAreaAndShiftDown(range);
    }

    public void InsertAreaAndShiftRight(Area range)
    {
        // Only pushed out references have to be dereferenced, other text references just move.
        if (range.RightColumn < XLHelper.MaxColumnNumber)
        {
            var rightRange = range.RightRange();
            var pushedOutColumns = Math.Min(range.Width, rightRange.Width);
            var pushedOutRange = rightRange.SliceFromRight(pushedOutColumns);
            DereferenceTextInRange(pushedOutRange);
        }

        _values.InsertAreaAndShiftRight(range);
    }

    public bool IsUsed(Point address) => _values.IsUsed(address);

    public void Swap(Point sp1, Point sp2) => _values.Swap(sp1, sp2);

    internal XLCellValue GetCellValue(Point point) => ToCellValue(in _values.RefAt(point));

    private XLCellValue ToCellValue(in XLValueSliceContent entry)
    {
        var type = entry.Type;
        var value = entry.Value;
        return type switch
        {
            XLDataType.Blank => Blank.Value,
            XLDataType.Boolean => value != 0,
            XLDataType.Number => value,
            XLDataType.Text => _sst[(int)value],
            XLDataType.Error => (XLError)value,
            XLDataType.DateTime => XLCellValue.FromSerialDateTime(entry.DateSerial(use1904DateSystem: false)),
            XLDataType.TimeSpan => XLCellValue.FromSerialTimeSpan(value),
            _ => throw new ArgumentOutOfRangeException(nameof(entry), type, "Unexpected data type.")
        };
    }

    /// <summary>
    /// The value a formula reads in the cell. A date is its serial in <paramref name="dateSystem"/>,
    /// which is the number the file holds when the cell was loaded from a file of that date system.
    /// </summary>
    internal ScalarValue GetFormulaValue(Point point, DateSystem dateSystem)
    {
        ref readonly var entry = ref _values.RefAt(point);
        return entry.Type == XLDataType.DateTime
            ? entry.DateSerial(dateSystem.Is1904)
            : ScalarValue.FromCell(ToCellValue(in entry), dateSystem);
    }

    /// <summary>
    /// The text <see cref="GetFormulaValue"/> reads in a text cell, without building the value.
    /// </summary>
    internal bool TryGetFormulaText(Point point, [NotNullWhen(true)] out string? text)
    {
        ref readonly var entry = ref _values.RefAt(point);
        text = entry.Type == XLDataType.Text ? _sst[(int)entry.Value] : null;
        return text is not null;
    }

    /// <summary>
    /// The number <see cref="GetFormulaValue"/> reads in a cell with a number, a date or a time,
    /// without building the value.
    /// </summary>
    internal bool TryGetFormulaNumber(Point point, DateSystem dateSystem, out double number)
    {
        ref readonly var entry = ref _values.RefAt(point);
        switch (entry.Type)
        {
            case XLDataType.Number or XLDataType.TimeSpan:
                number = entry.Value;
                return true;
            case XLDataType.DateTime:
                number = entry.DateSerial(dateSystem.Is1904);
                return true;
            default:
                number = 0;
                return false;
        }
    }

    /// <param name="point">Cell address.</param>
    /// <param name="cellValue">Value to write.</param>
    /// <param name="inline">
    /// Overrides the cell's current inline flag. Pass <c>true</c> for a value that is a formula
    /// result (e.g. a cell of a dynamic array's spill footprint), which is never shared. When
    /// <c>null</c> the cell keeps whatever flag it already had.
    /// </param>
    internal void SetCellValue(Point point, XLCellValue cellValue, bool? inline = null)
    {
        ref readonly var original = ref _values.RefAt(point);
        var isInline = inline ?? original.Inline;

        var originalIsText = original.Type == XLDataType.Text;
        var originalStringId = originalIsText ? (int)original.Value : 0;

        double value;
        if (cellValue.Type == XLDataType.Text)
        {
            // Change references. Increase first and then decrease to have fewer shuffles assigning same value to a cell.
            value = _sst.IncreaseRef(cellValue.GetText(), isInline);
            if (originalIsText)
                _sst.DecreaseRef(originalStringId);
        }
        else
        {
            // New value isn't a text -> dereference original text, if there was one.
            if (originalIsText)
                _sst.DecreaseRef(originalStringId);

            value = GetNonTextSliceValue(cellValue);
        }

        var modified = new XLValueSliceContent(value, cellValue.Type, isInline);
        _values.Set(point, in modified);
    }

    /// <summary>
    /// Writes the result of a formula, unless the cell already holds exactly that value.
    /// </summary>
    /// <remarks>
    /// A recalculation that gives a formula the value it had then leaves <see cref="Version"/> alone,
    /// so a loaded sheet whose formulas recalculate to the values the file had still counts as
    /// unchanged, and a save can keep its cells (#720). The value must match in type as well:
    /// a date the load typed by the cell's format and recalculated as a number is written.
    /// </remarks>
    internal void SetFormulaResult(Point point, XLCellValue cellValue)
    {
        if (!Holds(point, cellValue))
            SetCellValue(point, cellValue);
    }

    /// <summary>
    /// Does the cell at <paramref name="point"/> hold <paramref name="cellValue"/>, with the same type
    /// and, for a number, the same bits? A text must be plain, not rich.
    /// </summary>
    private bool Holds(Point point, XLCellValue cellValue)
    {
        ref readonly var original = ref _values.RefAt(point);
        if (original.Type != cellValue.Type)
            return false;

        if (cellValue.Type == XLDataType.Text)
        {
            var id = (int)original.Value;
            return _sst.GetRichText(id) is null
                   && string.Equals(_sst[id], cellValue.GetText(), StringComparison.Ordinal);
        }

        return BitConverter.DoubleToInt64Bits(original.Value)
               == BitConverter.DoubleToInt64Bits(GetNonTextSliceValue(cellValue));
    }

    /// <summary>
    /// Get the numeric representation of a non-text value, as it is stored in the slice.
    /// </summary>
    private static double GetNonTextSliceValue(XLCellValue cellValue)
    {
        if (cellValue.IsUnifiedNumber)
            return cellValue.GetUnifiedNumber();

        if (cellValue.IsBoolean)
            return cellValue.GetBoolean() ? 1 : 0;

        if (cellValue.IsError)
            return (int)cellValue.GetError();

        return 0; // blank
    }

    /// <summary>
    /// Fast path for initial worksheet loading. The caller guarantees that the cell at
    /// <paramref name="point"/> has never been written (original is blank), so we skip
    /// the original-value lookup, SST dereference, and the default-equality check in the
    /// underlying slice. The value must be non-blank.
    /// </summary>
    /// <param name="point">Cell address.</param>
    /// <param name="cellValue">Non-blank value to write.</param>
    /// <param name="inline">
    /// <c>true</c> for formula result text (not in the shared string table);
    /// <c>false</c> (default) for normal data cells.
    /// </param>
    internal void SetCellValueDuringLoad(Point point, XLCellValue cellValue, bool inline = false)
    {
        double value;
        if (cellValue.Type == XLDataType.Text)
        {
            // Fresh cell — no existing text to dereference.
            value = _sst.IncreaseRef(cellValue.GetText(), inline);
        }
        else if (cellValue.IsUnifiedNumber)
        {
            value = cellValue.GetUnifiedNumber();
        }
        else if (cellValue.IsBoolean)
        {
            value = cellValue.GetBoolean() ? 1 : 0;
        }
        else if (cellValue.IsError)
        {
            value = (int)cellValue.GetError();
        }
        else
        {
            value = 0;
        }

        var modified = new XLValueSliceContent(value, cellValue.Type, inline);
        _values.SetNonDefault(point, in modified);
    }

    /// <summary>
    /// Turns the date a load has just set at <paramref name="point"/> into one that counts from
    /// 1904. The cell keeps the serial the file holds, which a move to the 1900 date system would
    /// round (#1243).
    /// </summary>
    internal void CountDateFrom1904DuringLoad(Point point)
    {
        ref readonly var loaded = ref _values.RefAt(point);
        var content = new XLValueSliceContent(loaded.Value, XLDataType.DateTime, loaded.Inline, counts1904: true);
        _values.Set(point, in content);
    }

    /// <summary>
    /// The <see cref="SetCellValueDuringLoad"/> fast path for a text loaded from item
    /// <paramref name="fileIndex"/> of the file's shared string table. Records that index, so a
    /// save writes the text back at the same place.
    /// </summary>
    internal void SetSharedTextDuringLoad(Point point, string text, int fileIndex)
    {
        var id = _sst.IncreaseRefForFileText(text, fileIndex);

        var content = new XLValueSliceContent(id, XLDataType.Text, inline: false);
        _values.SetNonDefault(point, in content);
    }

    /// <summary>
    /// Records that the text of the cell at <paramref name="point"/> was loaded from item
    /// <paramref name="fileIndex"/> of the file's shared string table. For a text set by another
    /// route than <see cref="SetSharedTextDuringLoad"/>, such as a rich text.
    /// </summary>
    internal void RecordSharedTextFileIndex(Point point, int fileIndex)
    {
        ref readonly var cellValue = ref _values.RefAt(point);
        if (cellValue.Type == XLDataType.Text && !cellValue.Inline)
            _sst.RecordFileIndex((int)cellValue.Value, fileIndex);
    }

    internal XLImmutableRichText? GetRichText(Point point)
    {
        ref readonly var cellValue = ref _values.RefAt(point);
        if (cellValue.Type != XLDataType.Text)
            return null;

        var value = cellValue.Value;
        return _sst.GetRichText((int)value);
    }

    internal void SetRichText(Point point, XLImmutableRichText richText)
    {
        ArgumentNullException.ThrowIfNull(richText);

        ref readonly var original = ref _values.RefAt(point);

        // If original value was a text (no matter if plain or rich text),
        // dereference because it's being replaced.
        if (original.Type == XLDataType.Text)
        {
            var originalId = (int)original.Value;
            _sst.DecreaseRef(originalId);
        }

        var richTextId = _sst.IncreaseRef(richText, original.Inline);
        var modified = new XLValueSliceContent(richTextId, XLDataType.Text, original.Inline);
        _values.Set(point, modified);
    }

    /// <summary>
    /// Get cell value and share-string flag in a single slice lookup, avoiding a
    /// second Lut traversal when both are needed (e.g., during save).
    /// </summary>
    internal XLCellValue GetCellValueAndShareString(Point point, out bool shareString)
    {
        ref readonly var cellValue = ref _values.RefAt(point);
        shareString = !cellValue.Inline;
        return ToCellValue(in cellValue);
    }

    /// <summary>
    /// The cell's stored entry, uninterpreted: a text holds its id in the shared string table and a
    /// date its serial.
    /// </summary>
    internal ref readonly XLValueSliceContent GetEntry(Point point) => ref _values.RefAt(point);

    internal Slice<XLValueSliceContent>.Enumerator GetForwardEnumerator(Area range) => new(_values, range);

    internal bool GetShareString(Point point)
    {
        return !_values[point].Inline;
    }

    internal void SetShareString(Point point, bool shareString)
    {
        var inlineString = !shareString;
        ref readonly var original = ref _values.RefAt(point);
        if (original.Inline == inlineString)
            return;

        var cellValue = original.Value;
        if (original.Type == XLDataType.Text)
        {
            // Because inline is a part of SST, we have to update stringIds when inline flag changes.
            var originalStringId = (int)cellValue;
            var richText = _sst.GetRichText(originalStringId);
            if (richText is not null)
            {
                // Cell is storing rich text
                _sst.DecreaseRef(originalStringId);
                cellValue = _sst.IncreaseRef(richText, inlineString);
            }
            else
            {
                // Cell is storing plain text.
                var originalString = _sst[originalStringId];
                _sst.DecreaseRef(originalStringId);
                cellValue = _sst.IncreaseRef(originalString, inlineString);
            }
        }

        var modified = new XLValueSliceContent(cellValue, original.Type, inlineString);
        _values.Set(point, in modified);
    }

    internal int GetShareStringId(Point point)
    {
        ref readonly var value = ref _values.RefAt(point);
        if (value.Type != XLDataType.Text)
            throw new InvalidOperationException($"Asking for a shared string id of a non-text cell {point}.");

        return (int)_values[point].Value;
    }

    /// <summary>
    /// Prepare for worksheet removal, dereference all tests in a slice.
    /// </summary>
    internal void DereferenceSlice() => DereferenceTextInRange(Area.Full);

    private void DereferenceTextInRange(Area range)
    {
        // Dereference all texts in the range, so the ref count is kept correct.
        using var e = _values.GetEnumerator(range);
        while (e.MoveNext())
        {
            ref readonly var value = ref _values.RefAt(e.Current);
            if (value.Type == XLDataType.Text)
            {
                _sst.DecreaseRef((int)value.Value);
                var blank = new XLValueSliceContent(0, XLDataType.Blank, value.Inline);
                _values.Set(e.Current, in blank);
            }
        }
    }

    /// <summary>
    /// Layout: <c>[Value:8 bytes][_flags:1 byte]</c> where _flags packs
    /// <see cref="XLDataType"/> in bits 0-3, the Inline flag in bit 4 and, for a date, the date
    /// system its serial counts in in bit 5.
    /// </summary>
    /// <remarks>
    /// Without <c>Pack = 1</c> the double's alignment pads each array element to 16 bytes.
    /// </remarks>
    [StructLayout(LayoutKind.Sequential, Pack = 1)]
    internal readonly record struct XLValueSliceContent
    {
        /// <summary>
        /// A cell value in a very compact representation. The value is interpreted depending on a type.
        /// </summary>
        internal readonly double Value;

        /// <summary>
        /// Bits 0-3: <see cref="XLDataType"/>, bit 4: Inline flag, bit 5: a date counts from 1904.
        /// </summary>
        private readonly byte _flags;

        internal XLValueSliceContent(double value, XLDataType type, bool inline, bool counts1904 = false)
        {
            Value = value;
            _flags = (byte)((int)type | (inline ? 0x10 : 0) | (counts1904 ? 0x20 : 0));
        }

        /// <summary>
        /// Type of a cell <see cref="Value"/>.
        /// </summary>
        internal XLDataType Type => (XLDataType)(_flags & 0x0F);

        internal bool Inline => (_flags & 0x10) != 0;

        /// <summary>
        /// Is <see cref="Value"/> a date serial that counts from 1904? A date loaded from a file in
        /// the 1904 date system is, and every other date is a serial of the 1900 date system.
        /// </summary>
        private bool Counts1904 => (_flags & 0x20) != 0;

        /// <summary>
        /// The serial of the date in the 1900 or the 1904 date system. It is <see cref="Value"/>
        /// itself, to the bit, in the date system the entry counts in. In the other one it is
        /// moved by 1462 days, which can round its last bits.
        /// </summary>
        internal double DateSerial(bool use1904DateSystem)
        {
            if (Counts1904 == use1904DateSystem)
                return Value;

            return use1904DateSystem
                ? CellXmlWriter.ToFileSerialDateTime(Value, use1904DateSystem: true)
                : CellXmlWriter.FromFileSerialDateTime(Value, use1904DateSystem: true);
        }
    }
}
