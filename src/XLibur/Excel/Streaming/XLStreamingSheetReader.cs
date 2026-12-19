using System;
using System.Collections.Generic;
using System.Globalization;
using DocumentFormat.OpenXml.Spreadsheet;
using XLibur.Excel.Coordinates;
using XLibur.Excel.IO;
using XLibur.Utils;

namespace XLibur.Excel.Streaming;

/// <summary>
/// A cursor over the rows of one worksheet, from <see cref="XLStreamingReader.OpenWorksheet(string)"/>. It reads
/// the part's <c>&lt;sheetData&gt;</c> once, from start to end, and nothing after it.
/// </summary>
/// <remarks>
/// A value is what <see cref="XLWorkbook"/> loads into <see cref="IXLCell.CachedValue"/> for the same cell. A
/// cell whose <c>r</c> names a row other than its <c>&lt;row&gt;</c> is reported in the row it is written in.
/// </remarks>
public sealed class XLStreamingSheetReader : IDisposable
{
    private readonly XLStreamingReader _reader;
    private readonly ReaderStyles _styles;
    private readonly bool _readFormulas;
    private readonly bool _date1904;
    private PartScanner? _part;
    private char[] _scratch = new char[256];
    private char[] _attributeScratch = new char[64];
    private XLStreamingCell[] _cells = new XLStreamingCell[16];
    private int _count;
    private int _rowNumber;
    private int _lastRow;
    private int _lastColumn;
    private bool _sorted = true;
    private bool _started;
    private bool _faulted;
    private bool _disposed;
    private List<ReaderSharedString>? _sharedStrings;
    private Dictionary<uint, WorksheetSheetDataReader.SharedFormula>? _sharedFormulas;

    internal XLStreamingSheetReader(XLStreamingReader reader, XLStreamingSheetInfo info, ReaderStyles styles,
        PartScanner? part)
    {
        _reader = reader;
        _styles = styles;
        _readFormulas = reader.Options.ReadFormulas;
        _date1904 = reader.Date1904;
        _part = part;
        Info = info;
    }

    /// <summary>The worksheet this cursor reads.</summary>
    public XLStreamingSheetInfo Info { get; }

    /// <summary>
    /// The 1-based row number of the current row: the <c>r</c> of its <c>&lt;row&gt;</c>, or the row after the
    /// previous one when the file gives none. 0 before the first <see cref="ReadRow"/>.
    /// </summary>
    public int RowNumber => _rowNumber;

    /// <summary>
    /// The cells of the current row in file order, which Excel writes in ascending column order. Only the cells
    /// the file has are here. The span is valid until the next <see cref="ReadRow"/>; a cell copied out of it
    /// stays valid.
    /// </summary>
    public ReadOnlySpan<XLStreamingCell> Cells => _cells.AsSpan(0, _count);

    /// <summary>
    /// Moves to the next <c>&lt;row&gt;</c> that has at least one <c>&lt;c&gt;</c>. A row with no cells, which
    /// only formats the row, is passed over.
    /// </summary>
    /// <returns>False at the end of the sheet's cells.</returns>
    /// <exception cref="PartStructureException">
    /// The part is malformed, or a cell holds a value <see cref="XLWorkbook"/> also refuses: a number out of the
    /// range of a double, a date it cannot read, an element inside a value, or a rich text it cannot build. The
    /// cursor is then faulted.
    /// </exception>
    /// <exception cref="FormatException">A cell has a type or a reference that is not valid, as the model reports it.</exception>
    /// <exception cref="InvalidOperationException">An earlier call faulted.</exception>
    /// <exception cref="ObjectDisposedException">The cursor or its reader is disposed.</exception>
    public bool ReadRow()
    {
        ObjectDisposedException.ThrowIf(_disposed, this);
        if (_faulted)
            throw new InvalidOperationException("The reader faulted on an earlier row.");

        _count = 0;
        if (_part is null)
            return false;

        try
        {
            if (ReadNextRow(_part.Scanner))
                return true;

            Close();
            return false;
        }
        catch
        {
            _faulted = true;
            _count = 0;
            Close();
            throw;
        }
    }

    /// <summary>
    /// The value at a 1-based column of the current row, or <see cref="Blank.Value"/> when the row has no cell
    /// there. A binary search when the row's cells are in ascending column order, and a linear scan when not.
    /// </summary>
    public XLCellValue GetValue(int columnNumber)
    {
        var cells = Cells;
        if (_sorted)
        {
            int low = 0, high = cells.Length - 1;
            while (low <= high)
            {
                var middle = low + ((high - low) >> 1);
                var column = cells[middle].ColumnNumber;
                if (column == columnNumber)
                    return cells[middle].Value;

                if (column < columnNumber)
                    low = middle + 1;
                else
                    high = middle - 1;
            }

            return Blank.Value;
        }

        // As the model keeps it, the last cell written at a column wins.
        for (var i = cells.Length - 1; i >= 0; i--)
        {
            if (cells[i].ColumnNumber == columnNumber)
                return cells[i].Value;
        }

        return Blank.Value;
    }

    /// <summary>Releases the part's inflate stream and buffers. Safe to call more than once.</summary>
    public void Dispose()
    {
        if (_disposed)
            return;

        _disposed = true;
        _count = 0;
        Close();
        _reader.Release(this);
    }

    private void Close()
    {
        _part?.Dispose();
        _part = null;
    }

    private bool ReadNextRow(Utf8XmlScanner scanner)
    {
        if (!_started)
        {
            _started = true;
            if (!MoveToSheetData(scanner))
                return false;
        }

        while (StreamingReaderParts.ReadChild(scanner))
        {
            if (!StreamingReaderParts.IsMain(scanner, "row"u8))
            {
                scanner.SkipElement();
                continue;
            }

            var rowIndex = ReadRowIndex(scanner);
            if (rowIndex == 0)
                rowIndex = _lastRow + 1;
            _lastRow = rowIndex;

            if (scanner.IsEmptyElement)
                continue;

            _lastColumn = 0;
            _sorted = true;
            while (StreamingReaderParts.ReadChild(scanner))
            {
                if (StreamingReaderParts.IsMain(scanner, "c"u8))
                    ReadCell(scanner, rowIndex);
                else
                    scanner.SkipElement();
            }

            if (_count > 0)
            {
                _rowNumber = rowIndex;
                return true;
            }
        }

        return false;
    }

    /// <summary>Moves into the root's <c>&lt;sheetData&gt;</c>. False when the part has none, or an empty one.</summary>
    private static bool MoveToSheetData(Utf8XmlScanner scanner)
    {
        if (!StreamingReaderParts.MoveToRoot(scanner))
            return false;

        while (StreamingReaderParts.ReadChild(scanner))
        {
            if (StreamingReaderParts.IsMain(scanner, "sheetData"u8))
            {
                if (!scanner.IsEmptyElement)
                    return true;

                scanner.SkipElement();
                return false;
            }

            scanner.SkipElement();
        }

        return false;
    }

    /// <summary>The <c>r</c> of a <c>&lt;row&gt;</c>, or 0 when it has none or a malformed one, as the model reads it.</summary>
    private int ReadRowIndex(Utf8XmlScanner scanner)
    {
        var rowIndex = 0;
        var attributes = scanner.Attributes;
        while (attributes.MoveNext())
        {
            if (attributes.Namespace == XmlNs.None && attributes.LocalName.SequenceEqual("r"u8))
                _ = CellValueDecoder.TryParseOoxmlNonNegativeInt(AttributeChars(scanner, attributes.RawValue), out rowIndex);
        }

        return rowIndex;
    }

    private void ReadCell(Utf8XmlScanner scanner, int rowIndex)
    {
        if (!TryReadCanonicalAttributes(scanner.RawAttributes, out var reference, out var styleIndex, out var kind))
            ReadAttributes(scanner, out reference, out styleIndex, out kind);

        if (reference is null && _lastColumn == XLHelper.MaxColumnNumber)
            throw PartStructureException.InvalidCellReference(Info.Name, $"R{rowIndex}C{_lastColumn + 1}");

        var address = reference ?? new Point(rowIndex, _lastColumn + 1);
        _lastColumn = address.Column;

        XLCellValue value = Blank.Value;
        var hasFormula = false;
        string? formula = null;
        if (scanner.IsEmptyElement)
        {
            if (kind is CellKind.SharedString or CellKind.String)
                value = string.Empty;
        }
        else
        {
            // The children are looked for in schema order, as the model looks for them.
            var hasChild = StreamingReaderParts.ReadChild(scanner);
            if (hasChild && StreamingReaderParts.IsMain(scanner, "f"u8))
            {
                hasFormula = true;
                if (_readFormulas)
                    formula = ReadFormula(scanner, address);
                else
                    scanner.SkipElement();

                hasChild = StreamingReaderParts.ReadChild(scanner);
            }

            if (hasChild && StreamingReaderParts.IsMain(scanner, "v"u8))
            {
                var length = scanner.ReadElementText(ref _scratch, TextMode.CellValue);
                if (length == Utf8XmlScanner.ChildElement)
                    throw PartStructureException.ElementInCellValue(CellName(address));

                value = Decode(kind, _scratch.AsSpan(0, length), styleIndex, address);
                hasChild = StreamingReaderParts.ReadChild(scanner);
            }
            else if (kind is CellKind.SharedString or CellKind.String)
            {
                value = string.Empty;
            }

            if (hasChild && StreamingReaderParts.IsMain(scanner, "is"u8))
            {
                if (kind == CellKind.InlineString)
                    value = ReadInlineString(scanner, address);
                else
                    scanner.SkipElement();

                hasChild = StreamingReaderParts.ReadChild(scanner);
            }

            for (; hasChild; hasChild = StreamingReaderParts.ReadChild(scanner))
                scanner.SkipElement();
        }

        if (_date1904 && kind == CellKind.Number)
            value = CellValueDecoder.ShiftFrom1904(value);

        if (_count == _cells.Length)
            Array.Resize(ref _cells, _count * 2);

        if (_count > 0 && address.Column <= _cells[_count - 1].ColumnNumber)
            _sorted = false;

        _cells[_count++] = new XLStreamingCell(address.Column, value, styleIndex, hasFormula, formula);
    }

    private XLCellValue Decode(CellKind kind, ReadOnlySpan<char> text, int styleIndex, Point address)
    {
        switch (kind)
        {
            case CellKind.Number:
                return CellValueDecoder.TryDecodeNumber(text, _styles.NumberKindOf(styleIndex), out var number)
                    ? number
                    : Blank.Value;
            case CellKind.SharedString:
                return SharedString(text, address);
            case CellKind.String:
                return CellValueDecoder.DecodeText(text);
            case CellKind.Boolean:
                return CellValueDecoder.DecodeBoolean(text);
            case CellKind.Error:
                return CellValueDecoder.TryDecodeError(text, out var error) ? error : Blank.Value;
            case CellKind.Date:
                return CellValueDecoder.DecodeDate(text, Info.Name, address);
            default:
                // An inline string's value is in its <is>.
                return Blank.Value;
        }
    }

    private string SharedString(ReadOnlySpan<char> text, Point address)
    {
        var sharedStrings = _sharedStrings ??= _reader.SharedStrings;
        if (!CellValueDecoder.TryParseSharedStringIndex(text, out var index) || (uint)index >= (uint)sharedStrings.Count)
            return string.Empty;

        var entry = sharedStrings[index];
        return entry.Fault is { } fault
            ? throw PartStructureException.MalformedCellText(CellName(address), fault)
            : entry.Text;
    }

    /// <summary>The text of an <c>&lt;is&gt;</c>, as the model's <c>LoadInlineStringXml</c> makes it.</summary>
    private string ReadInlineString(Utf8XmlScanner scanner, Point address)
    {
        if (scanner.IsEmptyElement)
        {
            scanner.SkipElement();
            return string.Empty;
        }

        var maxDepth = scanner.Depth + WorksheetSheetDataReader.MaxInlineStringDepth;
        if (!StreamingReaderParts.ReadChild(scanner))
            return string.Empty;

        RichText rich;
        if (StreamingReaderParts.IsMain(scanner, "t"u8))
        {
            var length = scanner.ReadElementText(ref _scratch, TextMode.InlineText);
            if (!StreamingReaderParts.ReadChild(scanner))
                return XmlEncoder.DecodeString(_scratch.AsSpan(0, length));

            rich = new RichText { FirstText = new string(_scratch, 0, length) };
        }
        else
        {
            rich = new RichText();
        }

        if (!rich.ReadChildren(scanner, TextMode.InlineText, maxDepth, ref _scratch, onFirstChild: true))
            throw PartStructureException.InlineStringTooDeep(CellName(address), WorksheetSheetDataReader.MaxInlineStringDepth);

        // As the model reads the SDK's InlineString: its first <t> wins over runs, unless it has a phonetic run.
        if (rich.FirstText is { } first && !rich.HasPhonetics)
            return XmlEncoder.DecodeString(first);

        var cellText = rich.CellText(out var fault);
        return fault is null ? cellText : throw PartStructureException.MalformedCellText(CellName(address), fault);
    }

    /// <summary>The A1 text of the cell's <c>&lt;f&gt;</c>, as the model's <c>SetCellFormulaXml</c> loads it.</summary>
    private string? ReadFormula(Utf8XmlScanner scanner, Point address)
    {
        var type = CellFormulaValues.Normal;
        uint? sharedIndex = null;
        string? reference = null, input1 = null, input2 = null;
        bool is2D = false, input1Deleted = false, input2Deleted = false, isRow = false;
        var attributes = scanner.Attributes;
        while (attributes.MoveNext())
        {
            if (attributes.Namespace != XmlNs.None)
                continue;

            var name = attributes.LocalName;
            if (name.SequenceEqual("t"u8))
                type = WorksheetSheetDataReader.ParseFormulaType(AttributeChars(scanner, attributes.RawValue));
            else if (name.SequenceEqual("si"u8))
                sharedIndex = uint.Parse(AttributeChars(scanner, attributes.RawValue), CultureInfo.InvariantCulture);
            else if (name.SequenceEqual("ref"u8))
                reference = AttributeChars(scanner, attributes.RawValue).ToString();
            else if (name.SequenceEqual("r1"u8))
                input1 = AttributeChars(scanner, attributes.RawValue).ToString();
            else if (name.SequenceEqual("r2"u8))
                input2 = AttributeChars(scanner, attributes.RawValue).ToString();
            else if (name.SequenceEqual("dt2D"u8))
                is2D = WorksheetSheetDataReader.ParseXmlBool(AttributeChars(scanner, attributes.RawValue));
            else if (name.SequenceEqual("del1"u8))
                input1Deleted = WorksheetSheetDataReader.ParseXmlBool(AttributeChars(scanner, attributes.RawValue));
            else if (name.SequenceEqual("del2"u8))
                input2Deleted = WorksheetSheetDataReader.ParseXmlBool(AttributeChars(scanner, attributes.RawValue));
            else if (name.SequenceEqual("dtr"u8))
                isRow = WorksheetSheetDataReader.ParseXmlBool(AttributeChars(scanner, attributes.RawValue));
        }

        var length = scanner.ReadElementText(ref _scratch, TextMode.FormulaText);
        var text = new string(_scratch, 0, length);
        if (type == CellFormulaValues.Normal)
            return text;

        if (type == CellFormulaValues.Array)
            return reference is null ? null : text;

        if (type == CellFormulaValues.Shared)
        {
            return sharedIndex is { } index
                ? WorksheetSheetDataReader.SharedFormulaA1(text, address, index, _sharedFormulas ??= [], out _)
                : null;
        }

        return reference is null
            ? null
            : WorksheetSheetDataReader.DataTableFormula(reference, input1, input2, is2D, input1Deleted, input2Deleted,
                isRow).A1;
    }

    /// <summary>The <c>r</c>, <c>s</c> and <c>t</c> of a <c>&lt;c&gt;</c>, each decoded and parsed as the model reads it.</summary>
    private void ReadAttributes(Utf8XmlScanner scanner, out Point? reference, out int styleIndex, out CellKind kind)
    {
        reference = null;
        styleIndex = 0;
        kind = CellKind.Number;
        var attributes = scanner.Attributes;
        while (attributes.MoveNext())
        {
            if (attributes.Namespace != XmlNs.None)
                continue;

            var name = attributes.LocalName;
            if (name.Length != 1)
                continue;

            switch (name[0])
            {
                case (byte)'r':
                    var chars = AttributeChars(scanner, attributes.RawValue);
                    reference = Point.TryParse(chars, out var point)
                        ? point
                        : throw PartStructureException.InvalidCellReference(Info.Name, chars.ToString());
                    break;
                case (byte)'s':
                    // A malformed s leaves the default style, as the model reads it.
                    _ = CellValueDecoder.TryParseOoxmlNonNegativeInt(AttributeChars(scanner, attributes.RawValue), out styleIndex);
                    break;
                case (byte)'t':
                    kind = CellValueDecoder.ParseKind(AttributeChars(scanner, attributes.RawValue));
                    break;
            }
        }
    }

    /// <summary>
    /// <see cref="ReadAttributes"/> for the attributes as Excel writes them: unprefixed names of letters and
    /// digits, each followed by <c>="</c>, separated by spaces, with an <c>r</c>, <c>s</c> and <c>t</c> in their
    /// canonical spelling. False for anything else, which <see cref="ReadAttributes"/> then reads, so that the
    /// two cannot read a cell differently.
    /// </summary>
    private static bool TryReadCanonicalAttributes(ReadOnlySpan<byte> raw, out Point? reference, out int styleIndex,
        out CellKind kind)
    {
        reference = null;
        styleIndex = 0;
        kind = CellKind.Number;
        var i = 0;
        while (true)
        {
            while (i < raw.Length && raw[i] == (byte)' ')
                i++;

            if (i == raw.Length)
                return true;

            var nameStart = i;
            while (i < raw.Length && char.IsAsciiLetterOrDigit((char)raw[i]))
                i++;

            var nameLength = i - nameStart;
            if (nameLength == 0 || i + 1 >= raw.Length || raw[i] != (byte)'=' || raw[i + 1] != (byte)'"')
                return false;

            i += 2;
            var valueStart = i;
            while (i < raw.Length && raw[i] != (byte)'"')
                i++;

            if (i == raw.Length)
                return false;

            var value = raw[valueStart..i];
            i++;
            if (nameLength != 1)
                continue;

            switch (raw[nameStart])
            {
                case (byte)'r':
                    if (!TryParseCanonicalReference(value, out var point))
                        return false;
                    reference = point;
                    break;
                case (byte)'s':
                    if (!TryParseCanonicalIndex(value, out styleIndex))
                        return false;
                    break;
                case (byte)'t':
                    if (CanonicalKind(value) is not { } canonical)
                        return false;
                    kind = canonical;
                    break;
            }
        }
    }

    /// <summary>
    /// A reference of one to three capital letters and a row without a leading zero, inside the sheet: the
    /// subset of what <see cref="Point.TryParse"/> accepts that Excel writes, read to the same point.
    /// </summary>
    private static bool TryParseCanonicalReference(ReadOnlySpan<byte> raw, out Point point)
    {
        point = default;
        var i = 0;
        var column = 0;
        for (; i < raw.Length && i < 3 && (uint)(raw[i] - 'A') <= 'Z' - 'A'; i++)
            column = column * 26 + raw[i] - 'A' + 1;

        var digits = raw.Length - i;
        if (i == 0 || digits is < 1 or > XLHelper.MaxRowDigits || raw[i] == (byte)'0')
            return false;

        var row = 0;
        for (; i < raw.Length; i++)
        {
            var digit = (uint)(raw[i] - '0');
            if (digit > 9)
                return false;

            row = row * 10 + (int)digit;
        }

        if (row > XLHelper.MaxRowNumber || column > XLHelper.MaxColumnNumber)
            return false;

        point = new Point(row, column);
        return true;
    }

    /// <summary>One to nine ASCII digits, read as <see cref="CellValueDecoder.TryParseOoxmlNonNegativeInt"/> reads them.</summary>
    private static bool TryParseCanonicalIndex(ReadOnlySpan<byte> raw, out int index)
    {
        index = 0;
        if (raw.Length is < 1 or > 9)
            return false;

        foreach (var b in raw)
        {
            var digit = (uint)(b - '0');
            if (digit > 9)
                return false;

            index = index * 10 + (int)digit;
        }

        return true;
    }

    /// <summary>The kind of the seven spellings of <c>t</c> that <see cref="CellValueDecoder.ParseKind"/> accepts, or null for any other.</summary>
    private static CellKind? CanonicalKind(ReadOnlySpan<byte> raw)
    {
        if (raw.Length == 1)
        {
            return raw[0] switch
            {
                (byte)'s' => CellKind.SharedString,
                (byte)'n' => CellKind.Number,
                (byte)'b' => CellKind.Boolean,
                (byte)'e' => CellKind.Error,
                (byte)'d' => CellKind.Date,
                _ => null,
            };
        }

        if (raw.SequenceEqual("str"u8))
            return CellKind.String;

        return raw.SequenceEqual("inlineStr"u8) ? CellKind.InlineString : null;
    }

    /// <summary>
    /// An attribute value as characters. A value of printable ASCII without a reference, which is every <c>r</c>,
    /// <c>s</c> and <c>t</c> Excel writes, is widened as it is; anything else is decoded as XML.
    /// </summary>
    private ReadOnlySpan<char> AttributeChars(Utf8XmlScanner scanner, ReadOnlySpan<byte> raw)
    {
        if (raw.Length <= _attributeScratch.Length)
        {
            var chars = _attributeScratch.AsSpan(0, raw.Length);
            var i = 0;
            for (; i < raw.Length; i++)
            {
                var b = raw[i];
                if ((uint)(b - 0x20) >= 0x5F || b == (byte)'&')
                    break;

                chars[i] = (char)b;
            }

            if (i == raw.Length)
                return chars;
        }

        var length = scanner.DecodeAttribute(raw, ref _attributeScratch);
        return _attributeScratch.AsSpan(0, length);
    }

    /// <summary>A cell as a load error names it: <c>'Sheet'!A1</c>.</summary>
    private string CellName(Point address) => $"'{Info.Name}'!{address}";
}
