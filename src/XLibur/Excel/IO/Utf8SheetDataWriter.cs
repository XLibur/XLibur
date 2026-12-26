using System;
using System.Buffers;
using System.Globalization;
using System.IO;
using System.Text;
using System.Xml;
using XLibur.Excel.Coordinates;
using XLibur.Excel.RichText;
using XLibur.Utils;
using static XLibur.Excel.IO.OpenXmlConst;

namespace XLibur.Excel.IO;

/// <summary>
/// Writes a <c>&lt;sheetData&gt;</c> element: its start and end tags through the part's
/// <see cref="XmlWriter"/>, and its rows and cells as UTF-8 straight into the stream that writer
/// writes to, byte for byte what the writer would have written.
/// </summary>
internal sealed class Utf8SheetDataWriter : IDisposable
{
    internal const int BufferSize = 64 * 1024;

    private const int MaxNumberLength = 32;

    /// <summary>The digits of the last row number, <c>1048576</c>.</summary>
    private const int MaxRowDigits = 7;

    /// <summary>Room for <c>" spans="1:16384"</c>, with the quote that closes the row number before it.</summary>
    private const int MaxSpansLength = 20;

    /// <summary>Room for the reference, <c>s</c> and <c>t</c> attributes of a cell, with their quotes.</summary>
    private const int MaxCellAttributesLength = 40;

    /// <summary>Both are null in a writer of rows alone. See <see cref="ForRows"/>.</summary>
    private readonly XmlWriter? _xml;
    private readonly Stream? _output;
    private readonly string _prefix;
    private readonly byte[][] _startTags;
    private readonly byte[][] _endTags;
    private readonly byte[] _rowStart;
    private readonly byte[] _cellStart;
    private readonly byte[] _valueStart;
    private readonly byte[] _valueCellEnd;
    private readonly int _maxValueCellLength;
    private readonly byte[] _rowDigits = new byte[MaxRowDigits];
    private int _rowDigitCount;
    private int _rowOfDigits;

    private byte[] _buffer = ArrayPool<byte>.Shared.Rent(BufferSize);
    private int _length;
    private bool _started;
    private bool _startTagOpen;
    private byte[]? _x14AcQualifier;
    private Utf8XmlText.ScratchWriter? _scratch;

    /// <summary>Writes the <c>&lt;sheetData&gt;</c> start tag.</summary>
    /// <param name="xml">The part's writer.</param>
    /// <param name="output">The stream <paramref name="xml"/> writes to. It is flushed when the first
    /// row starts, so its flush must not change what it holds.</param>
    internal Utf8SheetDataWriter(XmlWriter xml, Stream output)
    {
        _xml = xml;
        _output = output;
        xml.WriteStartElement("sheetData", Main2006SsNs);
        _prefix = xml.LookupPrefix(Main2006SsNs)!;

        var qualifier = _prefix.Length == 0 ? string.Empty : _prefix + ":";
        var elements = Enum.GetValues<Element>();
        _startTags = Array.ConvertAll(elements, e => Encoding.ASCII.GetBytes("<" + qualifier + LocalName(e)));
        _endTags = Array.ConvertAll(elements, e => Encoding.ASCII.GetBytes("</" + qualifier + LocalName(e) + ">"));
        _rowStart = Encoding.ASCII.GetBytes("<" + qualifier + "row r=\"");
        _cellStart = Encoding.ASCII.GetBytes("<" + qualifier + "c r=\"");
        _valueStart = Encoding.ASCII.GetBytes("><" + qualifier + "v>");
        _valueCellEnd = Encoding.ASCII.GetBytes("</" + qualifier + "v></" + qualifier + "c>");
        _maxValueCellLength = _cellStart.Length + MaxCellAttributesLength + _valueStart.Length + MaxNumberLength
                              + _valueCellEnd.Length;
    }

    private Utf8SheetDataWriter(Utf8SheetDataWriter sheetData)
    {
        _prefix = sheetData._prefix;
        _startTags = sheetData._startTags;
        _endTags = sheetData._endTags;
        _rowStart = sheetData._rowStart;
        _cellStart = sheetData._cellStart;
        _valueStart = sheetData._valueStart;
        _valueCellEnd = sheetData._valueCellEnd;
        _maxValueCellLength = sheetData._maxValueCellLength;
        _started = true;
    }

    /// <summary>
    /// A writer of whole rows of this element, which keeps them in <see cref="Written"/> until
    /// <see cref="Rows"/> adds them here. Another thread can use it while this one is in use.
    /// </summary>
    internal Utf8SheetDataWriter ForRows() => new(this);

    /// <summary>What a writer from <see cref="ForRows"/> holds.</summary>
    internal ReadOnlySpan<byte> Written => _buffer.AsSpan(0, _length);

    /// <summary>Drops what a writer from <see cref="ForRows"/> holds after <paramref name="length"/> bytes.</summary>
    internal void Truncate(int length)
    {
        _length = length;
        _startTagOpen = false;
    }

    /// <summary>Adds whole rows that a writer from <see cref="ForRows"/> wrote.</summary>
    internal void Rows(ReadOnlySpan<byte> rows)
    {
        CloseStartTag();
        Reserve(0);
        WriteBuffer();
        _output!.Write(rows);
    }

    internal enum Element
    {
        Row,
        C,
        V,
        F,
        Is,
        T,
    }

    internal void StartElement(Element element)
    {
        CloseStartTag();
        Append(_startTags[(int)element]);
        _startTagOpen = true;
    }

    internal void EndElement(Element element)
    {
        if (_startTagOpen)
        {
            Append(" />"u8);
            _startTagOpen = false;
            return;
        }

        Append(_endTags[(int)element]);
    }

    /// <summary>
    /// Opens a <c>row</c> element with its <c>r</c> attribute, and its <c>spans</c> when
    /// <paramref name="maxColumn"/> is known. The start tag is left open for more attributes.
    /// </summary>
    internal void StartRow(int rowNumber, int maxColumn)
    {
        CloseStartTag();
        Reserve(_rowStart.Length + MaxRowDigits + MaxSpansLength);
        var buffer = _buffer.AsSpan();
        var at = _length;

        _rowStart.CopyTo(buffer[at..]);
        at += _rowStart.Length;
        var digits = RowDigits(rowNumber);
        digits.CopyTo(buffer[at..]);
        at += digits.Length;
        buffer[at++] = (byte)'"';

        if (maxColumn > 0)
        {
            " spans=\"1:"u8.CopyTo(buffer[at..]);
            at += 10;
            maxColumn.TryFormat(buffer[at..], out var written, provider: CultureInfo.InvariantCulture);
            at += written;
            buffer[at++] = (byte)'"';
        }

        _length = at;
        _startTagOpen = true;
    }

    internal void Attribute(ReadOnlySpan<byte> name, int value)
    {
        AttributeStart(name);
        AppendNumber(value);
        Append((byte)'"');
    }

    internal void Attribute(ReadOnlySpan<byte> name, uint value)
    {
        AttributeStart(name);
        AppendNumber(value);
        Append((byte)'"');
    }

    internal void Attribute(ReadOnlySpan<byte> name, double value, string format)
    {
        AttributeStart(name);
        AppendNumber(value, format);
        Append((byte)'"');
    }

    /// <summary>
    /// An attribute holding a reference, an index or a fixed word, which are printable ASCII.
    /// </summary>
    internal void Attribute(ReadOnlySpan<byte> name, string value)
    {
        if (value.AsSpan().IndexOfAnyExceptInRange(' ', '~') >= 0)
            throw new ArgumentException($"'{value}' is not printable ASCII.", nameof(value));

        AttributeStart(name);
        AppendEscaped(value, Utf8XmlText.AttributeEscapes);
        Append((byte)'"');
    }

    /// <summary>The <c>r</c> attribute of a cell.</summary>
    internal void ReferenceAttribute(Point point)
    {
        AttributeStart("r"u8);
        Reserve(CellXmlWriter.CellRefBufferLength);
        _length += WriteReference(_buffer.AsSpan(_length), point);
        Append((byte)'"');
    }

    internal void X14AcAttribute(ReadOnlySpan<byte> name, double value, string format)
    {
        _x14AcQualifier ??= Encoding.ASCII.GetBytes(
            (_xml!.LookupPrefix(X14Ac2009SsNs)
             ?? throw new InvalidOperationException("The x14ac namespace is not declared on the worksheet.")) + ":");

        Append((byte)' ');
        Append(_x14AcQualifier);
        Append(name);
        Append("=\""u8);
        AppendNumber(value, format);
        Append((byte)'"');
    }

    internal void XmlSpacePreserve() => Append(" xml:space=\"preserve\""u8);

    internal void Number(int value)
    {
        CloseStartTag();
        AppendNumber(value);
    }

    internal void Number(double value)
    {
        CloseStartTag();
        Reserve(MaxNumberLength);
        _length += WriteCellNumber(_buffer.AsSpan(_length), value);
    }

    internal void SharedStringCell(Point point, uint styleId, int sharedStringId)
    {
        var at = StartValueCell(point, styleId, " t=\"s\""u8);
        sharedStringId.TryFormat(_buffer.AsSpan(at), out var written, provider: CultureInfo.InvariantCulture);
        EndValueCell(at + written);
    }

    internal void NumberCell(Point point, uint styleId, double value)
    {
        var at = StartValueCell(point, styleId, default);
        EndValueCell(at + WriteCellNumber(_buffer.AsSpan(at), value));
    }

    internal void BooleanCell(Point point, uint styleId, bool value)
    {
        var at = StartValueCell(point, styleId, " t=\"b\""u8);
        _buffer[at] = value ? (byte)'1' : (byte)'0';
        EndValueCell(at + 1);
    }

    internal void FormulaText(string formula) => Text(XmlEncoder.EncodeString(formula));

    internal void Text(string text)
    {
        CloseStartTag();
        if (text.AsSpan().ContainsAny(Utf8XmlText.TextNeedsWriter))
            Append(Scratch.Text(text));
        else
            AppendEscaped(text, Utf8XmlText.TextEscapes);
    }

    internal void RichText(XLImmutableRichText richText, XLWorkbook.SaveContext context)
    {
        var elements = Scratch.RichText(richText, context);
        if (elements.IsEmpty)
            return;

        CloseStartTag();
        Append(elements);
    }

    /// <summary>Writes out the rows and cells and the <c>&lt;sheetData&gt;</c> end tag.</summary>
    internal void End()
    {
        WriteBuffer();
        _xml!.WriteEndElement();
    }

    public void Dispose()
    {
        ArrayPool<byte>.Shared.Return(_buffer);
        _buffer = [];
        _scratch?.Dispose();
    }

    private static string LocalName(Element element) => element switch
    {
        Element.Row => "row",
        Element.C => "c",
        Element.V => "v",
        Element.F => "f",
        Element.Is => "is",
        _ => "t",
    };

    private Utf8XmlText.ScratchWriter Scratch => _scratch ??= new Utf8XmlText.ScratchWriter(_prefix);

    /// <summary>
    /// Writes a cell up to the text of its <c>v</c> element, and reserves the rest of the cell.
    /// </summary>
    /// <returns>Where in the buffer the value goes. <see cref="EndValueCell"/> takes where it ends.</returns>
    private int StartValueCell(Point point, uint styleId, ReadOnlySpan<byte> typeAttribute)
    {
        CloseStartTag();
        Reserve(_maxValueCellLength);
        var buffer = _buffer.AsSpan();
        var at = _length;

        _cellStart.CopyTo(buffer[at..]);
        at += _cellStart.Length;

        at += WriteReference(buffer[at..], point);
        buffer[at++] = (byte)'"';

        // Style 0 is what a missing s means, and Excel does not write it.
        if (styleId != 0)
        {
            " s=\""u8.CopyTo(buffer[at..]);
            at += 4;
            styleId.TryFormat(buffer[at..], out var written, provider: CultureInfo.InvariantCulture);
            at += written;
            buffer[at++] = (byte)'"';
        }

        typeAttribute.CopyTo(buffer[at..]);
        at += typeAttribute.Length;
        _valueStart.CopyTo(buffer[at..]);
        return at + _valueStart.Length;
    }

    /// <summary>
    /// Writes the A1 reference of <paramref name="point"/>. The digits of a row are formatted once
    /// for all its cells.
    /// </summary>
    private int WriteReference(Span<byte> destination, Point point)
    {
        var letters = WriteColumnLetters(destination, point.Column);
        var digits = RowDigits(point.Row);
        digits.CopyTo(destination[letters..]);
        return letters + digits.Length;
    }

    private ReadOnlySpan<byte> RowDigits(int rowNumber)
    {
        if (rowNumber != _rowOfDigits)
        {
            if (!rowNumber.TryFormat(_rowDigits, out _rowDigitCount, provider: CultureInfo.InvariantCulture))
                throw new InvalidOperationException($"Row {rowNumber} does not fit in {MaxRowDigits} bytes.");

            _rowOfDigits = rowNumber;
        }

        return _rowDigits.AsSpan(0, _rowDigitCount);
    }

    internal static int WriteColumnLetters(Span<byte> destination, int column)
    {
        const int Letters = 26;
        const int FirstTwoLetterColumn = Letters + 1;
        const int FirstThreeLetterColumn = FirstTwoLetterColumn + Letters * Letters;

        if (column < FirstTwoLetterColumn)
        {
            destination[0] = (byte)('A' + column - 1);
            return 1;
        }

        if (column < FirstThreeLetterColumn)
        {
            column -= FirstTwoLetterColumn;
            destination[0] = (byte)('A' + column / Letters);
            destination[1] = (byte)('A' + column % Letters);
            return 2;
        }

        column -= FirstThreeLetterColumn;
        destination[0] = (byte)('A' + column / (Letters * Letters));
        destination[1] = (byte)('A' + column / Letters % Letters);
        destination[2] = (byte)('A' + column % Letters);
        return 3;
    }

    /// <summary>
    /// Writes a number as a cell's <c>v</c> holds it, in <see cref="CellXmlWriter.NumberFormat"/>.
    /// A whole number that an <see cref="int"/> holds is formatted as that <see cref="int"/>: the
    /// text is the same, digit for digit, and it costs a fraction of the shortest round-trip search.
    /// The bits are compared, so negative zero is not such a number: its text is <c>-0</c>.
    /// </summary>
    internal static int WriteCellNumber(Span<byte> destination, double value)
    {
        var whole = (int)value;
        int written;
        if (BitConverter.DoubleToInt64Bits(whole) == BitConverter.DoubleToInt64Bits(value))
            whole.TryFormat(destination, out written, provider: CultureInfo.InvariantCulture);
        else
            value.TryFormat(destination, out written, CellXmlWriter.NumberFormat, CultureInfo.InvariantCulture);

        return written;
    }

    private void EndValueCell(int at)
    {
        _valueCellEnd.CopyTo(_buffer.AsSpan(at));
        _length = at + _valueCellEnd.Length;
    }

    private void AttributeStart(ReadOnlySpan<byte> name)
    {
        Append((byte)' ');
        Append(name);
        Append("=\""u8);
    }

    private void CloseStartTag()
    {
        if (_startTagOpen)
        {
            Append((byte)'>');
            _startTagOpen = false;
        }
    }

    private void AppendEscaped(ReadOnlySpan<char> text, SearchValues<char> escapes)
    {
        Reserve(text.Length * Utf8XmlText.MaxEscapedBytesPerChar);
        _length += Utf8XmlText.WriteEscaped(text, escapes, _buffer.AsSpan(_length));
    }

    private void AppendNumber(int value)
    {
        Reserve(MaxNumberLength);
        value.TryFormat(_buffer.AsSpan(_length), out var written, provider: CultureInfo.InvariantCulture);
        _length += written;
    }

    private void AppendNumber(uint value)
    {
        Reserve(MaxNumberLength);
        value.TryFormat(_buffer.AsSpan(_length), out var written, provider: CultureInfo.InvariantCulture);
        _length += written;
    }

    private void AppendNumber(double value, string format)
    {
        Reserve(MaxNumberLength);
        value.TryFormat(_buffer.AsSpan(_length), out var written, format, CultureInfo.InvariantCulture);
        _length += written;
    }

    private void Append(byte value)
    {
        Reserve(1);
        _buffer[_length++] = value;
    }

    private void Append(ReadOnlySpan<byte> bytes)
    {
        Reserve(bytes.Length);
        bytes.CopyTo(_buffer.AsSpan(_length));
        _length += bytes.Length;
    }

    private void Reserve(int count)
    {
        if (!_started)
        {
            // Closes the <sheetData> start tag and hands what the writer holds to the stream, ahead
            // of the first byte written here.
            _xml!.WriteString(string.Empty);
            _xml.Flush();
            _started = true;
        }

        if (_buffer.Length - _length >= count)
            return;

        if (_output is null)
        {
            Grow(count);
            return;
        }

        WriteBuffer();
        if (_buffer.Length >= count)
            return;

        ArrayPool<byte>.Shared.Return(_buffer);
        _buffer = ArrayPool<byte>.Shared.Rent(count);
    }

    private void Grow(int count)
    {
        var larger = ArrayPool<byte>.Shared.Rent(Math.Max(_buffer.Length * 2, _length + count));
        _buffer.AsSpan(0, _length).CopyTo(larger);
        ArrayPool<byte>.Shared.Return(_buffer);
        _buffer = larger;
    }

    private void WriteBuffer()
    {
        _output!.Write(_buffer, 0, _length);
        _length = 0;
    }
}
