using System;
using System.Buffers;
using System.Globalization;
using System.IO;
using System.Text;
using System.Xml;
using XLibur.Excel.Coordinates;
using XLibur.Excel.RichText;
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

    private readonly XmlWriter _xml;
    private readonly Stream _output;
    private readonly string _prefix;
    private readonly byte[][] _startTags;
    private readonly byte[][] _endTags;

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
        Span<char> reference = stackalloc char[CellXmlWriter.CellRefBufferLength];
        var length = point.Format(reference);
        Reserve(length);
        for (var i = 0; i < length; i++)
            _buffer[_length + i] = (byte)reference[i];

        _length += length;
        Append((byte)'"');
    }

    internal void SpansAttribute(int maxColumn)
    {
        AttributeStart("spans"u8);
        Append("1:"u8);
        AppendNumber(maxColumn);
        Append((byte)'"');
    }

    internal void X14AcAttribute(ReadOnlySpan<byte> name, double value, string format)
    {
        _x14AcQualifier ??= Encoding.ASCII.GetBytes(
            (_xml.LookupPrefix(X14Ac2009SsNs)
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

    internal void Number(double value, string format)
    {
        CloseStartTag();
        AppendNumber(value, format);
    }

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
        _xml.WriteEndElement();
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
            _xml.WriteString(string.Empty);
            _xml.Flush();
            _started = true;
        }

        if (_buffer.Length - _length >= count)
            return;

        WriteBuffer();
        if (_buffer.Length >= count)
            return;

        ArrayPool<byte>.Shared.Return(_buffer);
        _buffer = ArrayPool<byte>.Shared.Rent(count);
    }

    private void WriteBuffer()
    {
        _output.Write(_buffer, 0, _length);
        _length = 0;
    }
}
