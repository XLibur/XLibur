using System;
using System.Buffers;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.Unicode;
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

    private static readonly SearchValues<char> TextEscapes = SearchValues.Create("&<>");

    private static readonly SearchValues<char> AttributeEscapes = SearchValues.Create("&<>\"");

    /// <summary>
    /// The characters element text cannot be encoded here for: everything below U+0020 but the tab
    /// (line breaks are converted, the rest are invalid), surrogates, and U+FFFE and U+FFFF.
    /// </summary>
    private static readonly SearchValues<char> TextNeedsWriter = SearchValues.Create(
        "\u0000\u0001\u0002\u0003\u0004\u0005\u0006\u0007\u0008\u000A\u000B\u000C\u000D\u000E\u000F" +
        "\u0010\u0011\u0012\u0013\u0014\u0015\u0016\u0017\u0018\u0019\u001A\u001B\u001C\u001D\u001E\u001F" +
        Surrogates() + (char)0xFFFE + (char)0xFFFF);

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
    private ScratchWriter? _scratch;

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
        AppendEscaped(value, AttributeEscapes);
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
        if (text.AsSpan().ContainsAny(TextNeedsWriter))
            Append(Scratch.Text(text));
        else
            AppendEscaped(text, TextEscapes);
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

    private ScratchWriter Scratch => _scratch ??= new ScratchWriter(_prefix);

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
        while (true)
        {
            var i = text.IndexOfAny(escapes);
            AppendUtf8(i < 0 ? text : text[..i]);
            if (i < 0)
                return;

            Append(text[i] switch
            {
                '&' => "&amp;"u8,
                '<' => "&lt;"u8,
                '>' => "&gt;"u8,
                _ => "&quot;"u8,
            });
            text = text[(i + 1)..];
        }
    }

    private void AppendUtf8(ReadOnlySpan<char> text)
    {
        Reserve(text.Length * 3);
        Utf8.FromUtf16(text, _buffer.AsSpan(_length), out _, out var written);
        _length += written;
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

    private static string Surrogates()
    {
        var chars = new char[0xE000 - 0xD800];
        for (var i = 0; i < chars.Length; i++)
            chars[i] = (char)(0xD800 + i);

        return new string(chars);
    }

    /// <summary>
    /// An <see cref="XmlWriter"/> with the part's settings, writing into memory inside an element
    /// that binds the main namespace to the part's prefix, so what it writes is what the part's
    /// writer would write in its place.
    /// </summary>
    private sealed class ScratchWriter : IDisposable
    {
        private readonly MemoryStream _stream = new();
        private readonly XmlWriter _xml;

        internal ScratchWriter(string prefix)
        {
            _xml = PartXmlWriter.Create(_stream, closeOutput: false);
            _xml.WriteStartElement(prefix, "_", Main2006SsNs);
            _xml.WriteString(string.Empty);
            _xml.Flush();
            _stream.SetLength(0);
        }

        internal ReadOnlySpan<byte> Text(string text)
        {
            _xml.WriteString(text);
            return Take();
        }

        internal ReadOnlySpan<byte> RichText(XLImmutableRichText richText, XLWorkbook.SaveContext context)
        {
            TextSerializer.WriteRichTextElements(_xml, richText, context);
            return Take();
        }

        public void Dispose() => _xml.Dispose();

        private ReadOnlySpan<byte> Take()
        {
            _xml.Flush();
            var length = (int)_stream.Length;
            _stream.SetLength(0);
            return _stream.GetBuffer().AsSpan(0, length);
        }
    }
}
