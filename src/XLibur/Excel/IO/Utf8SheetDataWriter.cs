using System;
using System.Buffers;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.Unicode;
using System.Xml;
using XLibur.Excel.RichText;
using static XLibur.Excel.IO.OpenXmlConst;

namespace XLibur.Excel.IO;

/// <summary>
/// Writes the content of <c>&lt;sheetData&gt;</c> as UTF-8 straight into the part stream, the same
/// bytes the <see cref="XmlWriter"/> that writes the rest of the part would produce.
/// </summary>
/// <remarks>
/// Created once the <see cref="XmlWriter"/> has written the <c>&lt;sheetData&gt;</c> start tag. The
/// first write closes that tag through the writer and drains it into the stream, and from there
/// bytes are buffered here and written to the stream in large blocks. <see cref="Finish"/> writes
/// what is left, after which the writer can write the end tag. A sheet with no rows never starts,
/// so the writer closes the element as <c>&lt;sheetData /&gt;</c> as before.
/// <para>
/// Text is written as <see cref="XmlWriter"/> writes it with <see cref="PartXmlWriter"/>'s
/// settings: <c>&amp;</c>, <c>&lt;</c> and <c>&gt;</c> are escaped, and every other character
/// that writer passes through unchanged is encoded here. Text holding anything else (a line break,
/// a control character, a surrogate, U+FFFE or U+FFFF) is rendered by a scratch writer with the
/// same settings, so line breaks become <see cref="Environment.NewLine"/> and an invalid
/// character throws the same exception. Rich text is rendered the same way.
/// </para>
/// </remarks>
internal sealed class Utf8SheetDataWriter : IDisposable
{
    private const int BufferSize = 64 * 1024;

    /// <summary>The longest number this writes: a <c>double</c> in "R" or "G15" form is 24 chars.</summary>
    private const int MaxNumberLength = 32;

    /// <summary>The local names of <see cref="Element"/>, in its order.</summary>
    private static readonly string[] LocalNames = ["row", "c", "v", "f", "is", "t"];

    private static readonly SearchValues<char> TextEscapes = SearchValues.Create("&<>");

    private static readonly SearchValues<char> AttributeEscapes = SearchValues.Create("&<>\"");

    /// <summary>
    /// The characters element text cannot be encoded here for: everything below U+0020 but the tab
    /// (line breaks are converted, the rest are invalid), surrogates, and U+FFFE and U+FFFF.
    /// </summary>
    private static readonly SearchValues<char> TextNeedsWriter = SearchValues.Create(
        "\u0000\u0001\u0002\u0003\u0004\u0005\u0006\u0007\u0008\u000A\u000B\u000C\u000D\u000E\u000F" +
        "\u0010\u0011\u0012\u0013\u0014\u0015\u0016\u0017\u0018\u0019\u001A\u001B\u001C\u001D\u001E\u001F" +
        Surrogates() + "￾￿");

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

    /// <param name="xml">The writer of the part, with the <c>&lt;sheetData&gt;</c> start tag just written.</param>
    /// <param name="output">The stream <paramref name="xml"/> writes into. It is flushed once, when the
    /// first row starts, so it must be one whose flush does not change what it holds.</param>
    internal Utf8SheetDataWriter(XmlWriter xml, Stream output)
    {
        _xml = xml;
        _output = output;
        _prefix = xml.LookupPrefix(Main2006SsNs)
                  ?? throw new InvalidOperationException("The sheetData element is not in the main namespace.");

        var qualifier = _prefix.Length == 0 ? string.Empty : _prefix + ":";
        _startTags = Array.ConvertAll(LocalNames, name => Encoding.ASCII.GetBytes("<" + qualifier + name));
        _endTags = Array.ConvertAll(LocalNames, name => Encoding.ASCII.GetBytes("</" + qualifier + name + ">"));
    }

    /// <summary>The elements of <c>&lt;sheetData&gt;</c> this writes.</summary>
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

    /// <summary>
    /// Ends <paramref name="element"/>, as <c>/&gt;</c> when nothing was written into it, as the
    /// <see cref="XmlWriter"/> does.
    /// </summary>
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

    internal void Attribute(ReadOnlySpan<byte> name, string value)
    {
        AttributeStart(name);
        if (value.AsSpan().IndexOfAnyExceptInRange(' ', '~') >= 0)
            Append(Scratch.AttributeValue(value));
        else
            AppendEscaped(value, AttributeEscapes);

        Append((byte)'"');
    }

    /// <summary>
    /// An attribute whose value is ASCII that needs no escaping, such as a cell reference.
    /// </summary>
    internal void AsciiAttribute(ReadOnlySpan<byte> name, ReadOnlySpan<char> value)
    {
        AttributeStart(name);
        Reserve(value.Length);
        Encoding.ASCII.GetBytes(value, _buffer.AsSpan(_length));
        _length += value.Length;
        Append((byte)'"');
    }

    /// <summary>The <c>spans</c> attribute of a row, <c>1:</c> to <paramref name="maxColumn"/>.</summary>
    internal void SpansAttribute(int maxColumn)
    {
        AttributeStart("spans"u8);
        Append("1:"u8);
        AppendNumber(maxColumn);
        Append((byte)'"');
    }

    /// <summary>An attribute in the <c>x14ac</c> namespace, which the part's root declares.</summary>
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

    /// <summary>Element text, escaped as <see cref="XmlWriter.WriteString"/> escapes it.</summary>
    internal void Text(string text)
    {
        CloseStartTag();
        if (text.AsSpan().ContainsAny(TextNeedsWriter))
            Append(Scratch.Text(text));
        else
            AppendEscaped(text, TextEscapes);
    }

    /// <summary>The runs, phonetic runs and phonetic properties of a rich text, inside its open parent.</summary>
    internal void RichText(XLImmutableRichText richText, XLWorkbook.SaveContext context)
    {
        var elements = Scratch.RichText(richText, context);
        if (elements.IsEmpty)
            return;

        CloseStartTag();
        Append(elements);
    }

    /// <summary>Writes what is buffered to the part, so the <see cref="XmlWriter"/> can go on.</summary>
    internal void Finish()
    {
        if (_length == 0)
            return;

        _output.Write(_buffer, 0, _length);
        _length = 0;
    }

    public void Dispose()
    {
        ArrayPool<byte>.Shared.Return(_buffer);
        _buffer = [];
        _scratch?.Dispose();
    }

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

    /// <summary>Text with no surrogate, so every char is at most three bytes.</summary>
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

    /// <summary>
    /// Makes room for <paramref name="count"/> bytes: writes the buffer out when it is full, and
    /// grows it only for text longer than the buffer.
    /// </summary>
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

        Finish();
        if (_buffer.Length >= count)
            return;

        ArrayPool<byte>.Shared.Return(_buffer);
        _buffer = ArrayPool<byte>.Shared.Rent(count);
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

        /// <summary>The length of <c>&lt;x:_ v="</c>, before an attribute value.</summary>
        private readonly int _attributeValueStart;

        internal ScratchWriter(string prefix)
        {
            _xml = PartXmlWriter.Create(_stream, closeOutput: false);
            _xml.WriteStartElement(prefix, "_", Main2006SsNs);
            _xml.WriteString(string.Empty);
            _xml.Flush();
            _stream.SetLength(0);
            _attributeValueStart = (prefix.Length == 0 ? 0 : prefix.Length + 1) + "<_ v=\"".Length;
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

        internal ReadOnlySpan<byte> AttributeValue(string value)
        {
            _xml.WriteStartElement("_", Main2006SsNs);
            _xml.WriteAttributeString("v", value);
            _xml.WriteEndElement();
            var element = Take();
            return element[_attributeValueStart..^"\" />".Length];
        }

        public void Dispose() => _xml.Dispose();

        /// <summary>What was written since the last call. Valid until the next write.</summary>
        private ReadOnlySpan<byte> Take()
        {
            _xml.Flush();
            var length = (int)_stream.Length;
            _stream.SetLength(0);
            return _stream.GetBuffer().AsSpan(0, length);
        }
    }
}
