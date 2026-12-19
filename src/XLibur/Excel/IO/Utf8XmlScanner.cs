using System;
using System.Buffers;
using System.IO;
using System.Runtime.CompilerServices;
using System.Text;
using System.Text.Unicode;

namespace XLibur.Excel.IO;

internal enum XmlToken : byte { StartTag, EndTag, End }

/// <summary>The namespace of a name. Main is SpreadsheetML and Relationships is the officeDocument relationships namespace, each Transitional or Strict.</summary>
internal enum XmlNs : byte { None, Main, Relationships, Other }

/// <summary>
/// What <see cref="Utf8XmlScanner.ReadElementText"/> does with whitespace and child elements. Each mode
/// is what the model load does with the same element.
/// </summary>
internal enum TextMode : byte
{
    /// <summary>
    /// A <c>&lt;v&gt;</c>: text and CDATA joined, whitespace kept. A child element stops the read with
    /// <see cref="Utf8XmlScanner.ChildElement"/>, so that the caller can name the cell (#1090).
    /// </summary>
    CellValue,

    /// <summary>A <c>&lt;t&gt;</c> of the shared strings: text and CDATA joined, whitespace kept. A child element is refused.</summary>
    SharedText,

    /// <summary>
    /// A <c>&lt;t&gt;</c> of an inline string. Text cut by a comment, a processing instruction, CDATA or an
    /// element is a run of pieces, and a piece of only whitespace is dropped unless
    /// <c>xml:space="preserve"</c> is in scope. The result is the first node that is left and not empty:
    /// the text up to the first CDATA or element, or the first CDATA when no text comes before it. Elements
    /// are passed over. This is what the SDK makes of such a string once the model has rewritten it.
    /// </summary>
    InlineText,

    /// <summary>An <c>&lt;f&gt;</c>: as <see cref="SharedText"/>.</summary>
    FormulaText,
}

/// <summary>
/// A pull tokenizer for UTF-8 XML over a stream, read in chunks. It reports start tags and end tags, and
/// reads the text of an element on request. Comments, processing instructions and the XML declaration are
/// skipped, and a DOCTYPE is refused. Only a tag must fit in the window. Text is decoded in pieces.
/// </summary>
/// <remarks>
/// The scanner checks nesting, tag and reference syntax, and the UTF-8 of text it decodes. It does not
/// check name characters, duplicate attributes, or text it skips, so it accepts some parts that
/// <see cref="System.Xml.XmlReader"/> refuses.
/// </remarks>
internal sealed class Utf8XmlScanner : IDisposable
{
    internal const int DefaultWindow = 64 * 1024;
    internal const int DefaultMaxTagBytes = 16 << 20;

    /// <summary>The result of <see cref="ReadElementText"/> in <see cref="TextMode.CellValue"/> for content that holds an element.</summary>
    internal const int ChildElement = -1;

    /// <summary>The most elements that may be open at once. It bounds the memory of the open-element stack.</summary>
    internal const int MaxDepth = 4096;

    private const int SniffBytes = 256;
    private const int ShortestReservedAttribute = 8;
    private const string StrictRelationshipsNs = "http://purl.oclc.org/ooxml/officeDocument/relationships";

    private static readonly SearchValues<byte> TextStops = SearchValues.Create(StopBytes("<&\r"u8));
    private static readonly SearchValues<byte> CDataStops = SearchValues.Create(StopBytes("]\r"u8));
    private static readonly SearchValues<byte> AttributeStops = SearchValues.Create(StopBytes("&<\t\n\r"u8));
    private static readonly SearchValues<char> Whitespace = SearchValues.Create(" \t\n\r");

    private readonly Stream _stream;
    private readonly Stream? _transcoder;
    private readonly string _partName;
    private readonly int _maxTagBytes;

    private byte[] _buf;
    private int _limit;
    private int _pos;
    private int _end;
    private long _base;
    private bool _eof;
    private bool _started;
    private bool _sawRoot;

    private XmlToken _token = XmlToken.EndTag;
    private bool _isEmpty;
    private XmlNs _ns;
    private int _depth;
    private long _tokenOffset;
    private int _nameStart;
    private int _nameLength;
    private int _prefixLength;
    private int _attrStart;
    private int _attrEnd;

    private Frame[] _frames = new Frame[16];
    private int _frameCount;
    private byte[] _names = new byte[128];
    private int _nameTop;

    private NsDeclaration[] _declarations = new NsDeclaration[8];
    private int _declarationCount;
    private byte[] _prefixes = new byte[32];
    private int _prefixTop;
    private XmlNs _defaultNs;
    private char[] _uriScratch = new char[96];

    /// <param name="part">The inflated part, as UTF-8. <see cref="Create"/> takes a part in another encoding.</param>
    /// <param name="partName">The part as the package names it, for errors.</param>
    /// <param name="initialWindow">The starting window size. A test sets it to 1 so that every token crosses a refill.</param>
    /// <param name="maxTagBytes">The largest single tag the window grows to hold before the part is refused.</param>
    internal Utf8XmlScanner(Stream part, string partName, int initialWindow = DefaultWindow, int maxTagBytes = DefaultMaxTagBytes)
        : this(part, null, partName, initialWindow, maxTagBytes)
    {
    }

    private Utf8XmlScanner(Stream part, Stream? transcoder, string partName, int initialWindow, int maxTagBytes)
    {
        ArgumentNullException.ThrowIfNull(part);
        ArgumentOutOfRangeException.ThrowIfLessThan(initialWindow, 1);

        _stream = part;
        _transcoder = transcoder;
        _partName = partName;
        _limit = initialWindow;
        _maxTagBytes = Math.Max(maxTagBytes, initialWindow);
        _buf = ArrayPool<byte>.Shared.Rent(initialWindow);
    }

    /// <summary>
    /// A scanner over a part in any encoding. The encoding comes from the byte order mark or the XML
    /// declaration, as <see cref="System.Xml.XmlReader"/> finds it, and a part that is not UTF-8 is
    /// transcoded on the way in. The part is left open.
    /// </summary>
    internal static Utf8XmlScanner Create(Stream part, string partName, int initialWindow = DefaultWindow,
        int maxTagBytes = DefaultMaxTagBytes)
    {
        ArgumentNullException.ThrowIfNull(part);

        var head = new byte[SniffBytes];
        var count = 0;
        try
        {
            int read;
            while (count < head.Length && (read = part.Read(head, count, head.Length - count)) > 0)
                count += read;
        }
        catch (Exception e) when (IsBadInput(e))
        {
            throw PartStructureException.UnreadablePart(partName, count, e);
        }

        var encoding = DetectEncoding(head.AsSpan(0, count), partName);
        Stream source = new PrefixedStream(head, count, part);
        if (encoding is null)
            return new Utf8XmlScanner(source, null, partName, initialWindow, maxTagBytes);

        var transcoder = Encoding.CreateTranscodingStream(source, encoding, Encoding.UTF8, leaveOpen: true);
        return new Utf8XmlScanner(transcoder, transcoder, partName, initialWindow, maxTagBytes);
    }

    /// <summary>The local name of the current tag. It stays valid until the next start tag is read.</summary>
    internal ReadOnlySpan<byte> LocalName
    {
        get
        {
            var skip = _prefixLength == 0 ? 0 : _prefixLength + 1;
            return _names.AsSpan(_nameStart + skip, _nameLength - skip);
        }
    }

    internal XmlNs Namespace => _ns;

    /// <summary>Whether the current start tag closes itself. Such an element has no end tag token.</summary>
    internal bool IsEmptyElement => _isEmpty;

    /// <summary>The number of elements open around the current tag. An end tag has the depth of its start tag.</summary>
    internal int Depth => _depth;

    /// <summary>The offset of the current tag in the part, counted in UTF-8 bytes.</summary>
    internal long ByteOffset => _tokenOffset;

    /// <summary>
    /// The attributes of the current start tag, namespace declarations included. They are valid until the
    /// next call that moves the scanner.
    /// </summary>
    internal AttributeEnumerator Attributes => new(this, RawAttributes);

    /// <summary>
    /// The bytes of the current start tag between its name and its end, as the file has them. Valid until the
    /// next call that moves the scanner.
    /// </summary>
    internal ReadOnlySpan<byte> RawAttributes =>
        _token == XmlToken.StartTag ? _buf.AsSpan(_attrStart, _attrEnd - _attrStart) : default;

    internal XmlToken Read()
    {
        if (!_started)
        {
            _started = true;
            if (Ensure(3) && Available.StartsWith("\uFEFF"u8))
                _pos += 3;
        }

        if (_token == XmlToken.End)
            return XmlToken.End;

        if (_token == XmlToken.StartTag && _isEmpty)
            PopFrame();

        return NextTag(resolve: true);
    }

    /// <summary>Moves past the end tag of the current start tag without decoding its content. The current token becomes that end tag.</summary>
    internal void SkipElement()
    {
        RequireStartTag();
        if (_isEmpty)
            CloseEmptyElement();
        else
            SkipToEndOfOpenElement();
    }

    /// <summary>
    /// Reads the content of the current start tag into <paramref name="scratch"/> as UTF-16 and moves past
    /// its end tag, which becomes the current token. References are decoded, CR LF and a lone CR become LF,
    /// and comments and processing instructions are passed over. <paramref name="mode"/> says what whitespace
    /// and a child element do.
    /// </summary>
    /// <param name="scratch">Where the text goes. It is replaced by a larger array when the text does not fit.</param>
    /// <param name="mode">Which element of the model load the content is read as.</param>
    /// <returns>
    /// The length of the text, or <see cref="ChildElement"/> in <see cref="TextMode.CellValue"/> when the
    /// content holds an element. The scanner then stands before that element.
    /// </returns>
    internal int ReadElementText(ref char[] scratch, TextMode mode)
    {
        RequireStartTag();
        if (_isEmpty)
        {
            CloseEmptyElement();
            return 0;
        }

        _attrStart = _attrEnd = 0;
        var dropWhitespace = mode == TextMode.InlineText && !_frames[_frameCount - 1].Preserve;
        var length = ReadShortAsciiText(ref scratch);
        if (length >= 0)
        {
            if (dropWhitespace && !scratch.AsSpan(0, length).ContainsAnyExcept(Whitespace))
                length = 0;

            ReadEndTag();
            return length;
        }

        length = 0;
        var piece = 0;
        var inCData = false;

        while (true)
        {
            var span = Available;
            var stop = span.IndexOfAny(inCData ? CDataStops : TextStops);
            var plain = stop < 0 ? span.Length : stop;
            if (plain > 0)
            {
                var consumed = AppendUtf8(span[..plain], ref scratch, ref length, isFinal: stop >= 0 || _eof);
                _pos += consumed;
                if (consumed < plain)
                {
                    ReadMore();
                    continue;
                }
            }

            if (stop < 0)
            {
                if (!ReadMore())
                    throw Truncated();
                continue;
            }

            switch (_buf[_pos])
            {
                case (byte)'\r':
                    if (_end - _pos < 2 && ReadMore())
                        continue;
                    Append('\n', ref scratch, ref length);
                    _pos++;
                    if (_pos < _end && _buf[_pos] == (byte)'\n')
                        _pos++;
                    break;

                case (byte)'&':
                    EnsureScratch(ref scratch, length + 2);
                    var referenceLength = TryDecodeReference(Available, _eof, scratch.AsSpan(length), out var written, _base + _pos);
                    if (referenceLength < 0)
                    {
                        ReadMore();
                        continue;
                    }

                    length += written;
                    _pos += referenceLength;
                    break;

                case (byte)']':
                    if (_end - _pos < 3)
                    {
                        if (!ReadMore())
                            throw Truncated();
                        continue;
                    }

                    if (_buf[_pos + 1] == (byte)']' && _buf[_pos + 2] == (byte)'>')
                    {
                        _pos += 3;
                        inCData = false;
                        piece = length;
                        if (mode == TextMode.InlineText && length > 0)
                        {
                            SkipToEndOfOpenElement();
                            return length;
                        }
                    }
                    else
                    {
                        Append(']', ref scratch, ref length);
                        _pos++;
                    }

                    break;

                case (byte)'<':
                    if (!Ensure(2))
                        throw Truncated();

                    if (dropWhitespace && !scratch.AsSpan(piece, length - piece).ContainsAnyExcept(Whitespace))
                        length = piece;
                    piece = length;

                    switch (_buf[_pos + 1])
                    {
                        case (byte)'/':
                            ReadEndTag();
                            return length;

                        case (byte)'?':
                            _pos += 2;
                            SkipUntil("?>"u8);
                            break;

                        case (byte)'!':
                            if (!OpensCData())
                            {
                                SkipUntil("-->"u8);
                            }
                            else if (mode == TextMode.InlineText && length > 0)
                            {
                                SkipUntil("]]>"u8);
                                SkipToEndOfOpenElement();
                                return length;
                            }
                            else
                            {
                                inCData = true;
                            }

                            break;

                        default:
                            if (mode == TextMode.CellValue)
                                return ChildElement;
                            if (mode != TextMode.InlineText)
                                throw Malformed("An element that holds only text has a child element.");

                            if (length > 0)
                            {
                                SkipToEndOfOpenElement();
                                return length;
                            }

                            ReadStartTag(resolve: false);
                            if (_isEmpty)
                                PopFrame();
                            else
                                SkipToEndOfOpenElement();
                            break;
                    }

                    break;

                default:
                    throw Malformed("A character is not allowed in XML.");
            }
        }
    }

    /// <summary>
    /// The text of a number, an index or a short word: printable ASCII with no reference, ended by an end tag.
    /// Returns its length with the scanner on that end tag, or -1 with nothing read when the content is anything else.
    /// </summary>
    private int ReadShortAsciiText(ref char[] scratch)
    {
        const int Longest = 32;
        EnsureScratch(ref scratch, Longest);
        var buffer = _buf;
        var limit = Math.Min(_end - 1, _pos + Longest);
        var length = 0;
        for (var i = _pos; i < limit; i++)
        {
            var b = buffer[i];
            if (b == (byte)'<')
            {
                if (buffer[i + 1] != (byte)'/')
                    return -1;

                _pos = i;
                return length;
            }

            if ((uint)(b - 0x20) >= 0x60 || b == (byte)'&')
                return -1;

            scratch[length++] = (char)b;
        }

        return -1;
    }

    /// <summary>
    /// Decodes a raw attribute value into <paramref name="scratch"/> as UTF-16: references are decoded, and
    /// a tab, a line feed, a carriage return and CR LF each become one space, as XML normalizes an attribute.
    /// </summary>
    /// <param name="raw">The value between its quotes, as <see cref="AttributeEnumerator.RawValue"/> gives it.</param>
    /// <param name="scratch">Where the value goes. It is replaced by a larger array when the value does not fit.</param>
    /// <returns>The length of the value.</returns>
    internal int DecodeAttribute(ReadOnlySpan<byte> raw, ref char[] scratch)
    {
        EnsureScratch(ref scratch, raw.Length);
        var length = 0;
        while (true)
        {
            var stop = raw.IndexOfAny(AttributeStops);
            var plain = stop < 0 ? raw : raw[..stop];
            if (Utf8.ToUtf16(plain, scratch.AsSpan(length), out _, out var written, replaceInvalidSequences: false)
                != OperationStatus.Done)
            {
                throw Malformed("A byte sequence is not valid UTF-8.", _tokenOffset);
            }

            length += written;
            if (stop < 0)
                return length;

            raw = raw[stop..];
            switch (raw[0])
            {
                case (byte)'&':
                    raw = raw[TryDecodeReference(raw, true, scratch.AsSpan(length), out written, _tokenOffset)..];
                    length += written;
                    break;

                case (byte)'<':
                    throw Malformed("An attribute value holds '<'.", _tokenOffset);

                case (byte)'\r':
                    scratch[length++] = ' ';
                    raw = raw[(raw.Length > 1 && raw[1] == (byte)'\n' ? 2 : 1)..];
                    break;

                case (byte)'\t' or (byte)'\n':
                    scratch[length++] = ' ';
                    raw = raw[1..];
                    break;

                default:
                    throw Malformed("A character is not allowed in XML.", _tokenOffset);
            }
        }
    }

    public void Dispose()
    {
        if (_buf.Length == 0)
            return;

        ArrayPool<byte>.Shared.Return(_buf);
        _buf = [];
        _pos = _end = _limit = 0;
        _eof = true;
        _transcoder?.Dispose();
    }

    private ReadOnlySpan<byte> Available => _buf.AsSpan(_pos, _end - _pos);

    private XmlToken NextTag(bool resolve)
    {
        while (true)
        {
            var lt = _pos < _end && _buf[_pos] == (byte)'<' ? 0 : Available.IndexOf((byte)'<');
            if (lt < 0)
            {
                _pos = _end;
                if (ReadMore())
                    continue;

                if (_frameCount > 0 || !_sawRoot)
                    throw Truncated();

                _token = XmlToken.End;
                _tokenOffset = _base + _pos;
                return XmlToken.End;
            }

            _pos += lt;
            if (_end - _pos < 2 && !Ensure(2))
                throw Truncated();

            switch (_buf[_pos + 1])
            {
                case (byte)'/':
                    ReadEndTag();
                    return XmlToken.EndTag;

                case (byte)'?':
                    _pos += 2;
                    SkipUntil("?>"u8);
                    break;

                case (byte)'!':
                    SkipUntil(OpensCData() ? "]]>"u8 : "-->"u8);
                    break;

                default:
                    ReadStartTag(resolve);
                    return XmlToken.StartTag;
            }
        }
    }

    private void ReadStartTag(bool resolve)
    {
        // A tag without attributes ends where its name does, and most tags of a sheet are such tags.
        var nameEnd = ScanName(_buf, _pos + 1, _end, out var colon);
        int length;
        var isEmpty = false;
        if (nameEnd < _end && _buf[nameEnd] == (byte)'>')
        {
            length = nameEnd + 1 - _pos;
        }
        else
        {
            // LocateTagEnd can refill, which moves the tag in the window and completes a name the window cut.
            length = LocateTagEnd();
            nameEnd = ScanName(_buf, _pos + 1, _pos + length - 1, out colon);

            isEmpty = _buf[_pos + length - 2] == (byte)'/';
        }

        var nameLength = nameEnd - _pos - 1;
        var attributesEnd = Math.Max(_pos + length - (isEmpty ? 2 : 1), nameEnd);
        if (nameLength == 0 || colon == 0 || colon == nameLength - 1)
            throw Malformed("A start tag has no valid name.");

        if (_frameCount == 0)
        {
            if (_sawRoot)
                throw Malformed("The part has more than one root element.");
            _sawRoot = true;
        }

        if (_frameCount == MaxDepth)
            throw PartStructureException.PartTooDeep(_partName, MaxDepth);

        if (_frameCount == _frames.Length)
            Array.Resize(ref _frames, _frames.Length * 2);
        if (_nameTop + nameLength > _names.Length)
            Array.Resize(ref _names, Math.Max(_names.Length * 2, _nameTop + nameLength));

        CopyName(_buf.AsSpan(_pos + 1, nameLength), _names.AsSpan(_nameTop, nameLength));
        ref var frame = ref _frames[_frameCount];
        frame = new Frame
        {
            NameStart = _nameTop,
            NameLength = nameLength,
            PrefixLength = Math.Max(colon, 0),
            DeclarationCount = _declarationCount,
            PrefixTop = _prefixTop,
            Preserve = _frameCount > 0 && _frames[_frameCount - 1].Preserve,
        };

        _tokenOffset = _base + _pos;
        if (resolve)
        {
            var attributes = _buf.AsSpan(nameEnd, attributesEnd - nameEnd);
            // The search for one byte is the cheaper one, and the attributes of a cell seldom hold an 'x'.
            if (attributes.Length >= ShortestReservedAttribute && attributes.Contains((byte)'x')
                && attributes.IndexOf("xml"u8) >= 0)
            {
                ReadReservedAttributes(attributes, ref frame);
            }

            frame.Ns = colon < 0 ? _defaultNs : ResolvePrefix(_buf.AsSpan(_pos + 1, colon));
        }

        _nameStart = frame.NameStart;
        _nameLength = nameLength;
        _prefixLength = frame.PrefixLength;
        _ns = frame.Ns;
        _attrStart = nameEnd;
        _attrEnd = attributesEnd;
        _depth = _frameCount;
        _isEmpty = isEmpty;
        _token = XmlToken.StartTag;

        _nameTop += nameLength;
        _frameCount++;
        _pos += length;
    }

    private void ReadEndTag()
    {
        if (_frameCount == 0)
            throw Malformed("An end tag has no start tag.");

        ref var frame = ref _frames[_frameCount - 1];
        var expected = _names.AsSpan(frame.NameStart, frame.NameLength);
        var length = expected.Length + 3;
        if (_end - _pos < length || _buf[_pos + length - 1] != (byte)'>' || !SameName(_buf.AsSpan(_pos + 2, expected.Length), expected))
        {
            length = LocateTagEnd();
            var name = _buf.AsSpan(_pos + 2, length - 3);
            var nameLength = name.Length;
            while (nameLength > 0 && name[nameLength - 1] <= (byte)' ')
                nameLength--;

            if (!name[..nameLength].SequenceEqual(expected))
                throw Malformed("An end tag does not match its start tag.");
        }

        _tokenOffset = _base + _pos;
        _pos += length;
        _nameStart = frame.NameStart;
        _nameLength = frame.NameLength;
        _prefixLength = frame.PrefixLength;
        _ns = frame.Ns;
        PopFrame();
        _depth = _frameCount;
        _isEmpty = false;
        _token = XmlToken.EndTag;
    }

    /// <summary>The index of the byte that ends the name that starts at <paramref name="from"/>, or <paramref name="limit"/>.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static int ScanName(byte[] buffer, int from, int limit, out int colon)
    {
        colon = -1;
        var i = from;
        for (; i < limit; i++)
        {
            var b = buffer[i];
            if (b <= (byte)' ' || b == (byte)'>' || b == (byte)'/')
                break;
            if (b == (byte)':' && colon < 0)
                colon = i - from;
        }

        return i;
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static void CopyName(ReadOnlySpan<byte> name, Span<byte> destination)
    {
        if (name.Length > 8)
        {
            name.CopyTo(destination);
            return;
        }

        for (var i = 0; i < name.Length; i++)
            destination[i] = name[i];
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static bool SameName(ReadOnlySpan<byte> name, ReadOnlySpan<byte> expected)
    {
        if (name.Length > 8)
            return name.SequenceEqual(expected);

        for (var i = 0; i < name.Length; i++)
        {
            if (name[i] != expected[i])
                return false;
        }

        return true;
    }

    private void CloseEmptyElement()
    {
        PopFrame();
        _isEmpty = false;
        _token = XmlToken.EndTag;
    }

    private void SkipToEndOfOpenElement()
    {
        var outer = _frameCount - 1;
        while (_frameCount > outer)
        {
            if (NextTag(resolve: false) == XmlToken.StartTag && _isEmpty)
                PopFrame();
        }
    }

    private void PopFrame()
    {
        ref var frame = ref _frames[--_frameCount];
        _nameTop = frame.NameStart;
        if (_declarationCount == frame.DeclarationCount)
            return;

        _declarationCount = frame.DeclarationCount;
        _prefixTop = frame.PrefixTop;
        _defaultNs = FindDefaultNs();
    }

    private void RequireStartTag()
    {
        if (_token != XmlToken.StartTag)
            throw new InvalidOperationException("The scanner is not on a start tag.");
    }

    /// <summary>
    /// The length of the tag at the read position, through its <c>&gt;</c>. A <c>&gt;</c> inside a quoted
    /// attribute value does not end the tag.
    /// </summary>
    private int LocateTagEnd()
    {
        var available = Available;
        var gt = available.IndexOf((byte)'>');
        if (gt >= 0)
        {
            // With no apostrophe, every quote is a double quote, so an even count means the '>' is outside a value.
            var tag = available[..gt];
            if (!tag.Contains((byte)'\'') && (tag.Count((byte)'"') & 1) == 0)
                return gt + 1;
        }

        byte quote = 0;
        var scanned = 1;
        while (true)
        {
            var span = _buf.AsSpan(_pos + scanned, _end - _pos - scanned);
            var found = quote == 0 ? span.IndexOfAny((byte)'"', (byte)'\'', (byte)'>') : span.IndexOf(quote);
            if (found < 0)
            {
                scanned = _end - _pos;
                if (!ReadMore())
                    throw Truncated();
                continue;
            }

            scanned += found + 1;
            if (quote != 0)
            {
                quote = 0;
                continue;
            }

            var mark = _buf[_pos + scanned - 1];
            if (mark == (byte)'>')
                return scanned;

            quote = mark;
        }
    }

    /// <summary>
    /// Moves past the opener of the <c>&lt;!</c> construct at the read position. True for a CDATA section,
    /// false for a comment. Anything else, a DOCTYPE included, is refused.
    /// </summary>
    private bool OpensCData()
    {
        Ensure(9);
        var span = Available;
        if (span.StartsWith("<!--"u8))
        {
            _pos += 4;
            return false;
        }

        if (span.StartsWith("<![CDATA["u8))
        {
            _pos += 9;
            return true;
        }

        if (span.StartsWith("<!DOCTYPE"u8))
            throw Malformed("A DOCTYPE is not allowed.");

        throw span.Length < 9 ? Truncated() : Malformed("The markup after '<!' is not a comment or a CDATA section.");
    }

    private void SkipUntil(ReadOnlySpan<byte> terminator)
    {
        while (true)
        {
            var span = Available;
            var found = span.IndexOf(terminator);
            if (found >= 0)
            {
                _pos += found + terminator.Length;
                return;
            }

            // The terminator can straddle the refill, so its possible start stays in the window.
            _pos = _end - Math.Min(span.Length, terminator.Length - 1);
            if (!ReadMore())
                throw Truncated();
        }
    }

    private bool Ensure(int count)
    {
        while (_end - _pos < count)
        {
            if (!ReadMore())
                return false;
        }

        return true;
    }

    /// <summary>
    /// Reads more of the part after the bytes in the window. The bytes from the read position on are kept,
    /// and they move to the front or the window grows when it is full. False at the end of the part.
    /// </summary>
    private bool ReadMore()
    {
        if (_eof)
            return false;

        if (_pos == _end)
        {
            _base += _pos;
            _pos = _end = 0;
        }
        else if (_end == _limit)
        {
            if (_pos > 0)
            {
                _buf.AsSpan(_pos, _end - _pos).CopyTo(_buf);
                _base += _pos;
                _end -= _pos;
                _pos = 0;
            }
            else
            {
                Grow();
            }
        }

        int read;
        try
        {
            read = _stream.Read(_buf, _end, _limit - _end);
        }
        catch (Exception e) when (IsBadInput(e))
        {
            throw PartStructureException.UnreadablePart(_partName, _base + _end, e);
        }

        if (read == 0)
        {
            _eof = true;
            return false;
        }

        _end += read;
        return true;
    }

    private void Grow()
    {
        if (_limit >= _maxTagBytes)
            throw Malformed($"A tag is longer than {_maxTagBytes} bytes.");

        _limit = (int)Math.Min(2L * _limit, _maxTagBytes);
        if (_limit <= _buf.Length)
            return;

        var larger = ArrayPool<byte>.Shared.Rent(_limit);
        _buf.AsSpan(0, _end).CopyTo(larger);
        ArrayPool<byte>.Shared.Return(_buf);
        _buf = larger;
    }

    private int AppendUtf8(ReadOnlySpan<byte> source, ref char[] scratch, ref int length, bool isFinal)
    {
        EnsureScratch(ref scratch, checked(length + source.Length));
        var status = Utf8.ToUtf16(source, scratch.AsSpan(length), out var read, out var written,
            replaceInvalidSequences: false, isFinalBlock: isFinal);
        length += written;
        if (status == OperationStatus.InvalidData)
            throw Malformed("A byte sequence is not valid UTF-8.", _base + _pos + read);

        return read;
    }

    private static void Append(char value, ref char[] scratch, ref int length)
    {
        EnsureScratch(ref scratch, length + 1);
        scratch[length++] = value;
    }

    private static void EnsureScratch(ref char[] scratch, int needed)
    {
        if (scratch.Length < needed)
            Array.Resize(ref scratch, (int)Math.Min(Math.Max(needed, 2L * scratch.Length), Array.MaxLength));
    }

    /// <summary>
    /// Decodes the reference that starts <paramref name="source"/> into <paramref name="destination"/>.
    /// Returns the length of the reference, or -1 when it runs past the end of a source that is not final.
    /// </summary>
    private int TryDecodeReference(ReadOnlySpan<byte> source, bool isFinal, Span<char> destination, out int written,
        long offset)
    {
        written = 0;
        if (source.Length > 1 && source[1] == (byte)'#')
        {
            var isHex = source.Length > 2 && source[2] == (byte)'x';
            var first = isHex ? 3 : 2;
            var value = 0u;
            for (var i = first; i < source.Length; i++)
            {
                var c = source[i];
                if (c == (byte)';' && i > first)
                {
                    if (!IsXmlChar(value))
                        throw Malformed("A character reference names a character that XML does not allow.", offset);

                    new Rune(value).TryEncodeToUtf16(destination, out written);
                    return i + 1;
                }

                var digit = isHex ? HexDigit(c) : c - (uint)'0';
                if (digit >= (isHex ? 16u : 10u))
                    throw Malformed("A character reference is malformed.", offset);

                // Past the last code point the value only has to stay too large.
                if (value <= 0x10FFFF)
                    value = value * (isHex ? 16u : 10u) + digit;
            }
        }
        else
        {
            var semicolon = source[..Math.Min(source.Length, 6)].IndexOf((byte)';');
            if (semicolon >= 0)
            {
                var name = source[1..semicolon];
                destination[0] = name switch
                {
                    _ when name.SequenceEqual("lt"u8) => '<',
                    _ when name.SequenceEqual("gt"u8) => '>',
                    _ when name.SequenceEqual("amp"u8) => '&',
                    _ when name.SequenceEqual("quot"u8) => '"',
                    _ when name.SequenceEqual("apos"u8) => '\'',
                    _ => throw Malformed("An entity is not one of the five that XML defines.", offset),
                };
                written = 1;
                return semicolon + 1;
            }

            if (source.Length >= 6)
                throw Malformed("An entity is not one of the five that XML defines.", offset);
        }

        if (isFinal)
            throw Malformed("A reference has no ';'.", offset);

        return -1;
    }

    private static uint HexDigit(byte c)
    {
        var digit = c - (uint)'0';
        if (digit < 10)
            return digit;

        var letter = (c | 0x20u) - 'a';
        return letter < 6 ? letter + 10 : uint.MaxValue;
    }

    private static bool IsXmlChar(uint value) =>
        value is 0x9 or 0xA or 0xD or (>= 0x20 and <= 0xD7FF) or (>= 0xE000 and <= 0xFFFD) or (>= 0x10000 and <= 0x10FFFF);

    private void ReadReservedAttributes(ReadOnlySpan<byte> attributes, ref Frame frame)
    {
        var next = 0;
        var declared = false;
        while (NextAttribute(attributes, ref next, out var attribute))
        {
            var name = attributes.Slice(attribute.NameStart, attribute.NameLength);
            var value = attributes.Slice(attribute.ValueStart, attribute.ValueLength);
            if (name.SequenceEqual("xmlns"u8))
            {
                Declare(default, value);
                declared = true;
            }
            else if (name.StartsWith("xmlns:"u8))
            {
                Declare(name[6..], value);
                declared = true;
            }
            else if (name.SequenceEqual("xml:space"u8))
            {
                frame.Preserve = ReadXmlSpace(value);
            }
        }

        if (declared)
            _defaultNs = FindDefaultNs();
    }

    private void Declare(ReadOnlySpan<byte> prefix, ReadOnlySpan<byte> rawUri)
    {
        var uriLength = DecodeAttribute(rawUri, ref _uriScratch);
        ReadOnlySpan<char> uri = _uriScratch.AsSpan(0, uriLength);
        XmlNs ns;
        if (uri.IsEmpty)
        {
            if (!prefix.IsEmpty)
                throw Malformed("A namespace prefix is bound to an empty name.", _tokenOffset);
            ns = XmlNs.None;
        }
        else if (uri.SequenceEqual(OpenXmlConst.Main2006SsNs) || uri.SequenceEqual(OpenXmlConst.StrictMainSsNs))
        {
            ns = XmlNs.Main;
        }
        else if (uri.SequenceEqual(OpenXmlConst.RelationshipsNs) || uri.SequenceEqual(StrictRelationshipsNs))
        {
            ns = XmlNs.Relationships;
        }
        else
        {
            ns = XmlNs.Other;
        }

        if (_declarationCount == _declarations.Length)
            Array.Resize(ref _declarations, _declarations.Length * 2);
        if (_prefixTop + prefix.Length > _prefixes.Length)
            Array.Resize(ref _prefixes, Math.Max(_prefixes.Length * 2, _prefixTop + prefix.Length));

        prefix.CopyTo(_prefixes.AsSpan(_prefixTop));
        _declarations[_declarationCount++] = new NsDeclaration(_prefixTop, prefix.Length, ns);
        _prefixTop += prefix.Length;
    }

    private bool ReadXmlSpace(ReadOnlySpan<byte> raw)
    {
        var length = DecodeAttribute(raw, ref _uriScratch);
        ReadOnlySpan<char> value = _uriScratch.AsSpan(0, length).Trim(" \t\n\r");
        if (value.SequenceEqual("preserve"))
            return true;
        if (value.SequenceEqual("default"))
            return false;

        throw Malformed("The value of xml:space is not 'preserve' or 'default'.", _tokenOffset);
    }

    private XmlNs FindDefaultNs()
    {
        for (var i = _declarationCount - 1; i >= 0; i--)
        {
            if (_declarations[i].PrefixLength == 0)
                return _declarations[i].Ns;
        }

        return XmlNs.None;
    }

    private XmlNs ResolvePrefix(ReadOnlySpan<byte> prefix)
    {
        for (var i = _declarationCount - 1; i >= 0; i--)
        {
            var declaration = _declarations[i];
            if (declaration.PrefixLength == prefix.Length
                && prefix.SequenceEqual(_prefixes.AsSpan(declaration.PrefixStart, declaration.PrefixLength)))
            {
                return declaration.Ns;
            }
        }

        if (prefix.SequenceEqual("xml"u8))
            return XmlNs.Other;

        throw Malformed("A namespace prefix is not declared.", _tokenOffset);
    }

    private bool NextAttribute(ReadOnlySpan<byte> attributes, ref int next, out AttributeParts parts)
    {
        var i = next;
        while (i < attributes.Length && attributes[i] <= (byte)' ')
            i++;

        if (i == attributes.Length)
        {
            next = i;
            parts = default;
            return false;
        }

        var nameStart = i;
        var colon = -1;
        while (i < attributes.Length && attributes[i] > (byte)' ' && attributes[i] != (byte)'=')
        {
            if (attributes[i] == (byte)':' && colon < 0)
                colon = i - nameStart;
            i++;
        }

        var nameLength = i - nameStart;
        while (i < attributes.Length && attributes[i] <= (byte)' ')
            i++;

        if (nameLength == 0 || colon == 0 || colon == nameLength - 1 || i == attributes.Length || attributes[i] != (byte)'=')
            throw Malformed("An attribute has no name or no value.", _tokenOffset);

        i++;
        while (i < attributes.Length && attributes[i] <= (byte)' ')
            i++;

        if (i == attributes.Length || attributes[i] is not ((byte)'"' or (byte)'\''))
            throw Malformed("An attribute value has no quotes.", _tokenOffset);

        var quote = attributes[i];
        var valueStart = ++i;
        var shortEnd = Math.Min(attributes.Length, valueStart + 12);
        while (i < shortEnd && attributes[i] != quote)
            i++;

        if (i == shortEnd)
        {
            var rest = attributes[i..].IndexOf(quote);
            if (rest < 0)
                throw Malformed("An attribute value has no closing quote.", _tokenOffset);
            i += rest;
        }

        parts = new AttributeParts(nameStart, nameLength, Math.Max(colon, 0), valueStart, i - valueStart);
        next = i + 1;
        return true;
    }

    private static Encoding? DetectEncoding(ReadOnlySpan<byte> head, string partName)
    {
        if (head.StartsWith("\uFEFF"u8))
            head = head[3..];
        else if (head.StartsWith<byte>([0xFF, 0xFE]) || head.StartsWith<byte>([0x3C, 0x00, 0x3F, 0x00]))
            return new UnicodeEncoding(bigEndian: false, byteOrderMark: false, throwOnInvalidBytes: true);
        else if (head.StartsWith<byte>([0xFE, 0xFF]) || head.StartsWith<byte>([0x00, 0x3C, 0x00, 0x3F]))
            return new UnicodeEncoding(bigEndian: true, byteOrderMark: false, throwOnInvalidBytes: true);

        if (!head.StartsWith("<?xml"u8))
            return null;

        var close = head.IndexOf("?>"u8);
        var at = close < 0 ? -1 : head[..close].IndexOf("encoding"u8);
        if (at < 0)
            return null;

        var rest = head[(at + 8)..close].TrimStart(" \t\r\n"u8);
        if (rest.IsEmpty || rest[0] != (byte)'=')
            throw PartStructureException.MalformedXml(partName, 0, "The XML declaration is malformed.");

        rest = rest[1..].TrimStart(" \t\r\n"u8);
        var nameLength = rest.Length > 1 && rest[0] is ((byte)'"' or (byte)'\'') ? rest[1..].IndexOf(rest[0]) : -1;
        if (nameLength < 0)
            throw PartStructureException.MalformedXml(partName, 0, "The XML declaration is malformed.");

        var name = Encoding.ASCII.GetString(rest.Slice(1, nameLength));
        Encoding encoding;
        try
        {
            encoding = Encoding.GetEncoding(name, EncoderFallback.ExceptionFallback, DecoderFallback.ExceptionFallback);
        }
        catch (ArgumentException)
        {
            throw PartStructureException.MalformedXml(partName, 0, $"The encoding '{name}' is not supported.");
        }

        return encoding.CodePage switch
        {
            65001 => null,
            // The bytes read as ASCII, so they are not in the UTF-16 or UTF-32 that the declaration names.
            1200 or 1201 or 12000 or 12001 => throw PartStructureException.MalformedXml(partName, 0,
                $"The part declares the encoding '{name}' and is not in it."),
            _ => encoding,
        };
    }

    private static bool IsBadInput(Exception e) => e is InvalidDataException or IOException or DecoderFallbackException;

    /// <summary>The bytes that end a run of plain text: the given marks, and the control characters XML does not allow.</summary>
    private static byte[] StopBytes(ReadOnlySpan<byte> marks)
    {
        var stops = new byte[marks.Length + 29];
        marks.CopyTo(stops);
        var count = marks.Length;
        for (byte c = 0; c < 0x20; c++)
        {
            if (c is not ((byte)'\t' or (byte)'\n' or (byte)'\r'))
                stops[count++] = c;
        }

        return stops;
    }

    private PartStructureException Truncated() =>
        PartStructureException.MalformedXml(_partName, _base + _end, "The part ends before its markup does.");

    private PartStructureException Malformed(string problem) => Malformed(problem, _base + _pos);

    private PartStructureException Malformed(string problem, long offset) =>
        PartStructureException.MalformedXml(_partName, offset, problem);

    /// <summary>The attributes of one start tag, in the order of the file.</summary>
    internal ref struct AttributeEnumerator
    {
        private readonly Utf8XmlScanner _scanner;
        private readonly ReadOnlySpan<byte> _attributes;
        private int _next;
        private AttributeParts _current;

        internal AttributeEnumerator(Utf8XmlScanner scanner, ReadOnlySpan<byte> attributes)
        {
            _scanner = scanner;
            _attributes = attributes;
        }

        /// <summary>
        /// The namespace of the attribute. An attribute without a prefix has none, and a namespace
        /// declaration is <see cref="XmlNs.Other"/>, as <see cref="System.Xml.XmlReader"/> reports them.
        /// </summary>
        internal XmlNs Namespace { get; private set; }

        internal ReadOnlySpan<byte> LocalName
        {
            get
            {
                var skip = _current.PrefixLength == 0 ? 0 : _current.PrefixLength + 1;
                return _attributes.Slice(_current.NameStart + skip, _current.NameLength - skip);
            }
        }

        /// <summary>The value as the file has it, between its quotes. <see cref="DecodeAttribute"/> decodes it.</summary>
        internal ReadOnlySpan<byte> RawValue => _attributes.Slice(_current.ValueStart, _current.ValueLength);

        internal bool MoveNext()
        {
            if (!_scanner.NextAttribute(_attributes, ref _next, out _current))
                return false;

            var name = _attributes.Slice(_current.NameStart, _current.NameLength);
            if (_current.PrefixLength == 0)
                Namespace = name.Length == 5 && name.SequenceEqual("xmlns"u8) ? XmlNs.Other : XmlNs.None;
            else if (_current.PrefixLength == 5 && name.StartsWith("xmlns:"u8))
                Namespace = XmlNs.Other;
            else
                Namespace = _scanner.ResolvePrefix(name[.._current.PrefixLength]);

            return true;
        }
    }

    private readonly record struct AttributeParts(int NameStart, int NameLength, int PrefixLength, int ValueStart, int ValueLength);

    private readonly record struct NsDeclaration(int PrefixStart, int PrefixLength, XmlNs Ns);

    private struct Frame
    {
        public int NameStart;
        public int NameLength;
        public int PrefixLength;
        public int DeclarationCount;
        public int PrefixTop;
        public XmlNs Ns;
        public bool Preserve;
    }

    /// <summary>The bytes read to find the encoding, then the rest of the part.</summary>
    private sealed class PrefixedStream(byte[] head, int headLength, Stream rest) : Stream
    {
        private int _position;

        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();

        public override long Position
        {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }

        public override int Read(byte[] buffer, int offset, int count) => Read(buffer.AsSpan(offset, count));

        public override int Read(Span<byte> buffer)
        {
            if (_position == headLength)
                return rest.Read(buffer);

            var count = Math.Min(buffer.Length, headLength - _position);
            head.AsSpan(_position, count).CopyTo(buffer);
            _position += count;
            return count;
        }

        public override void Flush()
        {
        }

        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}
