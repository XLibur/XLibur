using System;
using System.Buffers;
using System.IO;
using System.Text;

namespace XLibur.Excel.IO.Packaging;

/// <summary>
/// Counts how deep the elements of a UTF-8 part nest from its bytes, without an
/// <see cref="System.Xml.XmlReader"/>.
/// </summary>
/// <remarks>
/// A byte is taken for the character it is in ASCII, which holds in UTF-8 alone: in UTF-16 and in
/// the multibyte code pages, a byte of another character can be that of <c>&lt;</c> or <c>]</c>.
/// <para>
/// The count does not stop at markup that is not well formed, where a reader does: such a part
/// is refused here when it nests too deep after the error.
/// </para>
/// </remarks>
internal static class DepthScanner
{
    internal const int BufferSize = 16 * 1024;

    /// <summary>
    /// The bytes to have before the encoding is decided. A declaration that does not end within
    /// them is left to the reader.
    /// </summary>
    private const int HeadSize = 256;

    private static ReadOnlySpan<byte> Whitespace => " \t\r\n"u8;

    /// <summary>
    /// Reads <paramref name="xml"/> to its end and throws <see cref="PartStructureException"/> when
    /// an element sits deeper than <see cref="PartDepthGuard.MaxDepth"/>.
    /// </summary>
    /// <param name="xml">The part, from its start. Left open.</param>
    /// <param name="partName">The part as the package names it.</param>
    internal static void Check(Stream xml, string partName)
    {
        var buffer = ArrayPool<byte>.Shared.Rent(BufferSize);
        try
        {
            var read = xml.ReadAtLeast(buffer, HeadSize, throwOnEndOfStream: false);
            if (!IsUtf8(buffer.AsSpan(0, read)))
            {
                PartDepthGuard.CheckWithReader(new StartThenRest(buffer, read, xml), partName);
                return;
            }

            var lexer = new Lexer();
            while (read > 0)
            {
                switch (lexer.Feed(buffer.AsSpan(0, read)))
                {
                    case State.TooDeep:
                        throw PartStructureException.PartTooDeep(partName, PartDepthGuard.MaxDepth);
                    case State.RefusedByEveryReader:
                        return;
                }

                read = xml.Read(buffer, 0, buffer.Length);
            }
        }
        finally
        {
            ArrayPool<byte>.Shared.Return(buffer);
        }
    }

    /// <summary>
    /// Is the part one the reader would decode as UTF-8, or as ASCII, which is the same for every
    /// byte the scan looks at?
    /// </summary>
    /// <param name="head">The start of the part: all of it, or at least <see cref="HeadSize"/> bytes.</param>
    private static bool IsUtf8(ReadOnlySpan<byte> head)
    {
        if (head.StartsWith(Encoding.UTF8.Preamble))
            head = head[3..];

        if (head.IsEmpty)
            return true;

        // UTF-16 and UTF-32 put a zero byte in the first character, with or without a byte order
        // mark. Their marks, and EBCDIC, do not start with a character XML can start with.
        if (head[..Math.Min(4, head.Length)].Contains((byte)0))
            return false;

        if (head[0] != (byte)'<' && !Whitespace.Contains(head[0]))
            return false;

        var declarationStart = "<?xml"u8;
        if (!head.StartsWith(declarationStart) || head.Length == declarationStart.Length ||
            !Whitespace.Contains(head[declarationStart.Length]))
            return true;

        var declaration = head[declarationStart.Length..];
        var end = declaration.IndexOf("?>"u8);
        return end >= 0 && DeclaresUtf8(declaration[..end]);
    }

    /// <param name="declaration">The XML declaration, between <c>&lt;?xml</c> and <c>?&gt;</c>.</param>
    private static bool DeclaresUtf8(ReadOnlySpan<byte> declaration)
    {
        var rest = declaration.TrimStart(Whitespace);
        while (!rest.IsEmpty)
        {
            var equals = rest.IndexOf((byte)'=');
            if (equals < 0)
                return false;

            var name = rest[..equals].TrimEnd(Whitespace);
            rest = rest[(equals + 1)..].TrimStart(Whitespace);
            if (rest.IsEmpty || rest[0] is not ((byte)'"' or (byte)'\''))
                return false;

            var length = rest[1..].IndexOf(rest[0]);
            if (length < 0)
                return false;

            if (name.SequenceEqual("encoding"u8))
            {
                var encoding = rest.Slice(1, length);
                return Ascii.EqualsIgnoreCase(encoding, "UTF-8"u8) || Ascii.EqualsIgnoreCase(encoding, "US-ASCII"u8);
            }

            rest = rest[(length + 2)..].TrimStart(Whitespace);
        }

        return true;
    }

    private enum State
    {
        Text,

        /// <summary>After <c>&lt;</c>.</summary>
        MarkupStart,

        /// <summary>After <c>&lt;!</c>.</summary>
        Declaration,

        /// <summary>After <c>&lt;!-</c>.</summary>
        CommentStart,

        /// <summary>After <c>&lt;![</c>, as far into <c>&lt;![CDATA[</c> as the part has matched it.</summary>
        CDataStart,
        StartTag,
        EndTag,
        Comment,
        CData,
        ProcessingInstruction,

        /// <summary>A start tag with <see cref="PartDepthGuard.MaxDepth"/> elements open around it.</summary>
        TooDeep,

        /// <summary>
        /// A document type declaration, or a <c>&lt;!</c> that starts nothing a part may hold. The
        /// reader refuses both, and so will whoever reads the part next, so the check ends here.
        /// </summary>
        RefusedByEveryReader,
    }

    private struct Lexer
    {
        private State _state;
        private int _open;

        /// <summary>
        /// How much of what the state waits for has been seen: the bytes of <c>[CDATA[</c>, or the
        /// <c>-</c>, <c>]</c> or <c>?</c> that have to come right before the closing <c>&gt;</c>.
        /// </summary>
        private int _matched;

        /// <summary>The quote an attribute value is open in, or 0 outside a value.</summary>
        private byte _quote;

        /// <summary>Was the last byte of the start tag so far a <c>/</c> outside a value?</summary>
        private bool _afterSlash;

        /// <summary>
        /// Scans the next bytes of the part. Returns the state they end in: once that is
        /// <see cref="State.TooDeep"/> or <see cref="State.RefusedByEveryReader"/>, the check is over.
        /// </summary>
        internal State Feed(ReadOnlySpan<byte> bytes)
        {
            while (!bytes.IsEmpty && _state is not (State.TooDeep or State.RefusedByEveryReader))
            {
                var used = _state switch
                {
                    State.Text => Until(bytes, (byte)'<', State.MarkupStart),
                    State.MarkupStart => MarkupStart(bytes[0]),
                    State.Declaration => Declaration(bytes[0]),
                    State.CommentStart => CommentStart(bytes[0]),
                    State.CDataStart => CDataStart(bytes[0]),
                    State.StartTag => StartTag(bytes),
                    State.EndTag => Until(bytes, (byte)'>', State.Text),
                    State.Comment => UntilClosed(bytes, (byte)'-', 2),
                    State.CData => UntilClosed(bytes, (byte)']', 2),
                    _ => UntilClosed(bytes, (byte)'?', 1),
                };
                bytes = bytes[used..];
            }

            return _state;
        }

        private int Until(ReadOnlySpan<byte> bytes, byte end, State next)
        {
            var at = bytes.IndexOf(end);
            if (at < 0)
                return bytes.Length;

            _state = next;
            return at + 1;
        }

        private int MarkupStart(byte first)
        {
            switch (first)
            {
                case (byte)'/':
                    _open = Math.Max(_open - 1, 0);
                    _state = State.EndTag;
                    break;
                case (byte)'!':
                    _state = State.Declaration;
                    break;
                case (byte)'?':
                    _matched = 0;
                    _state = State.ProcessingInstruction;
                    break;
                default:
                    if (_open >= PartDepthGuard.MaxDepth)
                    {
                        _state = State.TooDeep;
                        break;
                    }

                    _open++;
                    _quote = 0;
                    _afterSlash = false;
                    _state = State.StartTag;
                    break;
            }

            return 1;
        }

        private int Declaration(byte next)
        {
            switch (next)
            {
                case (byte)'-':
                    _state = State.CommentStart;
                    break;
                case (byte)'[':
                    _matched = 1;
                    _state = State.CDataStart;
                    break;
                default:
                    _state = State.RefusedByEveryReader;
                    break;
            }

            return 1;
        }

        private int CommentStart(byte next)
        {
            _matched = 0;
            _state = next == (byte)'-' ? State.Comment : State.RefusedByEveryReader;
            return 1;
        }

        private int CDataStart(byte next)
        {
            var opener = "[CDATA["u8;
            if (next != opener[_matched])
            {
                _state = State.RefusedByEveryReader;
            }
            else if (++_matched == opener.Length)
            {
                _matched = 0;
                _state = State.CData;
            }

            return 1;
        }

        private int StartTag(ReadOnlySpan<byte> bytes)
        {
            if (_quote != 0)
            {
                var close = bytes.IndexOf(_quote);
                if (close < 0)
                    return bytes.Length;

                _quote = 0;
                _afterSlash = false;
                return close + 1;
            }

            var at = bytes.IndexOfAny((byte)'>', (byte)'"', (byte)'\'');
            if (at < 0)
            {
                _afterSlash = bytes[^1] == (byte)'/';
                return bytes.Length;
            }

            if (bytes[at] != (byte)'>')
            {
                _quote = bytes[at];
            }
            else
            {
                var empty = at > 0 ? bytes[at - 1] == (byte)'/' : _afterSlash;
                if (empty)
                    _open--;
                _state = State.Text;
            }

            _afterSlash = false;
            return at + 1;
        }

        /// <summary>
        /// Scans a comment, a CDATA section or a processing instruction, which ends at the first
        /// <c>&gt;</c> that has at least <paramref name="needed"/> of <paramref name="mark"/> right
        /// before it: <c>--&gt;</c>, <c>]]&gt;</c>, <c>?&gt;</c>.
        /// </summary>
        private int UntilClosed(ReadOnlySpan<byte> bytes, byte mark, int needed)
        {
            var at = 0;
            if (_matched == 0)
            {
                at = bytes.IndexOf(mark);
                if (at < 0)
                    return bytes.Length;
            }

            for (; at < bytes.Length; at++)
            {
                var b = bytes[at];
                if (b == mark)
                {
                    if (_matched < needed)
                        _matched++;
                    continue;
                }

                var closed = b == (byte)'>' && _matched == needed;
                _matched = 0;
                if (closed)
                    _state = State.Text;
                return at + 1;
            }

            return bytes.Length;
        }
    }

    /// <summary>
    /// A part read from its start again: the bytes the check has taken from the stream, then the
    /// rest of the stream.
    /// </summary>
    private sealed class StartThenRest(byte[] start, int startLength, Stream rest) : Stream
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
            if (_position == startLength)
                return rest.Read(buffer);

            var count = Math.Min(buffer.Length, startLength - _position);
            start.AsSpan(_position, count).CopyTo(buffer);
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
