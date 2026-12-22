using System;
using System.Buffers;
using System.IO;

namespace XLibur.Excel.IO;

/// <summary>
/// Reads a worksheet part through, unchanged, and as its bytes pass makes a copy of it with its
/// <c>&lt;sheetData&gt;</c> reduced to an empty element, for a part too large for
/// <see cref="WorksheetPartBuffer"/> (#723). The cells are read from this stream, so the part is
/// inflated once, and only the markup around the cells is held, never the cells.
/// </summary>
/// <remarks>
/// The copy is the one <see cref="WorksheetPartBuffer.CopyWithoutSheetData"/> makes of a part it
/// buffers, byte for byte. <c>&lt;sheetData&gt;</c> is placed by <see cref="SheetDataLocator"/>'s own
/// searches, fed a stretch of the part at a time, so any part the locator would refuse is refused
/// here too.
/// <para>
/// The cells are scanned in windows, by byte search, not tokenised. Each window starts with the bytes
/// of the one before that <see cref="SheetDataLocator.FindEndTag"/> asks to see again, enough that a
/// pattern split between two reads, such as the end tag, is found whole.
/// </para>
/// </remarks>
internal sealed class PartWithoutSheetDataReader : Stream
{
    /// <summary>
    /// The longest copy kept. A part whose markup outside the cells is longer is refused, so what a
    /// sheet keeps stays below what <see cref="WorksheetPartBuffer"/> would hold for a smaller part.
    /// </summary>
    internal const int MaxCopyLength = WorksheetPartBuffer.MaxBufferedLength;

    private const int DefaultWindowLength = 64 * 1024;

    /// <summary>The bytes that end an element name in a tag.</summary>
    private static readonly SearchValues<byte> NameEnd = SearchValues.Create(" \t\r\n/>"u8);

    private readonly Stream _part;
    private readonly int _windowLength;
    private readonly byte[] _endTag;
    private readonly byte[] _markupBeforeCells;
    private byte[]? _head;
    private byte[]? _window;
    private MemoryStream? _copy;
    private bool _inCells;
    private bool _atEnd;

    // Bytes read from the part but not yet served: a stretch of the head or of the window.
    private byte[]? _pending;
    private int _pendingStart;
    private int _pendingEnd;

    // What the last search asked to see again, at the start of the next window.
    private byte[]? _carrySource;
    private int _carryStart;
    private int _carried;

    private PartWithoutSheetDataReader(Stream part, int windowLength, byte[] head, int headLength, bool atEnd,
        in SheetDataLocator.StartTag tag)
    {
        _part = part;
        _windowLength = windowLength;
        _head = head;
        _atEnd = atEnd;
        _pending = head;
        _pendingEnd = headLength;
        _copy = new MemoryStream();

        var xml = head.AsSpan(0, headLength);
        if (tag.IsEmptyElement(xml))
        {
            // Already empty: the copy is the whole part.
            _endTag = [];
            _markupBeforeCells = CloseRoot(xml, xml[..tag.End]);
            _copy.Write(xml);
            CheckCopyLength();
            return;
        }

        // Everything before the start tag's '>', then '/>' in its place.
        _copy.Write(xml[..(tag.End - 1)]);
        _copy.Write("/>"u8);
        _markupBeforeCells = CloseRoot(xml, _copy.GetBuffer().AsSpan(0, (int)_copy.Length));

        _endTag = new byte[tag.NameLength + 2];
        SheetDataLocator.WriteEndTag(xml.Slice(tag.NameStart, tag.NameLength), _endTag);
        _inCells = true;
        Scan(head, tag.End, headLength - tag.End);
    }

    /// <summary>
    /// The copy up to and including the emptied <c>&lt;sheetData/&gt;</c>, known as soon as the
    /// reader is open: the elements a cell can depend on, such as <c>&lt;cols&gt;</c>. The root is
    /// closed after it: a reader on an element parses on past it, and would fail where the markup ends.
    /// Still there when the copy is refused later.
    /// </summary>
    internal byte[] MarkupBeforeCells => _markupBeforeCells;

    /// <summary>
    /// Returns <paramref name="markup"/> followed by the end tag of the root element that opens
    /// <paramref name="part"/>.
    /// </summary>
    /// <remarks>
    /// <see cref="SheetDataLocator.LocateStartTag"/> refuses a comment or processing instruction
    /// ahead of <c>&lt;sheetData&gt;</c>, so the first tag that does not start with <c>&lt;?</c> is
    /// the root's.
    /// </remarks>
    private static byte[] CloseRoot(ReadOnlySpan<byte> part, ReadOnlySpan<byte> markup)
    {
        var at = 0;
        while (true)
        {
            at += part[at..].IndexOf((byte)'<') + 1;
            if (part[at] != (byte)'?')
                break;
        }

        var name = part[at..];
        name = name[..name.IndexOfAny(NameEnd)];

        var closed = new byte[markup.Length + name.Length + 3];
        markup.CopyTo(closed);
        var endTag = closed.AsSpan(markup.Length);
        SheetDataLocator.WriteEndTag(name, endTag);
        endTag[^1] = (byte)'>';
        return closed;
    }

    /// <summary>
    /// Reads <paramref name="part"/> to the start tag of <c>&lt;sheetData&gt;</c> and returns a reader
    /// over the whole part, or null when <see cref="SheetDataLocator"/> would not place the start tag
    /// exactly, or when the markup ahead of it is longer than <see cref="MaxCopyLength"/>.
    /// </summary>
    /// <param name="part">The inflated part, read from its start.</param>
    /// <param name="sheetData">
    /// The start tag of <c>&lt;sheetData&gt;</c>, at its offset in the part, for a tokeniser on the reader to
    /// confirm. Default when the reader is not opened.
    /// </param>
    internal static PartWithoutSheetDataReader? TryOpen(Stream part, out SheetDataLocator.StartTag sheetData) =>
        TryOpen(part, DefaultWindowLength, out sheetData);

    /// <inheritdoc cref="TryOpen(Stream, out SheetDataLocator.StartTag)"/>
    /// <param name="part">The inflated part, read from its start.</param>
    /// <param name="windowLength">How many bytes to read at a time; small in tests, to split patterns.</param>
    /// <param name="sheetData">
    /// The start tag of <c>&lt;sheetData&gt;</c>, at its offset in the part. Default when the reader is not opened.
    /// </param>
    internal static PartWithoutSheetDataReader? TryOpen(Stream part, int windowLength,
        out SheetDataLocator.StartTag sheetData)
    {
        var head = ArrayPool<byte>.Shared.Rent(windowLength);
        if (!TryReadStartTag(part, ref head, out var headLength, out var atEnd, out sheetData))
        {
            ArrayPool<byte>.Shared.Return(head);
            return null;
        }

        return new PartWithoutSheetDataReader(part, windowLength, head, headLength, atEnd, in sheetData);
    }

    /// <summary>
    /// Reads the rest of the part, whatever the cell reader left, and returns the copy, or null when it
    /// was refused on the way: <see cref="SheetDataLocator"/> would not place the end tag exactly, or
    /// the copy grew longer than <see cref="MaxCopyLength"/>.
    /// </summary>
    internal byte[]? ReadToEndAndTakeCopy()
    {
        var scratch = ArrayPool<byte>.Shared.Rent(_windowLength);
        try
        {
            while (Read(scratch, 0, scratch.Length) > 0)
            {
                // The bytes are not wanted: reading them is what passes the rest of the part into the copy.
            }
        }
        finally
        {
            ArrayPool<byte>.Shared.Return(scratch);
        }

        var copy = _copy?.ToArray();
        _copy = null;
        return copy;
    }

    public override int Read(byte[] buffer, int offset, int count) => Read(buffer.AsSpan(offset, count));

    public override int Read(Span<byte> buffer)
    {
        if (buffer.IsEmpty)
            return 0;

        if (_pendingStart == _pendingEnd && _inCells)
            ReadWindow();

        if (_pendingStart < _pendingEnd)
        {
            var served = Math.Min(buffer.Length, _pendingEnd - _pendingStart);
            _pending.AsSpan(_pendingStart, served).CopyTo(buffer);
            _pendingStart += served;
            return served;
        }

        if (_atEnd)
            return 0;

        // Past the cells: everything that follows is copied as it passes.
        var read = _part.Read(buffer);
        if (read == 0)
        {
            _atEnd = true;
            return 0;
        }

        if (_copy is not null)
        {
            _copy.Write(buffer[..read]);
            CheckCopyLength();
        }

        return read;
    }

    /// <summary>
    /// Reads the next window of the cells, after what the last search asked to see again, serves the
    /// bytes it read and searches them for the end tag.
    /// </summary>
    private void ReadWindow()
    {
        var window = Window;
        _carrySource.AsSpan(_carryStart, _carried).CopyTo(window);
        var wanted = window.Length - _carried;
        var read = _part.ReadAtLeast(window.AsSpan(_carried), wanted, throwOnEndOfStream: false);
        _atEnd = read < wanted;

        _pending = window;
        _pendingStart = _carried;
        _pendingEnd = _carried + read;
        Scan(window, 0, _carried + read);
    }

    /// <summary>
    /// Searches <paramref name="source"/> from <paramref name="start"/> for the end tag of
    /// <c>&lt;sheetData&gt;</c>, and copies what follows it once found.
    /// </summary>
    private void Scan(byte[] source, int start, int length)
    {
        var span = source.AsSpan(start, length);
        switch (SheetDataLocator.FindEndTag(span, _endTag, _atEnd, out var at, out var carried))
        {
            case SheetDataLocator.ScanResult.Found:
                _inCells = false;
                _copy?.Write(span[at..]);
                CheckCopyLength();
                break;
            case SheetDataLocator.ScanResult.Refused:
                // The cells still pass to the reader; only the copy is given up.
                _inCells = false;
                _copy = null;
                break;
            default:
                // Kept where it is until the window is read again: the reader is served those bytes first.
                _carrySource = source;
                _carryStart = start + at;
                _carried = carried;
                break;
        }
    }

    private void CheckCopyLength()
    {
        if (_copy is not null && _copy.Length > MaxCopyLength)
            _copy = null;
    }

    /// <summary>Room for a window and the bytes carried into it, never longer than the end tag.</summary>
    private byte[] Window => _window ??= ArrayPool<byte>.Shared.Rent(_windowLength + _endTag.Length);

    /// <summary>
    /// Reads the part into <paramref name="head"/> until it holds the start tag of
    /// <c>&lt;sheetData&gt;</c>, doubling the buffer as it fills, so the start is searched again only
    /// a few times.
    /// </summary>
    private static bool TryReadStartTag(Stream part, ref byte[] head, out int headLength, out bool atEnd,
        out SheetDataLocator.StartTag tag)
    {
        headLength = 0;
        while (true)
        {
            if (headLength == head.Length)
            {
                if (head.Length >= MaxCopyLength)
                {
                    atEnd = false;
                    tag = default;
                    return false;
                }

                var larger = ArrayPool<byte>.Shared.Rent(head.Length * 2);
                head.AsSpan(0, headLength).CopyTo(larger);
                ArrayPool<byte>.Shared.Return(head);
                head = larger;
            }

            var wanted = head.Length - headLength;
            var read = part.ReadAtLeast(head.AsSpan(headLength), wanted, throwOnEndOfStream: false);
            headLength += read;
            atEnd = read < wanted;

            var result = SheetDataLocator.LocateStartTag(head.AsSpan(0, headLength), out tag);
            if (result == SheetDataLocator.ScanResult.Found)
                return true;

            if (result == SheetDataLocator.ScanResult.Refused || atEnd)
                return false;
        }
    }

    public override bool CanRead => true;
    public override bool CanSeek => false;
    public override bool CanWrite => false;
    public override long Length => throw new NotSupportedException();

    public override long Position
    {
        get => throw new NotSupportedException();
        set => throw new NotSupportedException();
    }

    public override void Flush()
    {
        // Read-only: nothing to flush.
    }

    public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            if (_head is not null)
                ArrayPool<byte>.Shared.Return(_head);
            if (_window is not null)
                ArrayPool<byte>.Shared.Return(_window);
            _head = _window = _pending = _carrySource = null;
        }

        base.Dispose(disposing);
    }
}
