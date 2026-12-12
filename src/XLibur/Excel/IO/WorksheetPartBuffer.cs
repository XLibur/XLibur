using System;
using System.Buffers;
using System.IO;
using DocumentFormat.OpenXml.Packaging;
using XLibur.Excel.IO.Packaging;

namespace XLibur.Excel.IO;

/// <summary>
/// A worksheet part inflated into memory once and split around its <c>&lt;sheetData&gt;</c>, so
/// the loader reads the cells and the rest of the markup separately without inflating or
/// tokenising the part more than once.
/// </summary>
/// <remarks>
/// Streaming the part costs three full passes over the cells on an open-and-save round trip: the
/// structural pass tokenises them to skip them, the cell pass tokenises them to read them, and the
/// save tokenises them a third time to copy the rest of the part without them. On a small
/// workbook those skips are a large share of the whole round trip. Here the cells are tokenised
/// once, and the markup around them is cut out by <see cref="SheetDataLocator"/> and kept, which
/// serves both the structural pass and the first save.
/// <para>
/// Only parts up to <see cref="MaxBufferedLength"/> are buffered. A larger part is streamed and
/// never held whole: <see cref="PartWithoutSheetDataReader"/> makes the same copy without the cells
/// from a stream (#723).
/// </para>
/// </remarks>
internal sealed class WorksheetPartBuffer : IDisposable
{
    /// <summary>
    /// The largest inflated part that is buffered. Big enough for any sheet where the fixed cost of
    /// the extra passes shows, small enough that the transient buffer stays well below the memory
    /// the loaded cells take anyway.
    /// </summary>
    internal const int MaxBufferedLength = 16 * 1024 * 1024;

    private PooledPartBytes? _bytes;

    private WorksheetPartBuffer(PooledPartBytes bytes, SheetDataLocator.Location sheetData)
    {
        _bytes = bytes;
        SheetData = sheetData;
    }

    internal SheetDataLocator.Location SheetData { get; }

    /// <summary>
    /// Is a part of <paramref name="declaredLength"/> bytes, inflated, too large to buffer? Such a
    /// part is split from a stream instead (<see cref="PartWithoutSheetDataReader"/>).
    /// </summary>
    internal static bool IsTooLarge(long declaredLength) => declaredLength > MaxBufferedLength;

    /// <summary>
    /// Reads and splits the part, or returns null when it is too large, when its stream does not
    /// match the length the package declares, or when <see cref="SheetDataLocator"/> cannot place
    /// the cells exactly.
    /// </summary>
    internal static WorksheetPartBuffer? TryRead(WorksheetPart worksheetPart)
    {
        // Unchecked: the cells go to readers that do not recurse, and the markup around them to the
        // SDK only as CheckedMarkup, or as bytes a save copies.
        using var stream = PartDepthGuard.OpenUnchecked(worksheetPart);

        long declaredLength;
        try
        {
            declaredLength = stream.Length;
        }
        catch (NotSupportedException)
        {
            return null;
        }

        if (declaredLength <= 0 || IsTooLarge(declaredLength))
            return null;

        // One byte of headroom, so a stream that runs past its declared length is caught rather
        // than silently truncated. The declared length comes from the zip directory and is not
        // trusted beyond sizing the buffer.
        var buffer = ArrayPool<byte>.Shared.Rent((int)declaredLength + 1);
        var length = stream.ReadAtLeast(buffer, buffer.Length, throwOnEndOfStream: false);

        if (length != declaredLength
            || !SheetDataLocator.TryLocate(buffer.AsSpan(0, length), out var sheetData))
        {
            ArrayPool<byte>.Shared.Return(buffer);
            return null;
        }

        return new WorksheetPartBuffer(new PooledPartBytes(buffer, length), sheetData);
    }

    /// <summary>A read-only stream over the whole part.</summary>
    internal MemoryStream OpenRead() => Bytes.OpenRead();

    /// <summary>The whole part.</summary>
    internal ReadOnlySpan<byte> Xml => Bytes.Bytes;

    /// <summary>
    /// Keeps the first <paramref name="length"/> bytes of the part past this buffer's disposal.
    /// </summary>
    /// <remarks>
    /// A small part shares the pooled array, so keeping it copies nothing. A pooled array of a size
    /// that is a large object stays out of the pool for as long as it is kept, and the next load
    /// would allocate a fresh one of that size, so a larger part is copied into segments instead.
    /// </remarks>
    internal IKeptPart Keep(int length) =>
        Bytes.Capacity < ByteSegments.LargeObjectThreshold
            ? Bytes.Share(length)
            : ByteSegments.CopyOf(Xml[..length]);

    /// <summary>
    /// Is <paramref name="markup"/> what <see cref="CopyWithoutSheetData"/> would return? Compared
    /// in place, without making the copy.
    /// </summary>
    internal bool EqualsWithoutSheetData(ReadOnlySpan<byte> markup)
    {
        var xml = Xml;
        if (SheetData.IsEmptyElement)
            return markup.SequenceEqual(xml);

        var startTagOpen = xml[..(SheetData.StartTagEnd - 1)];
        var suffix = xml[SheetData.End..];

        return markup.Length == startTagOpen.Length + 2 + suffix.Length
               && markup.StartsWith(startTagOpen)
               && markup[startTagOpen.Length..].StartsWith("/>"u8)
               && markup[(startTagOpen.Length + 2)..].SequenceEqual(suffix);
    }

    /// <summary>
    /// The part with <c>&lt;sheetData&gt;</c> reduced to an empty element and every other byte as
    /// it was.
    /// </summary>
    /// <remarks>
    /// The start tag is kept whole and only closed as an empty element. It can declare namespaces,
    /// including the prefix <c>&lt;sheetData&gt;</c> itself is written with when the root does not
    /// declare it, and a copy of the bare name would leave that prefix undeclared.
    /// </remarks>
    internal byte[] CopyWithoutSheetData()
    {
        var xml = Xml;
        if (SheetData.IsEmptyElement)
            return xml.ToArray();

        // Everything before the start tag's '>', then '/>' in its place.
        var startTagOpen = xml[..(SheetData.StartTagEnd - 1)];
        var suffix = xml[SheetData.End..];

        var copy = new byte[startTagOpen.Length + 2 + suffix.Length];
        var span = copy.AsSpan();

        startTagOpen.CopyTo(span);
        span[startTagOpen.Length] = (byte)'/';
        span[startTagOpen.Length + 1] = (byte)'>';
        suffix.CopyTo(span[(startTagOpen.Length + 2)..]);

        return copy;
    }

    public void Dispose()
    {
        if (_bytes is null)
            return;

        _bytes.Release();
        _bytes = null;
    }

    private PooledPartBytes Bytes => _bytes ?? throw new ObjectDisposedException(nameof(WorksheetPartBuffer));
}
