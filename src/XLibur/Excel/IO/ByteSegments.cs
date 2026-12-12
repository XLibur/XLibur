using System;
using System.IO;

namespace XLibur.Excel.IO;

/// <summary>
/// A copy of some bytes, kept in arrays of at most <see cref="SegmentLength"/> bytes each and
/// exactly as long as the bytes together.
/// </summary>
/// <remarks>
/// One array of the whole length would be a large object for any worksheet part past 85,000
/// bytes. Allocating a large object brings on full collections: a load that kept the 326 KB part of
/// an 8,000-cell sheet in one array took 1.18 ms, and 0.74 ms without the array.
/// </remarks>
internal sealed class ByteSegments : IKeptPart
{
    /// <summary>The size from which one array is a large object.</summary>
    internal const int LargeObjectThreshold = 85_000;

    private const int SegmentLength = 64 * 1024;

    private readonly byte[][] _segments;

    private ByteSegments(byte[][] segments, int length)
    {
        _segments = segments;
        Length = length;
    }

    internal int Length { get; }

    public int HeldBytes => Length;

    public void Release()
    {
    }

    internal static ByteSegments CopyOf(ReadOnlySpan<byte> bytes)
    {
        var segments = new byte[(bytes.Length + SegmentLength - 1) / SegmentLength][];
        for (var i = 0; i < segments.Length; i++)
        {
            var from = i * SegmentLength;
            segments[i] = bytes.Slice(from, Math.Min(SegmentLength, bytes.Length - from)).ToArray();
        }

        return new ByteSegments(segments, bytes.Length);
    }

    public Stream OpenRead() => new Reader(_segments);

    private sealed class Reader(byte[][] segments) : Stream
    {
        private int _segment;
        private int _offset;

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
            var read = 0;
            while (!buffer.IsEmpty && _segment < segments.Length)
            {
                var rest = segments[_segment].AsSpan(_offset);
                var taken = Math.Min(rest.Length, buffer.Length);
                rest[..taken].CopyTo(buffer);
                buffer = buffer[taken..];
                read += taken;
                _offset += taken;
                if (_offset == segments[_segment].Length)
                {
                    _segment++;
                    _offset = 0;
                }
            }

            return read;
        }

        public override void Flush()
        {
        }

        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();

        public override void SetLength(long value) => throw new NotSupportedException();

        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}
