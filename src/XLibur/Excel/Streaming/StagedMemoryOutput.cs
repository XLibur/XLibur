using System;
using System.Buffers;
using System.Collections.Generic;
using System.IO;
using XLibur.Excel.IO.Packaging;

namespace XLibur.Excel.Streaming;

/// <summary>
/// Holds what is written for a <see cref="MemoryStream"/> in pooled chunks, and copies it there once
/// it is whole.
/// </summary>
/// <remarks>
/// A <see cref="MemoryStream"/> doubles its buffer as it grows, so it allocates about three times
/// what it ends up with. The size of a streaming write is known only at its end.
/// <para>
/// Positions are those of the target, and the stream can be sought, so a
/// <see cref="System.IO.Compression.ZipArchive"/> writes the same bytes here as it would there.
/// </para>
/// </remarks>
internal sealed class StagedMemoryOutput(MemoryStream target) : Stream
{
    private const int ChunkLength = 64 * 1024;

    private readonly long _start = target.Position;

    private readonly List<byte[]> _chunks = [];

    private long _offset;

    private long _length;

    public override bool CanRead => false;

    public override bool CanSeek => true;

    public override bool CanWrite => true;

    public override long Length => _start + _length;

    public override long Position
    {
        get => _start + _offset;
        set
        {
            ArgumentOutOfRangeException.ThrowIfLessThan(value, _start);
            ArgumentOutOfRangeException.ThrowIfGreaterThan(value, Length);
            _offset = value - _start;
        }
    }

    public override long Seek(long offset, SeekOrigin origin) => Position = origin switch
    {
        SeekOrigin.Begin => offset,
        SeekOrigin.Current => Position + offset,
        _ => Length + offset,
    };

    public override void Write(byte[] buffer, int offset, int count) => Write(buffer.AsSpan(offset, count));

    public override void WriteByte(byte value) => Write([value]);

    public override void Write(ReadOnlySpan<byte> buffer)
    {
        while (!buffer.IsEmpty)
        {
            var chunk = (int)(_offset / ChunkLength);
            if (chunk == _chunks.Count)
                _chunks.Add(ArrayPool<byte>.Shared.Rent(ChunkLength));

            var room = _chunks[chunk].AsSpan((int)(_offset % ChunkLength)..ChunkLength);
            var count = Math.Min(buffer.Length, room.Length);
            buffer[..count].CopyTo(room);
            buffer = buffer[count..];
            _offset += count;
            _length = Math.Max(_length, _offset);
        }
    }

    public override void Flush()
    {
        // The target gets everything at once, when this stream is disposed.
    }

    public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();

    public override void SetLength(long value) => throw new NotSupportedException();

    /// <summary>Copies what was written to the target, which stays open.</summary>
    protected override void Dispose(bool disposing)
    {
        if (!disposing || _chunks.Count == 0)
            return;

        try
        {
            target.Reserve(Length);
            for (var copied = 0L; copied < _length; copied += ChunkLength)
            {
                var count = (int)Math.Min(ChunkLength, _length - copied);
                target.Write(_chunks[(int)(copied / ChunkLength)], 0, count);
            }
        }
        finally
        {
            foreach (var chunk in _chunks)
                ArrayPool<byte>.Shared.Return(chunk);

            _chunks.Clear();
        }
    }
}
