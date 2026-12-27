using System;
using System.IO;

namespace XLibur.Excel.IO;

/// <summary>
/// A seekable stream that several threads read at once, each through its own <see cref="OpenView">view</see>.
/// </summary>
/// <remarks>
/// A view keeps its own position, and moves the source to it and reads under one lock, so a seek and its read
/// are never split by another view's. A <see cref="System.IO.Compression.ZipArchive"/> seeks its stream before
/// each read of an entry, so two entries of one archive cannot be read on two threads; two archives, each over
/// its own view, can. After <see cref="Close"/> no view touches the source again.
/// </remarks>
internal sealed class SharedReadSource
{
    private readonly Stream _source;

#pragma warning disable S9422 // System.Threading.Lock needs .NET 9; this library also targets net8.0
    private readonly object _gate = new();
#pragma warning restore S9422

    private bool _closed;

    internal SharedReadSource(Stream source)
    {
        _source = source;
        Length = source.Length;
    }

    internal long Length { get; }

    internal Stream OpenView() => new View(this);

    /// <summary>Waits for a read in progress on another thread, then makes every later read throw.</summary>
    internal void Close()
    {
        lock (_gate)
            _closed = true;
    }

    private int ReadAt(long position, Span<byte> buffer)
    {
        lock (_gate)
        {
            ObjectDisposedException.ThrowIf(_closed, this);
            _source.Position = position;
            return _source.Read(buffer);
        }
    }

    private sealed class View(SharedReadSource owner) : Stream
    {
        private long _position;

        public override bool CanRead => true;

        public override bool CanSeek => true;

        public override bool CanWrite => false;

        public override long Length => owner.Length;

        public override long Position
        {
            get => _position;
            set
            {
                ArgumentOutOfRangeException.ThrowIfNegative(value);
                _position = value;
            }
        }

        public override int Read(byte[] buffer, int offset, int count) => Read(buffer.AsSpan(offset, count));

        public override int Read(Span<byte> buffer)
        {
            if (buffer.IsEmpty || _position >= owner.Length)
                return 0;

            var read = owner.ReadAt(_position, buffer);
            _position += read;
            return read;
        }

        public override long Seek(long offset, SeekOrigin origin)
        {
            Position = origin switch
            {
                SeekOrigin.Begin => offset,
                SeekOrigin.Current => _position + offset,
                SeekOrigin.End => owner.Length + offset,
                _ => throw new ArgumentOutOfRangeException(nameof(origin)),
            };
            return _position;
        }

        public override void Flush()
        {
        }

        public override void SetLength(long value) => throw new NotSupportedException();

        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}
