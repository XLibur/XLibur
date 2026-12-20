using System;
using System.Buffers;
using System.Collections.Generic;
using System.IO;
using System.Runtime.ExceptionServices;
using System.Threading;

namespace XLibur.Excel.Streaming;

/// <summary>
/// Passes what is written to it on to another stream from a pool thread, in chunks, so the writing
/// thread does not wait while the other stream compresses them.
/// </summary>
/// <remarks>
/// <para>
/// One thread at a time writes to the inner stream, and chunks reach it in the order they were
/// written. At most <see cref="MaxQueuedChunks"/> chunks wait. A write that would queue more takes
/// a chunk itself, or waits for the pool thread to take one, so memory stays bounded however fast
/// the caller writes.
/// </para>
/// <para>
/// The writing thread never waits for a pool thread that has not started. When the pool has no
/// thread to spare, the writing thread writes the chunks itself, as it would without this stream.
/// </para>
/// </remarks>
internal sealed class WriteBehindStream : Stream
{
    internal const int ChunkLength = 64 * 1024;

    private const int MaxQueuedChunks = 4;

    private readonly Stream _inner;

    private readonly object _gate = new();

    private readonly Queue<Chunk> _queue = new();

    private bool _writing;

    private bool _scheduled;

    private ExceptionDispatchInfo? _failure;

    private byte[] _chunk = ArrayPool<byte>.Shared.Rent(ChunkLength);

    private int _length;

    private bool _disposed;

    private readonly record struct Chunk(byte[] Buffer, int Length);

    internal WriteBehindStream(Stream inner)
    {
        _inner = inner;
    }

    public override bool CanRead => false;

    public override bool CanSeek => false;

    public override bool CanWrite => !_disposed;

    public override long Length => throw new NotSupportedException();

    public override long Position
    {
        get => throw new NotSupportedException();
        set => throw new NotSupportedException();
    }

    public override void Write(byte[] buffer, int offset, int count) => Write(buffer.AsSpan(offset, count));

    public override void Write(ReadOnlySpan<byte> buffer)
    {
        ObjectDisposedException.ThrowIf(_disposed, this);

        while (!buffer.IsEmpty)
        {
            var count = Math.Min(buffer.Length, ChunkLength - _length);
            buffer[..count].CopyTo(_chunk.AsSpan(_length));
            _length += count;
            buffer = buffer[count..];

            if (_length == ChunkLength)
                Submit(inBackground: true);
        }
    }

    public override void WriteByte(byte value) => Write([value]);

    /// <summary>
    /// Does nothing. A partial chunk is passed on when it fills or when the stream is disposed, so
    /// the many small flushes of an <see cref="System.Xml.XmlWriter"/> do not make small chunks.
    /// </summary>
    public override void Flush()
    {
    }

    public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();

    public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();

    public override void SetLength(long value) => throw new NotSupportedException();

    /// <summary>
    /// Writes what is left on this thread, then disposes the inner stream. No pool thread touches
    /// the inner stream once this returns or throws.
    /// </summary>
    protected override void Dispose(bool disposing)
    {
        if (_disposed || !disposing)
            return;

        _disposed = true;
        try
        {
            if (_length > 0)
                Submit(inBackground: false);

            WaitForQueue(0);
        }
        finally
        {
            lock (_gate)
            {
                while (_writing)
                    Monitor.Wait(_gate);

                while (_queue.TryDequeue(out var chunk))
                    ArrayPool<byte>.Shared.Return(chunk.Buffer);
            }

            if (_chunk.Length > 0)
                ArrayPool<byte>.Shared.Return(_chunk);

            _chunk = [];
            _inner.Dispose();
        }
    }

    private void Submit(bool inBackground)
    {
        lock (_gate)
        {
            _failure?.Throw();
            _queue.Enqueue(new Chunk(_chunk, _length));
            if (inBackground && !_writing && !_scheduled)
            {
                _scheduled = true;
                ThreadPool.UnsafeQueueUserWorkItem(static stream => stream.WriteOnPool(), this, preferLocal: false);
            }
        }

        _chunk = inBackground ? ArrayPool<byte>.Shared.Rent(ChunkLength) : [];
        _length = 0;
        WaitForQueue(MaxQueuedChunks);
    }

    /// <summary>
    /// Returns once at most <paramref name="maxQueued"/> chunks wait, and with 0 once the last one
    /// is written. Writes chunks itself while no other thread is writing one.
    /// </summary>
    private void WaitForQueue(int maxQueued)
    {
        while (true)
        {
            lock (_gate)
            {
                _failure?.Throw();
                if (_queue.Count <= maxQueued && !(maxQueued == 0 && _writing))
                    return;

                if (_writing)
                {
                    Monitor.Wait(_gate);
                    continue;
                }
            }

            TryWriteNext();
        }
    }

    private void WriteOnPool()
    {
        lock (_gate)
            _scheduled = false;

        while (TryWriteNext())
        {
            // Each call writes one chunk. Stop when TryWriteNext has none it may write.
        }
    }

    /// <summary>
    /// Writes the oldest chunk to the inner stream, unless there is none, another thread is
    /// writing one, or a write has failed.
    /// </summary>
    private bool TryWriteNext()
    {
        Chunk chunk;
        lock (_gate)
        {
            if (_writing || _failure is not null || !_queue.TryDequeue(out chunk))
                return false;

            _writing = true;
        }

        try
        {
            _inner.Write(chunk.Buffer, 0, chunk.Length);
        }
        catch (Exception failure)
        {
            lock (_gate)
                _failure ??= ExceptionDispatchInfo.Capture(failure);
        }
        finally
        {
            ArrayPool<byte>.Shared.Return(chunk.Buffer);
            lock (_gate)
            {
                _writing = false;
                Monitor.PulseAll(_gate);
            }
        }

        return true;
    }
}
