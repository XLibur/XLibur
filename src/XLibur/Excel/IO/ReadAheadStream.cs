using System;
using System.Buffers;
using System.Collections.Generic;
using System.IO;
using System.Runtime.ExceptionServices;
using System.Threading;

namespace XLibur.Excel.IO;

/// <summary>
/// Reads another stream ahead of its reader on a pool thread, in chunks, so the reader does not wait while the
/// other stream inflates them.
/// </summary>
/// <remarks>
/// <para>
/// One thread at a time reads the inner stream, and chunks reach the reader in the order they were read. At most
/// <see cref="MaxQueuedChunks"/> chunks wait, so memory stays bounded however slowly the reader reads.
/// </para>
/// <para>
/// The reader never waits for a pool thread that has not started. When no chunk waits and no thread is reading
/// one, the reader reads the next chunk itself, as it would without this stream. A failed read of the inner stream
/// reaches the reader, after the chunks read before it, as the exception the inner stream threw.
/// </para>
/// </remarks>
internal sealed class ReadAheadStream : Stream
{
    internal const int ChunkLength = 64 * 1024;

    /// <summary>The uncompressed length below which a part is read on the caller's thread.</summary>
    internal const long MinPartLength = 1024 * 1024;

    private const int MaxQueuedChunks = 16;

    private readonly Stream _inner;

    private readonly object _gate = new();

    private readonly Queue<Chunk> _queue = new();

    private bool _reading;

    private bool _scheduled;

    private bool _ended;

    private bool _disposed;

    private ExceptionDispatchInfo? _failure;

    private Chunk _current = new([], 0);

    private int _offset;

    private readonly record struct Chunk(byte[] Buffer, int Length);

    internal ReadAheadStream(Stream inner)
    {
        _inner = inner;
        lock (_gate)
            ScheduleIfIdle();
    }

    public override bool CanRead => !_disposed;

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
        ObjectDisposedException.ThrowIf(_disposed, this);
        if (buffer.IsEmpty)
            return 0;

        if (_offset == _current.Length && !TryTakeNext())
            return 0;

        var count = Math.Min(buffer.Length, _current.Length - _offset);
        _current.Buffer.AsSpan(_offset, count).CopyTo(buffer);
        _offset += count;
        return count;
    }

    public override void Flush()
    {
    }

    public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();

    public override void SetLength(long value) => throw new NotSupportedException();

    public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

    /// <summary>
    /// Waits for a read of the inner stream in progress on a pool thread, then disposes the inner stream. No pool
    /// thread touches the inner stream once this returns.
    /// </summary>
    protected override void Dispose(bool disposing)
    {
        if (_disposed || !disposing)
            return;

        try
        {
            lock (_gate)
            {
                _disposed = true;
                while (_reading)
                    Monitor.Wait(_gate);

                while (_queue.TryDequeue(out var chunk))
                    ArrayPool<byte>.Shared.Return(chunk.Buffer);
            }

            ReturnCurrent();
        }
        finally
        {
            _inner.Dispose();
        }
    }

    /// <summary>Makes the next chunk current, or returns false at the end of the inner stream.</summary>
    private bool TryTakeNext()
    {
        ReturnCurrent();
        while (true)
        {
            lock (_gate)
            {
                if (_queue.TryDequeue(out var chunk))
                {
                    _current = chunk;
                    _offset = 0;
                    if (_queue.Count <= MaxQueuedChunks / 2)
                        ScheduleIfIdle();
                    return true;
                }

                _failure?.Throw();
                if (_ended)
                    return false;

                if (_reading)
                {
                    Monitor.Wait(_gate);
                    continue;
                }
            }

            TryReadNext();
        }
    }

    private void ReturnCurrent()
    {
        if (_current.Buffer.Length > 0)
            ArrayPool<byte>.Shared.Return(_current.Buffer);

        _current = new Chunk([], 0);
        _offset = 0;
    }

    private void ScheduleIfIdle()
    {
        if (_reading || _scheduled || _ended || _disposed || _failure is not null || _queue.Count >= MaxQueuedChunks)
            return;

        _scheduled = true;
        ThreadPool.UnsafeQueueUserWorkItem(static stream => stream.ReadOnPool(), this, preferLocal: false);
    }

    private void ReadOnPool()
    {
        lock (_gate)
            _scheduled = false;

        bool read;
        do
            read = TryReadNext();
        while (read);
    }

    /// <summary>
    /// Reads the next chunk of the inner stream into the queue, unless another thread is reading one, the queue is
    /// full, or the inner stream has ended, failed or been disposed.
    /// </summary>
    private bool TryReadNext()
    {
        lock (_gate)
        {
            if (_reading || _ended || _disposed || _failure is not null || _queue.Count >= MaxQueuedChunks)
                return false;

            _reading = true;
        }

        var buffer = ArrayPool<byte>.Shared.Rent(ChunkLength);
        var length = 0;
        Exception? failure = null;
        try
        {
            int read;
            while (length < ChunkLength && (read = _inner.Read(buffer, length, ChunkLength - length)) > 0)
                length += read;
        }
        catch (Exception e)
        {
            failure = e;
        }

        var queued = false;
        lock (_gate)
        {
            if (length > 0 && !_disposed)
            {
                _queue.Enqueue(new Chunk(buffer, length));
                queued = true;
            }

            if (failure is not null)
                _failure = ExceptionDispatchInfo.Capture(failure);
            else if (length < ChunkLength)
                _ended = true;

            _reading = false;
            Monitor.PulseAll(_gate);
        }

        if (!queued)
            ArrayPool<byte>.Shared.Return(buffer);

        return true;
    }
}
