using System;
using System.Buffers;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Runtime.ExceptionServices;
using System.Threading;

namespace XLibur.Excel.IO.Packaging;

/// <summary>One block of a part's content, and the compressed form of it once that exists.</summary>
internal sealed class PartBlock
{
    internal byte[] Raw = [];

    /// <summary>Counts the writes into the block, so a compressed form can tell it is out of date.</summary>
    internal int Version;

    /// <summary>The last compression asked for. Read and written under the deflater's lock.</summary>
    internal (int Version, bool IsFinal)? Requested;

    /// <summary>The result of <see cref="Requested"/>, once it ran. Under the deflater's lock.</summary>
    internal DeflatedBlock? Deflated;
}

/// <summary>
/// A block as the zip entry stores it. <paramref name="Data"/> is null for a block that is stored
/// uncompressed, which is written from the block itself.
/// </summary>
internal sealed record DeflatedBlock(int Version, bool IsFinal, uint Crc, int RawLength, byte[]? Data, int Length);

/// <summary>
/// Compresses the blocks of one package's parts, on the thread pool while the save still writes
/// other content, and on the saving thread for whatever is left when the package closes.
/// </summary>
/// <remarks>
/// Every block of a part but its last ends with a deflate sync flush, which leaves the output on a
/// byte boundary without ending the stream, so the blocks written one after another are one deflate
/// stream. The last block ends the stream as usual, so a part of a single block is compressed
/// exactly as one <see cref="DeflateStream"/> would compress it.
/// <para>
/// The saving thread never waits for work that has not started. It takes queued blocks itself, and
/// waits only for the ones a pool thread is already compressing. A save therefore finishes even when
/// the pool has no thread to spare, as when many saves run at once, at the speed of a save that
/// compresses on one thread.
/// </para>
/// </remarks>
internal sealed class BlockDeflater
{
    /// <summary>Pool threads one save uses, beside the saving thread.</summary>
    private static readonly int MaxWorkersPerSave = Math.Min(8, Environment.ProcessorCount - 1);

    /// <summary>Pool threads all saves in the process use together.</summary>
    private static readonly int MaxWorkers = Environment.ProcessorCount;

    private static int _workersInProcess;

    private readonly object _gate = new();

    private readonly Queue<Job> _queue = new();

    private int _workers;

    private int _inFlight;

    private ExceptionDispatchInfo? _failure;

    private readonly record struct Job(PartBlock Block, int Version, int Length, bool IsFinal, CompressionLevel Level);

    /// <summary>
    /// Asks for <paramref name="block"/> to be compressed as it is now, unless that was already
    /// asked. With <paramref name="inBackground"/>, a pool thread may be started for it.
    /// </summary>
    internal void Request(PartBlock block, int length, bool isFinal, CompressionLevel level, bool inBackground)
    {
        lock (_gate)
        {
            var request = (block.Version, isFinal);
            if (block.Requested == request)
                return;

            block.Requested = request;
            _queue.Enqueue(new Job(block, block.Version, length, isFinal, level));

            if (!inBackground || _workers >= MaxWorkersPerSave)
                return;

            if (Interlocked.Increment(ref _workersInProcess) > MaxWorkers)
            {
                Interlocked.Decrement(ref _workersInProcess);
                return;
            }

            _workers++;
            ThreadPool.UnsafeQueueUserWorkItem(static deflater => deflater.Work(), this, preferLocal: false);
        }
    }

    /// <summary>Compresses every block asked for and not yet done. Returns when all of them are.</summary>
    internal void Complete()
    {
        try
        {
            while (TryTake(out var job))
                Run(job);
        }
        finally
        {
            lock (_gate)
            {
                // Empty unless this thread failed: no pool thread may start a block after this
                // returns, when the caller gives the blocks back.
                _queue.Clear();
                while (_inFlight > 0)
                    Monitor.Wait(_gate);
            }
        }

        _failure?.Throw();
    }

    /// <summary>Returns the compressed form of <paramref name="block"/> to the pool it came from.</summary>
    internal static void Release(PartBlock block)
    {
        if (block.Deflated?.Data is { } data)
            ArrayPool<byte>.Shared.Return(data);

        block.Deflated = null;
    }

    private bool TryTake(out Job job)
    {
        lock (_gate)
            return _queue.TryDequeue(out job);
    }

    private void Work()
    {
        try
        {
            while (true)
            {
                Job job;
                lock (_gate)
                {
                    if (!_queue.TryDequeue(out job))
                    {
                        _workers--;
                        return;
                    }

                    _inFlight++;
                }

                try
                {
                    Run(job);
                }
                catch (Exception failure)
                {
                    lock (_gate)
                        _failure ??= ExceptionDispatchInfo.Capture(failure);
                }
                finally
                {
                    lock (_gate)
                    {
                        _inFlight--;
                        Monitor.PulseAll(_gate);
                    }
                }
            }
        }
        finally
        {
            Interlocked.Decrement(ref _workersInProcess);
        }
    }

    private void Run(Job job)
    {
        var deflated = Deflate(job);
        lock (_gate)
        {
            // A block written again since this was asked for has a later request in the queue.
            if (job.Block.Requested != (job.Version, job.IsFinal))
            {
                if (deflated.Data is not null)
                    ArrayPool<byte>.Shared.Return(deflated.Data);

                return;
            }

            Release(job.Block);
            job.Block.Deflated = deflated;
        }
    }

    private static DeflatedBlock Deflate(Job job)
    {
        var raw = job.Block.Raw.AsSpan(0, job.Length);
        var crc = ZipCrc32.Compute(raw);
        if (job.Level == CompressionLevel.NoCompression)
            return new DeflatedBlock(job.Version, job.IsFinal, crc, job.Length, Data: null, job.Length);

        var output = new PooledOutput(job.Length / 4 + 64);
        var length = -1;
        using (var deflate = new DeflateStream(output, job.Level, leaveOpen: true))
        {
            deflate.Write(raw);
            if (!job.IsFinal)
            {
                // A sync flush. What the stream writes when it is disposed, the end of the deflate
                // stream, is left out: the next block continues from here.
                deflate.Flush();
                length = output.Written;
            }
        }

        return new DeflatedBlock(job.Version, job.IsFinal, crc, job.Length, output.Buffer,
            job.IsFinal ? output.Written : length);
    }

    /// <summary>A write-only stream into a pooled array, which the caller takes.</summary>
    private sealed class PooledOutput(int capacity) : Stream
    {
        internal byte[] Buffer { get; private set; } = ArrayPool<byte>.Shared.Rent(capacity);

        internal int Written { get; private set; }

        public override bool CanRead => false;

        public override bool CanSeek => false;

        public override bool CanWrite => true;

        public override long Length => Written;

        public override long Position
        {
            get => Written;
            set => throw new NotSupportedException();
        }

        public override void Write(byte[] buffer, int offset, int count) => Write(buffer.AsSpan(offset, count));

        public override void Write(ReadOnlySpan<byte> buffer)
        {
            if (Buffer.Length - Written < buffer.Length)
            {
                var larger = ArrayPool<byte>.Shared.Rent(Math.Max(Buffer.Length * 2, Written + buffer.Length));
                Buffer.AsSpan(0, Written).CopyTo(larger);
                ArrayPool<byte>.Shared.Return(Buffer);
                Buffer = larger;
            }

            buffer.CopyTo(Buffer.AsSpan(Written));
            Written += buffer.Length;
        }

        public override void Flush()
        {
            // Nothing is buffered.
        }

        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();

        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();

        public override void SetLength(long value) => throw new NotSupportedException();
    }
}
