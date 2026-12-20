using System;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using XLibur.Excel.Streaming;

namespace XLibur.Tests.Excel.Streaming;

public class WriteBehindStreamTests
{
    [Test]
    public async Task PassesEveryByteOnInWriteOrderOneWriteAtATime()
    {
        var expected = new byte[WriteBehindStream.ChunkLength * 20 + 123];
        new Random(7).NextBytes(expected);
        var inner = new RecordingStream();

        using (var stream = new WriteBehindStream(inner))
        {
            var offset = 0;
            var size = 1;
            while (offset < expected.Length)
            {
                var count = Math.Min(size, expected.Length - offset);
                stream.Write(expected, offset, count);
                offset += count;
                size = size * 7 % 150_001 + 1;
            }
        }

        var same = inner.Written.ToArray().AsSpan().SequenceEqual(expected);
        await Assert.That(same).IsTrue();
        await Assert.That(inner.MostConcurrentWrites).IsEqualTo(1);
        await Assert.That(inner.Disposed).IsTrue();
    }

    [Test]
    public async Task AFailedWriteToTheInnerStreamReachesTheWriter()
    {
        var inner = new RecordingStream { FailAfterWrites = 2 };
        var data = new byte[WriteBehindStream.ChunkLength];

        await Assert.That(() =>
        {
            using var stream = new WriteBehindStream(inner);
            for (var i = 0; i < 50; i++)
                stream.Write(data);
        }).Throws<IOException>();

        await Assert.That(inner.Disposed).IsTrue();
    }

    private sealed class RecordingStream : Stream
    {
        private int _concurrentWrites;

        private int _writes;

        internal MemoryStream Written { get; } = new();

        internal int MostConcurrentWrites { get; private set; }

        internal int FailAfterWrites { get; init; } = int.MaxValue;

        internal bool Disposed { get; private set; }

        public override bool CanRead => false;

        public override bool CanSeek => false;

        public override bool CanWrite => true;

        public override long Length => throw new NotSupportedException();

        public override long Position
        {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }

        public override void Write(byte[] buffer, int offset, int count)
        {
            var concurrent = Interlocked.Increment(ref _concurrentWrites);
            try
            {
                MostConcurrentWrites = Math.Max(MostConcurrentWrites, concurrent);
                if (++_writes > FailAfterWrites)
                    throw new IOException("The disk is full.");

                // Slower than the writer, so chunks queue up and the writer has to wait.
                Thread.Sleep(1);
                Written.Write(buffer, offset, count);
            }
            finally
            {
                Interlocked.Decrement(ref _concurrentWrites);
            }
        }

        protected override void Dispose(bool disposing)
        {
            Disposed = true;
            base.Dispose(disposing);
        }

        public override void Flush()
        {
        }

        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();

        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();

        public override void SetLength(long value) => throw new NotSupportedException();
    }
}
