using System;
using System.IO;

namespace XLibur.Excel.IO.Packaging;

/// <summary>
/// The stream of a part, which checks the whole part with <see cref="PartDepthGuard.Check"/>
/// before the first read from it.
/// </summary>
/// <remarks>
/// The check waits for the first read so that a reader that does not recurse can decline it
/// (<see cref="PartDepthGuard.TakeUnchecked"/>), and so that a stream opened only to be asked its
/// length costs nothing.
/// </remarks>
internal sealed class DepthCheckedStream : Stream
{
    private readonly Stream _inner;
    private readonly string _partName;
    private readonly Func<Stream>? _openAgain;
    private readonly Action _passed;
    private bool _pending = true;

    /// <param name="inner">The stream of the part.</param>
    /// <param name="partName">The part as the package names it.</param>
    /// <param name="openAgain">
    /// Opens the part a second time, for a stream that cannot seek. Null for a stream that can,
    /// which is checked where it is.
    /// </param>
    /// <param name="passed">Called once the part passes, so its next stream is not checked again.</param>
    internal DepthCheckedStream(Stream inner, string partName, Func<Stream>? openAgain, Action passed)
    {
        _inner = inner;
        _partName = partName;
        _openAgain = openAgain;
        _passed = passed;
    }

    internal void SkipCheck() => _pending = false;

    private void CheckOnce()
    {
        if (!_pending)
            return;

        if (_openAgain is null)
        {
            // Held in memory, so its length is what it holds.
            if (_inner.Length >= PartDepthGuard.ShortestDeepPart)
            {
                var position = _inner.Position;
                _inner.Position = 0;
                PartDepthGuard.Check(_inner, _partName);
                _inner.Position = position;
            }
        }
        else if (!EndsBeforeItCanBeDeep(_openAgain))
        {
            using var again = _openAgain();
            PartDepthGuard.Check(again, _partName);
        }

        _pending = false;
        _passed();
    }

    /// <summary>
    /// Is the part shorter than <see cref="PartDepthGuard.ShortestDeepPart"/>? Read to find out:
    /// the length a zip archive declares for an entry is not the length its stream runs to.
    /// </summary>
    private static bool EndsBeforeItCanBeDeep(Func<Stream> open)
    {
        using var part = open();
        Span<byte> start = stackalloc byte[PartDepthGuard.ShortestDeepPart];
        return part.ReadAtLeast(start, start.Length, throwOnEndOfStream: false) < start.Length;
    }

    public override bool CanRead => _inner.CanRead;

    public override bool CanSeek => _inner.CanSeek;

    public override bool CanWrite => _inner.CanWrite;

    public override long Length => _inner.Length;

    public override long Position
    {
        get => _inner.Position;
        set => _inner.Position = value;
    }

    public override int Read(byte[] buffer, int offset, int count)
    {
        CheckOnce();
        return _inner.Read(buffer, offset, count);
    }

    public override int Read(Span<byte> buffer)
    {
        CheckOnce();
        return _inner.Read(buffer);
    }

    public override long Seek(long offset, SeekOrigin origin) => _inner.Seek(offset, origin);

    public override void SetLength(long value) => _inner.SetLength(value);

    public override void Write(byte[] buffer, int offset, int count) => _inner.Write(buffer, offset, count);

    public override void Write(ReadOnlySpan<byte> buffer) => _inner.Write(buffer);

    public override void Flush() => _inner.Flush();

    protected override void Dispose(bool disposing)
    {
        if (disposing)
            _inner.Dispose();

        base.Dispose(disposing);
    }
}
