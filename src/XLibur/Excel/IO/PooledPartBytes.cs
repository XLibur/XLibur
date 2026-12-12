using System;
using System.Buffers;
using System.IO;
using System.Threading;

namespace XLibur.Excel.IO;

/// <summary>
/// A worksheet part's bytes in an array rented from <see cref="ArrayPool{T}"/>, shared by the
/// buffer the load reads the part through and by the waiting sheet that keeps a prefix of it.
/// </summary>
/// <remarks>
/// The array goes back to the pool once, when the last holder lets go. The load's buffer holds one
/// reference from the start. A waiting sheet takes another with <see cref="Share"/> and lets it go
/// when its cells are read or it is dropped, which can be before or after the load's buffer is
/// disposed, and on another thread.
/// </remarks>
internal sealed class PooledPartBytes
{
    private byte[]? _array;
    private int _references = 1;

    internal PooledPartBytes(byte[] array, int length)
    {
        _array = array;
        Length = length;
    }

    /// <summary>The part's length. The rented array is longer.</summary>
    internal int Length { get; }

    /// <summary>The length of the rented array, which is what this object holds.</summary>
    internal int Capacity => Volatile.Read(ref _array)?.Length ?? 0;

    internal ReadOnlySpan<byte> Bytes => Rented.AsSpan(0, Length);

    internal MemoryStream OpenRead() => new(Rented, 0, Length, writable: false);

    /// <summary>Takes a reference for a holder that reads the first <paramref name="length"/> bytes.</summary>
    internal IKeptPart Share(int length)
    {
        if (Interlocked.Increment(ref _references) <= 1)
            throw new ObjectDisposedException(nameof(PooledPartBytes));

        return new Lease(this, length);
    }

    /// <summary>Lets go of one reference.</summary>
    internal void Release()
    {
        if (Interlocked.Decrement(ref _references) != 0)
            return;

        if (Interlocked.Exchange(ref _array, null) is { } array)
            ArrayPool<byte>.Shared.Return(array);
    }

    private byte[] Rented => Volatile.Read(ref _array) ?? throw new ObjectDisposedException(nameof(PooledPartBytes));

    private sealed class Lease(PooledPartBytes owner, int length) : IKeptPart
    {
        public int HeldBytes { get; } = owner.Capacity;

        public Stream OpenRead() => new MemoryStream(owner.Rented, 0, length, writable: false);

        public void Release() => owner.Release();
    }
}
