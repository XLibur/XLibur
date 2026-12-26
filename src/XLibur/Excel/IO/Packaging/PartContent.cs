using System;
using System.Buffers;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;

namespace XLibur.Excel.IO.Packaging;

/// <summary>
/// The content of one part a save writes, held in blocks of
/// <see cref="BlockSize"/> bytes so that each can be compressed apart from the others.
/// </summary>
/// <remarks>
/// A block is handed to the <see cref="BlockDeflater"/> as soon as the content grows past it, while
/// the save goes on writing. A block written again after that is compressed again when the package
/// closes.
/// </remarks>
internal sealed class PartContent(BlockDeflater deflater, CompressionLevel level)
{
    /// <summary>
    /// Each block starts deflate with an empty window, so smaller blocks make a larger file, and
    /// the last block of a part is compressed only when the package closes, so larger blocks make
    /// a longer wait there. On a sheet of 8 MB, blocks of 1 MB made the package 0.13% larger than
    /// one stream did, and blocks of 512 KB 0.3% larger for a save 5 ms shorter in 76.
    /// </summary>
    internal const int BlockSize = 1024 * 1024;

    private const int SmallestBlock = 4096;

    /// <summary>A smaller block is quicker to compress on the saving thread than to hand over.</summary>
    private const int SmallestBackgroundBlock = 64 * 1024;

    private readonly List<PartBlock> _blocks = [];

    internal long Length { get; private set; }

    internal int BlockCount => (int)((Length + BlockSize - 1) / BlockSize);

    internal PartBlock Block(int index) => _blocks[index];

    internal int BlockLength(int index) => (int)Math.Min(BlockSize, Length - (long)index * BlockSize);

    internal Stream Open(FileAccess access) => new PartStream(this, access);

    /// <summary>Asks for every block that has no compressed form of its present content.</summary>
    internal void RequestDeflate()
    {
        var count = BlockCount;
        for (var index = 0; index < count; index++)
        {
            var length = BlockLength(index);
            deflater.Request(_blocks[index], length, isFinal: index == count - 1, level,
                inBackground: length >= SmallestBackgroundBlock);
        }
    }

    /// <summary>
    /// Fills the content, which is empty, with what <paramref name="source"/> holds. No block is
    /// compressed yet: a save often reads a part only to write it again.
    /// </summary>
    internal void Load(Stream source)
    {
        while (true)
        {
            var index = (int)(Length / BlockSize);
            var offset = (int)(Length % BlockSize);
            var block = BlockWithCapacity(index, offset + 1);
            var read = source.Read(block.Raw.AsSpan(offset, Math.Min(block.Raw.Length, BlockSize) - offset));
            if (read == 0)
                return;

            block.MarkChanged();
            Length += read;
        }
    }

    /// <summary>
    /// Writes the content as an entry of <paramref name="zip"/>, once every block is compressed.
    /// </summary>
    internal PartChecksum WriteTo(ZipEntryWriter zip, string name, DateTime? lastWriteTime = null)
    {
        var count = BlockCount;
        var crc = 0u;
        var deflated = false;
        for (var index = 0; index < count; index++)
        {
            var block = _blocks[index].Deflated!;
            crc = index == 0 ? block.Crc : ZipCrc32.Combine(crc, block.Crc, block.RawLength);
            deflated |= block.Data is not null;
        }

        zip.BeginEntry(name, deflated, crc, DeflatedLength, Length, lastWriteTime);
        for (var index = 0; index < count; index++)
        {
            var block = _blocks[index];
            var data = block.Deflated!.Data ?? block.Raw;
            zip.Write(data.AsSpan(0, block.Deflated.Length));
        }

        return new PartChecksum(crc, Length);
    }

    /// <summary>The length of the content as the entry stores it, once every block is compressed.</summary>
    internal long DeflatedLength
    {
        get
        {
            var length = 0L;
            for (var index = 0; index < BlockCount; index++)
                length += _blocks[index].Deflated!.Length;

            return length;
        }
    }

    internal void Release()
    {
        foreach (var block in _blocks)
        {
            BlockDeflater.Release(block);
            ArrayPool<byte>.Shared.Return(block.Raw);
            block.Raw = [];
        }

        _blocks.Clear();
        Length = 0;
    }

    internal void SetLength(long value)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(value);

        if (value > Length)
        {
            Fill(Length, value);
            return;
        }

        // Blocks past the end keep their arrays, for the content to grow into again.
        if (value % BlockSize != 0)
            _blocks[(int)(value / BlockSize)].MarkChanged();

        Length = value;
    }

    internal int Read(long position, Span<byte> buffer)
    {
        var read = 0;
        while (!buffer.IsEmpty && position < Length)
        {
            var index = (int)(position / BlockSize);
            var offset = (int)(position % BlockSize);
            var count = Math.Min(buffer.Length, BlockLength(index) - offset);
            _blocks[index].Raw.AsSpan(offset, count).CopyTo(buffer);
            buffer = buffer[count..];
            position += count;
            read += count;
        }

        return read;
    }

    internal void Write(long position, ReadOnlySpan<byte> data)
    {
        if (position > Length)
            Fill(Length, position);

        while (!data.IsEmpty)
        {
            var index = (int)(position / BlockSize);
            var offset = (int)(position % BlockSize);
            var count = Math.Min(data.Length, BlockSize - offset);

            var completesBlockBefore = offset == 0 && index > 0 && position == Length;
            if (completesBlockBefore)
                deflater.Request(_blocks[index - 1], BlockSize, isFinal: false, level, inBackground: true);

            var block = BlockWithCapacity(index, offset + count);
            data[..count].CopyTo(block.Raw.AsSpan(offset));
            block.MarkChanged();

            data = data[count..];
            position += count;
            if (position > Length)
                Length = position;
        }
    }

    /// <summary>Extends the content with zeros: a pooled array holds what its last user left.</summary>
    private void Fill(long from, long to)
    {
        while (from < to)
        {
            var index = (int)(from / BlockSize);
            var offset = (int)(from % BlockSize);
            var count = (int)Math.Min(to - from, BlockSize - offset);
            var block = BlockWithCapacity(index, offset + count);
            block.Raw.AsSpan(offset, count).Clear();
            block.MarkChanged();
            from += count;
        }

        Length = to;
    }

    private PartBlock BlockWithCapacity(int index, int capacity)
    {
        while (_blocks.Count <= index)
            _blocks.Add(new PartBlock());

        var block = _blocks[index];
        if (block.Raw.Length >= capacity)
            return block;

        // Only the first block starts small, so a part of a few hundred bytes does not take a
        // whole block. It cannot be in the deflater yet: a block goes there once it is full.
        var size = index == 0
            ? Math.Min(BlockSize, Math.Max(capacity, Math.Max(SmallestBlock, block.Raw.Length * 2)))
            : BlockSize;
        var raw = ArrayPool<byte>.Shared.Rent(size);
        var used = index < BlockCount ? BlockLength(index) : 0;
        block.Raw.AsSpan(0, used).CopyTo(raw);
        if (block.Raw.Length > 0)
            ArrayPool<byte>.Shared.Return(block.Raw);

        block.Raw = raw;
        return block;
    }

    private sealed class PartStream(PartContent content, FileAccess access) : Stream
    {
        private long _position;

        public override bool CanRead => access != FileAccess.Write;

        public override bool CanWrite => access != FileAccess.Read;

        public override bool CanSeek => true;

        public override long Length => content.Length;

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
            if (!CanRead)
                throw new NotSupportedException();

            var read = content.Read(_position, buffer);
            _position += read;
            return read;
        }

        public override void Write(byte[] buffer, int offset, int count) => Write(buffer.AsSpan(offset, count));

        public override void Write(ReadOnlySpan<byte> buffer)
        {
            if (!CanWrite)
                throw new NotSupportedException();

            content.Write(_position, buffer);
            _position += buffer.Length;
        }

        public override void SetLength(long value)
        {
            if (!CanWrite)
                throw new NotSupportedException();

            content.SetLength(value);
        }

        public override long Seek(long offset, SeekOrigin origin)
        {
            Position = origin switch
            {
                SeekOrigin.Begin => offset,
                SeekOrigin.Current => _position + offset,
                SeekOrigin.End => content.Length + offset,
                _ => throw new ArgumentOutOfRangeException(nameof(origin), origin, null)
            };
            return _position;
        }

        public override void Flush()
        {
            // The content is the store: nothing is buffered.
        }
    }
}
