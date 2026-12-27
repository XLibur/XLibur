using System;
using System.IO;

namespace XLibur.Excel.IO.Binary;

/// <summary>
/// Reads the records of a binary part, one after the other (MS-XLSB 2.1.4).
/// </summary>
/// <remarks>
/// A record of an alternate content block written for one old version of Excel alone is not returned:
/// the block after it holds the same content for the versions since.
/// </remarks>
internal sealed class BinaryRecordReader(Stream stream, string partName) : IDisposable
{
    private const int BlockLength = 64 * 1024;

    private readonly byte[] _block = new byte[BlockLength];
    private byte[] _payload = new byte[1024];
    private int _position;
    private int _available;
    private int _length;

    internal string PartName { get; } = partName;

    /// <summary>The type of the current record, one of <see cref="BinaryRecordType"/>.</summary>
    internal int Type { get; private set; }

    /// <summary>The content of the current record. The next <see cref="Read"/> writes over it.</summary>
    internal BinaryRecord Record => new(_payload.AsSpan(0, _length), PartName);

    public void Dispose() => stream.Dispose();

    /// <summary>Goes to the next record. Returns false at the end of the part.</summary>
    internal bool Read()
    {
        while (ReadRecord())
        {
            if (Type == BinaryRecordType.ACEnd)
                continue;

            if (Type != BinaryRecordType.ACBegin)
                return true;

            if (!IsForCurrentVersions())
                SkipAlternateContent();
        }

        return false;
    }

    private bool IsForCurrentVersions()
    {
        var record = Record;
        var count = record.UInt16();
        for (var i = 0; i < count; i++)
        {
            _ = record.UInt16();
            var isMinimum = (record.UInt16() & 0x8000) != 0;
            if (isMinimum)
                return true;
        }

        return false;
    }

    private void SkipAlternateContent()
    {
        while (ReadRecord())
        {
            if (Type == BinaryRecordType.ACEnd)
                return;
        }
    }

    private bool ReadRecord()
    {
        var first = NextByte();
        if (first < 0)
            return false;

        Type = first;
        if ((first & 0x80) != 0)
            Type = (first & 0x7F) | ((RequiredByte() & 0x7F) << 7);

        var length = 0;
        for (var shift = 0; shift < 28; shift += 7)
        {
            var next = RequiredByte();
            length |= (next & 0x7F) << shift;
            if ((next & 0x80) == 0)
                break;
        }

        ReadPayload(length);
        return true;
    }

    /// <remarks>
    /// The buffer grows with what the part holds, not with the length the record states, which may be
    /// 256 MB in a part of a few bytes.
    /// </remarks>
    private void ReadPayload(int length)
    {
        _length = 0;
        while (_length < length)
        {
            if (_position == _available && !Fill())
                throw PartStructureException.MalformedBinaryPart(PartName, "it ends inside a record");

            var count = Math.Min(length - _length, _available - _position);
            if (_payload.Length < _length + count)
                Array.Resize(ref _payload, Math.Max(_length + count, _payload.Length * 2));

            _block.AsSpan(_position, count).CopyTo(_payload.AsSpan(_length));
            _position += count;
            _length += count;
        }
    }

    private int RequiredByte()
    {
        var next = NextByte();
        return next >= 0 ? next : throw PartStructureException.MalformedBinaryPart(PartName, "it ends inside a record");
    }

    private int NextByte() => _position < _available || Fill() ? _block[_position++] : -1;

    private bool Fill()
    {
        _position = 0;
        _available = stream.Read(_block, 0, BlockLength);
        return _available > 0;
    }
}
