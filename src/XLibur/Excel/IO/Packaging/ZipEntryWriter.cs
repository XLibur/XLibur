using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace XLibur.Excel.IO.Packaging;

/// <summary>
/// Writes a zip archive from entries whose checksum and sizes are known before their data is
/// written, so the data can be compressed elsewhere and the output is never read or sought.
/// </summary>
/// <remarks>
/// <see cref="System.IO.Compression.ZipArchive"/> compresses what it is given and takes no
/// compressed data. The headers written here are the ones it writes for the same entry: no data
/// descriptor, no extra field unless a size or an offset needs Zip64.
/// </remarks>
internal sealed class ZipEntryWriter
{
    private const uint LocalHeaderSignature = 0x04034b50;
    private const uint CentralHeaderSignature = 0x02014b50;
    private const uint EndOfCentralDirectorySignature = 0x06054b50;
    private const uint Zip64EndOfCentralDirectorySignature = 0x06064b50;
    private const uint Zip64LocatorSignature = 0x07064b50;

    private const ushort Zip64ExtraFieldId = 0x0001;
    private const ushort VersionDeflate = 20;
    private const ushort VersionZip64 = 45;
    private const ushort Utf8NameFlag = 0x0800;
    private const ushort MethodStored = 0;
    private const ushort MethodDeflate = 8;

    private const int LocalHeaderLength = 30;
    private const int LocalZip64ExtraLength = 20;
    private const int CentralHeaderLength = 46;
    private const int CentralZip64ExtraLength = 28;
    private const int Zip64EndLength = 56;
    private const int Zip64LocatorLength = 20;
    private const int EndLength = 22;

    private readonly Stream _output;

    private readonly bool _forceZip64;

    private readonly List<Entry> _entries = [];

    private readonly uint _dosTime;

    /// <summary>The directory records of the entries an archive appended to already had, as they were.</summary>
    private readonly byte[] _keptRecords = [];

    private readonly long _keptCount;

    private readonly byte[] _comment = [];

    private long _position;

    private long _entryEnd;

    private readonly record struct Entry(byte[] Name, ushort Flags, ushort Method, uint DosTime, uint Crc,
        long CompressedLength, long Length, long Offset);

    /// <summary>
    /// With <paramref name="forceZip64"/>, every size and offset is written in Zip64 form, as an
    /// archive past 4 GB has them.
    /// </summary>
    internal ZipEntryWriter(Stream output, bool forceZip64 = false)
    {
        _output = output;
        _forceZip64 = forceZip64;
        _dosTime = ToDosTime(DateTime.Now);
    }

    private ZipEntryWriter(Stream archive, ZipDirectory directory)
        : this(archive)
    {
        _keptRecords = directory.Records;
        _keptCount = directory.Count;
        _comment = directory.Comment;
        _position = directory.AppendAt;
        _entryEnd = _position;
        archive.Position = _position;
    }

    /// <summary>
    /// Adds entries to the archive in <paramref name="archive"/>, after the ones it has. The first
    /// entry goes over its directory, so <see cref="Finish"/> has to follow.
    /// </summary>
    internal static ZipEntryWriter AppendTo(Stream archive) => new(archive, ZipDirectory.Read(archive));

    /// <summary>
    /// Starts an entry. Exactly <paramref name="compressedLength"/> bytes must follow through
    /// <see cref="Write"/> before the next entry or <see cref="Finish"/>. Without a
    /// <paramref name="lastWriteTime"/>, the entry has the time the writer was created.
    /// </summary>
    internal void BeginEntry(string name, bool deflated, uint crc, long compressedLength, long length,
        DateTime? lastWriteTime = null)
    {
        CheckEntryComplete();

        var nameBytes = Encoding.UTF8.GetBytes(name);
        if (nameBytes.Length > ushort.MaxValue)
            throw new ArgumentException("The entry name is too long for a zip archive.", nameof(name));

        var flags = nameBytes.Length == name.Length ? (ushort)0 : Utf8NameFlag;
        var entry = new Entry(nameBytes, flags, deflated ? MethodDeflate : MethodStored,
            lastWriteTime is { } time ? ToDosTime(time) : _dosTime, crc, compressedLength, length, _position);
        _entries.Add(entry);

        var zip64 = _forceZip64 || compressedLength >= uint.MaxValue || length >= uint.MaxValue;

        Span<byte> header = stackalloc byte[LocalHeaderLength + LocalZip64ExtraLength];
        BinaryPrimitives.WriteUInt32LittleEndian(header, LocalHeaderSignature);
        BinaryPrimitives.WriteUInt16LittleEndian(header[4..], zip64 ? VersionZip64 : VersionDeflate);
        BinaryPrimitives.WriteUInt16LittleEndian(header[6..], flags);
        BinaryPrimitives.WriteUInt16LittleEndian(header[8..], entry.Method);
        BinaryPrimitives.WriteUInt32LittleEndian(header[10..], entry.DosTime);
        BinaryPrimitives.WriteUInt32LittleEndian(header[14..], crc);
        BinaryPrimitives.WriteUInt32LittleEndian(header[18..], zip64 ? uint.MaxValue : (uint)compressedLength);
        BinaryPrimitives.WriteUInt32LittleEndian(header[22..], zip64 ? uint.MaxValue : (uint)length);
        BinaryPrimitives.WriteUInt16LittleEndian(header[26..], (ushort)nameBytes.Length);
        BinaryPrimitives.WriteUInt16LittleEndian(header[28..], zip64 ? (ushort)20 : (ushort)0);
        if (zip64)
        {
            BinaryPrimitives.WriteUInt16LittleEndian(header[30..], Zip64ExtraFieldId);
            BinaryPrimitives.WriteUInt16LittleEndian(header[32..], 16);
            BinaryPrimitives.WriteInt64LittleEndian(header[34..], length);
            BinaryPrimitives.WriteInt64LittleEndian(header[42..], compressedLength);
        }

        Put(header[..30]);
        Put(nameBytes);
        if (zip64)
            Put(header[30..]);

        _entryEnd = _position + compressedLength;
    }

    internal void Write(ReadOnlySpan<byte> data) => Put(data);

    internal static long MaxHeadersLength(string name) =>
        LocalHeaderLength + LocalZip64ExtraLength + CentralHeaderLength + CentralZip64ExtraLength
        + 2L * Encoding.UTF8.GetByteCount(name);

    internal const int MaxEndLength = Zip64EndLength + Zip64LocatorLength + EndLength;

    internal void Finish()
    {
        CheckEntryComplete();

        var directoryStart = _position;
        Put(_keptRecords);
        Span<byte> header = stackalloc byte[CentralHeaderLength + CentralZip64ExtraLength];
        foreach (var entry in _entries)
            WriteCentralHeader(entry, header);

        WriteEnd(directoryStart, _position - directoryStart);
    }

    /// <summary>Writes the central directory header of <paramref name="entry"/>, using <paramref name="header"/> as scratch.</summary>
    private void WriteCentralHeader(in Entry entry, Span<byte> header)
    {
        var zip64Lengths = _forceZip64 || entry.CompressedLength >= uint.MaxValue || entry.Length >= uint.MaxValue;
        var zip64Offset = _forceZip64 || entry.Offset >= uint.MaxValue;
        var extraLength = (zip64Lengths ? 16 : 0) + (zip64Offset ? 8 : 0);
        if (extraLength > 0)
            extraLength += 4;

        var version = extraLength > 0 ? VersionZip64 : VersionDeflate;

        header.Clear();
        BinaryPrimitives.WriteUInt32LittleEndian(header, CentralHeaderSignature);
        BinaryPrimitives.WriteUInt16LittleEndian(header[4..], version);
        BinaryPrimitives.WriteUInt16LittleEndian(header[6..], version);
        BinaryPrimitives.WriteUInt16LittleEndian(header[8..], entry.Flags);
        BinaryPrimitives.WriteUInt16LittleEndian(header[10..], entry.Method);
        BinaryPrimitives.WriteUInt32LittleEndian(header[12..], entry.DosTime);
        BinaryPrimitives.WriteUInt32LittleEndian(header[16..], entry.Crc);
        BinaryPrimitives.WriteUInt32LittleEndian(header[20..], zip64Lengths ? uint.MaxValue : (uint)entry.CompressedLength);
        BinaryPrimitives.WriteUInt32LittleEndian(header[24..], zip64Lengths ? uint.MaxValue : (uint)entry.Length);
        BinaryPrimitives.WriteUInt16LittleEndian(header[28..], (ushort)entry.Name.Length);
        BinaryPrimitives.WriteUInt16LittleEndian(header[30..], (ushort)extraLength);
        BinaryPrimitives.WriteUInt32LittleEndian(header[42..], zip64Offset ? uint.MaxValue : (uint)entry.Offset);
        if (extraLength > 0)
            WriteZip64Extra(entry, header[46..], extraLength, zip64Lengths, zip64Offset);

        Put(header[..46]);
        Put(entry.Name);
        Put(header.Slice(46, extraLength));
    }

    private static void WriteZip64Extra(in Entry entry, Span<byte> extra, int extraLength, bool zip64Lengths,
        bool zip64Offset)
    {
        BinaryPrimitives.WriteUInt16LittleEndian(extra, Zip64ExtraFieldId);
        BinaryPrimitives.WriteUInt16LittleEndian(extra[2..], (ushort)(extraLength - 4));
        extra = extra[4..];
        if (zip64Lengths)
        {
            BinaryPrimitives.WriteInt64LittleEndian(extra, entry.Length);
            BinaryPrimitives.WriteInt64LittleEndian(extra[8..], entry.CompressedLength);
            extra = extra[16..];
        }

        if (zip64Offset)
            BinaryPrimitives.WriteInt64LittleEndian(extra, entry.Offset);
    }

    /// <summary>Writes the end of central directory record, after the Zip64 ones when the archive needs them.</summary>
    private void WriteEnd(long directoryStart, long directoryLength)
    {
        var entryCount = _keptCount + _entries.Count;
        var zip64End = _forceZip64 || entryCount >= ushort.MaxValue || directoryStart >= uint.MaxValue
                       || directoryLength >= uint.MaxValue;
        if (zip64End)
            WriteZip64End(entryCount, directoryStart, directoryLength);

        Span<byte> end = stackalloc byte[EndLength];
        var count = zip64End ? ushort.MaxValue : (ushort)entryCount;
        BinaryPrimitives.WriteUInt32LittleEndian(end, EndOfCentralDirectorySignature);
        BinaryPrimitives.WriteUInt16LittleEndian(end[8..], count);
        BinaryPrimitives.WriteUInt16LittleEndian(end[10..], count);
        BinaryPrimitives.WriteUInt32LittleEndian(end[12..], zip64End ? uint.MaxValue : (uint)directoryLength);
        BinaryPrimitives.WriteUInt32LittleEndian(end[16..], zip64End ? uint.MaxValue : (uint)directoryStart);
        BinaryPrimitives.WriteUInt16LittleEndian(end[20..], (ushort)_comment.Length);
        Put(end);
        Put(_comment);
    }

    private void WriteZip64End(long entryCount, long directoryStart, long directoryLength)
    {
        var recordStart = _position;

        Span<byte> record = stackalloc byte[Zip64EndLength];
        BinaryPrimitives.WriteUInt32LittleEndian(record, Zip64EndOfCentralDirectorySignature);
        BinaryPrimitives.WriteInt64LittleEndian(record[4..], 44);
        BinaryPrimitives.WriteUInt16LittleEndian(record[12..], VersionZip64);
        BinaryPrimitives.WriteUInt16LittleEndian(record[14..], VersionZip64);
        BinaryPrimitives.WriteInt64LittleEndian(record[24..], entryCount);
        BinaryPrimitives.WriteInt64LittleEndian(record[32..], entryCount);
        BinaryPrimitives.WriteInt64LittleEndian(record[40..], directoryLength);
        BinaryPrimitives.WriteInt64LittleEndian(record[48..], directoryStart);
        Put(record);

        Span<byte> locator = stackalloc byte[Zip64LocatorLength];
        BinaryPrimitives.WriteUInt32LittleEndian(locator, Zip64LocatorSignature);
        BinaryPrimitives.WriteInt64LittleEndian(locator[8..], recordStart);
        BinaryPrimitives.WriteUInt32LittleEndian(locator[16..], 1);
        Put(locator);
    }

    private void CheckEntryComplete()
    {
        if (_position != _entryEnd)
            throw new InvalidOperationException("The data of a zip entry is not the length its header gives.");
    }

    private void Put(ReadOnlySpan<byte> bytes)
    {
        _output.Write(bytes);
        _position += bytes.Length;
    }

    /// <summary>What the end of an archive says about its directory.</summary>
    /// <param name="Records">The directory records, as the archive has them.</param>
    /// <param name="Count">The number of records.</param>
    /// <param name="Comment">The comment of the archive.</param>
    /// <param name="AppendAt">Where an entry can be added without writing over another.</param>
    private readonly record struct ZipDirectory(byte[] Records, long Count, byte[] Comment, long AppendAt)
    {
        internal static ZipDirectory Read(Stream archive)
        {
            var tail = new byte[(int)Math.Min(archive.Length, EndLength + ushort.MaxValue)];
            var tailStart = archive.Length - tail.Length;
            ReadAt(archive, tailStart, tail);

            // The last signature there is, as the zip reader takes it.
            Span<byte> signature = stackalloc byte[4];
            BinaryPrimitives.WriteUInt32LittleEndian(signature, EndOfCentralDirectorySignature);
            var at = tail.AsSpan(0, Math.Max(0, tail.Length - EndLength + signature.Length)).LastIndexOf(signature);
            if (at < 0)
                throw new InvalidDataException("The zip archive has no end of central directory record.");

            var end = tail.AsSpan(at);
            long count = BinaryPrimitives.ReadUInt16LittleEndian(end[10..]);
            long length = BinaryPrimitives.ReadUInt32LittleEndian(end[12..]);
            long start = BinaryPrimitives.ReadUInt32LittleEndian(end[16..]);
            var recordsEnd = tailStart + at;
            var isZip64 = count == ushort.MaxValue || length == uint.MaxValue || start == uint.MaxValue;
            if (isZip64 && ReadZip64End(archive, recordsEnd) is { } zip64)
                (count, length, start, recordsEnd) = zip64;

            var commentLength = Math.Min(BinaryPrimitives.ReadUInt16LittleEndian(end[20..]), end.Length - EndLength);
            var records = new byte[length];
            ReadAt(archive, start, records);

            // A directory that is not just before the end can have entries after it.
            var appendAt = start + length == recordsEnd ? start : archive.Length;
            return new ZipDirectory(records, count, end.Slice(EndLength, commentLength).ToArray(), appendAt);
        }

        /// <summary>The Zip64 form of the end record at <paramref name="end"/>, or null when there is none.</summary>
        private static (long Count, long Length, long Start, long RecordsEnd)? ReadZip64End(Stream archive, long end)
        {
            if (end < Zip64LocatorLength)
                return null;

            Span<byte> locator = stackalloc byte[Zip64LocatorLength];
            ReadAt(archive, end - Zip64LocatorLength, locator);
            if (BinaryPrimitives.ReadUInt32LittleEndian(locator) != Zip64LocatorSignature)
                return null;

            var recordStart = BinaryPrimitives.ReadInt64LittleEndian(locator[8..]);
            Span<byte> record = stackalloc byte[Zip64EndLength];
            ReadAt(archive, recordStart, record);
            if (BinaryPrimitives.ReadUInt32LittleEndian(record) != Zip64EndOfCentralDirectorySignature)
                return null;

            return (BinaryPrimitives.ReadInt64LittleEndian(record[32..]),
                BinaryPrimitives.ReadInt64LittleEndian(record[40..]),
                BinaryPrimitives.ReadInt64LittleEndian(record[48..]), recordStart);
        }

        private static void ReadAt(Stream archive, long position, Span<byte> buffer)
        {
            archive.Position = position;
            archive.ReadExactly(buffer);
        }
    }

    /// <summary>The MS-DOS date and time of a zip header, which starts in 1980 and ends in 2107.</summary>
    private static uint ToDosTime(DateTime time)
    {
        if (time.Year is < 1980 or > 2107)
            time = new DateTime(1980, 1, 1, 0, 0, 0, DateTimeKind.Unspecified);

        return (uint)(((time.Year - 1980) << 25) | (time.Month << 21) | (time.Day << 16)
                      | (time.Hour << 11) | (time.Minute << 5) | (time.Second >> 1));
    }
}
