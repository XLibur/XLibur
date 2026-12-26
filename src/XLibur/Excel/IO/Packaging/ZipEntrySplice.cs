using System;
using System.Buffers.Binary;
using System.IO;
using System.IO.Compression;
using System.IO.Hashing;
using System.Text;

namespace XLibur.Excel.IO.Packaging;

/// <summary>
/// One entry of a zip archive held in memory, to be replaced with every other entry left as it is,
/// down to its compressed bytes.
/// </summary>
/// <remarks>
/// <see cref="ZipArchive"/> can do the same in <see cref="ZipArchiveMode.Update"/>, and reads and
/// writes the whole archive to do it. Only an archive whose layout leaves no doubt is taken here:
/// one disk, no zip64 and no encryption, the central directory just before the end record, and no
/// entry that shares bytes with the one replaced. <see cref="Find"/> gives null for any other.
/// </remarks>
internal sealed class ZipEntrySplice
{
    private const uint LocalSignature = 0x04034B50;
    private const uint CentralSignature = 0x02014B50;
    private const uint EndSignature = 0x06054B50;
    private const int LocalLength = 30;
    private const int CentralLength = 46;
    private const int EndLength = 22;
    private const ushort EncryptedFlag = 0x0001;
    private const ushort Utf8NameFlag = 0x0800;
    private const ushort Stored = 0;
    private const ushort Deflated = 8;

    /// <summary>The most content an entry may declare: <see cref="Read"/> allocates it before it reads any.</summary>
    private const uint MaxContentLength = 1024 * 1024;

    private readonly ReadOnlyMemory<byte> _zip;

    /// <summary>Where the central directory starts, which is where the entries end.</summary>
    private readonly int _directory;

    private readonly int _end;

    /// <summary>The central directory record of the entry.</summary>
    private readonly int _central;

    private readonly int _local;

    /// <summary>Where the next entry starts, past any data descriptor of this one.</summary>
    private readonly int _localEnd;

    private ZipEntrySplice(ReadOnlyMemory<byte> zip, int directory, int end, int central, int local, int localEnd)
    {
        _zip = zip;
        _directory = directory;
        _end = end;
        _central = central;
        _local = local;
        _localEnd = localEnd;
    }

    /// <summary>
    /// The entry named <paramref name="name"/>, compared as part names are, or null when there is
    /// not exactly one or the archive is not one this can take apart.
    /// </summary>
    internal static ZipEntrySplice? Find(ReadOnlyMemory<byte> zip, string name)
    {
        var bytes = zip.Span;
        if (!TryFindDirectory(bytes, out var directory, out var end))
            return null;

        var found = -1;
        for (var at = directory; at < end; at += CentralRecordLength(bytes, at))
        {
            if (!IsPlainRecord(bytes, at, directory, end))
                return null;

            if (!Encoding.UTF8.GetString(bytes.Slice(at + CentralLength, U16(bytes, at + 28)))
                    .Equals(name, StringComparison.OrdinalIgnoreCase))
                continue;

            if (found >= 0)
                return null;

            found = at;
        }

        if (found < 0 || !IsReadable(bytes, found))
            return null;

        var local = (int)U32(bytes, found + 42);
        return TryFindLocalEnd(bytes, directory, end, found, local, out var localEnd)
            ? new ZipEntrySplice(zip, directory, end, found, local, localEnd)
            : null;
    }

    /// <summary>The content of the entry as the archive has it.</summary>
    internal byte[] Read()
    {
        var bytes = _zip.Span;
        var data = _zip.Slice(DataStart(bytes, _local), (int)U32(bytes, _central + 20));
        if (U16(bytes, _central + 10) == Stored)
            return data.ToArray();

        // As the zip reader does: up to the declared length, or to where the data ends if that is sooner.
        var content = new byte[U32(bytes, _central + 24)];
        using var inflated = new DeflateStream(new MemoryStream(data.ToArray(), writable: false), CompressionMode.Decompress);
        var length = inflated.ReadAtLeast(content, content.Length, throwOnEndOfStream: false);
        return length == content.Length ? content : content[..length];
    }

    /// <summary>The archive with <paramref name="content"/>, stored uncompressed, as the content of the entry.</summary>
    internal byte[] Replace(ReadOnlySpan<byte> content)
    {
        var bytes = _zip.Span;
        var name = bytes.Slice(_central + CentralLength, U16(bytes, _central + 28));
        var newLocalLength = LocalLength + name.Length + content.Length;
        var shift = newLocalLength - (_localEnd - _local);
        var newCentralLength = CentralLength + name.Length;
        var centralShift = newCentralLength - CentralRecordLength(bytes, _central);

        var replaced = new byte[checked(bytes.Length + shift + centralShift)];
        var output = replaced.AsSpan();
        bytes[.._local].CopyTo(output);
        WriteLocal(output[_local..], name, content);
        bytes[_localEnd.._directory].CopyTo(output[(_local + newLocalLength)..]);

        var newDirectory = _directory + shift;
        var write = newDirectory;
        for (var read = _directory; read < _end; read += CentralRecordLength(bytes, read))
        {
            if (read == _central)
            {
                WriteCentral(output[write..], name, content);
                write += newCentralLength;
                continue;
            }

            var record = bytes.Slice(read, CentralRecordLength(bytes, read));
            record.CopyTo(output[write..]);
            var local = U32(bytes, read + 42);
            if (local > _local)
                BinaryPrimitives.WriteUInt32LittleEndian(output[(write + 42)..], (uint)(local + shift));

            write += record.Length;
        }

        bytes[_end..].CopyTo(output[write..]);
        BinaryPrimitives.WriteUInt32LittleEndian(output[(write + 12)..], (uint)(write - newDirectory));
        BinaryPrimitives.WriteUInt32LittleEndian(output[(write + 16)..], (uint)newDirectory);
        return replaced;
    }

    private void WriteLocal(Span<byte> header, ReadOnlySpan<byte> name, ReadOnlySpan<byte> content)
    {
        BinaryPrimitives.WriteUInt32LittleEndian(header, LocalSignature);
        WriteSharedFields(header[4..], name, content);
        name.CopyTo(header[LocalLength..]);
        content.CopyTo(header[(LocalLength + name.Length)..]);
    }

    private void WriteCentral(Span<byte> header, ReadOnlySpan<byte> name, ReadOnlySpan<byte> content)
    {
        // The version it was made by and the file attributes stay; the comment and the extra fields go.
        _zip.Span.Slice(_central, CentralLength).CopyTo(header);
        WriteSharedFields(header[6..], name, content);
        header.Slice(32, 2).Clear();
        BinaryPrimitives.WriteUInt32LittleEndian(header[42..], (uint)_local);
        name.CopyTo(header[CentralLength..]);
    }

    /// <summary>The fields from the version needed to the length of the extra field, the same in both headers.</summary>
    private void WriteSharedFields(Span<byte> fields, ReadOnlySpan<byte> name, ReadOnlySpan<byte> content)
    {
        var old = _zip.Span[(_central + 6)..];
        old[..2].CopyTo(fields);
        BinaryPrimitives.WriteUInt16LittleEndian(fields[2..], (ushort)(U16(old, 2) & Utf8NameFlag));
        BinaryPrimitives.WriteUInt16LittleEndian(fields[4..], Stored);
        old.Slice(6, 4).CopyTo(fields[6..]);
        BinaryPrimitives.WriteUInt32LittleEndian(fields[10..], Crc32.HashToUInt32(content));
        BinaryPrimitives.WriteUInt32LittleEndian(fields[14..], (uint)content.Length);
        BinaryPrimitives.WriteUInt32LittleEndian(fields[18..], (uint)content.Length);
        BinaryPrimitives.WriteUInt16LittleEndian(fields[22..], (ushort)name.Length);
        BinaryPrimitives.WriteUInt16LittleEndian(fields[24..], 0);
    }

    /// <remarks>
    /// The directory has to end where the end record starts. A zip64 record would be between them,
    /// and an archive with other data before it has offsets that do not add up to that.
    /// </remarks>
    private static bool TryFindDirectory(ReadOnlySpan<byte> bytes, out int directory, out int end)
    {
        directory = 0;
        for (end = bytes.Length - EndLength; end >= 0 && end >= bytes.Length - EndLength - ushort.MaxValue; end--)
        {
            if (U32(bytes, end) == EndSignature)
                break;
        }

        // The zip reader takes the last signature there is, even one inside a comment.
        if (end < 0 || U32(bytes, end) != EndSignature || U32(bytes, end + 4) != 0
            || end + EndLength + U16(bytes, end + 20) != bytes.Length)
            return false;

        var start = U32(bytes, end + 16);
        if (start + (long)U32(bytes, end + 12) != end)
            return false;

        directory = (int)start;
        var count = 0;
        for (var at = directory; at < end; at += CentralRecordLength(bytes, at))
        {
            if (at + CentralLength > end)
                return false;

            count++;
        }

        return count == U16(bytes, end + 10) && count == U16(bytes, end + 8);
    }

    private static bool IsPlainRecord(ReadOnlySpan<byte> bytes, int at, int directory, int end) =>
        U32(bytes, at) == CentralSignature
        && at + CentralRecordLength(bytes, at) <= end
        && (U16(bytes, at + 8) & EncryptedFlag) == 0
        && U16(bytes, at + 34) == 0
        && U32(bytes, at + 20) != uint.MaxValue
        && U32(bytes, at + 24) != uint.MaxValue
        && U32(bytes, at + 42) + (long)LocalLength <= directory;

    private static bool IsReadable(ReadOnlySpan<byte> bytes, int at)
    {
        var length = U32(bytes, at + 24);
        return length <= MaxContentLength && U16(bytes, at + 10) switch
        {
            Stored => U32(bytes, at + 20) == length,
            Deflated => true,
            _ => false,
        };
    }

    /// <summary>
    /// Where the entry after the one at <paramref name="local"/> starts, or false when another shares
    /// its bytes or any entry is not where the directory says, which the archive path refuses to save.
    /// </summary>
    private static bool TryFindLocalEnd(ReadOnlySpan<byte> bytes, int directory, int end, int found, int local, out int localEnd)
    {
        localEnd = directory;
        for (var at = directory; at < end; at += CentralRecordLength(bytes, at))
        {
            var other = (int)U32(bytes, at + 42);
            if (U32(bytes, other) != LocalSignature)
                return false;

            var limit = other < local || (other == local && at != found) ? local : directory;
            if (DataEnd(bytes, at, other) > limit)
                return false;

            if (other > local)
                localEnd = Math.Min(localEnd, other);
        }

        return DataEnd(bytes, found, local) <= localEnd;
    }

    private static int DataStart(ReadOnlySpan<byte> bytes, int local) =>
        local + LocalLength + U16(bytes, local + 26) + U16(bytes, local + 28);

    private static long DataEnd(ReadOnlySpan<byte> bytes, int central, int local) =>
        DataStart(bytes, local) + (long)U32(bytes, central + 20);

    private static int CentralRecordLength(ReadOnlySpan<byte> bytes, int at) =>
        CentralLength + U16(bytes, at + 28) + U16(bytes, at + 30) + U16(bytes, at + 32);

    private static ushort U16(ReadOnlySpan<byte> bytes, int at) => BinaryPrimitives.ReadUInt16LittleEndian(bytes[at..]);

    private static uint U32(ReadOnlySpan<byte> bytes, int at) => BinaryPrimitives.ReadUInt32LittleEndian(bytes[at..]);
}
