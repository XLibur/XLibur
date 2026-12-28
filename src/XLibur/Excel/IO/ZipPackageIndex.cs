using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.IO;
using System.IO.Compression;
using XLibur.Excel.IO.Binary;
using XLibur.Excel.IO.Encryption;
using XLibur.Excel.IO.Packaging;

namespace XLibur.Excel.IO;

internal readonly record struct ZipRelationship(string Id, string Type, string? PartName);

/// <remarks>
/// Part names compare case-insensitively, as OPC part names do. Unlike System.IO.Packaging this reads
/// nothing it is not asked for, so a malformed part that the reader never needs cannot stop it.
/// </remarks>
internal sealed class ZipPackageIndex : IDisposable
{
    private const string TransitionalTypePrefix = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
    private const string StrictTypePrefix = "http://purl.oclc.org/ooxml/officeDocument/relationships/"; // NOSONAR: a namespace name, never fetched
    private const string BinaryWorkbookContentType = "application/vnd.ms-excel.sheet.binary.macroEnabled.main";

    private readonly Stream? _owned;
    private readonly SharedReadSource _source;
    private readonly ZipArchive _archive;

    /// <summary>Each part's position in <see cref="ZipArchive.Entries"/>, the same in every archive over the source.</summary>
    private readonly Dictionary<string, int> _entries = new(StringComparer.OrdinalIgnoreCase);

    private ZipPackageIndex(Stream? owned, SharedReadSource source, ZipArchive archive)
    {
        _owned = owned;
        _source = source;
        _archive = archive;
        var entries = archive.Entries;
        for (var i = 0; i < entries.Count; i++)
            _entries.TryAdd(entries[i].FullName, i);
    }

    internal static ZipPackageIndex Open(Stream input, bool ownsInput, string? password, long maxUncompressedSize)
    {
        var owned = ownsInput ? input : null;
        try
        {
            var source = input;
            if (!source.CanSeek)
            {
                var copy = new MemoryStream();
                source.CopyTo(copy);
                copy.Position = 0;
                owned?.Dispose();
                owned = source = copy;
            }

            if (EncryptedPackageContainer.IsCompoundFile(source))
            {
                var decrypted = WorkbookEncryption.Decrypt(source, password);
                owned?.Dispose();
                owned = source = decrypted;
            }

            InflationLimit.Check(source, maxUncompressedSize);

            var shared = new SharedReadSource(source);
            ZipArchive archive;
            try
            {
                archive = new ZipArchive(shared.OpenView(), ZipArchiveMode.Read, leaveOpen: true);
            }
            catch (Exception e) when (e is InvalidDataException or IOException or ArgumentException)
            {
                throw PartStructureException.PackageCannotBeOpened(e);
            }

            var index = new ZipPackageIndex(owned, shared, archive);
            if (!index.IsBinaryWorkbook())
                return index;

            MemoryStream converted;
            using (index)
                converted = BinaryWorkbookConverter.ToXlsx(source, maxUncompressedSize);

            return Open(converted, ownsInput: true, password: null, maxUncompressedSize);
        }
        catch when (owned is not null && owned != input)
        {
            owned.Dispose();
            throw;
        }
    }

    internal List<ZipRelationship> Relationships(string sourcePartName)
    {
        var slash = sourcePartName.LastIndexOf('/');
        var directory = sourcePartName[..(slash + 1)];
        var relationshipsPart = $"{directory}_rels/{sourcePartName[(slash + 1)..]}.rels";

        var relationships = new List<ZipRelationship>();
        if (!TryOpenScanner(relationshipsPart, out var part))
            return relationships;

        using (part)
        {
            var scanner = part.Scanner;
            var scratch = new char[256];
            XmlToken token;
            while ((token = scanner.Read()) != XmlToken.End)
            {
                if (token == XmlToken.StartTag && scanner.Depth == 1 && scanner.LocalName.SequenceEqual("Relationship"u8)
                    && ReadRelationship(scanner, directory, ref scratch) is { } relationship)
                {
                    relationships.Add(relationship);
                }
            }
        }

        return relationships;
    }

    /// <summary>A <c>&lt;Relationship&gt;</c>, or null when it lacks an <c>Id</c>, a <c>Type</c> or a <c>Target</c>.</summary>
    private static ZipRelationship? ReadRelationship(Utf8XmlScanner scanner, string directory, ref char[] scratch)
    {
        string? id = null, type = null, target = null;
        var external = false;
        var attributes = scanner.Attributes;
        while (attributes.MoveNext())
        {
            if (attributes.Namespace != XmlNs.None)
                continue;

            var name = attributes.LocalName;
            if (name.SequenceEqual("Id"u8))
                id = Decode(scanner, attributes.RawValue, ref scratch);
            else if (name.SequenceEqual("Type"u8))
                type = Decode(scanner, attributes.RawValue, ref scratch);
            else if (name.SequenceEqual("Target"u8))
                target = Decode(scanner, attributes.RawValue, ref scratch);
            else if (name.SequenceEqual("TargetMode"u8))
                external = Decode(scanner, attributes.RawValue, ref scratch) == "External";
        }

        if (id is null || type is null || target is null)
            return null;

        return new ZipRelationship(id, ShortType(type),
            external ? null : ResolveTarget(directory, target)); // NOSONAR: TargetMode="External" sets it
    }

    internal bool HasPart(string partName) => TryFindEntry(partName, out _);

    /// <summary>A part to read on this thread, which must be the thread that opened the package.</summary>
    internal bool TryOpenScanner(string partName, [NotNullWhen(true)] out PartScanner? part)
    {
        part = null;
        if (!TryFindEntry(partName, out var index))
            return false;

        part = OpenScanner(_archive.Entries[index], partName, null, readAhead: false);
        return true;
    }

    /// <summary>
    /// A part to read on this thread, inflated on a pool thread ahead of the reader when it is at least
    /// <see cref="ReadAheadStream.MinPartLength"/> long.
    /// </summary>
    internal bool TryOpenReadAheadScanner(string partName, [NotNullWhen(true)] out PartScanner? part)
    {
        part = null;
        if (!TryFindEntry(partName, out var index))
            return false;

        if (_archive.Entries[index].Length < ReadAheadStream.MinPartLength)
            return TryOpenScanner(partName, out part);

        part = OpenDetached(index, partName, readAhead: true);
        return true;
    }

    internal static string DisplayName(string partName) => "/" + partName;

    /// <summary>Closes the package. A part still being read on another thread fails on its next read.</summary>
    public void Dispose()
    {
        _source.Close();
        _archive.Dispose();
        _owned?.Dispose();
    }

    private bool TryFindEntry(string partName, out int index) =>
        _entries.TryGetValue(partName, out index) || _entries.TryGetValue(Uri.UnescapeDataString(partName), out index);

    /// <summary>A part from an archive of its own over the source, so its reads never move another part's.</summary>
    private PartScanner OpenDetached(int index, string partName, bool readAhead)
    {
        ZipArchive archive;
        try
        {
            archive = new ZipArchive(_source.OpenView(), ZipArchiveMode.Read, leaveOpen: false);
        }
        catch (Exception e) when (e is InvalidDataException or IOException)
        {
            throw PartStructureException.UnreadablePart(DisplayName(partName), 0, e);
        }

        try
        {
            return OpenScanner(archive.Entries[index], partName, archive, readAhead);
        }
        catch
        {
            archive.Dispose();
            throw;
        }
    }

    private static PartScanner OpenScanner(ZipArchiveEntry entry, string partName, ZipArchive? detachedArchive, bool readAhead)
    {
        Stream stream;
        try
        {
            stream = entry.Open();
        }
        catch (Exception e) when (e is InvalidDataException or IOException or NotSupportedException)
        {
            throw PartStructureException.UnreadablePart(DisplayName(partName), 0, e);
        }

        if (readAhead)
            stream = new ReadAheadStream(stream);

        try
        {
            return new PartScanner(stream, Utf8XmlScanner.Create(stream, DisplayName(partName)), detachedArchive);
        }
        catch
        {
            stream.Dispose();
            throw;
        }
    }

    private bool IsBinaryWorkbook()
    {
        if (!TryOpenScanner("[Content_Types].xml", out var part))
            return false;

        using (part)
        {
            var scanner = part.Scanner;
            var scratch = new char[128];
            while (scanner.Read() != XmlToken.End)
            {
                var attributes = scanner.Attributes;
                while (attributes.MoveNext())
                {
                    if (attributes.Namespace == XmlNs.None && attributes.LocalName.SequenceEqual("ContentType"u8)
                        && string.Equals(Decode(scanner, attributes.RawValue, ref scratch), BinaryWorkbookContentType,
                            StringComparison.OrdinalIgnoreCase))
                    {
                        return true;
                    }
                }
            }
        }

        return false;
    }

    private static string Decode(Utf8XmlScanner scanner, ReadOnlySpan<byte> raw, ref char[] scratch)
    {
        var length = scanner.DecodeAttribute(raw, ref scratch);
        return new string(scratch, 0, length);
    }

    private static string ShortType(string type)
    {
        if (type.StartsWith(TransitionalTypePrefix, StringComparison.Ordinal))
            return type[TransitionalTypePrefix.Length..];

        return type.StartsWith(StrictTypePrefix, StringComparison.Ordinal) ? type[StrictTypePrefix.Length..] : type;
    }

    /// <summary>The entry name a target names, from the folder of its source part, as OPC resolves a relative reference.</summary>
    private static string ResolveTarget(string sourceDirectory, string target)
    {
        var path = target.Replace('\\', '/');
        var fragment = path.IndexOf('#');
        if (fragment >= 0)
            path = path[..fragment];

        path = path.StartsWith('/') ? path[1..] : sourceDirectory + path;
        var segments = new List<string>();
        foreach (var segment in path.Split('/'))
        {
            if (segment is "" or ".")
                continue;

            if (segment == "..")
            {
                if (segments.Count > 0)
                    segments.RemoveAt(segments.Count - 1);
            }
            else
            {
                segments.Add(segment);
            }
        }

        return string.Join('/', segments);
    }
}

internal sealed class PartScanner(Stream stream, Utf8XmlScanner scanner, ZipArchive? detachedArchive) : IDisposable
{
    internal Utf8XmlScanner Scanner { get; } = scanner;

    internal Stream Stream { get; } = stream;

    public void Dispose()
    {
        Scanner.Dispose();
        Stream.Dispose();
        detachedArchive?.Dispose();
    }
}
