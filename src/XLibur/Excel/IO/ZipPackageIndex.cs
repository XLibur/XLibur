using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.IO;
using System.IO.Compression;
using XLibur.Excel.IO.Encryption;
using XLibur.Excel.IO.Packaging;

namespace XLibur.Excel.IO;

/// <summary>
/// A relationship of a part, with its target resolved to a part name, or null for an external target. The type
/// is without its Transitional or Strict prefix, such as <c>worksheet</c>.
/// </summary>
internal readonly record struct ZipRelationship(string Id, string Type, string? PartName);

/// <summary>
/// A package opened with <see cref="ZipArchive"/>, for a reader that needs a few relationships and one part
/// at a time. It runs the checks <see cref="XLWorkbook"/> runs on a package it loads, in the same order.
/// </summary>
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
    private readonly ZipArchive _archive;
    private readonly Dictionary<string, ZipArchiveEntry> _entries = new(StringComparer.OrdinalIgnoreCase);

    private ZipPackageIndex(Stream? owned, ZipArchive archive)
    {
        _owned = owned;
        _archive = archive;
        foreach (var entry in archive.Entries)
            _entries.TryAdd(entry.FullName, entry);
    }

    /// <summary>
    /// Opens a package: a stream that cannot seek is copied to memory, an encrypted workbook is decrypted,
    /// the inflated size is checked, and a binary workbook is refused. <paramref name="input"/> is disposed with
    /// the index when <paramref name="ownsInput"/> is set.
    /// </summary>
    /// <exception cref="PartStructureException">The package is too large, or is not a zip archive.</exception>
    /// <exception cref="NotSupportedException">The package is a binary workbook.</exception>
    internal static ZipPackageIndex Open(Stream input, bool ownsInput, string? password, long maxUncompressedSize)
    {
        var owned = ownsInput ? input : null;
        try
        {
            var source = input;
            if (!source.CanSeek)
            {
                // The zip's directory is at its end. XLWorkbook copies such a stream the same way.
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

            ZipArchive archive;
            try
            {
                archive = new ZipArchive(source, ZipArchiveMode.Read, leaveOpen: true);
            }
            catch (Exception e) when (e is InvalidDataException or IOException or ArgumentException)
            {
                throw PartStructureException.PackageCannotBeOpened(e);
            }

            var index = new ZipPackageIndex(owned, archive);
            if (index.IsBinaryWorkbook())
            {
                index.Dispose();
                throw BinaryWorkbook.NotSupported();
            }

            return index;
        }
        catch when (owned is not null && owned != input)
        {
            owned.Dispose();
            throw;
        }
    }

    /// <summary>
    /// The relationships of a part, or of the package when <paramref name="sourcePartName"/> is empty. A
    /// part with no relationships part has none.
    /// </summary>
    /// <exception cref="PartStructureException">The relationships part is not well-formed XML.</exception>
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
            char[] scratch = new char[256];
            XmlToken token;
            while ((token = scanner.Read()) != XmlToken.End)
            {
                if (token != XmlToken.StartTag || scanner.Depth != 1 || !scanner.LocalName.SequenceEqual("Relationship"u8))
                    continue;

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
                    continue;

                relationships.Add(new ZipRelationship(id, ShortType(type),
                    external ? null : ResolveTarget(directory, target)));
            }
        }

        return relationships;
    }

    internal bool HasPart(string partName) =>
        _entries.ContainsKey(partName) || _entries.ContainsKey(Uri.UnescapeDataString(partName));

    /// <summary>Opens a part as a scanner, or returns false when the package has no such part.</summary>
    internal bool TryOpenScanner(string partName, [NotNullWhen(true)] out PartScanner? part)
    {
        part = null;
        if (!_entries.TryGetValue(partName, out var entry)
            && !_entries.TryGetValue(Uri.UnescapeDataString(partName), out entry))
        {
            return false;
        }

        Stream stream;
        try
        {
            stream = entry.Open();
        }
        catch (Exception e) when (e is InvalidDataException or IOException or NotSupportedException)
        {
            throw PartStructureException.UnreadablePart(DisplayName(partName), 0, e);
        }

        try
        {
            part = new PartScanner(stream, Utf8XmlScanner.Create(stream, DisplayName(partName)));
            return true;
        }
        catch
        {
            stream.Dispose();
            throw;
        }
    }

    /// <summary>A part name as errors give it, with its leading slash.</summary>
    internal static string DisplayName(string partName) => "/" + partName;

    public void Dispose()
    {
        _archive.Dispose();
        _owned?.Dispose();
    }

    private bool IsBinaryWorkbook()
    {
        if (!TryOpenScanner("[Content_Types].xml", out var part))
            return false;

        using (part)
        {
            var scanner = part.Scanner;
            char[] scratch = new char[128];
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

/// <summary>A scanner over one part, and the inflate stream it reads, released together.</summary>
internal sealed class PartScanner(Stream stream, Utf8XmlScanner scanner) : IDisposable
{
    internal Utf8XmlScanner Scanner { get; } = scanner;

    public void Dispose()
    {
        Scanner.Dispose();
        stream.Dispose();
    }
}
