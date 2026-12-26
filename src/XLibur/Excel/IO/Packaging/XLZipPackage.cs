// Licensed to the .NET Foundation under one or more agreements.
// The .NET Foundation licenses this file to you under the MIT license.
//
// Ported from dotnet/runtime v10.0.0,
// src/libraries/System.IO.Packaging/src/System/IO/Packaging/ZipPackage.cs, and changed for XLibur
// as the remarks on XLZipPackage describe. See THIRD-PARTY-NOTICES.md.

using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.IO.Packaging;
using DocumentFormat.OpenXml.Packaging;

namespace XLibur.Excel.IO.Packaging;

/// <summary>
/// The zip package a save of a loaded workbook edits: <see cref="ZipPackage"/>, except that every
/// part the save opens is stored at the level the save asks for (#688).
/// </summary>
/// <remarks>
/// <see cref="ZipPackage"/> rewrites a part into its existing zip entry, and an entry's compression
/// is fixed when the entry is created, so a loaded part kept the level the file gave it whatever
/// <see cref="SaveOptions.CompressionLevel"/> said. This package deletes the entry the first time a
/// part is opened and writes the part again at the requested level.
/// <para>
/// A part the save never opens is never touched: <see cref="ZipArchiveMode.Update"/> moves its
/// compressed bytes as they are. That is how a sheet the save keeps whole (#702) keeps its bytes.
/// A part that is opened, even only to be read, is stored at the requested level. The package
/// relationships and the core properties are the exception: they are stored uncompressed, as
/// <see cref="ZipPackage"/> creates them in every package (<see cref="LevelFor"/>).
/// </para>
/// <para>
/// The parts the save opens are held and compressed as those of a new workbook are
/// (<see cref="PartContent"/>). When the package closes, the archive removes the entries they had
/// from the stream, and the parts are added after the entries that are left. Nothing is written to
/// the stream before every part is compressed.
/// </para>
/// <para>
/// Changes from <see cref="ZipPackage"/>: only an existing package opened for reading and writing is
/// supported, which is all a save needs. Interleaved parts, which only XPS writes, are not read; their
/// pieces stay in the archive as unknown entries, as do entries that do not name a valid part. Content
/// types are compared by their text, with the type and subtype compared as <see cref="ZipPackage"/>
/// does. Part names are validated with the public <see cref="PackUriHelper"/>, which applies the same
/// rules.
/// </para>
/// </remarks>
internal sealed class XLZipPackage : Package
{
    private const string ForwardSlash = "/";

    private const string CorePropertiesContentType = "application/vnd.openxmlformats-package.core-properties+xml";

    private static readonly Uri PackageRelationshipsPartUri = new("/_rels/.rels", UriKind.Relative);

    private readonly Stream _stream;

    /// <summary>The archive the entries are removed from. None is opened in it: it would write that entry again.</summary>
    private readonly ZipArchive _zipArchive;

    /// <summary>The same archive, opened to be read.</summary>
    private readonly ZipArchive _asLoaded;

    private readonly BlockDeflater _deflater = new();

    /// <summary>The entries to write, in the order the save first wrote them, then the ones it only read.</summary>
    private readonly List<WrittenEntry> _written = [];

    /// <summary>Content of deleted parts. Not given back yet: a pool thread may still be compressing one of its blocks.</summary>
    private readonly List<PartContent> _deleted = [];

    private bool _closed;

    private readonly CompressionLevel _level;

    private readonly ContentTypeHelper _contentTypeHelper;

    private readonly IgnoredItemHelper _ignoredItemHelper;

    /// <summary>Every part this package created an object for.</summary>
    private readonly List<XLZipPackagePart> _parts = [];

    /// <summary>Each external target the SDK read through a stand-in, by the stand-in.</summary>
    private Dictionary<string, string>? _targetsByStandIn;

    /// <summary>
    /// Opens the package in <paramref name="stream"/> for reading and writing. Each part the save
    /// opens is stored at <paramref name="level"/>. The stream is left open when the package closes.
    /// With <paramref name="keepPartsOnlyRead"/>, a part that is only read, and the content types
    /// when no part is added or removed, stay as the file had them, down to the compressed bytes:
    /// for a save that writes one part of a package and keeps the rest.
    /// </summary>
    internal XLZipPackage(Stream stream, CompressionLevel level, bool keepPartsOnlyRead = false)
        : base(FileAccess.ReadWrite)
    {
        if (stream.CanSeek && stream.Length == 0)
            throw new FileFormatException("A zero-size stream is not a valid zip archive.");

        _stream = stream;
        _level = level;
        KeepsPartsOnlyRead = keepPartsOnlyRead;
        stream.Position = 0;
        try
        {
            _asLoaded = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
            _zipArchive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true);
        }
        catch (InvalidDataException)
        {
            throw new FileFormatException("The package contains corrupted data.");
        }

        try
        {
            _ignoredItemHelper = new IgnoredItemHelper(_zipArchive);
            _contentTypeHelper = new ContentTypeHelper(_zipArchive, _ignoredItemHelper, this);

            // As Package.Open does for a ZipPackage: every part is read now, which GetPartCore relies on.
            GetParts();
        }
        catch
        {
            _asLoaded.Dispose();
            _zipArchive.Dispose();
            throw;
        }
    }

    internal bool KeepsPartsOnlyRead { get; }

    protected override PackagePart CreatePartCore(Uri partUri, string contentType, CompressionOption compressionOption)
    {
        ArgumentNullException.ThrowIfNull(contentType);

        var normalizedName = OpcContentTypes.NormalizedName(partUri);

        // An ignored entry that names the same part would show up as a second part next time.
        _ignoredItemHelper.Delete(normalizedName);

        // The base class passes a validated part URI, whose original string is the part name.
        var zipItemName = partUri.OriginalString[1..];
        var level = ToCompressionLevel(compressionOption);
        var written = AddNew(zipItemName, level);

        _contentTypeHelper.AddContentType(partUri, normalizedName, contentType);

        return Track(new XLZipPackagePart(this, written, partUri, contentType, level));
    }

    protected override PackagePart? GetPartCore(Uri partUri)
    {
        // As in ZipPackage: every part is read in GetPartsCore, so a part not found then does not exist.
        return null;
    }

    protected override void DeletePartCore(Uri partUri)
    {
        var normalizedName = OpcContentTypes.NormalizedName(partUri);

        // The base class still holds the part when it calls this.
        if (PartExists(partUri) && GetPart(partUri) is XLZipPackagePart part)
            part.Delete();

        _ignoredItemHelper.Delete(normalizedName);
        _contentTypeHelper.DeleteContentType(normalizedName);
    }

    protected override PackagePart[] GetPartsCore()
    {
        var parts = new List<PackagePart>(_zipArchive.Entries.Count);
        foreach (var entry in _zipArchive.Entries)
        {
            if (!IsZipItemValidOpcPart(entry.FullName))
                continue;

            var partUri = new Uri(ForwardSlash + entry.FullName, UriKind.Relative);
            if (!OpcContentTypes.TryNormalizedName(partUri, out var normalizedName))
            {
                // Not a valid part name, so no part can ever map to this entry.
                continue;
            }

            var contentType = _contentTypeHelper.GetContentType(partUri, normalizedName);
            if (contentType is null)
            {
                // A part with no content type. It is kept out of the way, as a part added later under
                // the same name or with the same extension would make it show up again.
                _ignoredItemHelper.AddItemForAtomicPart(partUri, normalizedName, entry.FullName);
                continue;
            }

            parts.Add(Track(new XLZipPackagePart(this, entry, partUri, contentType,
                LevelFor(partUri, contentType))));
        }

        return parts.ToArray();
    }

    protected override void FlushCore()
    {
        // The package is written once, when it closes.
    }

    protected override void Dispose(bool disposing)
    {
        try
        {
            if (disposing && !_closed)
            {
                _closed = true;
                Write();
            }
        }
        finally
        {
            base.Dispose(disposing);
        }
    }

    private void Write()
    {
        try
        {
            if (_targetsByStandIn is not null)
            {
                foreach (var part in _parts)
                    part.RestoreTargets(_targetsByStandIn);
            }

            // The base class wrote the core properties as it began to close, before this.
            foreach (var part in _parts)
                part.WriteCorePropertiesLineBreaksAsCrlf();

            foreach (var part in _parts)
                part.WriteIfOnlyRead();

            _contentTypeHelper.Save();

            foreach (var entry in _written)
                entry.Content.RequestDeflate();

            _deflater.Complete();

            // An archive that lost no entry is left undisposed: .NET 10 can drop the end record of one
            // it did not change.
            var lostEntries = _zipArchive.Entries.Count != _asLoaded.Entries.Count;
            _asLoaded.Dispose();
            if (lostEntries)
                _zipArchive.Dispose();

            if (_written.Count == 0)
                return;

            var zip = ZipEntryWriter.AppendTo(_stream);
            foreach (var entry in _written)
                entry.Content.WriteTo(zip, entry.Name, entry.LastWriteTime);

            zip.Finish();
            _stream.SetLength(_stream.Position);
        }
        finally
        {
            _deflater.Cancel();
            foreach (var entry in _written)
                entry.Content.Release();

            foreach (var content in _deleted)
                content.Release();
        }
    }

    /// <summary>
    /// Lets go of the package without writing anything to the stream, for a save that threw: the
    /// stream keeps what it held.
    /// </summary>
    /// <remarks>
    /// An archive in <see cref="ZipArchiveMode.Update"/> writes the stream only when it is disposed, so
    /// the archive is left undisposed. Closing the package would write it, and could throw an exception
    /// of its own over the one the save threw.
    /// </remarks>
    internal void Discard()
    {
        _closed = true;
        _deflater.Cancel();
        _asLoaded.Dispose();
    }

    /// <summary>
    /// Has the package write back, as it closes, each external target that
    /// <paramref name="document"/> holds through a stand-in (<see cref="StandInTargets"/>). Called
    /// before the document closes.
    /// </summary>
    internal void RestoreTargetsOf(OpenXmlPackage document) => _targetsByStandIn = StandInTargets.Of(document);

    /// <summary>The part or item in <paramref name="entry"/> as the file has it, in a stream that can seek.</summary>
    internal MemoryStream ReadAsLoaded(ZipArchiveEntry entry)
    {
        // Read whole: the two archives share one stream.
        var content = new MemoryStream();
        using (var stream = OpenAsLoaded(entry))
            stream.CopyTo(content);

        content.Position = 0;
        return content;
    }

    private Stream OpenAsLoaded(ZipArchiveEntry entry) =>
        (_asLoaded.GetEntry(entry.FullName)
         ?? throw new InvalidOperationException($"The archive has no entry '{entry.FullName}'.")).Open();

    /// <summary>
    /// Removes <paramref name="entry"/> from the archive and gives the entry that takes its place at
    /// <paramref name="level"/>, once it is passed to <see cref="AddWritten"/>: with the same content
    /// when <paramref name="keepContent"/>, or empty.
    /// </summary>
    internal WrittenEntry ReplaceEntry(ZipArchiveEntry entry, CompressionLevel level, bool keepContent)
    {
        var content = new PartContent(_deflater, level);
        if (keepContent)
        {
            using var stream = OpenAsLoaded(entry);
            content.Load(stream);
        }

        var written = new WrittenEntry(entry.FullName, content, entry.LastWriteTime.DateTime);
        entry.Delete();
        return written;
    }

    /// <summary>Has the package write <paramref name="entry"/>, after the ones added before.</summary>
    internal void AddWritten(WrittenEntry entry) => _written.Add(entry);

    /// <summary>Leaves out <paramref name="entry"/>, of a part since deleted.</summary>
    internal void DeleteWritten(WrittenEntry entry)
    {
        _written.Remove(entry);
        _deleted.Add(entry.Content);
    }

    private WrittenEntry AddNew(string name, CompressionLevel level)
    {
        var entry = new WrittenEntry(name, new PartContent(_deflater, level), LastWriteTime: null);
        AddWritten(entry);
        return entry;
    }

    /// <summary>An entry this package writes. A null <paramref name="LastWriteTime"/> is the time of the save.</summary>
    internal sealed record WrittenEntry(string Name, PartContent Content, DateTime? LastWriteTime);

    /// <summary>
    /// The level a loaded part is written at: the save's, except for the package relationships and
    /// the core properties.
    /// </summary>
    /// <remarks>
    /// <see cref="System.IO.Packaging"/> creates both of those uncompressed in every package, so a new
    /// workbook's save stores them whatever the level. Deflating parts of a few hundred bytes at
    /// <see cref="CompressionLevel.Optimal"/> cost more than it saved: on a workbook of 8,000 numbers
    /// whose properties were changed, the round trip took 8% longer.
    /// </remarks>
    private CompressionLevel LevelFor(Uri partUri, string contentType) =>
        PackUriHelper.ComparePartUri(partUri, PackageRelationshipsPartUri) == 0
        || string.Equals(contentType, CorePropertiesContentType, StringComparison.OrdinalIgnoreCase)
            ? CompressionLevel.NoCompression
            : _level;

    private XLZipPackagePart Track(XLZipPackagePart part)
    {
        _parts.Add(part);
        return part;
    }

    /// <summary>
    /// Is the zip item a part? Leaves out the content types item, and entries with a leading or a
    /// trailing slash, such as the folders some zip tools add.
    /// </summary>
    private static bool IsZipItemValidOpcPart(string zipItemName)
    {
        if (zipItemName.StartsWith(OpcContentTypes.FileName, StringComparison.OrdinalIgnoreCase))
            return false;

        return !zipItemName.StartsWith(ForwardSlash, StringComparison.Ordinal)
               && !zipItemName.EndsWith(ForwardSlash, StringComparison.Ordinal);
    }

    internal static CompressionLevel ToCompressionLevel(CompressionOption compressionOption) => compressionOption switch
    {
        CompressionOption.NotCompressed => CompressionLevel.NoCompression,
        CompressionOption.Normal => CompressionLevel.Optimal,
        CompressionOption.Maximum => CompressionLevel.SmallestSize,
        CompressionOption.Fast or CompressionOption.SuperFast => CompressionLevel.Fastest,
        _ => throw new ArgumentOutOfRangeException(nameof(compressionOption), compressionOption, null)
    };

    internal static CompressionOption ToCompressionOption(CompressionLevel level) => level switch
    {
        CompressionLevel.NoCompression => CompressionOption.NotCompressed,
        CompressionLevel.Fastest => CompressionOption.Fast,
        CompressionLevel.SmallestSize => CompressionOption.Maximum,
        _ => CompressionOption.Normal
    };

    /// <summary>
    /// Keeps the <c>[Content_Types].xml</c> entry of the archive as <see cref="OpcContentTypes"/> has it.
    /// </summary>
    private sealed class ContentTypeHelper
    {
        private readonly XLZipPackage _package;

        private readonly IgnoredItemHelper _ignoredItemHelper;

        private readonly OpcContentTypes _types = new();

        private readonly ZipArchiveEntry? _contentTypesEntry;

        private bool _dirty;

        internal ContentTypeHelper(ZipArchive zipArchive, IgnoredItemHelper ignoredItemHelper, XLZipPackage package)
        {
            _package = package;
            _ignoredItemHelper = ignoredItemHelper;

            _contentTypesEntry = FindContentTypesEntry(zipArchive);
            if (_contentTypesEntry is null)
                return;

            using (var stream = package.ReadAsLoaded(_contentTypesEntry))
                _types.Read(stream);

            // Like a part that is opened, they are stored at the level of the save.
            _dirty = !package.KeepsPartsOnlyRead;
        }

        internal void AddContentType(Uri partUri, string normalizedName, string contentType)
        {
            var change = _types.Add(partUri, normalizedName, contentType);
            if (change == OpcContentTypes.Change.None)
                return;

            _dirty = true;

            // Ignored items with this extension would show up as parts the next time.
            if (change == OpcContentTypes.Change.AddedDefault)
                _ignoredItemHelper.DeleteItemsWithExtension(OpcContentTypes.ExtensionOf(partUri.OriginalString));
        }

        internal string? GetContentType(Uri partUri, string normalizedName) => _types.Get(partUri, normalizedName);

        internal void DeleteContentType(string normalizedName)
        {
            if (_types.Delete(normalizedName))
                _dirty = true;
        }

        internal void Save()
        {
            if (!_dirty)
                return;

            _contentTypesEntry?.Delete();
            var content = _package.AddNew(OpcContentTypes.FileName, _package._level).Content;
            using var stream = content.Open(FileAccess.Write);
            _types.WriteTo(stream);
        }

        private static ZipArchiveEntry? FindContentTypesEntry(ZipArchive zipArchive)
        {
            foreach (var entry in zipArchive.Entries)
            {
                if (string.Equals(entry.FullName, OpcContentTypes.FileName, StringComparison.OrdinalIgnoreCase))
                    return entry;
            }

            return null;
        }
    }

    /// <summary>
    /// Keeps the zip items that name a valid part but have no content type. They are deleted when a
    /// part of the same name is created, or a default content type is added for their extension, so
    /// that they do not show up as parts the next time the package is opened.
    /// </summary>
    private sealed class IgnoredItemHelper(ZipArchive zipArchive)
    {
        /// <summary>Zip item names by normalized part name.</summary>
        private readonly Dictionary<string, List<string>> _items = new(StringComparer.Ordinal);

        /// <summary>Normalized part names by extension, compared ignoring case.</summary>
        private readonly Dictionary<string, List<string>> _extensions = new(StringComparer.OrdinalIgnoreCase);

        internal void AddItemForAtomicPart(Uri partUri, string normalizedName, string zipItemName)
        {
            AddTo(_items, normalizedName, zipItemName);
            AddTo(_extensions, OpcContentTypes.ExtensionOf(partUri.OriginalString), normalizedName);
        }

        private static void AddTo(Dictionary<string, List<string>> lists, string key, string value)
        {
            if (!lists.TryGetValue(key, out var list))
            {
                list = [];
                lists.Add(key, list);
            }

            list.Add(value);
        }

        internal void Delete(string normalizedName)
        {
            if (!_items.Remove(normalizedName, out var zipItemNames))
                return;

            foreach (var zipItemName in zipItemNames)
                zipArchive.GetEntry(zipItemName)?.Delete();
        }

        internal void DeleteItemsWithExtension(string extension)
        {
            if (!_extensions.Remove(extension, out var normalizedNames))
                return;

            foreach (var normalizedName in normalizedNames)
                Delete(normalizedName);
        }
    }
}
