// Licensed to the .NET Foundation under one or more agreements.
// The .NET Foundation licenses this file to you under the MIT license.
//
// Ported from dotnet/runtime v10.0.0,
// src/libraries/System.IO.Packaging/src/System/IO/Packaging/ZipPackagePart.cs and ZipStreamManager.cs,
// and changed for XLibur as the remarks on XLZipPackage describe. See THIRD-PARTY-NOTICES.md.

using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.IO.Packaging;
using System.Xml.Linq;

namespace XLibur.Excel.IO.Packaging;

/// <summary>
/// A part of an <see cref="XLZipPackage"/>: an entry of the loaded archive until the part is first
/// opened, and from then on the content the package writes in its place.
/// </summary>
internal sealed class XLZipPackagePart : PackagePart
{
    private readonly XLZipPackage _package;

    /// <summary>The entry as the file has it, or null once <see cref="_written"/> takes its place.</summary>
    private ZipArchiveEntry? _entry;

    /// <summary>What the package writes for the part, or null while the part stays as the file has it.</summary>
    private XLZipPackage.WrittenEntry? _written;

    /// <summary>The level the part is written at.</summary>
    private readonly CompressionLevel _level;

    /// <summary>Did the save open the part to write it, or create it?</summary>
    private bool _isWritten;

    /// <summary>Has what the part holds passed <see cref="PartDepthGuard"/>, or been written by this save?</summary>
    private bool _depthPassed;

    /// <summary>Kept apart from <see cref="PackagePart.Uri"/>, which a closed package refuses.</summary>
    private readonly bool _isRelationshipPart;

    /// <summary>Kept apart from <see cref="PackagePart.ContentType"/>, which a closed package refuses.</summary>
    private readonly bool _isCoreProperties;

    /// <summary>A part the loaded archive has in <paramref name="entry"/>.</summary>
    internal XLZipPackagePart(XLZipPackage package, ZipArchiveEntry entry, Uri partUri, string contentType,
        CompressionLevel level)
        : this(package, partUri, contentType, level)
    {
        _entry = entry;
    }

    /// <summary>A part this save creates, written as <paramref name="written"/>.</summary>
    internal XLZipPackagePart(XLZipPackage package, XLZipPackage.WrittenEntry written, Uri partUri, string contentType,
        CompressionLevel level)
        : this(package, partUri, contentType, level)
    {
        _written = written;
        _isWritten = true;
    }

    private XLZipPackagePart(XLZipPackage package, Uri partUri, string contentType, CompressionLevel level)
        : base(package, partUri, contentType, XLZipPackage.ToCompressionOption(level))
    {
        _package = package;
        _level = level;
        _isRelationshipPart = PackUriHelper.IsRelationshipPartUri(partUri);
        _isCoreProperties = contentType == CorePropertiesLineBreaks.ContentType;
    }

    protected override Stream? GetStreamCore(FileMode mode, FileAccess access)
    {
        if (_entry is null && _written is null)
            return null;

        // Created afresh, the part holds only what this save writes.
        if (mode == FileMode.Create)
            _depthPassed = true;

        var write = mode == FileMode.Create || access != FileAccess.Read;
        if (_entry is not null)
        {
            if (!write && _package.KeepsPartsOnlyRead)
                return CheckDepthOnFirstRead(_package.ReadAsLoaded(_entry));

            _written = _package.ReplaceEntry(_entry, _level, keepContent: mode != FileMode.Create);
            _entry = null;
        }
        else if (mode == FileMode.Create)
        {
            _written!.Content.SetLength(0);
        }

        if (write && !_isWritten)
        {
            _isWritten = true;
            _package.AddWritten(_written!);
        }

        var stream = _written!.Content.Open(access);
        return access == FileAccess.Write ? stream : CheckDepthOnFirstRead(stream);
    }

    /// <summary>
    /// The SDK loads a part the load never read when a save first needs it, such as the calculation
    /// chain of a workbook that lost a sheet. Both streams this part gives out can seek.
    /// </summary>
    private Stream CheckDepthOnFirstRead(Stream stream) =>
        _depthPassed
            ? stream
            : new DepthCheckedStream(stream, Uri.OriginalString, openAgain: null, () => _depthPassed = true);

    /// <summary>
    /// Puts back each external target of a relationship part this save wrote that holds a stand-in
    /// in <paramref name="targetsByStandIn"/> (<see cref="StandInTargets"/>).
    /// </summary>
    internal void RestoreTargets(Dictionary<string, string> targetsByStandIn)
    {
        if (_written is null || !_isWritten || !_isRelationshipPart)
            return;

        XDocument? restored;
        using (var stream = _written.Content.Open(FileAccess.Read))
            restored = StandInTargets.Restored(stream, targetsByStandIn);

        if (restored is null)
            return;

        using var write = _written.Content.Open(FileAccess.ReadWrite);
        StandInTargets.Write(restored, write);
    }

    /// <summary>
    /// Makes the line breaks of the core properties the same on every OS
    /// (<see cref="CorePropertiesLineBreaks"/>), if this save wrote them.
    /// </summary>
    internal void WriteCorePropertiesLineBreaksAsCrlf()
    {
        if (_written is null || !_isWritten || !_isCoreProperties)
            return;

        using var stream = _written.Content.Open(FileAccess.ReadWrite);
        CorePropertiesLineBreaks.WriteAsCrlf(stream);
    }

    /// <summary>
    /// Has the package write the part if the save only read it, so that it is stored at the level of
    /// the save.
    /// </summary>
    internal void WriteIfOnlyRead()
    {
        if (_written is not null && !_isWritten)
            _package.AddWritten(_written);
    }

    /// <summary>The checksum of the part as the file has it, or null once the save has opened the part.</summary>
    internal PartChecksum? ChecksumInFile => _entry is null ? null : new PartChecksum(_entry.Crc32, _entry.Length);

    internal void Delete()
    {
        _entry?.Delete();
        _entry = null;
        if (_written is not null)
            _package.DeleteWritten(_written);

        _written = null;
    }
}
