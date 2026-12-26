using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.IO.Packaging;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;

namespace XLibur.Excel.IO.Packaging;

/// <summary>
/// The zip package a save of a new workbook writes: every part is held in memory while the save
/// builds it, compressed in blocks on several threads, and written to the output once, when the
/// package closes.
/// </summary>
/// <remarks>
/// <see cref="ZipPackage"/> holds a new package the same way, uncompressed in memory until it
/// closes, and then compresses one part after another on the closing thread. Here a part is
/// compressed a block at a time, most of it while the save is still writing later content.
/// <para>
/// The package holds any part the OpenXML SDK or the save creates, reads back or writes again, so
/// nothing about a workbook decides whether it is used.
/// </para>
/// </remarks>
internal sealed class XLNewZipPackage : Package
{
    private readonly Stream _output;

    private readonly CompressionLevel _level;

    private readonly bool _forceZip64;

    private readonly BlockDeflater _deflater = new();

    private readonly OpcContentTypes _contentTypes = new();

    private readonly List<NewPart> _parts = [];

    private readonly List<PartContent> _deleted = [];

    /// <summary>The checksum of each part by its entry name, filled as the package closes.</summary>
    internal Dictionary<string, PartChecksum> WrittenChecksums { get; } = new(StringComparer.Ordinal);

    private bool _written;

    /// <summary>Each external target the document holds through a stand-in, by the stand-in.</summary>
    private Dictionary<string, string>? _targetsByStandIn;

    /// <summary>
    /// Creates a package that is written to <paramref name="output"/> when it closes, from the
    /// position the stream is at then. The stream is left open. With
    /// <paramref name="forceZip64"/>, the archive is written as one past 4 GB is.
    /// </summary>
    internal XLNewZipPackage(Stream output, CompressionLevel level, bool forceZip64 = false)
        : base(FileAccess.ReadWrite)
    {
        _output = output;
        _level = level;
        _forceZip64 = forceZip64;
    }

    protected override PackagePart CreatePartCore(Uri partUri, string contentType, CompressionOption compressionOption)
    {
        ArgumentNullException.ThrowIfNull(contentType);

        var normalizedName = OpcContentTypes.NormalizedName(partUri);
        _contentTypes.Add(partUri, normalizedName, contentType);

        var content = new PartContent(_deflater, XLZipPackage.ToCompressionLevel(compressionOption));
        var part = new NewPart(this, partUri, normalizedName, contentType, compressionOption, content);
        _parts.Add(part);
        return part;
    }

    protected override PackagePart? GetPartCore(Uri partUri)
    {
        // The base class holds every part this package created, and there are no others.
        return null;
    }

    protected override void DeletePartCore(Uri partUri)
    {
        var normalizedName = OpcContentTypes.NormalizedName(partUri);
        var index = _parts.FindIndex(part => part.NormalizedName == normalizedName);
        if (index >= 0)
        {
            // Not given back yet: a pool thread may still be compressing one of its blocks.
            _deleted.Add(_parts[index].Content);
            _parts.RemoveAt(index);
        }

        _contentTypes.Delete(normalizedName);
    }

    protected override PackagePart[] GetPartsCore() => [];

    protected override void FlushCore()
    {
        // The package is written once, when it closes.
    }

    protected override void Dispose(bool disposing)
    {
        try
        {
            if (disposing && !_written)
            {
                _written = true;
                Write();
            }
        }
        finally
        {
            base.Dispose(disposing);
        }
    }

    /// <summary>
    /// Has the package write, as it closes, each external target that <paramref name="document"/>
    /// holds through a stand-in (<see cref="StandInTargets"/>), and each in <paramref name="copied"/>.
    /// Called before the document closes.
    /// </summary>
    /// <param name="document">The document the save wrote.</param>
    /// <param name="copied">
    /// Targets by stand-in for parts copied from a package written with the stand-ins in it, whose
    /// relationships the document holds as plain URIs, or null.
    /// </param>
    internal void RestoreTargetsOf(OpenXmlPackage document, Dictionary<string, string>? copied = null)
    {
        _targetsByStandIn = StandInTargets.Of(document);
        if (copied is null)
            return;

        _targetsByStandIn ??= new(StringComparer.Ordinal);
        foreach (var (standIn, target) in copied)
            _targetsByStandIn[standIn] = target;
    }

    private void RestoreTargets(Dictionary<string, string> targetsByStandIn)
    {
        foreach (var part in _parts)
        {
            // From the entry name: the base class refuses the part's own members once the package closes.
            if (!PackUriHelper.IsRelationshipPartUri(new Uri("/" + part.EntryName, UriKind.Relative)))
                continue;

            XDocument? restored;
            using (var stream = part.Content.Open(FileAccess.Read))
                restored = StandInTargets.Restored(stream, targetsByStandIn);

            if (restored is null)
                continue;

            using var write = part.Content.Open(FileAccess.ReadWrite);
            StandInTargets.Write(restored, write);
        }
    }

    private void Write()
    {
        var contentTypes = new PartContent(_deflater, _level);
        try
        {
            if (_targetsByStandIn is not null)
                RestoreTargets(_targetsByStandIn);

            // The base class wrote the core properties as it began to close, before this.
            foreach (var part in _parts)
            {
                if (part.IsCoreProperties)
                {
                    using var stream = part.Content.Open(FileAccess.ReadWrite);
                    CorePropertiesLineBreaks.WriteAsCrlf(stream);
                }
            }

            using (var stream = contentTypes.Open(FileAccess.Write))
                _contentTypes.WriteTo(stream);

            foreach (var part in _parts)
                part.Content.RequestDeflate();

            contentTypes.RequestDeflate();
            _deflater.Complete();

            ReserveOutput(contentTypes);
            var zip = new ZipEntryWriter(_output, _forceZip64);
            foreach (var part in _parts)
                WriteEntry(zip, part.EntryName, part.Content);

            WriteEntry(zip, OpcContentTypes.FileName, contentTypes);
            zip.Finish();
        }
        finally
        {
            contentTypes.Release();
            foreach (var part in _parts)
                part.Content.Release();

            foreach (var content in _deleted)
                content.Release();
        }
    }

    /// <summary>
    /// Grows a caller's <see cref="MemoryStream"/> once to hold the archive. Written into as it is,
    /// it doubles its buffer from 256 bytes up to the archive size, and allocates about three times
    /// the archive.
    /// </summary>
    private void ReserveOutput(PartContent contentTypes)
    {
        if (_output is not MemoryStream memory)
            return;

        var length = memory.Position + ZipEntryWriter.MaxEndLength
                                     + MaxEntryLength(OpcContentTypes.FileName, contentTypes);
        foreach (var part in _parts)
            length += MaxEntryLength(part.EntryName, part.Content);

        if (length <= memory.Capacity || length > int.MaxValue)
            return;

        try
        {
            memory.Capacity = (int)length;
        }
        catch (NotSupportedException)
        {
            // A stream over a fixed buffer cannot grow. The writes fail if the archive does not fit.
        }
    }

    private static long MaxEntryLength(string name, PartContent content)
    {
        var length = ZipEntryWriter.MaxHeadersLength(name);
        for (var index = 0; index < content.BlockCount; index++)
            length += content.Block(index).Deflated!.Length;

        return length;
    }

    private void WriteEntry(ZipEntryWriter zip, string name, PartContent content)
    {
        var count = content.BlockCount;
        var crc = 0u;
        var compressedLength = 0L;
        var deflated = false;
        for (var index = 0; index < count; index++)
        {
            var block = content.Block(index).Deflated!;
            crc = ZipCrc32.Combine(crc, block.Crc, block.RawLength);
            compressedLength += block.Length;
            deflated |= block.Data is not null;
        }

        WrittenChecksums[name] = new PartChecksum(crc, content.Length);
        zip.BeginEntry(name, deflated, crc, compressedLength, content.Length);
        for (var index = 0; index < count; index++)
        {
            var block = content.Block(index);
            var data = block.Deflated!.Data ?? block.Raw;
            zip.Write(data.AsSpan(0, block.Deflated.Length));
        }
    }

    private sealed class NewPart(XLNewZipPackage package, Uri partUri, string normalizedName, string contentType,
        CompressionOption compressionOption, PartContent content)
        : PackagePart(package, partUri, contentType, compressionOption)
    {
        internal PartContent Content => content;

        internal string NormalizedName => normalizedName;

        /// <summary>Kept apart from <see cref="PackagePart.ContentType"/>, which a closed package refuses.</summary>
        internal bool IsCoreProperties { get; } = contentType == CorePropertiesLineBreaks.ContentType;

        /// <summary>The base class passes a validated part URI, whose original string is the part name.</summary>
        internal string EntryName { get; } = partUri.OriginalString[1..];

        protected override Stream GetStreamCore(FileMode mode, FileAccess access)
        {
            if (mode == FileMode.Create)
                content.SetLength(0);

            return content.Open(access);
        }
    }
}
