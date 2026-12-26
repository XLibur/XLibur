using System;
using System.IO;
using System.IO.Packaging;

namespace XLibur.Excel.IO.Packaging;

/// <summary>
/// A package of the core properties alone, so that <see cref="PackageProperties"/> reads and writes
/// the part as it does in a whole package, without one to open.
/// </summary>
internal sealed class CorePropertiesPackage : Package
{
    private static readonly Uri RelationshipsUri = new("/_rels/.rels", UriKind.Relative);

    private static readonly Uri PropertiesUri = new("/core.xml", UriKind.Relative);

    private static readonly byte[] Relationships =
        """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="core" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="/core.xml"/></Relationships>"""u8.ToArray();

    private readonly MemoryPart _relationships;

    private readonly MemoryPart _properties;

    private CorePropertiesPackage(byte[] content)
        : base(FileAccess.ReadWrite)
    {
        _relationships = new MemoryPart(this, RelationshipsUri,
            "application/vnd.openxmlformats-package.relationships+xml", Relationships);
        _properties = new MemoryPart(this, PropertiesUri, CorePropertiesLineBreaks.ContentType, content);

        // The base class finds no part that this has not listed.
        GetParts();
    }

    /// <summary>The part <paramref name="content"/> holds, as it is written after <paramref name="change"/>.</summary>
    internal static ReadOnlyMemory<byte> Rewrite(byte[] content, Action<PackageProperties> change)
    {
        var package = new CorePropertiesPackage(content);
        using (package)
            change(package.PackageProperties);

        var written = package._properties.Content;
        CorePropertiesLineBreaks.WriteAsCrlf(written);
        return written.GetBuffer().AsMemory(0, (int)written.Length);
    }

    protected override PackagePart? GetPartCore(Uri partUri) => null;

    protected override PackagePart[] GetPartsCore() => [_relationships, _properties];

    protected override PackagePart CreatePartCore(Uri partUri, string contentType, CompressionOption compressionOption) =>
        throw new NotSupportedException();

    protected override void DeletePartCore(Uri partUri) => throw new NotSupportedException();

    protected override void FlushCore()
    {
        // The parts are in memory.
    }

    private sealed class MemoryPart(Package package, Uri uri, string contentType, byte[] content)
        : PackagePart(package, uri, contentType)
    {
        internal OpenMemoryStream Content { get; } = new(content);

        protected override Stream GetStreamCore(FileMode mode, FileAccess access)
        {
            Content.Position = 0;
            if (mode == FileMode.Create)
                Content.SetLength(0);

            return Content;
        }
    }

    /// <summary>A stream the package can close, and that is then read or written again.</summary>
    private sealed class OpenMemoryStream : MemoryStream
    {
        internal OpenMemoryStream(byte[] content)
            : base(content.Length + 512)
        {
            Write(content);
        }

        protected override void Dispose(bool disposing)
        {
            // Holds no resource but its buffer.
        }
    }
}
