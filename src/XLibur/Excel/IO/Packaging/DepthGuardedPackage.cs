using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Packaging;

namespace XLibur.Excel.IO.Packaging;

/// <summary>
/// A package opened to be read, each of whose parts is checked with <see cref="PartDepthGuard"/>
/// before its first read. The SDK reads a part through its stream, and so does XLibur once the SDK
/// has the package, so this covers every reader of every part from then on.
/// </summary>
internal sealed class DepthGuardedPackage : Package
{
    private readonly Package _inner;

    internal DepthGuardedPackage(Package inner)
        : base(FileAccess.Read)
    {
        _inner = inner;

        // As Package.Open does. A package looks a part up among those it has listed, and never
        // asks GetPartCore for one.
        GetParts();
    }

    protected override PackagePart[] GetPartsCore()
    {
        var parts = new List<PackagePart>();
        foreach (var part in _inner.GetParts())
            parts.Add(new GuardedPart(this, part));

        return parts.ToArray();
    }

    protected override PackagePart? GetPartCore(Uri partUri) => null;

    protected override PackagePart CreatePartCore(Uri partUri, string contentType, CompressionOption compressionOption) =>
        throw new NotSupportedException();

    protected override void DeletePartCore(Uri partUri) => throw new NotSupportedException();

    protected override void FlushCore()
    {
        // Read-only: nothing to flush.
    }

    protected override void Dispose(bool disposing)
    {
        try
        {
            if (disposing)
                _inner.Close();
        }
        finally
        {
            base.Dispose(disposing);
        }
    }

    private sealed class GuardedPart(Package package, PackagePart inner)
        : PackagePart(package, inner.Uri, inner.ContentType, inner.CompressionOption)
    {
        private bool _passed;

        protected override Stream GetStreamCore(FileMode mode, FileAccess access)
        {
            var stream = inner.GetStream(mode, access);
            return _passed
                ? stream
                : new DepthCheckedStream(stream, Uri.OriginalString, () => inner.GetStream(mode, access), () => _passed = true);
        }
    }
}
