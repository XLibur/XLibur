using System;
using System.Diagnostics.CodeAnalysis;
using System.IO;
using System.IO.Packaging;
using System.Linq;
using System.Xml;

namespace XLibur.Excel.IO;

/// <summary>
/// Opens a package for reading without the copy the OpenXML SDK makes of it.
/// </summary>
/// <remarks>
/// Opened read-only from a stream or a file, the SDK wraps the source so it cannot be written,
/// then copies the entire package to a temporary file on disk and reopens it from there. The copy
/// exists for one purpose: an external relationship whose target is not a valid URI has to be
/// rewritten before <see cref="System.IO.Packaging"/> will read the part it belongs to, and the SDK
/// can only rewrite a package it can write. On a small workbook that copy was most of the cost of
/// opening the package, and it wrote the caller's whole file to disk to read it.
/// <para>
/// Almost no package needs the rewrite. So the package is opened here directly, and its
/// relationship parts are checked with the rule the SDK applies. When one would be rewritten, or
/// anything at all goes wrong, this gives up and the caller opens through the SDK as before, which
/// then produces the same document or the same exception it always did.
/// </para>
/// <para>
/// A package whose relationships or core properties the package reader cannot read is refused
/// here with a <see cref="PartStructureException"/> naming the part: the SDK lets the reader's own
/// exception escape for those (#1104, #1115, #1122). A relationships part the SDK rewrites is left
/// to the SDK.
/// </para>
/// </remarks>
internal static class ReadOnlyPackageOpener
{
    private const string TargetModeAttribute = "TargetMode";
    private const string TargetAttribute = "Target";
    private const string TypeAttribute = "Type";
    private const string CorePropertiesRelationship =
        "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";

    private const string StrictTypePrefix = "http://purl.oclc.org/ooxml/"; // NOSONAR: a namespace name, never fetched

    private static readonly Uri PackageRoot = new("/", UriKind.Relative);

    /// <summary>
    /// Opens <paramref name="stream"/> as a read-only package, or returns null when the SDK has to
    /// open it instead. The stream is left open either way.
    /// </summary>
    /// <exception cref="PartStructureException">
    /// The package reader cannot read a relationships part or the core properties part.
    /// </exception>
    internal static Package? TryOpen(Stream stream) => TryOpen(stream, out _);

    /// <summary>
    /// As <see cref="TryOpen(Stream)"/>, and says whether any relationship of the package has a type
    /// of the Strict conformance class. The SDK reports a package as Strict for such a relationship
    /// of a part it loads; every relationship part is read here, so this is true whenever that is.
    /// </summary>
    internal static Package? TryOpen(Stream stream, out bool hasStrictRelationship)
    {
        hasStrictRelationship = false;
        Package? package = null;
        try
        {
            package = Package.Open(stream, FileMode.Open, FileAccess.Read);
            if (BinaryWorkbook.IsBinaryWorkbook(package))
                return package;

            var needsUriRewriting = NeedsUriRewriting(package, out hasStrictRelationship);
            ReadCoreProperties(package);
            if (!needsUriRewriting)
                return package;
        }
        catch (PartStructureException)
        {
            package?.Close();
            throw;
        }
        catch (Exception e) when (e is FormatException or IOException or InvalidDataException or ArgumentException
                                      or XmlException or InvalidOperationException or NotSupportedException)
        {
            // Whatever the SDK makes of this package — including the exception it throws for a
            // damaged one — is the answer, so it gets to open the package itself.
        }

        package?.Close();
        return null;
    }

    /// <summary>
    /// Whether any relationship part holds an external target the SDK would rewrite: one that is
    /// not <see cref="IsUri"/>.
    /// </summary>
    /// <remarks>
    /// Mirrors <c>PackageUriHandlingExtensions.Update</c> in the SDK, including its lenient reading
    /// of <c>TargetMode</c>. Every relationship part is checked, where the SDK checks those of the
    /// parts it visits, so this can only fall back more often than needed, never less. Each part the
    /// SDK would not rewrite is read as the package reader reads it, so one it cannot read is
    /// refused here. The SDK rewrites none of the package's own relationships.
    /// <para>
    /// A part the package reader takes is not read again: its relationships are checked, which are
    /// all it holds but for markup compatibility choices the reader did not take. Only the markup of
    /// a part it refuses says whether the SDK would rewrite it.
    /// </para>
    /// </remarks>
    private static bool NeedsUriRewriting(Package package, out bool hasStrictRelationship)
    {
        hasStrictRelationship = false;
        var needsUriRewriting = false;
        foreach (var part in package.GetParts())
        {
            if (!PackUriHelper.IsRelationshipPartUri(part.Uri))
                continue;

            var source = PackUriHelper.GetSourcePartUriFromRelationshipPartUri(part.Uri);
            var hasUnparsableTarget = TryReadRelationships(package, source, out var relationships, out var refusal)
                ? HasUnparsableExternalTarget(relationships, ref hasStrictRelationship)
                : HasUnparsableExternalTarget(part, ref hasStrictRelationship);

            if (hasUnparsableTarget && source != PackageRoot)
                needsUriRewriting = true;
            else if (refusal is not null)
                throw PartStructureException.UnreadableRelationships(part.Uri.OriginalString, refusal);
        }

        return needsUriRewriting;
    }

    /// <summary>
    /// The relationships of <paramref name="source"/> as the package reader reads them. Returns false
    /// when it refuses them, with why, or when the package has no such part to read them of.
    /// </summary>
    private static bool TryReadRelationships(Package package, Uri source,
        [NotNullWhen(true)] out PackageRelationshipCollection? relationships, out Exception? refusal)
    {
        relationships = null;
        refusal = null;
        try
        {
            if (source == PackageRoot)
                relationships = package.GetRelationships();
            else if (package.PartExists(source))
                relationships = package.GetPart(source).GetRelationships();
        }
        catch (Exception e) when (e is XmlException or ArgumentException or FormatException)
        {
            refusal = e;
        }

        return relationships is not null;
    }

    private static bool HasUnparsableExternalTarget(PackageRelationshipCollection relationships, ref bool hasStrictRelationship)
    {
        foreach (var relationship in relationships)
        {
            if (relationship.RelationshipType.StartsWith(StrictTypePrefix, StringComparison.Ordinal))
                hasStrictRelationship = true;

            if (relationship.TargetMode == TargetMode.External && !IsUri(relationship.TargetUri.OriginalString))
                return true;
        }

        return false;
    }

    private static void ReadCoreProperties(Package package)
    {
        try
        {
            _ = package.PackageProperties;
        }
        catch (Exception e) when (e is XmlException or ArgumentException or FormatException)
        {
            throw PartStructureException.UnreadableCoreProperties(CorePropertiesPartName(package), e);
        }
    }

    private static string CorePropertiesPartName(Package package)
    {
        var core = package.GetRelationshipsByType(CorePropertiesRelationship).FirstOrDefault();
        if (core is null)
            return "(no core properties relationship)";

        return core.TargetMode == TargetMode.Internal
            ? PackUriHelper.ResolvePartUri(PackageRoot, core.TargetUri).OriginalString
            : core.TargetUri.OriginalString;
    }

    private static bool HasUnparsableExternalTarget(PackagePart relationshipPart, ref bool hasStrictRelationship)
    {
        using var stream = relationshipPart.GetStream(FileMode.Open, FileAccess.Read);
        using var reader = PartXmlReader.Create(stream);
        while (reader.Read())
        {
            if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "Relationship")
                continue;

            if (reader.GetAttribute(TypeAttribute)?.StartsWith(StrictTypePrefix, StringComparison.Ordinal) == true)
                hasStrictRelationship = true;

            if (!Enum.TryParse<TargetMode>(reader.GetAttribute(TargetModeAttribute), out var mode)
                || mode != TargetMode.External)
            {
                continue;
            }

            if (!IsUri(reader.GetAttribute(TargetAttribute) ?? string.Empty))
                return true;
        }

        return false;
    }

    /// <summary>Whether the SDK reads an external target as it is, rather than through a stand-in.</summary>
    internal static bool IsUri(string target) =>
        target.Length > 0 && Uri.TryCreate(target, UriKind.RelativeOrAbsolute, out _);
}
