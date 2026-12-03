using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;

namespace XLibur.Excel.IO.Packaging;

/// <summary>
/// The external targets the SDK read through a stand-in, which a package puts back in the
/// relationship parts a save writes.
/// </summary>
/// <remarks>
/// <see cref="System.IO.Packaging"/> cannot hold a target that is not a URI, so the SDK reads one
/// through a stand-in, <c>rewritten://</c> and a GUID, in a <see cref="Uri"/> of its own whose
/// <see cref="Uri.ToString"/> is the target. The SDK puts the target back when the document
/// closes, but only in the relationship part it read it from, and before the package writes the
/// relationships the save changed. So the stand-in stayed in the file in a part whose
/// relationships the save changed, in a part the SDK created, such as the workbook part of a
/// changed document type, and in a hyperlink, which holds the stand-in of the load (#1114). A new
/// package has no part the SDK read, so a hyperlink copied or opened from a loaded workbook kept
/// its stand-in in every one (#1118).
/// </remarks>
internal static class StandInTargets
{
    /// <summary>
    /// Each external target of <paramref name="document"/> that is held by a stand-in, by the
    /// stand-in, or null when there is none.
    /// </summary>
    internal static Dictionary<string, string>? Of(OpenXmlPackage document)
    {
        Dictionary<string, string>? targetsByStandIn = null;
        foreach (var container in document.GetAllParts().Prepend<OpenXmlPartContainer>(document))
        {
            foreach (var relationship in container.ExternalRelationships.Concat<ReferenceRelationship>(container.HyperlinkRelationships))
            {
                var uri = relationship.Uri;
                if (uri.GetType() != typeof(Uri) && uri.ToString() is var target && !ReadOnlyPackageOpener.IsUri(target))
                    (targetsByStandIn ??= new(StringComparer.Ordinal))[uri.OriginalString] = target;
            }
        }

        return targetsByStandIn;
    }

    /// <summary>
    /// The relationship part in <paramref name="relationshipPart"/> with each stand-in in
    /// <paramref name="targetsByStandIn"/> replaced by its target, or null when it holds none.
    /// </summary>
    internal static XDocument? Restored(Stream relationshipPart, Dictionary<string, string> targetsByStandIn)
    {
        XDocument relationships;
        using (var reader = PartXmlReader.Create(relationshipPart))
            relationships = XDocument.Load(reader);

        var restored = false;
        foreach (var relationship in relationships.Root!.Elements())
        {
            if (relationship.Attribute("Target") is { } target &&
                targetsByStandIn.TryGetValue(target.Value, out var original))
            {
                target.Value = original;
                restored = true;
            }
        }

        return restored ? relationships : null;
    }

    /// <summary>Writes <paramref name="relationships"/> over the content of <paramref name="stream"/>.</summary>
    internal static void Write(XDocument relationships, Stream stream)
    {
        stream.SetLength(0);
        relationships.Save(stream, System.Xml.Linq.SaveOptions.DisableFormatting);
    }
}
