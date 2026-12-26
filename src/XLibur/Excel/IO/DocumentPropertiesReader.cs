using System;
using System.IO;
using System.IO.Packaging;
using System.Linq;
using System.Xml;
using DocumentFormat.OpenXml;
using XLibur.Excel.IO.Packaging;
using XLibur.Utils;

namespace XLibur.Excel.IO;

/// <summary>
/// Reads from a package, without the SDK, what a load needs before anything asks for the workbook
/// itself: the kind of document it is and its document properties.
/// </summary>
/// <remarks>
/// It reads what the SDK reads, where the SDK reads it, and answers only for a package shaped as
/// Excel writes one. For any other it says so, and the load opens the package through the SDK,
/// which then gives the same properties or the same exception as it always did.
/// </remarks>
internal static class DocumentPropertiesReader
{
    private const string OfficeDocumentRelationship =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";

    private const string CorePropertiesRelationship =
        "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";

    private const string ExtendedPropertiesRelationship =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties";

    private const string ExtendedPropertiesContentType =
        "application/vnd.openxmlformats-officedocument.extended-properties+xml";

    private const string ExtendedPropertiesNamespace =
        "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";

    private static readonly Uri PackageRoot = new("/", UriKind.Relative);

    /// <summary>
    /// The document type the content type of the workbook part states, or null when the package
    /// does not have exactly one workbook part of a type the SDK opens.
    /// </summary>
    internal static SpreadsheetDocumentType? DocumentTypeOf(Package package)
    {
        var relationships = package.GetRelationshipsByType(OfficeDocumentRelationship).ToList();
        if (relationships.Count != 1 || PartOf(package, relationships[0]) is not { } workbookPart)
            return null;

        return workbookPart.ContentType switch
        {
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml" => SpreadsheetDocumentType.Workbook,
            "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml" => SpreadsheetDocumentType.Template,
            "application/vnd.ms-excel.sheet.macroEnabled.main+xml" => SpreadsheetDocumentType.MacroEnabledWorkbook,
            "application/vnd.ms-excel.template.macroEnabled.main+xml" => SpreadsheetDocumentType.MacroEnabledTemplate,
            "application/vnd.ms-excel.addin.macroEnabled.main+xml" => SpreadsheetDocumentType.AddIn,
            _ => null,
        };
    }

    /// <summary>The name of the zip entry the core properties are in, or null when the package has none.</summary>
    internal static string? CorePropertiesEntryOf(Package package) =>
        package.GetRelationshipsByType(CorePropertiesRelationship).FirstOrDefault() is { } relationship
            ? PartOf(package, relationship)?.Uri.OriginalString[1..]
            : null;

    /// <summary>The core properties, as <c>XLWorkbook.SetProperties</c> takes them from the SDK's view of the same part.</summary>
    internal static void ReadCoreProperties(PackageProperties core, XLWorkbookProperties properties)
    {
        properties.Author = XmlEncoder.DecodeOrNull(core.Creator);
        properties.Category = XmlEncoder.DecodeOrNull(core.Category);
        properties.Comments = XmlEncoder.DecodeOrNull(core.Description);
        if (core.Created != null)
            properties.Created = core.Created.Value;
        if (core.Modified != null)
            properties.Modified = core.Modified.Value;
        properties.Keywords = XmlEncoder.DecodeOrNull(core.Keywords);
        properties.LastModifiedBy = XmlEncoder.DecodeOrNull(core.LastModifiedBy);
        properties.Status = XmlEncoder.DecodeOrNull(core.ContentStatus);
        properties.Subject = XmlEncoder.DecodeOrNull(core.Subject);
        properties.Title = XmlEncoder.DecodeOrNull(core.Title);
    }

    /// <summary>
    /// Reads the company and the manager from the extended properties part, when the package has
    /// one. Returns false when the part is not one this can read as the SDK does.
    /// </summary>
    internal static bool TryReadCompanyAndManager(Package package, XLWorkbookProperties properties)
    {
        var relationships = package.GetRelationshipsByType(ExtendedPropertiesRelationship).ToList();
        if (relationships.Count == 0)
            return true;

        if (relationships.Count != 1
            || PartOf(package, relationships[0]) is not { } part
            || part.ContentType != ExtendedPropertiesContentType)
            return false;

        using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
        using var reader = PartXmlReader.Create(stream);
        if (reader.MoveToContent() != XmlNodeType.Element
            || reader.LocalName != "Properties"
            || reader.NamespaceURI != ExtendedPropertiesNamespace)
            return false;

        if (!TryReadChildren(reader, out var company, out var manager))
            return false;

        while (reader.Read())
        {
            // To the end of the part: a part that is not well formed is refused by the load that reads it, not later.
        }

        if (company is not null)
            properties.Company = XmlEncoder.DecodeString(company);
        if (manager is not null)
            properties.Manager = XmlEncoder.DecodeString(manager);
        return true;
    }

    /// <summary>
    /// Reads the children of the <c>Properties</c> element the reader is on, keeping the first
    /// company and the first manager. Returns false on content this does not read as the SDK does.
    /// </summary>
    private static bool TryReadChildren(XmlReader reader, out string? company, out string? manager)
    {
        company = null;
        manager = null;
        if (reader.IsEmptyElement)
            return true;

        reader.Read();
        while (reader.NodeType != XmlNodeType.EndElement)
        {
            if (reader.NodeType != XmlNodeType.Element)
                return false;

            var isExtendedProperty = reader.NamespaceURI == ExtendedPropertiesNamespace;
            if (isExtendedProperty && reader.LocalName == "Company" && company is null)
                company = reader.ReadElementContentAsString();
            else if (isExtendedProperty && reader.LocalName == "Manager" && manager is null)
                manager = reader.ReadElementContentAsString();
            else if (!TrySkip(reader))
                return false;
        }

        return true;
    }

    /// <summary>
    /// Skips the element the reader is on, as <see cref="XmlReader.Skip"/> does. Returns false when
    /// an element inside it nests deeper than a part may (<see cref="PartDepthGuard"/>).
    /// </summary>
    /// <remarks>
    /// Every save of the model loads this part through the SDK. Refused here, the part goes to the
    /// load that reads it through the SDK now, which says what is wrong with it, and not to a save.
    /// </remarks>
    private static bool TrySkip(XmlReader reader)
    {
        var depth = reader.Depth;
        if (!reader.IsEmptyElement)
        {
            while (reader.Read() && reader.Depth > depth)
            {
                if (PartDepthGuard.IsTooDeep(reader))
                    return false;
            }
        }

        reader.Read();
        return true;
    }

    private static PackagePart? PartOf(Package package, PackageRelationship relationship)
    {
        if (relationship.TargetMode != TargetMode.Internal)
            return null;

        var uri = PackUriHelper.ResolvePartUri(PackageRoot, relationship.TargetUri);
        return package.PartExists(uri) ? package.GetPart(uri) : null;
    }
}
