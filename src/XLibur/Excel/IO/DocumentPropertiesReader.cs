using System;
using System.IO;
using System.IO.Packaging;
using System.Linq;
using System.Xml;
using DocumentFormat.OpenXml;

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

    /// <summary>The core properties, as <c>XLWorkbook.SetProperties</c> takes them from the SDK's view of the same part.</summary>
    internal static void ReadCoreProperties(PackageProperties core, XLWorkbookProperties properties)
    {
        properties.Author = core.Creator;
        properties.Category = core.Category;
        properties.Comments = core.Description;
        if (core.Created != null)
            properties.Created = core.Created.Value;
        if (core.Modified != null)
            properties.Modified = core.Modified.Value;
        properties.Keywords = core.Keywords;
        properties.LastModifiedBy = core.LastModifiedBy;
        properties.Status = core.ContentStatus;
        properties.Subject = core.Subject;
        properties.Title = core.Title;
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

        string? company = null;
        string? manager = null;
        if (!reader.IsEmptyElement)
        {
            reader.Read();
            while (reader.NodeType != XmlNodeType.EndElement)
            {
                if (reader.NodeType != XmlNodeType.Element)
                    return false;

                if (reader.NamespaceURI != ExtendedPropertiesNamespace)
                    reader.Skip();
                else if (reader.LocalName == "Company" && company is null)
                    company = reader.ReadElementContentAsString();
                else if (reader.LocalName == "Manager" && manager is null)
                    manager = reader.ReadElementContentAsString();
                else
                    reader.Skip();
            }
        }

        // To the end of the part: a part that is not well formed is refused by the load that reads it, not later.
        while (reader.Read())
        {
        }

        if (company is not null)
            properties.Company = company;
        if (manager is not null)
            properties.Manager = manager;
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
