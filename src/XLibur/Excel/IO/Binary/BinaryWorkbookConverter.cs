using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Xml;

namespace XLibur.Excel.IO.Binary;

/// <summary>
/// Converts an Excel Binary Workbook (.xlsb) into the .xlsx package the loaders read.
/// </summary>
/// <remarks>
/// The two formats have the same parts. An .xlsb holds the ones of the spreadsheet itself as binary
/// records, which are written here as XML, and the others, such as drawings, charts and the theme, as
/// the XML an .xlsx has, which is copied. A binary part of a kind that is not converted is left out
/// with the relationships to it: a pivot table with its cache, a slicer, a query and a connection.
/// </remarks>
internal sealed class BinaryWorkbookConverter
{
    private const string ContentTypesName = "[Content_Types].xml";
    private const string ContentTypesNamespace = "http://schemas.openxmlformats.org/package/2006/content-types";
    private const string RelationshipsNamespace = "http://schemas.openxmlformats.org/package/2006/relationships";
    private const string RelationshipsContentType = "application/vnd.openxmlformats-package.relationships+xml";
    private const string VbaContentType = "application/vnd.ms-office.vbaProject";
    private const string MacroWorkbookContentType = "application/vnd.ms-excel.sheet.macroEnabled.main+xml";
    private const string BinaryContentTypePrefix = "application/vnd.ms-excel.";
    private const string SpreadsheetContentTypePrefix = "application/vnd.openxmlformats-officedocument.spreadsheetml.";

    /// <summary>The binary parts that are converted, by their content type.</summary>
    private static readonly Dictionary<string, (PartKind Kind, string ContentType)> ConvertedParts =
        new(StringComparer.OrdinalIgnoreCase)
        {
            [BinaryContentTypePrefix + "sheet.binary.macroEnabled.main"] = (PartKind.Workbook, SpreadsheetContentTypePrefix + "sheet.main+xml"),
            [BinaryContentTypePrefix + "worksheet"] = (PartKind.Worksheet, SpreadsheetContentTypePrefix + "worksheet+xml"),
            [BinaryContentTypePrefix + "chartsheet"] = (PartKind.ChartSheet, SpreadsheetContentTypePrefix + "chartsheet+xml"),
            [BinaryContentTypePrefix + "dialogsheet"] = (PartKind.DialogSheet, SpreadsheetContentTypePrefix + "dialogsheet+xml"),
            [BinaryContentTypePrefix + "macrosheet"] = (PartKind.MacroSheet, BinaryContentTypePrefix + "macrosheet+xml"),
            [BinaryContentTypePrefix + "intlmacrosheet"] = (PartKind.MacroSheet, BinaryContentTypePrefix + "intlmacrosheet+xml"),
            [BinaryContentTypePrefix + "styles"] = (PartKind.Styles, SpreadsheetContentTypePrefix + "styles+xml"),
            [BinaryContentTypePrefix + "sharedStrings"] = (PartKind.SharedStrings, SpreadsheetContentTypePrefix + "sharedStrings+xml"),
            [BinaryContentTypePrefix + "table"] = (PartKind.Table, SpreadsheetContentTypePrefix + "table+xml"),
            [BinaryContentTypePrefix + "comments"] = (PartKind.Comments, SpreadsheetContentTypePrefix + "comments+xml"),
            [BinaryContentTypePrefix + "externalLink"] = (PartKind.ExternalLink, SpreadsheetContentTypePrefix + "externalLink+xml"),
            [BinaryContentTypePrefix + "sheetMetadata"] = (PartKind.Metadata, SpreadsheetContentTypePrefix + "sheetMetadata+xml"),
        };

    private readonly Dictionary<string, Part> _parts = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, ZipArchiveEntry> _entries = new(StringComparer.OrdinalIgnoreCase);
    private readonly long _maxUncompressedSize;
    private BinaryFormulaContext _context = new();
    private BinaryStyles _styles = new([], [], []);
    private BinaryMetadata _metadata = new();
    private long _written;

    /// <summary>The new names given out, and the last number tried for each name that was taken.</summary>
    private readonly HashSet<string> _newNames = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, int> _nameNumbers = new(StringComparer.OrdinalIgnoreCase);

    private BinaryWorkbookConverter(ZipArchive source, long maxUncompressedSize)
    {
        _maxUncompressedSize = maxUncompressedSize;
        foreach (var entry in source.Entries)
        {
            if (!entry.FullName.EndsWith('/'))
                _entries.TryAdd("/" + entry.FullName.Replace('\\', '/').TrimStart('/'), entry);
        }
    }

    private enum PartKind
    {
        /// <summary>A part both formats have in the same form.</summary>
        Copied,
        Workbook,
        Worksheet,
        ChartSheet,
        DialogSheet,
        MacroSheet,
        Styles,
        SharedStrings,
        Table,
        Comments,
        ExternalLink,
        Metadata,
    }

    /// <summary>
    /// Converts the package in <paramref name="source"/>, a stream that can seek. Returns the .xlsx,
    /// positioned at its start.
    /// </summary>
    /// <param name="source">The .xlsb.</param>
    /// <param name="maxUncompressedSize">The most bytes the parts of the .xlsx may hold together.</param>
    /// <exception cref="PartStructureException">The package or a part of it is malformed.</exception>
    internal static MemoryStream ToXlsx(Stream source, long maxUncompressedSize)
    {
        source.Position = 0;
        var destination = new MemoryStream();
        try
        {
            using (var archive = new ZipArchive(source, ZipArchiveMode.Read, leaveOpen: true))
            using (var target = new ZipArchive(destination, ZipArchiveMode.Create, leaveOpen: true))
                new BinaryWorkbookConverter(archive, maxUncompressedSize).Convert(target);
        }
        catch (Exception e) when (e is InvalidDataException or XmlException)
        {
            throw PartStructureException.PackageCannotBeOpened(e);
        }

        destination.Position = 0;
        return destination;
    }

    private void Convert(ZipArchive target)
    {
        ReadContentTypes();
        ReadMetadata();
        foreach (var part in _parts.Values)
            ReadRelationships(part.Name, part.Relationships);

        var workbookPart = _parts.Values.FirstOrDefault(part => part.Kind == PartKind.Workbook)
                           ?? throw PartStructureException.MissingPart("/xl/workbook.bin");
        var workbook = ReadWorkbook(workbookPart);
        var formulas = new BinaryFormulaReader(_context);

        WriteContentTypes(target);
        var packageRelationships = new BinaryPartRelationships();
        ReadRelationships("/", packageRelationships);
        WriteRelationships(target, "/", packageRelationships);

        foreach (var part in _parts.Values)
        {
            WriteRelationships(target, part.NewName, part.Relationships);
            if (part.Kind == PartKind.Copied)
                Copy(target, part);
            else
                WriteXml(target, part, workbook, formulas);
        }
    }

    private void ReadContentTypes()
    {
        var defaults = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var overrides = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        if (_entries.TryGetValue("/" + ContentTypesName, out var contentTypes))
            ReadContentTypes(contentTypes, defaults, overrides);

        foreach (var name in _entries.Keys)
        {
            if (IsRelationshipsPart(name) || name == "/" + ContentTypesName)
                continue;

            if (!overrides.TryGetValue(name, out var type)
                && !defaults.TryGetValue(Path.GetExtension(name).TrimStart('.'), out type))
            {
                continue;
            }

            AddPart(name, type);
        }

        var hasMacros = _parts.Values.Any(part => part.ContentType.Equals(VbaContentType, StringComparison.OrdinalIgnoreCase));
        foreach (var part in _parts.Values.Where(part => hasMacros && part.Kind == PartKind.Workbook))
            part.ContentType = MacroWorkbookContentType;
    }

    private static void ReadContentTypes(ZipArchiveEntry contentTypes, Dictionary<string, string> defaults,
        Dictionary<string, string> overrides)
    {
        using var stream = contentTypes.Open();
        using var reader = PartXmlReader.Create(stream);
        while (reader.Read())
        {
            if (reader.NodeType != XmlNodeType.Element || reader.GetAttribute("ContentType") is not { } type)
                continue;

            if (reader.LocalName == "Default" && reader.GetAttribute("Extension") is { } extension)
                defaults[extension] = type;
            else if (reader.LocalName == "Override" && reader.GetAttribute("PartName") is { } name)
                overrides[name] = type;
        }
    }

    private void AddPart(string name, string contentType)
    {
        if (ConvertedParts.TryGetValue(contentType, out var converted))
        {
            _parts[name] = new Part(name, NewNameOf(name), converted.Kind, converted.ContentType);
            return;
        }

        // A type that ends in .12 is that of a whole file, such as the workbook embedded for a chart.
        var isBinary = contentType.StartsWith(BinaryContentTypePrefix, StringComparison.OrdinalIgnoreCase)
                       && !contentType.EndsWith("+xml", StringComparison.OrdinalIgnoreCase)
                       && !contentType.EndsWith(".12", StringComparison.Ordinal);
        if (!isBinary)
            _parts[name] = new Part(name, name, PartKind.Copied, contentType);
    }

    private string NewNameOf(string name)
    {
        var stem = name[..^Path.GetExtension(name).Length];
        var newName = stem + ".xml";
        while (_entries.ContainsKey(newName) || !_newNames.Add(newName))
        {
            var number = _nameNumbers.GetValueOrDefault(stem) + 1;
            _nameNumbers[stem] = number;
            newName = $"{stem}_{number}.xml";
        }

        return newName;
    }

    /// <summary>Reads the metadata first of all: a part left with nothing to keep is left out like any other.</summary>
    private void ReadMetadata()
    {
        if (_parts.Values.FirstOrDefault(part => part.Kind == PartKind.Metadata) is not { } part)
            return;

        using var reader = OpenRecords(part);
        _metadata = BinaryMetadata.Read(reader);
        if (_metadata.IsEmpty)
            _parts.Remove(part.Name);
    }

    private BinaryWorkbookPart ReadWorkbook(Part part)
    {
        BinaryWorkbookPart workbook;
        using (var reader = OpenRecords(part))
            workbook = BinaryWorkbookPart.Read(reader);

        _context = workbook.Context;
        var readLinks = new HashSet<Part>();
        foreach (var link in _context.Links.Where(link => link.Kind == BinaryLinkKind.External))
        {
            var relationship = part.Relationships.Get(workbook.ExternalLinkIds[link.Number - 1]);
            if (relationship?.PartName is { } name && _parts.TryGetValue(name, out var linkPart) && linkPart.Kind == PartKind.ExternalLink)
            {
                // Reading one part again for every link could take any amount of memory.
                if (!readLinks.Add(linkPart))
                    throw PartStructureException.MalformedBinaryPart(part.Name, "two external links lead to the same part");

                using var reader = OpenRecords(linkPart);
                BinaryExternalLinkConverter.ReadNames(reader, link);
            }
        }

        foreach (var table in _parts.Values.Where(other => other.Kind == PartKind.Table))
        {
            using var reader = OpenRecords(table);
            BinaryTableConverter.ReadDefinition(reader, _context.Tables);
        }

        if (_parts.Values.FirstOrDefault(other => other.Kind == PartKind.Styles) is { } styles)
        {
            using var reader = OpenRecords(styles);
            _styles = BinaryStylesConverter.ReadStyles(reader);
        }

        return workbook;
    }

    private void WriteXml(ZipArchive target, Part part, BinaryWorkbookPart workbook, BinaryFormulaReader formulas)
    {
        using var stream = Create(target, part.NewName);
        using var xml = new BinaryXmlWriter(stream, part.Name);
        if (part.Kind == PartKind.Workbook)
        {
            workbook.Write(xml, part.Relationships, formulas);
            return;
        }

        if (part.Kind == PartKind.Metadata)
        {
            _metadata.Write(xml);
            return;
        }

        using var reader = OpenRecords(part);
        switch (part.Kind)
        {
            case PartKind.Styles:
                BinaryStylesConverter.Convert(reader, xml);
                break;
            case PartKind.SharedStrings:
                BinaryTextPartConverter.ConvertSharedStrings(reader, xml, _styles.Fonts);
                break;
            case PartKind.Comments:
                BinaryTextPartConverter.ConvertComments(reader, xml, _styles.Fonts);
                break;
            case PartKind.Table:
                BinaryTableConverter.Convert(reader, xml, formulas);
                break;
            case PartKind.ExternalLink:
                BinaryExternalLinkConverter.Convert(reader, xml, part.Relationships);
                break;
            case PartKind.ChartSheet:
                ConvertSheet("chartsheet", BinaryXmlWriter.MainNamespace);
                break;
            case PartKind.DialogSheet:
                ConvertSheet("dialogsheet", BinaryXmlWriter.MainNamespace);
                break;
            case PartKind.MacroSheet:
                ConvertSheet("macrosheet", BinaryXmlWriter.XmNamespace);
                break;
            default:
                ConvertSheet("worksheet", BinaryXmlWriter.MainNamespace);
                break;
        }

        void ConvertSheet(string element, string ns) =>
            new BinarySheetConverter(reader, xml, part.Relationships, formulas, _metadata, _styles).Convert(element, ns);
    }

    private void ReadRelationships(string partName, BinaryPartRelationships relationships)
    {
        if (!_entries.TryGetValue(RelationshipsPartOf(partName), out var entry))
            return;

        using var stream = entry.Open();
        using var reader = PartXmlReader.Create(stream);
        while (reader.Read())
        {
            if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "Relationship")
                continue;

            var id = reader.GetAttribute("Id");
            var type = reader.GetAttribute("Type");
            var relationshipTarget = reader.GetAttribute("Target");
            if (id is null || type is null || relationshipTarget is null)
                continue;

            var isExternal = reader.GetAttribute("TargetMode") == "External";
            var name = isExternal ? null : ResolveTarget(partName, relationshipTarget);
            var isLeftOut = name is not null && _entries.ContainsKey(name) && !_parts.ContainsKey(name);
            if (!isLeftOut)
                relationships.Add(new BinaryPartRelationship(id, type, relationshipTarget, isExternal, name));
        }
    }

    /// <summary>The part a target names, or null for one that names a place in the part itself.</summary>
    private string? ResolveTarget(string partName, string relationshipTarget)
    {
        if (relationshipTarget.StartsWith('#'))
            return null;

        var segments = new List<string>();
        if (!relationshipTarget.StartsWith('/'))
            segments.AddRange(partName[..partName.LastIndexOf('/')].Split('/', StringSplitOptions.RemoveEmptyEntries));

        foreach (var segment in relationshipTarget.Split('/', StringSplitOptions.RemoveEmptyEntries))
        {
            if (segment == "..")
            {
                if (segments.Count > 0)
                    segments.RemoveAt(segments.Count - 1);
            }
            else if (segment != ".")
            {
                segments.Add(segment);
            }
        }

        // An entry of the zip has the name as it is in the target, or without the escapes.
        var name = "/" + string.Join('/', segments);
        return _entries.ContainsKey(name) ? name : Uri.UnescapeDataString(name);
    }

    private void WriteRelationships(ZipArchive target, string partName, BinaryPartRelationships relationships)
    {
        if (!relationships.All.Any())
            return;

        using var stream = Create(target, RelationshipsPartOf(partName));
        using var writer = CreateWriter(stream);
        writer.WriteStartDocument(standalone: true);
        writer.WriteStartElement("Relationships", RelationshipsNamespace);
        foreach (var relationship in relationships.All)
        {
            writer.WriteStartElement("Relationship", RelationshipsNamespace);
            writer.WriteAttributeString("Id", relationship.Id);
            writer.WriteAttributeString("Type", relationship.Type);
            writer.WriteAttributeString("Target",
                relationship.PartName is { } name && _parts.TryGetValue(name, out var part) && part.Name != part.NewName
                    ? part.NewName
                    : relationship.Target);
            if (relationship.IsExternal)
                writer.WriteAttributeString("TargetMode", "External");

            writer.WriteEndElement();
        }

        writer.WriteEndDocument();
    }

    private void WriteContentTypes(ZipArchive target)
    {
        using var stream = Create(target, "/" + ContentTypesName);
        using var writer = CreateWriter(stream);
        writer.WriteStartDocument(standalone: true);
        writer.WriteStartElement("Types", ContentTypesNamespace);
        writer.WriteStartElement("Default", ContentTypesNamespace);
        writer.WriteAttributeString("Extension", "rels");
        writer.WriteAttributeString("ContentType", RelationshipsContentType);
        writer.WriteEndElement();
        foreach (var part in _parts.Values)
        {
            writer.WriteStartElement("Override", ContentTypesNamespace);
            writer.WriteAttributeString("PartName", part.NewName);
            writer.WriteAttributeString("ContentType", part.ContentType);
            writer.WriteEndElement();
        }

        writer.WriteEndDocument();
    }

    private static XmlWriter CreateWriter(Stream stream) =>
        XmlWriter.Create(stream, new XmlWriterSettings { Encoding = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false) });

    private void Copy(ZipArchive target, Part part)
    {
        using var source = _entries[part.Name].Open();
        using var destination = Create(target, part.NewName);
        source.CopyTo(destination);
    }

    private BinaryRecordReader OpenRecords(Part part) => new(_entries[part.Name].Open(), part.Name);

    private LimitedStream Create(ZipArchive target, string partName) =>
        new(target.CreateEntry(partName.TrimStart('/'), CompressionLevel.Fastest).Open(), this, partName);

    private static bool IsRelationshipsPart(string name) =>
        name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) && name.Contains("/_rels/", StringComparison.OrdinalIgnoreCase);

    private static string RelationshipsPartOf(string partName)
    {
        var slash = partName.LastIndexOf('/');
        return $"{partName[..slash]}/_rels/{partName[(slash + 1)..]}.rels";
    }

    private sealed class Part(string name, string newName, PartKind kind, string contentType)
    {
        internal string Name { get; } = name;
        internal string NewName { get; } = newName;
        internal PartKind Kind { get; } = kind;
        internal string ContentType { get; set; } = contentType;
        internal BinaryPartRelationships Relationships { get; } = new();
    }

    /// <summary>Counts what the conversion writes, and refuses a package that grows past the limit.</summary>
    private sealed class LimitedStream(Stream stream, BinaryWorkbookConverter owner, string partName) : Stream
    {
        private long _length;

        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => throw new NotSupportedException();

        public override long Position
        {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }

        public override void Write(byte[] buffer, int offset, int count) => Write(buffer.AsSpan(offset, count));

        public override void Write(ReadOnlySpan<byte> buffer)
        {
            _length += buffer.Length;
            owner._written += buffer.Length;
            if (owner._written > owner._maxUncompressedSize)
                throw PartStructureException.PackageTooLarge(owner._maxUncompressedSize, partName, _length);

            stream.Write(buffer);
        }

        public override void Flush() => stream.Flush();
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();

        protected override void Dispose(bool disposing)
        {
            if (disposing)
                stream.Dispose();

            base.Dispose(disposing);
        }
    }
}
