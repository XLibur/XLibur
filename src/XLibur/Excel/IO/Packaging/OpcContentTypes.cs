// Licensed to the .NET Foundation under one or more agreements.
// The .NET Foundation licenses this file to you under the MIT license.
//
// Ported from dotnet/runtime v10.0.0,
// src/libraries/System.IO.Packaging/src/System/IO/Packaging/ZipPackage.cs, and changed for XLibur
// as the remarks on XLZipPackage describe. See THIRD-PARTY-NOTICES.md.

using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Packaging;
using System.Xml;

namespace XLibur.Excel.IO.Packaging;

/// <summary>
/// The content types of a package, <c>[Content_Types].xml</c>: a default content type per
/// extension, and an override per part whose content type differs from its extension's default.
/// </summary>
internal sealed class OpcContentTypes
{
    internal const string FileName = "[Content_Types].xml";

    private const string TypesNamespaceUri = "http://schemas.openxmlformats.org/package/2006/content-types";
    private const string TypesTagName = "Types";
    private const string DefaultTagName = "Default";
    private const string ExtensionAttributeName = "Extension";
    private const string ContentTypeAttributeName = "ContentType";
    private const string OverrideTagName = "Override";
    private const string PartNameAttributeName = "PartName";

    /// <summary>Extensions as the file spelled them, compared ignoring case.</summary>
    private readonly Dictionary<string, string> _defaults = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Overrides by normalized part name: the part name as given, and its content type.</summary>
    private readonly Dictionary<string, (string PartName, string ContentType)> _overrides = new(StringComparer.Ordinal);

    /// <summary>What recording the content type of a new part changed.</summary>
    internal enum Change
    {
        None,
        AddedOverride,
        AddedDefault
    }

    /// <summary>
    /// Records the content type of a new part: as its extension's default when the extension has
    /// none yet, as nothing more when the default matches, or else as an override.
    /// </summary>
    internal Change Add(Uri partUri, string normalizedName, string contentType)
    {
        var extension = ExtensionOf(partUri.OriginalString);
        if (extension.Length == 0
            || (_defaults.TryGetValue(extension, out var defaultType) && !AreTypeAndSubTypeEqual(defaultType, contentType)))
        {
            _overrides[normalizedName] = (partUri.OriginalString, contentType);
            return Change.AddedOverride;
        }

        if (defaultType is not null)
            return Change.None;

        _defaults.Add(extension, contentType);
        return Change.AddedDefault;
    }

    internal string? Get(Uri partUri, string normalizedName)
    {
        if (_overrides.TryGetValue(normalizedName, out var entry))
            return entry.ContentType;

        return _defaults.GetValueOrDefault(ExtensionOf(partUri.OriginalString));
    }

    /// <summary>Removes the override of a part. Returns whether it had one.</summary>
    internal bool Delete(string normalizedName) => _overrides.Remove(normalizedName);

    internal void WriteTo(Stream stream)
    {
        using var writer = XmlWriter.Create(stream, new XmlWriterSettings { Encoding = System.Text.Encoding.UTF8 });
        writer.WriteStartDocument();
        writer.WriteStartElement(TypesTagName, TypesNamespaceUri);

        foreach (var (extension, contentType) in _defaults)
        {
            writer.WriteStartElement(DefaultTagName);
            writer.WriteAttributeString(ExtensionAttributeName, extension);
            writer.WriteAttributeString(ContentTypeAttributeName, contentType);
            writer.WriteEndElement();
        }

        foreach (var (partName, contentType) in _overrides.Values)
        {
            writer.WriteStartElement(OverrideTagName);
            writer.WriteAttributeString(PartNameAttributeName, partName);
            writer.WriteAttributeString(ContentTypeAttributeName, contentType);
            writer.WriteEndElement();
        }

        writer.WriteEndElement();
        writer.WriteEndDocument();
    }

    /// <summary>
    /// Reads the content types of a package a save edits. It reads only what the save needs: the
    /// package was loaded first, through <see cref="ZipPackage"/>, which checks the file against
    /// its schema.
    /// </summary>
    internal void Read(Stream stream)
    {
        using var reader = XmlReader.Create(stream, new XmlReaderSettings { IgnoreWhitespace = true });
        reader.MoveToContent();
        if (reader.NodeType != XmlNodeType.Element || reader.LocalName != TypesTagName
                                                   || reader.NamespaceURI != TypesNamespaceUri)
            throw new XmlException("The content types of the package do not start with a Types element.");

        while (reader.Read())
        {
            if (reader.NodeType == XmlNodeType.Element && reader.Depth == 1 && reader.NamespaceURI == TypesNamespaceUri)
                ReadEntry(reader);
        }
    }

    internal static string NormalizedName(Uri partUri) =>
        PackUriHelper.GetNormalizedPartUri(partUri).OriginalString;

    internal static bool TryNormalizedName(Uri partUri, out string normalizedName)
    {
        try
        {
            normalizedName = NormalizedName(partUri);
            return true;
        }
        catch (ArgumentException)
        {
            normalizedName = string.Empty;
            return false;
        }
    }

    /// <summary>The extension of a part name, without the dot, or empty.</summary>
    internal static string ExtensionOf(string partName)
    {
        var slash = partName.LastIndexOf('/');
        var dot = partName.LastIndexOf('.');
        return dot > slash ? partName[(dot + 1)..] : string.Empty;
    }

    /// <summary>Reads one <c>Default</c> or <c>Override</c> element; skips any other.</summary>
    private void ReadEntry(XmlReader reader)
    {
        var contentType = reader.GetAttribute(ContentTypeAttributeName);
        if (contentType is null)
            return;

        if (reader.LocalName == DefaultTagName)
        {
            var extension = reader.GetAttribute(ExtensionAttributeName);
            if (!string.IsNullOrEmpty(extension))
                _defaults[extension] = contentType;
        }
        else if (reader.LocalName == OverrideTagName)
        {
            var partName = reader.GetAttribute(PartNameAttributeName);
            if (!string.IsNullOrEmpty(partName)
                && TryNormalizedName(new Uri(partName, UriKind.Relative), out var normalizedName))
                _overrides[normalizedName] = (partName, contentType);
        }
    }

    /// <summary>Do two content types have the same type and subtype, ignoring case and parameters?</summary>
    private static bool AreTypeAndSubTypeEqual(string first, string second)
    {
        var firstMediaType = first.AsSpan();
        var secondMediaType = second.AsSpan();
        var firstEnd = firstMediaType.IndexOf(';');
        var secondEnd = secondMediaType.IndexOf(';');
        if (firstEnd >= 0) firstMediaType = firstMediaType[..firstEnd];
        if (secondEnd >= 0) secondMediaType = secondMediaType[..secondEnd];
        return firstMediaType.Trim().Equals(secondMediaType.Trim(), StringComparison.OrdinalIgnoreCase);
    }
}
