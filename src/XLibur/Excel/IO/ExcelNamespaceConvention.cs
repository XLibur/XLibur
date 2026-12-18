using System;
using System.Collections.Generic;
using System.Linq;
using DocumentFormat.OpenXml;

namespace XLibur.Excel.IO;

/// <summary>
/// Which part roots Excel writes in the default namespace, and the declaration that makes the SDK
/// and XLibur's own writers do the same (#429).
/// </summary>
/// <remarks>
/// Excel writes <c>&lt;worksheet xmlns="…main"&gt;</c> with unprefixed children for the SpreadsheetML
/// parts, the slicer and timeline parts and the two extended property parts. Theme, drawing, chart and
/// core property roots stay prefixed, as Excel writes them. A root that already binds its own
/// namespace to a prefix, which is what a loaded file written with <c>x:</c> has, is left alone, so the
/// content of a loaded file keeps the form it was loaded in.
/// </remarks>
internal static class ExcelNamespaceConvention
{
    private static readonly HashSet<string> DefaultNamespaces =
    [
        OpenXmlConst.Main2006SsNs,
        OpenXmlConst.X14Main2009SsNs,
        OpenXmlConst.X15Main2010SsNs,
        OpenXmlConst.ExtendedPropertiesNs,
        OpenXmlConst.CustomPropertiesNs,
    ];

    /// <summary>
    /// Makes the root's own namespace its default namespace, as the first declaration. Does nothing
    /// for a root outside the convention or one that already binds its namespace. Idempotent.
    /// </summary>
    internal static void Apply(OpenXmlElement root)
    {
        var ns = root.NamespaceUri;
        if (!DefaultNamespaces.Contains(ns))
            return;

        var declarations = root.NamespaceDeclarations.ToArray();
        if (declarations.Any(d => d.Value == ns))
            return;

        foreach (var declaration in declarations)
            root.RemoveNamespaceDeclaration(declaration.Key);

        root.AddNamespaceDeclaration(string.Empty, ns);
        foreach (var declaration in declarations)
            root.AddNamespaceDeclaration(declaration.Key, declaration.Value);
    }

    /// <summary>
    /// The prefix the SDK writes <paramref name="root"/> with: its own prefixed declaration for its
    /// namespace, else the default when it declares that, else its <see cref="OpenXmlElement.Prefix"/>.
    /// </summary>
    internal static string WritePrefix(OpenXmlElement root)
    {
        var ns = root.NamespaceUri;
        var own = root.NamespaceDeclarations
            .FirstOrDefault(d => d.Value == ns && !string.IsNullOrEmpty(d.Key));
        if (!string.IsNullOrEmpty(own.Key))
            return own.Key;

        if (root.NamespaceDeclarations.Any(d => d.Value == ns && d.Key.Length == 0))
            return string.Empty;

        return root.Prefix ?? string.Empty;
    }
}
