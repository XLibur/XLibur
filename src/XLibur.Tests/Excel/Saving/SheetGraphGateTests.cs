using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.Saving;

/// <summary>
/// Everything a workbook holds besides its document properties is in one holder, reached through
/// one getter (<c>XLWorkbook.Graph</c>), so that a load leaves the holder unread until the getter
/// is first called, and a save of a workbook whose getter was never called writes the package it
/// was loaded from. State kept beside the holder, or a second way to it, would be read or written
/// without that load, and changed without that save knowing.
/// </summary>
public class SheetGraphGateTests
{
    /// <summary>
    /// Every line of the library that names the holder's field or type, or takes the holder from the
    /// getter without reading a member of it there: the getter, the read it starts, a new workbook's
    /// empty holder and the disposal. A line added here is another place that has to know whether
    /// the holder is loaded.
    /// </summary>
    private static readonly string[] AllowedUses =
    [
        "Excel/XLWorkbook_Graph.cs: private SheetGraph? _graph;",
        "Excel/XLWorkbook_Graph.cs: private SheetGraph Graph => Volatile.Read(ref _graph) ?? LoadGraph();",
        "Excel/XLWorkbook_Graph.cs: internal bool IsGraphLoaded => Volatile.Read(ref _graph) is not null;",
        "Excel/XLWorkbook_Graph.cs: private void StartEmptyGraph() => _graph = new SheetGraph(this);",
        "Excel/XLWorkbook_Graph.cs: internal SheetGraph? UnderConstruction { get; set; }",
        "Excel/XLWorkbook_Graph.cs: private SheetGraph LoadGraph()",
        "Excel/XLWorkbook_Graph.cs: if (_graph is { } read)",
        "Excel/XLWorkbook_Graph.cs: var graph = new SheetGraph(this);",
        "Excel/XLWorkbook_Graph.cs: Volatile.Write(ref _graph, graph);",
        "Excel/XLWorkbook_Graph.cs: private SheetGraph? CloseGraph()",
        "Excel/XLWorkbook_Graph.cs: if (_graph is null)",
        "Excel/XLWorkbook_Graph.cs: return _graph;",
        "Excel/XLWorkbook_Graph.cs: private sealed class SheetGraph(XLWorkbook workbook)",
    ];

    /// <summary>
    /// The instance fields of <see cref="XLWorkbook"/> that are not the holder, each with the reason
    /// no package part but the document properties is read into it or written from it.
    /// </summary>
    private static readonly Dictionary<string, string> StateBesideTheHolder = new()
    {
        ["_graph"] = "the holder",
        ["Properties"] = "the document properties, which a load reads without the holder",
        ["_graphicEngine"] = "an engine from the load options",
        ["_fontEngine"] = "an engine from the load options",
        ["DpiX"] = "a load option",
        ["DpiY"] = "a load option",
        ["_calcEngine"] = "the engine; what it knows of the sheets it builds from them",
        ["Encryptor"] = "a test seam",
        ["_recalculatesAtLoad"] = "a load option",
        ["_eagerLoad"] = "a load option",
        ["_maxUncompressedSize"] = "a load option",
        ["_loadSource"] = "where the package came from",
        ["_originalFile"] = "where the package came from",
        ["_originalStream"] = "where the package came from",
        ["_isFromBinaryWorkbook"] = "where the package came from",
        ["_binaryWorkbookFile"] = "where the package came from",
        ["_templateSheetSource"] = "where the package came from",
        ["_encryptionPassword"] = "where the package came from",
        ["_encryptedFile"] = "where the package came from",
        ["_encryptedStream"] = "where the package came from",
        ["_spreadsheetDocumentType"] = "where the package came from",
        ["_deferredGraph"] = "the read a load left for the getter, with the package it reads",
        ["UntouchedSaves"] = "a count of saves",
        ["_unkeptSave"] = "what a save of the model has yet to commit; null until one runs",
    };

    private static readonly Regex HolderUse = new(@"_graph\b|\bSheetGraph\b|\bGraph\b(?!\.)", RegexOptions.None, TimeSpan.FromSeconds(1));

    [Test]
    public async Task The_holder_is_reached_only_through_its_getter()
    {
        var library = LibrarySourceDirectory();
        var uses = new List<string>();
        foreach (var file in Directory.EnumerateFiles(library, "*.cs", SearchOption.AllDirectories))
        {
            var relative = Path.GetRelativePath(library, file).Replace('\\', '/');
            if (relative.StartsWith("bin/", StringComparison.Ordinal) || relative.StartsWith("obj/", StringComparison.Ordinal))
                continue;

            uses.AddRange(File.ReadLines(file)
                .Select(line => line.Trim())
                .Where(line => !line.StartsWith("//", StringComparison.Ordinal))
                .Where(line => HolderUse.IsMatch(line))
                .Select(line => $"{relative}: {line}"));
        }

        await Assert.That(uses.Order(StringComparer.Ordinal))
            .IsEquivalentTo(AllowedUses.Order(StringComparer.Ordinal));
    }

    [Test]
    public async Task Every_field_of_the_workbook_is_the_holder_or_listed_beside_it()
    {
        var fields = typeof(XLWorkbook)
            .GetFields(BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.DeclaredOnly)
            .Select(field => field.Name.StartsWith('<') ? field.Name[1..field.Name.IndexOf('>')] : field.Name)
            .Order()
            .ToList();

        await Assert.That(fields.Except(StateBesideTheHolder.Keys)).IsEmpty();
        await Assert.That(StateBesideTheHolder.Keys.Except(fields)).IsEmpty();
    }

    private static string LibrarySourceDirectory()
    {
        for (var directory = new DirectoryInfo(AppContext.BaseDirectory); directory is not null; directory = directory.Parent)
        {
            var library = Path.Combine(directory.FullName, "XLibur", "XLibur.csproj");
            if (File.Exists(library))
                return Path.GetDirectoryName(library)!;
        }

        throw new DirectoryNotFoundException($"XLibur.csproj is not beside a directory above {AppContext.BaseDirectory}.");
    }
}
