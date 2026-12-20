using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;

namespace XLibur.Tests.Excel.Cells;

/// <summary>
/// A sheet's cells and rows are reached through one gate (<c>XLCellsCollection.EnsureCells</c>), so
/// that a sheet whose cells are not parsed yet can parse them on the first read. The ungated names
/// are for the code that fills the model while the sheet loads and for dropping the sheet.
/// </summary>
public class CellsGateTests
{
    /// <summary>
    /// Every line of the library that uses an ungated name. A read through one of them, of a sheet
    /// whose cells are not parsed yet, finds a sheet without cells and reports no error. A line
    /// added here must be one that cannot run on such a sheet, or that fills or drops it.
    /// </summary>
    private static readonly string[] AllowedUngatedUses =
    [
        "Excel/Cells/XLCellsCollection.cs: private readonly CellSlices _rawSlices;",
        "Excel/Cells/XLCellsCollection.cs: _rawSlices = new CellSlices(ws);",
        "Excel/Cells/XLCellsCollection.cs: return ref _rawSlices;",
        "Excel/Cells/XLCellsCollection.cs: internal ref readonly CellSlices RawSlices => ref _rawSlices;",
        "Excel/Cells/XLCellsCollection.cs: foreach (var slice in _rawSlices.All)",
        "Excel/Cells/XLCellsCollection.cs: _rawSlices.ValueSlice.DereferenceSlice();",
        "Excel/Cells/XLCellsCollection.cs: foreach (var slice in _rawSlices.All)",

        // DropPartlyReadCells: what a read of the cells that failed part way left behind.
        "Excel/Cells/XLCellsCollection.cs: _rawSlices.ValueSlice.DereferenceSlice();",
        "Excel/Cells/XLCellsCollection.cs: foreach (var slice in _rawSlices.All)",
        "Excel/Cells/XLCellsCollection.cs: _ws.Internals.RawRows.Clear();",

        "Excel/IO/WorksheetSheetDataReader.cs: ref readonly var slices = ref context.Worksheet.Internals.CellsCollection.RawSlices;",
        "Excel/IO/WorksheetSheetDataReader.cs: var hasRow = context.Worksheet.Internals.RawRows.TryGetValue(rowIndex, out var r);",
        "Excel/IO/WorksheetSheetDataReader.cs: var rows = context.Worksheet.Internals.RawRows;",
        "Excel/IO/WorksheetSheetDataReader.cs: ref readonly var slices = ref ws.Internals.CellsCollection.RawSlices;",
        "Excel/IO/WorksheetSheetDataReader.cs: var formulaSlice = ws.Internals.CellsCollection.RawSlices.FormulaSlice;",
        "Excel/IO/WorksheetSheetDataReader.Scanner.cs: ref readonly var slices = ref context.Worksheet.Internals.CellsCollection.RawSlices;",
        "Excel/XLWorksheetInternals.cs: _rawRows = rowsCollection;",
        "Excel/XLWorksheetInternals.cs: private readonly XLRowsCollection _rawRows;",
        "Excel/XLWorksheetInternals.cs: return _rawRows;",
        "Excel/XLWorksheetInternals.cs: internal XLRowsCollection RawRows => _rawRows;",
        "Excel/XLWorksheetInternals.cs: _rawRows.Clear();",
    ];

    [Test]
    public async Task UngatedCellsAndRows_AreUsedOnlyWhereListed()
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
                .Where(line => line.Contains("RawSlices", StringComparison.OrdinalIgnoreCase)
                               || line.Contains("RawRows", StringComparison.OrdinalIgnoreCase))
                .Select(line => $"{relative}: {line}"));
        }

        await Assert.That(uses.Order(StringComparer.Ordinal))
            .IsEquivalentTo(AllowedUngatedUses.Order(StringComparer.Ordinal));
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
