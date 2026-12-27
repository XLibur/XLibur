using System.Collections.Generic;

namespace XLibur.Excel.IO.Binary;

internal enum BinaryLinkKind
{
    /// <summary>The workbook itself.</summary>
    ThisWorkbook,

    /// <summary>The sheet the formula is on, whichever that is.</summary>
    SameSheet,

    AddIn,

    /// <summary>Another workbook, or a DDE or OLE source.</summary>
    External,
}

/// <summary>What a reference to another sheet or to another workbook's name goes through.</summary>
/// <param name="Kind">What the link leads to.</param>
/// <param name="Number">The number a formula names an external link by, from 1. 0 for another kind.</param>
internal sealed record BinaryLink(BinaryLinkKind Kind, int Number = 0)
{
    internal List<string> SheetNames { get; } = [];

    /// <summary>The names the link defines, in the order formulas count them.</summary>
    internal List<string> Names { get; } = [];
}

/// <summary>The sheets of a link that a reference covers. A negative sheet is none, or a deleted one.</summary>
internal readonly record struct BinarySheetSpan(int Link, int FirstSheet, int LastSheet);

/// <summary>A defined name. <c>Sheet</c> is the place of the sheet it belongs to, or null for the workbook.</summary>
internal readonly record struct BinaryDefinedName(string Name, int? Sheet);

internal sealed record BinaryTable(string Name, IReadOnlyList<string> Columns);

/// <summary>
/// What a formula refers to by number: the sheets, the defined names, the tables and the external
/// links of the workbook.
/// </summary>
internal sealed class BinaryFormulaContext
{
    internal List<string> SheetNames { get; } = [];

    internal List<BinaryLink> Links { get; } = [];

    internal List<BinarySheetSpan> SheetSpans { get; } = [];

    internal List<BinaryDefinedName> DefinedNames { get; } = [];

    internal Dictionary<uint, BinaryTable> Tables { get; } = [];
}
