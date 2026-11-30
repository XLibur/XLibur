using System;
using System.Linq;
using DocumentFormat.OpenXml.Packaging;

namespace XLibur.Excel.IO;

/// <summary>
/// Decides, for one load, which sheets leave their <c>&lt;sheetData&gt;</c> unread until something
/// reads a cell or a row of theirs, and holds what those sheets share: what their cells are read
/// with, the lock their reads take and the count of the bytes they keep.
/// </summary>
/// <remarks>
/// A workbook opened to change its properties, or to read one sheet of several, never reads most
/// of its cells, and parsing them is most of the time a load takes.
/// <para>
/// The sheets that wait keep this object, and nothing else does once the load ends. So the file's
/// shared strings and the stylesheet the styles are resolved from (<see cref="LoadedCellContext"/>)
/// stay in memory until the last waiting sheet is read or dropped, and no longer.
/// </para>
/// </remarks>
internal sealed class CellDeferral
{
    /// <summary>
    /// The most bytes the waiting sheets of one workbook keep between them. A sheet that would take
    /// the count past it is read at load.
    /// </summary>
    internal const long MaxRetainedBytes = 64L * 1024 * 1024;

    private readonly bool _eagerLoad;
    private readonly bool _recalculatesAtLoad;
    private readonly bool _hasRichData;
    private bool? _hasRichSharedStrings;
    private long _retainedBytes;

    internal CellDeferral(LoadedCellContext cells, bool eagerLoad, bool recalculatesAtLoad, bool hasRichData)
    {
        Cells = cells;
        _eagerLoad = eagerLoad;
        _recalculatesAtLoad = recalculatesAtLoad;
        _hasRichData = hasRichData;
    }

    /// <summary>
    /// Whether a load leaves any sheet's cells unread. Off, every load reads every sheet.
    /// </summary>
    internal static bool Enabled { get; set; } = true;

    internal LoadedCellContext Cells { get; }

    /// <summary>
    /// Held while a waiting sheet's cells are read. One for the workbook: a read writes the
    /// workbook's shared string table and resolves styles through one cache.
    /// </summary>
    internal object Gate { get; } = new();

    /// <summary>
    /// Returns what the sheet needs to read its cells later, or null when they are to be read now.
    /// Every reason to read them now is here.
    /// </summary>
    /// <param name="part">
    /// The sheet's part, buffered whole with <c>&lt;sheetData&gt;</c> located. A part too large to
    /// buffer, or one <see cref="SheetDataLocator"/> refuses, has none and is read at load.
    /// </param>
    /// <param name="worksheetPart">The part in the package, for the parts it relates to.</param>
    /// <param name="inherited">What the sheet's cells inherit, taken once its columns were loaded.</param>
    internal PendingSheetData? TryDefer(WorksheetPartBuffer part, WorksheetPart worksheetPart, InheritedStyles inherited)
    {
        var sheetData = part.SheetData;
        if (!Enabled || sheetData.IsEmptyElement)
            return null;

        // LoadOptions.EagerLoad: the caller asked the constructor for every cell.
        if (_eagerLoad)
            return null;

        // The recalculation reads every formula slice as soon as the load ends.
        if (_recalculatesAtLoad)
            return null;

        // The load gives a cell with a vm index its image or its error once the cells are read.
        if (_hasRichData)
            return null;

        // A rich text is built through an XLCell, in the font the cell has when it is built. Read
        // later, that is the font of a sheet the caller may have restyled.
        if (_hasRichSharedStrings ??= Cells.SharedStrings?.Any(text => text.IsRichText) ?? false)
            return null;

        // Each of these is loaded into cells, or reads them, before the load ends.
        if (worksheetPart.Parts.Any(related => related.OpenXmlPart
                is WorksheetCommentsPart or WorksheetThreadedCommentsPart or TableDefinitionPart or PivotTablePart))
            return null;

        if (!HoldsOnlyPlainCells(part.Xml[sheetData.StartTagEnd..sheetData.End]))
            return null;

        // Up to the end of <sheetData>: the root's start tag declares the namespaces the cells
        // are read in, and nothing after the cells is read again.
        var retained = sheetData.End;
        if (_retainedBytes + retained > MaxRetainedBytes)
            return null;

        _retainedBytes += retained;
        return new PendingSheetData(this, ByteSegments.CopyOf(part.Xml[..retained]), sheetData.Prefix, inherited);
    }

    /// <summary>A waiting sheet was read or dropped, and no longer keeps its bytes.</summary>
    internal void Release(int retained) => _retainedBytes -= retained;

    /// <summary>
    /// Is the content of <c>&lt;sheetData&gt;</c> free of what a read at load is kept for?
    /// </summary>
    /// <remarks>
    /// <list type="bullet">
    /// <item>A formula. The calc engine learns at the end of the load whether a formula was left
    /// clean, a rename or a delete of a sheet rewrites formula text, and a shared formula that the
    /// parser refuses fails the load.</item>
    /// <item>An inline string, which can be a rich text.</item>
    /// <item>A <c>cm</c>, <c>vm</c> or <c>ph</c> attribute. Each is kept beside a cell's notes and
    /// images, which the load adds after the cells.</item>
    /// </list>
    /// A <c>&lt;</c> starts markup wherever it is, so no formula or inline string is missed, with
    /// or without a prefix. An attribute name is followed by <c>=</c>, so none of those is missed
    /// either. Text that only looks like one of them makes the sheet read at load, which costs
    /// time and nothing else.
    /// </remarks>
    private static bool HoldsOnlyPlainCells(ReadOnlySpan<byte> content) =>
        content.IndexOf("<f"u8) < 0
        && content.IndexOf(":f"u8) < 0
        && content.IndexOf("<is"u8) < 0
        && content.IndexOf(":is"u8) < 0
        && !StatesAttribute(content, "cm"u8)
        && !StatesAttribute(content, "vm"u8)
        && !StatesAttribute(content, "ph"u8);

    private static bool StatesAttribute(ReadOnlySpan<byte> content, ReadOnlySpan<byte> name)
    {
        while (true)
        {
            var at = content.IndexOf(name);
            if (at < 0)
                return false;

            content = content[(at + name.Length)..];
            var rest = content.TrimStart(" \t\r\n"u8);
            if (!rest.IsEmpty && rest[0] == (byte)'=')
                return true;
        }
    }
}
