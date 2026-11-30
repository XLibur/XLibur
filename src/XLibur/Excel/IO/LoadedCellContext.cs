using System.Collections.Generic;

namespace XLibur.Excel.IO;

/// <summary>
/// What the cells of every sheet of a workbook are read with, beside the sheet's own part and its
/// <see cref="InheritedStyles"/>. The load makes one for all its sheets and drops it when it ends.
/// </summary>
/// <remarks>
/// Nothing here reads the package: the shared strings are parsed, and <see cref="StyleCache"/>
/// resolves a style from the stylesheet the load holds in memory, also after the load has disposed
/// its document. So cells can be read from it for as long as it is kept.
/// </remarks>
/// <param name="SharedStrings">The file's shared strings by index, or null when it has no table.</param>
/// <param name="StyleCache">The style of each <c>cellXfs</c> index.</param>
/// <param name="Use1904DateSystem">Whether the file counts its date serials from 1904.</param>
/// <param name="DynamicArrayCmIndexes">
/// The <c>cm</c> indexes that mark a formula as a dynamic array, or null when the file has none.
/// </param>
internal sealed record LoadedCellContext(
    SharedStringEntry[]? SharedStrings,
    StyleValueCache StyleCache,
    bool Use1904DateSystem,
    HashSet<uint>? DynamicArrayCmIndexes);
