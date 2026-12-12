using System;
using System.Text.RegularExpressions;

namespace XLibur.Excel.IO;

/// <summary>
/// The <c>name</c> of a <c>tableColumn</c> as Excel writes it: each line break is <c>_x000a_</c>, and
/// the text <c>_x000a_</c> itself is escaped as <c>_x005f_x000a_</c>.
/// </summary>
/// <remarks>
/// A line break of any kind encodes the same way, and decodes as LF, the line break a header cell's
/// text loads with. So the name and its header cell agree after a load on every OS (#1156).
/// </remarks>
internal static partial class TableColumnName
{
    private const string EncodedLineBreak = "_x000a_";

    internal static string Encode(string name) =>
        LineBreak().Replace(name.Replace(EncodedLineBreak, "_x005f_x000a_", StringComparison.Ordinal), EncodedLineBreak);

    internal static string Decode(string name) =>
        Escape().Replace(name, static m => m.Length == EncodedLineBreak.Length ? "\n" : EncodedLineBreak);

    [GeneratedRegex(@"\r\n|\r|\n")]
    private static partial Regex LineBreak();

    /// <summary>The escaped text first, so its own <c>_x000a_</c> is not read as a line break.</summary>
    [GeneratedRegex("_x005f_x000a_|_x000a_")]
    private static partial Regex Escape();
}
