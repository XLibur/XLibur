using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace XLibur.Excel.CalcEngine.Functions;

/// <summary>
/// The Unicode scripts that <c>\p</c> names (#1583), from a table of one Unicode version that
/// <c>tools/unicode-scripts/New-ScriptTable.ps1</c> generates, as .NET has no script data.
/// </summary>
internal static partial class UnicodeScripts
{
    private static readonly Dictionary<string, Script> ByName = CreateTable()
        .SelectMany(static script => script.Names, static (script, name) => (name, script))
        .ToDictionary(static p => p.name, static p => p.script, StringComparer.Ordinal);

    private static readonly ConcurrentDictionary<(Script Script, bool Extensions, bool Negated), CodePointSet> Sets = new();

    /// <summary>
    /// The characters of a script, or with <paramref name="extensions"/> the characters that have it
    /// as their script or in their script extensions; or null when there is no such script.
    /// </summary>
    /// <remarks>
    /// PCRE2 and Excel add the extensions to the script, so U+30FC is still <c>Common</c>. Unicode's
    /// Script_Extensions instead replaces the script of a character that lists extensions.
    /// </remarks>
    /// <param name="name">A name of the script in lower case without spaces, <c>-</c> or <c>_</c>.</param>
    /// <param name="extensions">Whether to include the characters whose script extensions name the script.</param>
    /// <param name="negated">Whether to return every other character instead.</param>
    public static CodePointSet? Find(string name, bool extensions, bool negated)
    {
        if (!ByName.TryGetValue(name, out var script))
            return null;

        return Sets.GetOrAdd((script, extensions, negated), static key =>
        {
            var ranges = Parse(key.Script.Ranges);
            var set = CodePointSet.FromRanges(key.Extensions ? ranges.Concat(Parse(key.Script.ExtensionRanges)) : ranges);
            return key.Negated ? set.Complement() : set;
        });
    }

    private static IEnumerable<(int First, int Last)> Parse(string ranges) =>
        ranges.Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(static range =>
        {
            var dash = range.IndexOf('-');
            var first = int.Parse(range.AsSpan(0, dash < 0 ? range.Length : dash), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture);
            var last = dash < 0 ? first : int.Parse(range.AsSpan(dash + 1), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture);
            return (first, last);
        });

    /// <param name="Names">The script's names, as <see cref="Find"/> takes them.</param>
    /// <param name="Ranges">The code points of the script, in hex, such as <c>370-373 37F</c>.</param>
    /// <param name="ExtensionRanges">The code points whose script extensions name the script, written likewise.</param>
    private sealed record Script(string[] Names, string Ranges, string ExtensionRanges);
}
