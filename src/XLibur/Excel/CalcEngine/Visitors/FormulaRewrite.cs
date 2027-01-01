using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using XLibur.Excel.Coordinates;
using XLibur.Parser;

namespace XLibur.Excel.CalcEngine.Visitors;

/// <summary>
/// What a change of the workbook does to formula text that names what changed. Every holder of such text
/// rewrites it through one of these, so that they all change the same way.
/// </summary>
internal abstract class FormulaRewrite
{
    /// <summary>
    /// Rewrites <paramref name="text"/>.
    /// </summary>
    /// <param name="text">The formula text, in A1 notation, without a leading <c>=</c>.</param>
    /// <param name="formulaSheetName">The sheet the parser reads the formula as being on.</param>
    /// <param name="origin">The cell the formula is in.</param>
    /// <param name="rewritten">The rewritten text, or <paramref name="text"/> when it is refused.</param>
    /// <returns><c>false</c> when the parser refused the text, which is then kept as it is.</returns>
    internal abstract bool TryRewrite(string text, string formulaSheetName, Point origin, out string rewritten);

    /// <summary>
    /// Replaces each range of <paramref name="text"/> with its text, from the last to the first, so
    /// that every range still indexes the text it came from.
    /// </summary>
    protected static string Splice(string text, IEnumerable<(SymbolRange Range, string Text)> replacements)
    {
        var ordered = replacements.OrderByDescending(r => r.Range.Start).ToList();
        if (ordered.Count == 0)
            return text;

        var sb = new StringBuilder(text);
        foreach (var (range, replacement) in ordered)
        {
            var length = Math.Min(range.End, text.Length) - range.Start;
            sb.Remove(range.Start, length).Insert(range.Start, replacement);
        }

        return sb.ToString();
    }
}
