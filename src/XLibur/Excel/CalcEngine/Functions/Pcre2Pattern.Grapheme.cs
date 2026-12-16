using System;
using System.Globalization;
using System.Text;

namespace XLibur.Excel.CalcEngine.Functions;

internal static partial class Pcre2Pattern
{
    private const int ZeroWidthJoiner = 0x200D;

    private const int CopyrightSign = 0xA9;

    private const int CombiningAcute = 0x301;

    /// <summary>
    /// <c>\X</c>, one extended grapheme cluster as PCRE2 10.46 finds it (pcre2_extuni.c). PCRE2
    /// steps through the text with a table of the Grapheme_Cluster_Break values that may follow
    /// each other, which differs from UAX #29 in places: nothing follows a regional indicator but
    /// another, a prepend character joins no Extended_Pictographic, and there is no rule for Indic
    /// conjuncts. Two regional indicators join only after an even number of them.
    /// </summary>
    private static readonly Lazy<string> GraphemeCluster = new(BuildGraphemeCluster);

    /// <summary>The Grapheme_Cluster_Break values PCRE2 tells apart.</summary>
    private enum GraphemeBreak : byte
    {
        Other,
        Cr,
        Lf,
        Control,
        Extend,
        SpacingMark,
        Zwj,
        Prepend,
        L,
        V,
        T,
        LV,
        LVT,
        RegionalIndicator,
        ExtendedPictographic,
    }

    private static string BuildGraphemeCluster()
    {
        var breaks = new GraphemeBreak[0x110000];
        for (var c = 0; c < breaks.Length; c++)
            breaks[c] = GraphemeBreakOf(c);

        string Of(params GraphemeBreak[] values) => CodePointSet.Where(c => System.Array.IndexOf(values, breaks[c]) >= 0).Pattern;

        var extend = Of(GraphemeBreak.Extend);
        var tail = Of(GraphemeBreak.Extend, GraphemeBreak.SpacingMark, GraphemeBreak.Zwj);
        var pictographic = Of(GraphemeBreak.ExtendedPictographic);
        var prepend = Of(GraphemeBreak.Prepend);
        var indicator = Of(GraphemeBreak.RegionalIndicator);
        var (l, v, t) = (Of(GraphemeBreak.L), Of(GraphemeBreak.V), Of(GraphemeBreak.T));
        var hangul = $"(?:{l}*(?:(?:{Of(GraphemeBreak.LV)}|{v}){v}*{t}*|{Of(GraphemeBreak.LVT)}{t}*)|{l}+|{t}+)";
        var secondIndicator = $"(?<=(?<!{indicator})(?:{indicator}{indicator})*{indicator}){indicator}";
        var zwj = CodePointSet.Of(ZeroWidthJoiner).Pattern;
        return $@"(?>\r\n?|{Of(GraphemeBreak.Lf, GraphemeBreak.Control)}" +
               $"|{pictographic}(?:{extend}*{zwj}{pictographic})*{extend}*(?:{Of(GraphemeBreak.SpacingMark, GraphemeBreak.Zwj)}{tail}*)?" +
               $"|{prepend}*(?:{hangul}{tail}*|{indicator}(?:{secondIndicator})?|{Of(GraphemeBreak.Other, GraphemeBreak.Extend, GraphemeBreak.SpacingMark, GraphemeBreak.Zwj)}{tail}*)" +
               $"|{prepend}+)";
    }

    /// <summary>
    /// The Grapheme_Cluster_Break value of a code point. Hangul and regional indicators are fixed
    /// ranges; the others are found from how .NET's UAX #29 text elements join the code point to
    /// characters of known values.
    /// </summary>
    private static GraphemeBreak GraphemeBreakOf(int c)
    {
        switch (c)
        {
            case '\r':
                return GraphemeBreak.Cr;
            case '\n':
                return GraphemeBreak.Lf;
            case ZeroWidthJoiner:
                return GraphemeBreak.Zwj;
            case >= 0xD800 and <= 0xDFFF:
                return GraphemeBreak.Control;
            case >= 0x1F1E6 and <= 0x1F1FF:
                return GraphemeBreak.RegionalIndicator;
            case >= 0x1100 and <= 0x115F or >= 0xA960 and <= 0xA97C:
                return GraphemeBreak.L;
            case >= 0x1160 and <= 0x11A7 or >= 0xD7B0 and <= 0xD7C6:
                return GraphemeBreak.V;
            case >= 0x11A8 and <= 0x11FF or >= 0xD7CB and <= 0xD7FB:
                return GraphemeBreak.T;
            case >= 0xAC00 and <= 0xD7A3:
                return (c - 0xAC00) % 28 == 0 ? GraphemeBreak.LV : GraphemeBreak.LVT;
        }

        if (OneCluster('a', c))
            return OneCluster(CopyrightSign, c, ZeroWidthJoiner, CopyrightSign) ? GraphemeBreak.Extend : GraphemeBreak.SpacingMark;

        if (OneCluster(c, 'a'))
            return GraphemeBreak.Prepend;

        if (!OneCluster(c, CombiningAcute))
            return GraphemeBreak.Control;

        return OneCluster(c, ZeroWidthJoiner, CopyrightSign) ? GraphemeBreak.ExtendedPictographic : GraphemeBreak.Other;
    }

    private static bool OneCluster(params ReadOnlySpan<int> codePoints)
    {
        Span<char> text = stackalloc char[2 * codePoints.Length];
        var length = 0;
        foreach (var codePoint in codePoints)
            length += new Rune(codePoint).EncodeToUtf16(text[length..]);

        return StringInfo.GetNextTextElementLength(text[..length]) == length;
    }
}
