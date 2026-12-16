using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;

namespace XLibur.Excel.CalcEngine.Functions;

/// <summary>
/// A set of Unicode code points, kept as an inversion list: ascending bounds where each even
/// index starts a run of members and the next odd index ends it, exclusive. PCRE2 matches a
/// character class against code points, and <see cref="Pattern"/> writes the set as a .NET
/// pattern that matches a code point above U+FFFF as its surrogate pair (#1344).
/// </summary>
internal sealed class CodePointSet
{
    private const int End = 0x110000;

    private const int SurrogateStart = 0xD800;

    private const int SurrogateEnd = 0xE000;

    public static readonly CodePointSet Empty = new([]);

    public static readonly CodePointSet All = new([0, End]);

    /// <summary>The code points that equal each other under PCRE2's caseless matching, each group of two or more.</summary>
    private static readonly Lazy<int[][]> CaseGroups = new(BuildCaseGroups);

    private readonly int[] _bounds;

    private string? _pattern;

    private CodePointSet(int[] bounds) => _bounds = bounds;

    public bool IsEmpty => _bounds.Length == 0;

    public static CodePointSet Of(int codePoint) => new([codePoint, codePoint + 1]);

    /// <summary>The set of the code points in the ranges, each given by its first and last code point.</summary>
    public static CodePointSet FromRanges(IEnumerable<(int First, int Last)> ranges)
    {
        var bounds = new List<int>();
        foreach (var (first, last) in ranges.OrderBy(static r => r.First))
        {
            if (bounds.Count > 0 && first <= bounds[^1])
                bounds[^1] = Math.Max(bounds[^1], last + 1);
            else
                bounds.AddRange([first, last + 1]);
        }

        return new CodePointSet([.. bounds]);
    }

    public static CodePointSet Where(Func<int, bool> contains)
    {
        var bounds = new List<int>();
        var inside = false;
        for (var c = 0; c < End; c++)
        {
            if (contains(c) == inside)
                continue;

            bounds.Add(c);
            inside = !inside;
        }

        if (inside)
            bounds.Add(End);

        return new CodePointSet([.. bounds]);
    }

    public bool Contains(int codePoint)
    {
        var at = System.Array.BinarySearch(_bounds, codePoint);
        return at >= 0 ? at % 2 == 0 : ~at % 2 == 1;
    }

    public CodePointSet Union(CodePointSet other) => Combine(other, static (a, b) => a || b);

    public CodePointSet Intersect(CodePointSet other) => Combine(other, static (a, b) => a && b);

    public CodePointSet Except(CodePointSet other) => Combine(other, static (a, b) => a && !b);

    public CodePointSet SymmetricExcept(CodePointSet other) => Combine(other, static (a, b) => a != b);

    public CodePointSet Complement() => All.Except(this);

    /// <summary>The set with every code point that equals a member under caseless matching.</summary>
    public CodePointSet CaseClosed()
    {
        var added = CaseGroups.Value.Where(g => g.Any(Contains)).SelectMany(static g => g).Select(static c => (c, c));
        return Union(FromRanges(added));
    }

    /// <summary>
    /// The set with every code point that equals a member under caseless matching, or under
    /// PCRE2's <c>(?r)</c>, only those on the same side of U+0080 as the member.
    /// </summary>
    public CodePointSet CaseClosed(bool restrict)
    {
        if (!restrict)
            return CaseClosed();

        var ascii = FromRanges([(0, 0x7F)]);
        return Intersect(ascii).CaseClosed().Intersect(ascii).Union(Except(ascii).CaseClosed().Except(ascii));
    }

    private CodePointSet Combine(CodePointSet other, Func<bool, bool, bool> keep)
    {
        var a = _bounds;
        var b = other._bounds;
        var bounds = new List<int>();
        var (i, j) = (0, 0);
        var inside = false;
        while (i < a.Length || j < b.Length)
        {
            var at = Math.Min(i < a.Length ? a[i] : End, j < b.Length ? b[j] : End);
            while (i < a.Length && a[i] == at)
                i++;
            while (j < b.Length && b[j] == at)
                j++;

            var now = keep(i % 2 == 1, j % 2 == 1);
            if (now == inside)
                continue;

            bounds.Add(at);
            inside = now;
        }

        return new CodePointSet([.. bounds]);
    }

    /// <summary>
    /// A .NET pattern that matches one member: a class of the members up to U+FFFF, and each
    /// member above it as a high surrogate followed by a low one. No surrogate is a member. The
    /// pattern is one item, so that a quantifier after it repeats a whole member.
    /// </summary>
    public string Pattern => _pattern ??= BuildPattern();

    private string BuildPattern()
    {
        var parts = new List<string>();
        var bmp = Intersect(FromRanges([(0, SurrogateStart - 1), (SurrogateEnd, 0xFFFF)]));
        if (!bmp.IsEmpty)
        {
            var positive = bmp.ClassBody();
            var negative = FromRanges([(0, 0xFFFF)]).Except(bmp).ClassBody();
            parts.Add(positive.Length <= negative.Length ? $"[{positive}]" : $"[^{negative}]");
        }

        parts.AddRange(SurrogatePairs());
        return parts.Count switch
        {
            0 => "(?!)",
            1 when !bmp.IsEmpty => parts[0],
            _ => $"(?:{string.Join('|', parts)})",
        };
    }

    /// <summary>The members above U+FFFF, as alternatives that each join a run of high surrogates to the low surrogates that follow them.</summary>
    private IEnumerable<string> SurrogatePairs()
    {
        var lows = new SortedDictionary<int, List<(int First, int Last)>>();
        for (var k = 0; k < _bounds.Length; k += 2)
        {
            var first = Math.Max(_bounds[k], 0x10000);
            var last = _bounds[k + 1] - 1;
            for (var c = first; c <= last;)
            {
                var high = 0xD800 + ((c - 0x10000) >> 10);
                var lastOfHigh = Math.Min(last, 0x10000 + ((high - 0xD800 + 1) << 10) - 1);
                if (!lows.TryGetValue(high, out var list))
                    lows[high] = list = [];

                list.Add((Low(c), Low(lastOfHigh)));
                c = lastOfHigh + 1;
            }
        }

        var runs = new List<(int First, int Last, string Lows)>();
        foreach (var (high, list) in lows)
        {
            var body = FromRanges(list).ClassBody();
            if (runs.Count > 0 && runs[^1].Last == high - 1 && runs[^1].Lows == body)
                runs[^1] = runs[^1] with { Last = high };
            else
                runs.Add((high, high, body));
        }

        foreach (var (first, last, body) in runs)
        {
            var sb = new StringBuilder();
            if (first == last)
                AppendUnit(sb, first);
            else
                AppendUnit(AppendUnit(sb.Append('['), first).Append('-'), last).Append(']');

            yield return sb.Append('[').Append(body).Append(']').ToString();
        }

        static int Low(int c) => 0xDC00 + ((c - 0x10000) & 0x3FF);
    }

    /// <summary>The members as the body of a .NET class, in <c>\uXXXX</c> units. Only for a set within U+FFFF.</summary>
    private string ClassBody()
    {
        var sb = new StringBuilder();
        for (var k = 0; k < _bounds.Length; k += 2)
        {
            var first = _bounds[k];
            var last = _bounds[k + 1] - 1;
            AppendUnit(sb, first);
            if (last > first)
                AppendUnit(sb.Append('-'), last);
        }

        return sb.ToString();
    }

    private static StringBuilder AppendUnit(StringBuilder sb, int unit) => sb.Append("\\u").Append(unit.ToString("X4", CultureInfo.InvariantCulture));

    /// <summary>
    /// Groups the code points that have the same simple case folding, as PCRE2 does. The folding
    /// is taken as the lower case of the upper case, which is it for all but the dotted and dotless
    /// I, which PCRE2 matches only to themselves. No character from U+20000 on has a case.
    /// </summary>
    private static int[][] BuildCaseGroups()
    {
        var byFold = new Dictionary<int, List<int>>();
        for (var c = 0; c < 0x20000; c++)
        {
            if (c is >= SurrogateStart and < SurrogateEnd or 0x130 or 0x131)
                continue;

            var upper = Rune.ToUpperInvariant(new Rune(c));
            var fold = Rune.ToLowerInvariant(upper).Value;
            if (fold == c && upper.Value == c)
                continue;

            if (!byFold.TryGetValue(fold, out var group))
                byFold[fold] = group = [fold];

            if (c != fold)
                group.Add(c);
        }

        return byFold.Values.Where(static g => g.Count > 1).Select(static g => g.ToArray()).ToArray();
    }
}
