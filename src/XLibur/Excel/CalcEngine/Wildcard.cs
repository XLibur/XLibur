using System;

namespace XLibur.Excel.CalcEngine;

/// <summary>
/// A wildcard is at most 255 chars long text. It can contain <c>*</c> which indicates any number characters (including zero)
/// and <c>?</c> which indicates any single character.
/// If you need to find <c>*</c> or <c>?</c> in a text, prefix them with
/// an escape character <c>~</c>.
/// </summary>
internal readonly struct Wildcard
{
    /// <summary>A longer pattern matches nothing.</summary>
    internal const int MaxLength = 255;

    private readonly string _pattern;
    private readonly bool _unpairedTilda;
    private readonly bool _hasWildcards;

    public Wildcard(string pattern)
    {
        _pattern = pattern;
        _hasWildcards = pattern.AsSpan().IndexOfAny('*', '?') >= 0;
        var tildes = 0;
        while (tildes < _pattern.Length && _pattern[_pattern.Length - tildes - 1] == '~')
            tildes++;

        _unpairedTilda = tildes % 2 == 1;
    }

    /// <summary>
    /// Search for the wildcard anywhere in the text.
    /// </summary>
    /// <param name="input">Text used to search for a pattern.</param>
    /// <returns>zero-based index of a first character in a text that matches to a pattern or -1, if match wasn't found.</returns>
    public int Search(ReadOnlySpan<char> input)
    {
        var pattern = _pattern.AsSpan();
        if (_pattern.Length > MaxLength)
            return -1;

        if (_unpairedTilda)
            pattern = pattern[..^1];

        for (var i = 0; i <= input.Length; i++)
        {
            var (isMatch, _) = MatchFromStart(pattern, input[i..], stopAtPatternEnd: true);
            if (isMatch)
                return i;
        }

        return -1;
    }

    /// <summary>
    /// Match the pattern against input.
    /// </summary>
    /// <returns>Pattern matches the whole input.</returns>
    public bool Matches(ReadOnlySpan<char> input)
    {
        var pattern = _pattern.AsSpan();
        if (_pattern.Length > MaxLength)
            return false;

        if (_unpairedTilda)
            pattern = pattern[..^1];

        var (isMatch, inputEndIndex) = MatchFromStart(pattern, input, stopAtPatternEnd: false);
        return isMatch && inputEndIndex == input.Length;
    }

    /// <summary>
    /// Match the pattern against the whole input as a criterion (COUNTIF and its family) or a custom
    /// autofilter value does. A pattern with no <c>*</c> or <c>?</c> is plain text, so its <c>~</c> is a tilde.
    /// </summary>
    public bool MatchesCriteria(ReadOnlySpan<char> input)
    {
        if (_hasWildcards)
            return Matches(input);

        return _pattern.Length <= MaxLength && input.Equals(_pattern, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// Does the start of an input match the pattern?
    /// When <paramref name="stopAtPatternEnd"/> is set, the match succeeds as soon as the whole pattern
    /// is matched, even when input remains. Otherwise a <c>*</c> backtracks to make the pattern match up
    /// to the end of the input.
    /// </summary>
    private static (bool IsMatch, int InputEndIndex) MatchFromStart(ReadOnlySpan<char> pattern,
        ReadOnlySpan<char> input, bool stopAtPatternEnd)
    {
        var inputIndex = 0;
        var patternIndex = 0;
        var starIndex = -1;
        var matchIndex = 0;

        while (inputIndex < input.Length)
        {
            if (stopAtPatternEnd && patternIndex == pattern.Length)
                return (true, inputIndex);

            if (TryMatchPatternChar(pattern, input, ref patternIndex, ref inputIndex, ref starIndex, ref matchIndex))
                continue;

            return (patternIndex == pattern.Length, inputIndex);
        }

        while (patternIndex < pattern.Length && pattern[patternIndex] == '*')
            patternIndex++;

        return (patternIndex == pattern.Length, inputIndex);
    }

    private static bool TryMatchPatternChar(ReadOnlySpan<char> pattern, ReadOnlySpan<char> input,
        ref int patternIndex, ref int inputIndex, ref int starIndex, ref int matchIndex)
    {
        if (patternIndex < pattern.Length &&
            TryAdvanceOnPatternChar(pattern, input, ref patternIndex, ref inputIndex, ref starIndex, ref matchIndex))
            return true;

        // Backtrack: let the last star swallow one more input character.
        if (starIndex != -1)
        {
            matchIndex++;
            inputIndex = matchIndex;
            patternIndex = starIndex + 1;
            return true;
        }

        return false;
    }

    /// <summary>
    /// Consume the pattern character at <paramref name="patternIndex"/>, which must be in range:
    /// a <c>?</c>, a <c>*</c> or a (possibly <c>~</c>-escaped) literal that matches the input.
    /// </summary>
    private static bool TryAdvanceOnPatternChar(ReadOnlySpan<char> pattern, ReadOnlySpan<char> input,
        ref int patternIndex, ref int inputIndex, ref int starIndex, ref int matchIndex)
    {
        if (pattern[patternIndex] == '?')
        {
            inputIndex++;
            patternIndex++;
            return true;
        }

        if (pattern[patternIndex] == '*')
        {
            starIndex = patternIndex;
            matchIndex = inputIndex;
            patternIndex++;
            return true;
        }

        var pi = patternIndex;
        if (pattern[pi] == '~' && pi + 1 < pattern.Length)
            pi++;

        if (char.ToUpperInvariant(pattern[pi]) != char.ToUpperInvariant(input[inputIndex]))
            return false;

        inputIndex++;
        patternIndex = pi + 1;
        return true;
    }
}
