using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using XLibur.Utils;

namespace XLibur.Excel.CalcEngine;

/// <summary>
/// Stands other characters in for those the parser refuses anywhere, the ones XML cannot carry, while
/// it reads a formula. Excel takes such a character in a string, in a quoted sheet name and in a
/// column name, and nowhere else, so only those are hidden and the parser still refuses the rest.
/// </summary>
/// <remarks>
/// Each hidden character gets a stand-in that neither the formula nor the text a rewrite injects holds,
/// so putting it back is exact. It is one UTF-16 character as well, so every
/// <see cref="Parser.SymbolRange"/> the parser reports indexes the original text. And it is one a sheet
/// name needs quotes for, as it does for the hidden character, so that the parser writes them. The
/// parser does not ask for them for a private-use character.
/// </remarks>
internal sealed class HiddenCharacters
{
    /// <summary>The first of a run of 422 characters, all with the properties the remarks ask for.</summary>
    private const char FirstStandIn = '\uAA5A';

    /// <inheritdoc cref="FirstStandIn"/>
    private const char LastStandIn = '\uABFF';

    private readonly Dictionary<char, char> _standIns = [];
    private readonly Dictionary<char, char> _originals = [];

    private HiddenCharacters()
    {
    }

    /// <summary>
    /// The stand-ins for <paramref name="formula"/>, or <c>null</c> when nothing has to be hidden, as in
    /// almost every formula.
    /// </summary>
    /// <param name="formula">The formula text.</param>
    /// <param name="injected">The text a rewrite writes into the formula, if it does.</param>
    internal static HiddenCharacters? Find(string formula, IInjectsText? injected = null)
    {
        if (!XmlEncoder.HasInvalidCharacter(formula) && injected is not { InjectsHiddenCharacter: true })
            return null;

        List<string> texts = [formula];
        if (injected is not null)
            texts.AddRange(injected.InjectedText);

        var used = new HashSet<char>();
        foreach (var text in texts)
            used.UnionWith(text);

        var hidden = new HiddenCharacters();
        var standIn = FirstStandIn;
        foreach (var text in texts)
        {
            // Nothing left to stand in for a character, so the parser refuses the formula.
            if (!hidden.TryAddStandIns(text, used, ref standIn))
                break;
        }

        return hidden;
    }

    /// <summary>Gives each invalid character of <paramref name="text"/> a stand-in, while there is one left.</summary>
    /// <param name="text">The text to hide characters of.</param>
    /// <param name="used">The characters that cannot be a stand-in.</param>
    /// <param name="standIn">The next stand-in to try.</param>
    private bool TryAddStandIns(string text, HashSet<char> used, ref char standIn)
    {
        for (var i = XmlEncoder.IndexOfInvalid(text, 0); i >= 0; i = XmlEncoder.IndexOfInvalid(text, i + 1))
        {
            if (_standIns.ContainsKey(text[i]))
                continue;

            while (standIn <= LastStandIn && used.Contains(standIn))
                standIn++;

            if (standIn > LastStandIn)
                return false;

            _standIns.Add(text[i], standIn);
            _originals.Add(standIn, text[i]);
            standIn++;
        }

        return true;
    }

    /// <summary>Hides the characters that are in a string, a quoted name or brackets.</summary>
    internal string HideInFormula(string formula)
    {
        var chars = formula.ToCharArray();
        var i = 0;
        while (i < chars.Length)
        {
            i = chars[i] switch
            {
                '"' or '\'' => HideInQuotes(formula, chars, i),
                '[' => HideInBrackets(formula, chars, i),
                _ => i + 1,
            };
        }

        return new string(chars);
    }

    /// <summary>Hides the characters of the text the quote at <paramref name="open"/> starts, and gives the index after it.</summary>
    private int HideInQuotes(string formula, char[] chars, int open)
    {
        // A doubled quote closes the text and opens it again, which comes to the same.
        var i = open + 1;
        while (i < chars.Length && formula[i] != formula[open])
            HideAt(formula, chars, i++);

        return i + 1;
    }

    /// <summary>Hides the characters in the bracket at <paramref name="open"/>, and gives the index after the one that closes it.</summary>
    private int HideInBrackets(string formula, char[] chars, int open)
    {
        var depth = 1;
        var isEscaped = false;
        var i = open + 1;
        for (; i < chars.Length && depth > 0; i++)
        {
            var c = formula[i];

            // An apostrophe escapes the character after it, which then opens or closes nothing.
            if (isEscaped || c is not ('[' or ']'))
                HideAt(formula, chars, i);
            else
                depth += c == '[' ? 1 : -1;

            isEscaped = !isEscaped && c == '\'';
        }

        return i;
    }

    /// <summary>Hides the characters of a name that a rewrite writes into the formula.</summary>
    internal string HideInName(string name)
    {
        var chars = name.ToCharArray();
        for (var i = 0; i < chars.Length; i++)
            HideAt(name, chars, i);

        return new string(chars);
    }

    /// <summary>Puts every hidden character of <paramref name="text"/> back.</summary>
    [return: NotNullIfNotNull(nameof(text))]
    internal string? Restore(string? text)
    {
        if (text is null)
            return null;

        char[]? chars = null;
        for (var i = 0; i < text.Length; i++)
        {
            if (_originals.TryGetValue(text[i], out var original))
                (chars ??= text.ToCharArray())[i] = original;
        }

        return chars is null ? text : new string(chars);
    }

    private void HideAt(string text, char[] chars, int i)
    {
        // Half of a pair is a character here only when the other half is missing.
        if (_standIns.TryGetValue(text[i], out var standIn) && XmlEncoder.IsInvalidAt(text, i))
            chars[i] = standIn;
    }
}
