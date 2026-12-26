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
        List<string>? texts = null;
        if (XmlEncoder.HasInvalidCharacter(formula))
            texts = [formula];

        if (injected is not null)
        {
            foreach (var text in injected.InjectedText)
            {
                if (XmlEncoder.HasInvalidCharacter(text))
                    (texts ??= []).Add(text);
            }
        }

        if (texts is null)
            return null;

        var used = new HashSet<char>(formula);
        if (injected is not null)
        {
            foreach (var text in injected.InjectedText)
                used.UnionWith(text);
        }

        var hidden = new HiddenCharacters();
        var standIn = FirstStandIn;
        foreach (var text in texts)
        {
            for (var i = XmlEncoder.IndexOfInvalid(text, 0); i >= 0; i = XmlEncoder.IndexOfInvalid(text, i + 1))
            {
                if (hidden._standIns.ContainsKey(text[i]))
                    continue;

                while (standIn <= LastStandIn && used.Contains(standIn))
                    standIn++;

                // Nothing left to stand in for it, so the parser refuses the formula.
                if (standIn > LastStandIn)
                    return hidden;

                hidden._standIns.Add(text[i], standIn);
                hidden._originals.Add(standIn, text[i]);
                standIn++;
            }
        }

        return hidden;
    }

    /// <summary>Hides the characters that are in a string, a quoted name or brackets.</summary>
    internal string HideInFormula(string formula)
    {
        var chars = formula.ToCharArray();
        var quote = '\0';
        var brackets = 0;
        for (var i = 0; i < chars.Length; i++)
        {
            var c = chars[i];
            if (quote != '\0')
            {
                // A doubled quote closes the text and opens it again, which comes to the same.
                if (c == quote)
                    quote = '\0';
                else
                    HideAt(formula, chars, i);
            }
            else if (brackets > 0)
            {
                if (c == '\'' && i + 1 < chars.Length)
                    HideAt(formula, chars, ++i); // An apostrophe escapes the character after it.
                else if (c == '[')
                    brackets++;
                else if (c == ']')
                    brackets--;
                else
                    HideAt(formula, chars, i);
            }
            else if (c is '"' or '\'')
            {
                quote = c;
            }
            else if (c == '[')
            {
                brackets++;
            }
        }

        return new string(chars);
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
