using System;
using System.Buffers;
using System.Diagnostics.CodeAnalysis;
using System.Linq;
using System.Text;
using System.Xml;
using DocumentFormat.OpenXml;

namespace XLibur.Utils;

/// <summary>
/// The <c>_xHHHH_</c> escape of the spreadsheet text types: a character XML cannot carry is written
/// as <c>_xHHHH_</c>, and a literal underscore that would otherwise open such an escape is itself
/// written as <c>_x005F_</c>.
/// </summary>
/// <remarks>
/// Decoding scans left to right and consumes each escape whole, so the underscore that closes one
/// escape cannot open the next. Encoding has to agree with that: it looks ahead at the original
/// text without consuming anything, so overlapping lookalikes such as <c>_x005F_x0041_</c> are
/// escaped at every underscore that opens one.
/// <para>
/// Excel escapes every text the schema types as <c>ST_Xstring</c>, in an attribute as in an element,
/// and formulas and document properties as well. A text is encoded where it is put into the file's
/// XML and decoded where it is taken out, so a new property needs both. DrawingML has no escape, and
/// Excel leaves the character out there: see <see cref="RemoveInvalidCharacters(string?)"/>.
/// </para>
/// </remarks>
internal static class XmlEncoder
{
    private const int EscapeLength = 7; // _xHHHH_
    private const int LongEscapeLength = 11; // _xHHHHHHHH_

    /// <summary>An underscore, or a char that is not an XML character on its own.</summary>
    private static readonly SearchValues<char> EncodingCandidates = SearchValues.Create(
        Enumerable.Range(char.MinValue, char.MaxValue + 1)
            .Select(c => (char)c)
            .Where(c => c == '_' || !XmlConvert.IsXmlChar(c))
            .ToArray());

    /// <summary>A char that is not an XML character on its own. It may be half of a pair that is.</summary>
    private static readonly SearchValues<char> NotCharactersAlone = SearchValues.Create(
        Enumerable.Range(char.MinValue, char.MaxValue + 1)
            .Select(c => (char)c)
            .Where(c => !XmlConvert.IsXmlChar(c))
            .ToArray());

    [return: NotNullIfNotNull(nameof(text))]
    public static string? EncodeString(string? text)
    {
        // Fast-path: if the string has no characters that need encoding, return as-is.
        // Most shared strings are plain text (letters, digits, punctuation) and don't
        // need any XML encoding or _xHHHH_ escape processing.
        if (text is null || !text.AsSpan().ContainsAny(EncodingCandidates) || !NeedsEncoding(text))
            return text;

        return Encode(text, isColumnName: false);
    }

    /// <summary>
    /// Encodes the <c>name</c> of a <c>tableColumn</c>, where a line feed is escaped too. The digits
    /// are in lower case, as Excel writes them in an attribute.
    /// </summary>
    internal static string EncodeColumnName(string name) => Encode(name, isColumnName: true);

    private static string Encode(string encodeStr, bool isColumnName)
    {
        var escapedUnderscore = isColumnName ? "_x005f_" : "_x005F_";
        var sb = new StringBuilder(encodeStr.Length + 16);
        var len = encodeStr.Length;

        // Index in sb of the latest underscore written as itself, i.e. one that opens nothing in
        // the original text. If an escape follows within the next five characters it can turn out
        // to open one in the output.
        var literalUnderscore = -1;
        var i = 0;
        while (i < len)
        {
            var currentChar = encodeStr[i];
            if (currentChar == '_')
            {
                if (OpensEscape(encodeStr, i))
                {
                    sb.Append(escapedUnderscore);
                }
                else
                {
                    literalUnderscore = sb.Length;
                    sb.Append('_');
                }

                i++;
            }
            else if (IsWrittenAsItself(currentChar, isColumnName))
            {
                sb.Append(currentChar);
                i++;
            }
            else if (i + 1 < len && XmlConvert.IsXmlSurrogatePair(encodeStr[i + 1], currentChar))
            {
                sb.Append(currentChar);
                sb.Append(encodeStr[i + 1]);
                i += 2;
            }
            else
            {
                AppendEscape(sb, currentChar, literalUnderscore, escapedUnderscore, isColumnName ? "x4" : "X4");
                i++;
            }
        }

        return sb.ToString();
    }

    private static bool IsWrittenAsItself(char c, bool isColumnName) =>
        XmlConvert.IsXmlChar(c) && !(isColumnName && c == '\n');

    private static void AppendEscape(StringBuilder sb, char currentChar, int literalUnderscore, string escapedUnderscore,
        string hexFormat)
    {
        // The escape starts with an underscore, which may close "_xHHHH" written just
        // before it as plain characters into a different escape. Escape that opener.
        if (literalUnderscore >= 0 && EndsWithEscapeBody(sb, literalUnderscore))
        {
            sb.Remove(literalUnderscore, 1);
            sb.Insert(literalUnderscore, escapedUnderscore);
        }

        sb.Append("_x").Append(((int)currentChar).ToString(hexFormat)).Append('_');
    }

    /// <summary>
    /// Checks whether a string contains any characters that require encoding.
    /// Returns false (no encoding needed) for the common case of plain text.
    /// </summary>
    private static bool NeedsEncoding(string s)
    {
        var len = s.Length;
        var i = 0;
        while (i < len)
        {
            var c = s[i];

            // An underscore that opens a _xHHHH_ pattern needs to be escaped itself.
            if (c == '_' && OpensEscape(s, i))
                return true;

            // Check for non-XML characters that need encoding.
            if (!XmlConvert.IsXmlChar(c))
            {
                // Valid surrogate pair doesn't need encoding.
                if (i + 1 < len && XmlConvert.IsXmlSurrogatePair(s[i + 1], c))
                {
                    i += 2; // Skip the surrogate pair
                    continue;
                }

                return true;
            }

            i++;
        }

        return false;
    }

    /// <summary>
    /// Whether the underscore at <paramref name="index"/> is followed by <c>xHHHH_</c> or
    /// <c>xHHHHHHHH_</c>. ECMA-376 (ST_Xstring) defines only the first; the second is what
    /// <see cref="XmlConvert.DecodeName"/> accepted for a character outside the BMP, and is read
    /// so that text from a producer using it keeps loading.
    /// </summary>
    private static bool OpensEscape(ReadOnlySpan<char> s, int index) => EscapeLengthAt(s, index) > 0;

    /// <summary>
    /// The length of the escape that starts at the underscore at <paramref name="index"/> (7 or 11),
    /// or 0 when none starts there.
    /// </summary>
    private static int EscapeLengthAt(ReadOnlySpan<char> s, int index)
    {
        if (index + 1 >= s.Length || s[index + 1] != 'x')
            return 0;

        if (HexRunEndsWithUnderscore(s, index + 2, 4))
            return EscapeLength;

        return HexRunEndsWithUnderscore(s, index + 2, 8) ? LongEscapeLength : 0;
    }

    private static bool HexRunEndsWithUnderscore(ReadOnlySpan<char> s, int start, int hexCount)
    {
        if (start + hexCount >= s.Length || s[start + hexCount] != '_')
            return false;

        for (var k = 0; k < hexCount; k++)
        {
            if (!IsHexDigit(s[start + k]))
                return false;
        }

        return true;
    }

    /// <summary>
    /// Whether <paramref name="sb"/> ends, after the underscore at <paramref name="underscore"/>, with
    /// exactly <c>xHHHH</c> or <c>xHHHHHHHH</c>: an escape that a following underscore would close.
    /// </summary>
    private static bool EndsWithEscapeBody(StringBuilder sb, int underscore)
    {
        var hexCount = sb.Length - underscore - 2;
        if (hexCount is not (4 or 8) || sb[underscore + 1] != 'x')
            return false;

        for (var k = 0; k < hexCount; k++)
        {
            if (!IsHexDigit(sb[underscore + 2 + k]))
                return false;
        }

        return true;
    }

    private static bool IsHexDigit(char c)
    {
        return (uint)(c - '0') <= 9 || (uint)(c - 'a') <= 5 || (uint)(c - 'A') <= 5;
    }

    /// <summary>
    /// Appends the character an escape stands for. An 8-digit escape that is not a scalar value
    /// (beyond U+10FFFF, or a surrogate) is not one, and is left as the text it is.
    /// </summary>
    private static bool TryDecodeEscape(ReadOnlySpan<char> s, int index, int escapeLength, StringBuilder sb)
    {
        long code = 0;
        for (var k = index + 2; k < index + escapeLength - 1; k++)
            code = (code << 4) | (uint)HexValue(s[k]);

        if (escapeLength == EscapeLength)
        {
            sb.Append((char)code);
            return true;
        }

        if (code > 0x10FFFF || code is >= 0xD800 and <= 0xDFFF)
            return false;

        sb.Append(char.ConvertFromUtf32((int)code));
        return true;
    }

    private static int HexValue(char c)
    {
        return c <= '9' ? c - '0' : (c | 0x20) - 'a' + 10;
    }

    /// <summary>Decodes the text of an attribute or element that may be absent, and is then null.</summary>
    [return: NotNullIfNotNull(nameof(text))]
    public static string? DecodeOrNull(string? text) => text is null ? null : DecodeString(text);

    /// <summary>
    /// <paramref name="text"/> without the characters XML cannot carry, for a text that has no escape.
    /// Excel leaves them out of the names and texts of a drawing too.
    /// </summary>
    [return: NotNullIfNotNull(nameof(text))]
    public static string? RemoveInvalidCharacters(string? text) => ReplaceInvalidCharacters(text, string.Empty);

    [return: NotNullIfNotNull(nameof(text))]
    private static string? ReplaceInvalidCharacters(string? text, string replacement = "\uFFFD")
    {
        if (text is null || IndexOfInvalid(text, 0) < 0)
            return text;

        var sb = new StringBuilder(text.Length);
        var start = 0;
        for (var i = IndexOfInvalid(text, 0); i >= 0; i = IndexOfInvalid(text, start))
        {
            sb.Append(text, start, i - start).Append(replacement);
            start = i + 1;
        }

        return sb.Append(text, start, text.Length - start).ToString();
    }

    /// <summary>
    /// <paramref name="address"/> with each character XML cannot carry percent-encoded, as Excel writes
    /// one in the target of a hyperlink.
    /// </summary>
    internal static Uri PercentEncodeInvalidCharacters(Uri address)
    {
        var text = address.OriginalString;
        var i = IndexOfInvalid(text, 0);
        if (i < 0)
            return address;

        var sb = new StringBuilder(text.Length + 8);
        var start = 0;
        for (; i >= 0; i = IndexOfInvalid(text, start))
        {
            sb.Append(text, start, i - start).Append(Uri.EscapeDataString(text.AsSpan(i, 1)));
            start = i + 1;
        }

        return new Uri(sb.Append(text, start, text.Length - start).ToString(), UriKind.RelativeOrAbsolute);
    }

    /// <summary>
    /// Removes the characters XML cannot carry from each text and attribute of the chart
    /// <paramref name="root"/>. In a reference, U+FFFD takes the character's place: without it, the
    /// reference could name another sheet, and the chart would show that sheet's data.
    /// </summary>
    internal static void RemoveInvalidCharacters(OpenXmlElement root)
    {
        foreach (var element in root.Descendants().Prepend(root))
        {
            if (element is OpenXmlLeafTextElement { Text: { } text } leaf && IndexOfInvalid(text, 0) >= 0)
                leaf.Text = leaf.LocalName == "f" ? ReplaceInvalidCharacters(text) : RemoveInvalidCharacters(text);

            foreach (var attribute in element.GetAttributes())
            {
                if (attribute.Value is { } value && IndexOfInvalid(value, 0) >= 0)
                    element.SetAttribute(new OpenXmlAttribute(attribute.Prefix, attribute.LocalName,
                        attribute.NamespaceUri, RemoveInvalidCharacters(value)));
            }
        }
    }

    internal static bool HasInvalidCharacter(string text) => IndexOfInvalid(text, 0) >= 0;

    /// <summary>Whether the character at <paramref name="i"/> is not one XML can carry, nor half of a pair.</summary>
    internal static bool IsInvalidAt(string text, int i)
        => !XmlConvert.IsXmlChar(text[i])
           && !(i + 1 < text.Length && XmlConvert.IsXmlSurrogatePair(text[i + 1], text[i]))
           && !(i > 0 && XmlConvert.IsXmlSurrogatePair(text[i], text[i - 1]));

    /// <summary>The index of the first character at or after <paramref name="start"/> that XML cannot carry, or -1.</summary>
    internal static int IndexOfInvalid(string text, int start)
    {
        while (true)
        {
            var next = text.AsSpan(start).IndexOfAny(NotCharactersAlone);
            if (next < 0)
                return -1;

            var i = start + next;
            if (i + 1 >= text.Length || !XmlConvert.IsXmlSurrogatePair(text[i + 1], text[i]))
                return i;

            start = i + 2;
        }
    }

    public static string DecodeString(string? decodeStr)
    {
        if (string.IsNullOrEmpty(decodeStr)) return string.Empty;

        // Fast-path: if the string contains no _xHHHH_ escape sequence, return as-is.
        // The vast majority of shared strings are plain text.
        return IndexOfEscape(decodeStr) < 0 ? decodeStr : DecodeString(decodeStr.AsSpan());
    }

    public static string DecodeString(ReadOnlySpan<char> decodeStr)
    {
        var first = IndexOfEscape(decodeStr);
        if (first < 0)
            return new string(decodeStr);

        // Strings "escaped" with _X (capital X) are not escapes.
        // Example: _Xceed_Something
        // https://github.com/XLibur/XLibur/issues/1154
        var sb = new StringBuilder(decodeStr.Length);
        sb.Append(decodeStr[..first]);
        var i = first;
        while (i < decodeStr.Length)
        {
            var c = decodeStr[i];
            var escapeLength = c == '_' ? EscapeLengthAt(decodeStr, i) : 0;
            if (escapeLength > 0 && TryDecodeEscape(decodeStr, i, escapeLength, sb))
            {
                i += escapeLength;
            }
            else
            {
                sb.Append(c);
                i++;
            }
        }

        return sb.ToString();
    }

    private static int IndexOfEscape(ReadOnlySpan<char> s)
    {
        var start = 0;
        while (true)
        {
            var next = s[start..].IndexOf('_');
            if (next < 0)
                return -1;

            start += next;
            if (OpensEscape(s, start))
                return start;

            start++;
        }
    }
}
