using System;
using System.Runtime.CompilerServices;
using XLibur.Excel.Coordinates;

namespace XLibur.Excel.IO;

/// <summary>
/// Reads the attributes of a <c>&lt;c&gt;</c> from the bytes <see cref="Utf8XmlScanner"/> gives, for the
/// streaming reader and the load.
/// </summary>
internal static class CellAttributes
{
    /// <summary>
    /// Reads the <c>r</c>, <c>s</c> and <c>t</c> of attributes as Excel writes them: unprefixed names of letters
    /// and digits, each followed by <c>="</c>, separated by spaces, with those three in their canonical
    /// spelling. False for anything else, which the caller then reads an attribute at a time, so that the two
    /// cannot read a cell differently.
    /// </summary>
    /// <param name="raw">The attributes of the start tag (<see cref="Utf8XmlScanner.RawAttributes"/>).</param>
    /// <param name="reference">The <c>r</c>, or null when the cell has none.</param>
    /// <param name="styleIndex">The <c>s</c>, or 0 when the cell has none.</param>
    /// <param name="kind">The <c>t</c>, or <see cref="CellKind.Number"/> when the cell has none.</param>
    /// <param name="hasTwoLetterName">
    /// Whether an attribute has a name of two characters, as <c>cm</c>, <c>vm</c> and <c>ph</c> have.
    /// </param>
    internal static bool TryReadCanonical(ReadOnlySpan<byte> raw, out Point? reference, out int styleIndex,
        out CellKind kind, out bool hasTwoLetterName)
    {
        reference = null;
        styleIndex = 0;
        kind = CellKind.Number;
        hasTwoLetterName = false;
        var i = 0;
        while (SkipSpaces(raw, ref i))
        {
            if (!TryReadAttribute(raw, ref i, out var name, out var value))
                return false;

            if (name.Length != 1)
                hasTwoLetterName |= name.Length == 2;
            else if (!TryReadValue(name[0], value, ref reference, ref styleIndex, ref kind))
                return false;
        }

        return true;
    }

    /// <summary>Moves past spaces. False at the end of the attributes.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static bool SkipSpaces(ReadOnlySpan<byte> raw, ref int i)
    {
        while (i < raw.Length && raw[i] == (byte)' ')
            i++;

        return i < raw.Length;
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static bool TryReadAttribute(ReadOnlySpan<byte> raw, ref int i, out ReadOnlySpan<byte> name,
        out ReadOnlySpan<byte> value)
    {
        name = default;
        value = default;
        var nameStart = i;
        while (i < raw.Length && char.IsAsciiLetterOrDigit((char)raw[i]))
            i++;

        if (i == nameStart || i + 1 >= raw.Length || raw[i] != (byte)'=' || raw[i + 1] != (byte)'"')
            return false;

        name = raw[nameStart..i];
        i += 2;
        var valueStart = i;
        while (i < raw.Length && raw[i] != (byte)'"')
            i++;

        if (i == raw.Length)
            return false;

        value = raw[valueStart..i];
        i++;
        return true;
    }

    /// <summary>Reads the value of an attribute with a name of one character. One that is not known is skipped.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static bool TryReadValue(byte name, ReadOnlySpan<byte> value, ref Point? reference, ref int styleIndex,
        ref CellKind kind)
    {
        switch (name)
        {
            case (byte)'r':
                if (!TryParseCanonicalReference(value, out var point))
                    return false;
                reference = point;
                break;
            case (byte)'s':
                return TryParseCanonicalIndex(value, out styleIndex);
            case (byte)'t':
                if (CanonicalKind(value) is not { } canonical)
                    return false;
                kind = canonical;
                break;
        }

        return true;
    }

    /// <summary>
    /// The value of an attribute as characters, in <paramref name="scratch"/>: references decoded and
    /// whitespace normalized, as <see cref="Utf8XmlScanner.DecodeAttribute"/> reads it.
    /// </summary>
    internal static ReadOnlySpan<char> Chars(Utf8XmlScanner scanner, ReadOnlySpan<byte> raw, ref char[] scratch)
    {
        if (raw.Length <= scratch.Length)
        {
            var chars = scratch.AsSpan(0, raw.Length);
            var i = 0;
            for (; i < raw.Length; i++)
            {
                var b = raw[i];
                if ((uint)(b - 0x20) >= 0x5F || b == (byte)'&')
                    break;

                chars[i] = (char)b;
            }

            if (i == raw.Length)
                return chars;
        }

        var length = scanner.DecodeAttribute(raw, ref scratch);
        return scratch.AsSpan(0, length);
    }

    private static bool TryParseCanonicalReference(ReadOnlySpan<byte> raw, out Point point)
    {
        point = default;
        var i = 0;
        var column = 0;
        for (; i < raw.Length && i < 3 && (uint)(raw[i] - 'A') <= 'Z' - 'A'; i++)
            column = column * 26 + raw[i] - 'A' + 1;

        var digits = raw.Length - i;
        if (i == 0 || digits is < 1 or > XLHelper.MaxRowDigits || raw[i] == (byte)'0')
            return false;

        var row = 0;
        for (; i < raw.Length; i++)
        {
            var digit = (uint)(raw[i] - '0');
            if (digit > 9)
                return false;

            row = row * 10 + (int)digit;
        }

        if (row > XLHelper.MaxRowNumber || column > XLHelper.MaxColumnNumber)
            return false;

        point = new Point(row, column);
        return true;
    }

    private static bool TryParseCanonicalIndex(ReadOnlySpan<byte> raw, out int index)
    {
        index = 0;
        if (raw.Length is < 1 or > 9)
            return false;

        foreach (var b in raw)
        {
            var digit = (uint)(b - '0');
            if (digit > 9)
                return false;

            index = index * 10 + (int)digit;
        }

        return true;
    }

    private static CellKind? CanonicalKind(ReadOnlySpan<byte> raw)
    {
        if (raw.Length == 1)
        {
            return raw[0] switch
            {
                (byte)'s' => CellKind.SharedString,
                (byte)'n' => CellKind.Number,
                (byte)'b' => CellKind.Boolean,
                (byte)'e' => CellKind.Error,
                (byte)'d' => CellKind.Date,
                _ => null,
            };
        }

        if (raw.SequenceEqual("str"u8))
            return CellKind.String;

        return raw.SequenceEqual("inlineStr"u8) ? CellKind.InlineString : null;
    }
}
