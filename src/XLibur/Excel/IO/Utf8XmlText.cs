using System;
using System.Buffers;
using System.IO;
using System.Text.Unicode;
using System.Xml;
using XLibur.Excel.RichText;
using static XLibur.Excel.IO.OpenXmlConst;

namespace XLibur.Excel.IO;

/// <summary>
/// The escaping rules of the parts XLibur writes as UTF-8 bytes instead of through an
/// <see cref="XmlWriter"/>, byte for byte what the part's writer would have written.
/// </summary>
internal static class Utf8XmlText
{
    /// <summary>The most bytes <see cref="WriteEscaped"/> writes for one char: <c>&amp;quot;</c>.</summary>
    internal const int MaxEscapedBytesPerChar = 6;

    internal static readonly SearchValues<char> TextEscapes = SearchValues.Create("&<>");

    internal static readonly SearchValues<char> AttributeEscapes = SearchValues.Create("&<>\"");

    /// <summary>
    /// The characters element text cannot be encoded here for: everything below U+0020 but the tab
    /// (line breaks are converted, the rest are invalid), surrogates, and U+FFFE and U+FFFF.
    /// </summary>
    internal static readonly SearchValues<char> TextNeedsWriter = SearchValues.Create(
        "\u0000\u0001\u0002\u0003\u0004\u0005\u0006\u0007\u0008\u000A\u000B\u000C\u000D\u000E\u000F" +
        "\u0010\u0011\u0012\u0013\u0014\u0015\u0016\u0017\u0018\u0019\u001A\u001B\u001C\u001D\u001E\u001F" +
        Surrogates() + (char)0xFFFE + (char)0xFFFF);

    /// <summary>
    /// Writes <paramref name="text"/> as UTF-8 with <paramref name="escapes"/> replaced by their
    /// entities. <paramref name="destination"/> must hold <see cref="MaxEscapedBytesPerChar"/> bytes
    /// per char, and <paramref name="text"/> must hold nothing from <see cref="TextNeedsWriter"/>.
    /// </summary>
    /// <returns>The number of bytes written.</returns>
    internal static int WriteEscaped(ReadOnlySpan<char> text, SearchValues<char> escapes, Span<byte> destination)
    {
        var length = 0;
        while (true)
        {
            var i = text.IndexOfAny(escapes);
            Utf8.FromUtf16(i < 0 ? text : text[..i], destination[length..], out _, out var written);
            length += written;
            if (i < 0)
                return length;

            var entity = text[i] switch
            {
                '&' => "&amp;"u8,
                '<' => "&lt;"u8,
                '>' => "&gt;"u8,
                _ => "&quot;"u8,
            };
            entity.CopyTo(destination[length..]);
            length += entity.Length;
            text = text[(i + 1)..];
        }
    }

    private static string Surrogates()
    {
        var chars = new char[0xE000 - 0xD800];
        for (var i = 0; i < chars.Length; i++)
            chars[i] = (char)(0xD800 + i);

        return new string(chars);
    }

    /// <summary>
    /// An <see cref="XmlWriter"/> with the part's settings, writing into memory inside an element
    /// that binds the main namespace to the part's prefix, so what it writes is what the part's
    /// writer would write in its place.
    /// </summary>
    internal sealed class ScratchWriter : IDisposable
    {
        private readonly MemoryStream _stream = new();
        private readonly XmlWriter _xml;

        internal ScratchWriter(string prefix)
        {
            _xml = PartXmlWriter.Create(_stream, closeOutput: false);
            _xml.WriteStartElement(prefix, "_", Main2006SsNs);
            _xml.WriteString(string.Empty);
            _xml.Flush();
            _stream.SetLength(0);
        }

        internal ReadOnlySpan<byte> Text(string text)
        {
            _xml.WriteString(text);
            return Take();
        }

        internal ReadOnlySpan<byte> RichText(XLImmutableRichText richText, XLWorkbook.SaveContext context)
        {
            TextSerializer.WriteRichTextElements(_xml, richText, context);
            return Take();
        }

        public void Dispose() => _xml.Dispose();

        private ReadOnlySpan<byte> Take()
        {
            _xml.Flush();
            var length = (int)_stream.Length;
            _stream.SetLength(0);
            return _stream.GetBuffer().AsSpan(0, length);
        }
    }
}
