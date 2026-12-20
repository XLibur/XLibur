using System;
using System.Buffers;
using System.IO;
using System.Xml;
using XLibur.Excel.RichText;
using static XLibur.Excel.XLWorkbook;

namespace XLibur.Excel.IO;

internal sealed class SharedStringItemWriter : IDisposable
{
    private const string Prefix = "";

    private static ReadOnlySpan<byte> TextItemStart => "<si><t"u8;
    private static ReadOnlySpan<byte> PreserveSpace => " xml:space=\"preserve\""u8;
    private static ReadOnlySpan<byte> TextItemEnd => "</t></si>"u8;
    private static ReadOnlySpan<byte> ItemStart => "<si>"u8;
    private static ReadOnlySpan<byte> ItemEnd => "</si>"u8;
    private static ReadOnlySpan<byte> EmptyItem => "<si />"u8;

    private readonly XmlWriter _xml;
    private readonly Stream _output;
    private byte[] _buffer = ArrayPool<byte>.Shared.Rent(Utf8SheetDataWriter.BufferSize);
    private int _length;
    private Utf8XmlText.ScratchWriter? _scratch;

    internal SharedStringItemWriter(XmlWriter xml, Stream output)
    {
        _xml = xml;
        _output = output;

        // Closes the <sst> start tag and hands what the writer holds to the stream, ahead of
        // the items written here.
        xml.WriteString(string.Empty);
        xml.Flush();
    }

    private Utf8XmlText.ScratchWriter Scratch => _scratch ??= new Utf8XmlText.ScratchWriter(Prefix);

    internal void Text(string text)
    {
        var encoded = CellXmlWriter.EncodeText(text, out var preserveSpaces);
        var viaWriter = encoded.AsSpan().ContainsAny(Utf8XmlText.TextNeedsWriter);
        var content = viaWriter ? Scratch.Text(encoded) : default;
        var contentLength = viaWriter ? content.Length : encoded.Length * Utf8XmlText.MaxEscapedBytesPerChar;

        Reserve(TextItemStart.Length + PreserveSpace.Length + 1 + contentLength + TextItemEnd.Length);
        Append(TextItemStart);
        if (preserveSpaces)
            Append(PreserveSpace);

        _buffer[_length++] = (byte)'>';
        if (viaWriter)
            Append(content);
        else
            _length += Utf8XmlText.WriteEscaped(encoded, Utf8XmlText.TextEscapes, _buffer.AsSpan(_length));

        Append(TextItemEnd);
    }

    internal void RichText(XLImmutableRichText richText, SaveContext context)
    {
        var elements = Scratch.RichText(richText, context);
        if (elements.IsEmpty)
        {
            Reserve(EmptyItem.Length);
            Append(EmptyItem);
            return;
        }

        Reserve(ItemStart.Length + elements.Length + ItemEnd.Length);
        Append(ItemStart);
        Append(elements);
        Append(ItemEnd);
    }

    internal void End()
    {
        _output.Write(_buffer, 0, _length);
        _length = 0;
        _xml.WriteEndElement();
    }

    public void Dispose()
    {
        ArrayPool<byte>.Shared.Return(_buffer);
        _buffer = [];
        _scratch?.Dispose();
    }

    private void Append(ReadOnlySpan<byte> bytes)
    {
        bytes.CopyTo(_buffer.AsSpan(_length));
        _length += bytes.Length;
    }

    private void Reserve(int count)
    {
        if (_buffer.Length - _length >= count)
            return;

        _output.Write(_buffer, 0, _length);
        _length = 0;
        if (_buffer.Length >= count)
            return;

        ArrayPool<byte>.Shared.Return(_buffer);
        _buffer = ArrayPool<byte>.Shared.Rent(count);
    }
}
