using System;
using System.Buffers;
using System.IO;
using System.Xml;
using DocumentFormat.OpenXml.Packaging;
using XLibur.Excel.RichText;
using XLibur.Extensions;
using XLibur.Utils;
using static XLibur.Excel.XLWorkbook;
using static XLibur.Excel.IO.OpenXmlConst;

namespace XLibur.Excel.IO;

internal static class SharedStringTableWriter
{
    private const string Prefix = "x";

    internal static void GenerateSharedStringTablePartContent(XLWorkbook workbook, SharedStringTablePart sharedStringTablePart,
        SaveContext context)
    {
        var output = sharedStringTablePart.GetStream(FileMode.Create);
        using var xml = PartXmlWriter.Create(output, closeOutput: true);

        xml.WriteStartDocument();

        // Due to streaming and XLWorkbook structure, we don't know count before strings are written.
        // Attributes count and uniqueCount are optional thus are omitted.
        xml.WriteStartElement(Prefix, "sst", Main2006SsNs);

        var sst = workbook.SharedStringTable;
        var map = sst.GetConsecutiveMap();
        context.SstMap = map;

        // The map does not follow id order (texts loaded from a file come first, in the file's
        // order), so the items are written in the order of the ids they are mapped to.
        var idsInWriteOrder = new int[sst.Count];
        var written = 0;
        for (var sharedStringId = 0; sharedStringId < map.Length; ++sharedStringId)
        {
            var continuousId = map[sharedStringId];
            if (continuousId < 0)
                continue;

            idsInWriteOrder[continuousId] = sharedStringId;
            written++;
        }

        if (written == 0)
        {
            xml.WriteEndElement();
        }
        else
        {
            using var items = new Utf8ItemWriter(xml, output);
            foreach (var sharedStringId in idsInWriteOrder.AsSpan(0, written))
            {
                var richText = sst.GetRichText(sharedStringId);
                if (richText is not null)
                    items.RichText(richText, context);
                else
                    items.Text(sst[sharedStringId]);
            }

            items.End();
        }

        xml.Close();
    }

    private sealed class Utf8ItemWriter : IDisposable
    {
        private static ReadOnlySpan<byte> TextItemStart => "<x:si><x:t"u8;
        private static ReadOnlySpan<byte> PreserveSpace => " xml:space=\"preserve\""u8;
        private static ReadOnlySpan<byte> TextItemEnd => "</x:t></x:si>"u8;
        private static ReadOnlySpan<byte> ItemStart => "<x:si>"u8;
        private static ReadOnlySpan<byte> ItemEnd => "</x:si>"u8;
        private static ReadOnlySpan<byte> EmptyItem => "<x:si />"u8;

        private readonly XmlWriter _xml;
        private readonly Stream _output;
        private byte[] _buffer = ArrayPool<byte>.Shared.Rent(Utf8SheetDataWriter.BufferSize);
        private int _length;
        private Utf8XmlText.ScratchWriter? _scratch;

        internal Utf8ItemWriter(XmlWriter xml, Stream output)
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
}
