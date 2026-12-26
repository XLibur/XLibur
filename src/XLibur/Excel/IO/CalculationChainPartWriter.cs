using System;
using System.Buffers;
using System.Globalization;
using System.IO;
using System.Text;
using System.Xml;
using DocumentFormat.OpenXml.Packaging;
using XLibur.Excel.Coordinates;
using static XLibur.Excel.XLWorkbook;
using static XLibur.Excel.IO.OpenXmlConst;

namespace XLibur.Excel.IO;

/// <summary>
/// Writes <c>xl/calcChain.xml</c> straight to the part, one <c>&lt;c&gt;</c> per formula cell.
/// </summary>
/// <remarks>
/// A save used to build a <c>CalculationCell</c> element and a reference string per formula cell
/// only to serialize them once, about 18 MB on a round trip of 10,000 orders (#1247). The bytes
/// match what the SDK wrote from those elements.
/// </remarks>
internal static class CalculationChainPartWriter
{
    internal static void GenerateContent(WorkbookPart workbookPart, XLWorkbook workbook, SaveContext context)
    {
        var part = workbookPart.CalculationChainPart
                   ?? workbookPart.AddNewPart<CalculationChainPart>(context.RelIdGenerator.GetNext(RelType.Workbook));

        // A root still loaded would be saved again by the SDK over what is written here.
        if (part.IsRootElementLoaded)
            part.UnloadRootElement();

        var cellCount = 0;
        var output = part.GetStream(FileMode.Create);
        using (var xml = PartXmlWriter.Create(output, closeOutput: true))
        {
            xml.WriteStartDocument();
            xml.WriteStartElement("calcChain", Main2006SsNs);

            using var cells = new CellWriter(xml, output);
            foreach (var worksheet in workbook.WorksheetsInternal)
            {
                var formulas = worksheet.Internals.CellsCollection.FormulaSlice;
                if (formulas.IsEmpty)
                    continue;

                cells.StartSheet(worksheet.SheetId);
                using var formulaEnumerator = formulas.GetForwardEnumerator(Area.Full);
                while (formulaEnumerator.MoveNext())
                {
                    var formula = formulaEnumerator.Current;
                    var point = formulaEnumerator.Point;
                    switch (formula.Type)
                    {
                        case FormulaType.DataTable:
                            continue;
                        case FormulaType.Array:
                            cellCount += WriteArrayFormula(cells, worksheet, formula.Range, point);
                            break;
                        default:
                            cells.Write(point, array: false);
                            cellCount++;
                            break;
                    }
                }
            }

            cells.End();
            xml.WriteEndElement();
        }

        if (cellCount == 0)
            workbookPart.DeletePart(part);
    }

    /// <summary>
    /// The first cell of an array formula is written twice: once marked as the array, then again
    /// with every other cell of the range.
    /// </summary>
    private static int WriteArrayFormula(CellWriter cells, XLWorksheet worksheet, Area range, Point point)
    {
        if (range.FirstPoint != point)
            return 0;

        cells.Write(point, array: true);
        var count = 1;
        foreach (var childCell in worksheet.Range(XLRangeAddress.FromSheetRange(worksheet, range)).Cells())
        {
            cells.Write(Point.FromAddress(childCell.Address), array: false);
            count++;
        }

        return count;
    }

    /// <summary>
    /// Writes the <c>c</c> elements as UTF-8 straight into the stream the part's writer writes to, byte
    /// for byte what the writer would have written.
    /// </summary>
    private sealed class CellWriter(XmlWriter xml, Stream output) : IDisposable
    {
        /// <summary>Room for one element: a reference, a sheet id and the markup around them.</summary>
        private const int MaxCellLength = 64;

        private byte[] _buffer = ArrayPool<byte>.Shared.Rent(Utf8SheetDataWriter.BufferSize);
        private byte[] _cellEnd = [];
        private byte[] _arrayCellEnd = [];
        private int _length;
        private bool _started;

        internal void StartSheet(uint sheetId)
        {
            var id = sheetId.ToString(CultureInfo.InvariantCulture);
            _cellEnd = Encoding.ASCII.GetBytes($"\" i=\"{id}\" />");
            _arrayCellEnd = Encoding.ASCII.GetBytes($"\" i=\"{id}\" a=\"1\" />");
        }

        internal void Write(Point point, bool array)
        {
            if (_buffer.Length - _length < MaxCellLength)
                WriteBuffer();

            var buffer = _buffer.AsSpan();
            var at = _length;
            "<c r=\""u8.CopyTo(buffer[at..]);
            at += 6;
            at += Utf8SheetDataWriter.WriteColumnLetters(buffer[at..], point.Column);
            point.Row.TryFormat(buffer[at..], out var digits, provider: CultureInfo.InvariantCulture);
            at += digits;
            var end = array ? _arrayCellEnd : _cellEnd;
            end.CopyTo(buffer[at..]);
            _length = at + end.Length;
        }

        internal void End()
        {
            if (_length > 0)
                WriteBuffer();
        }

        public void Dispose()
        {
            ArrayPool<byte>.Shared.Return(_buffer);
            _buffer = [];
        }

        private void WriteBuffer()
        {
            if (!_started)
            {
                // Closes the <calcChain> start tag and hands what the writer holds to the stream,
                // ahead of the first cell written here.
                xml.WriteString(string.Empty);
                xml.Flush();
                _started = true;
            }

            output.Write(_buffer, 0, _length);
            _length = 0;
        }
    }
}
