using System.Globalization;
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
    private const string Prefix = "x";

    internal static void GenerateContent(WorkbookPart workbookPart, XLWorkbook workbook, SaveContext context)
    {
        var part = workbookPart.CalculationChainPart
                   ?? workbookPart.AddNewPart<CalculationChainPart>(context.RelIdGenerator.GetNext(RelType.Workbook));

        // A root still loaded would be saved again by the SDK over what is written here.
        if (part.IsRootElementLoaded)
            part.UnloadRootElement();

        var cellCount = 0;
        using (var xml = PartXmlWriter.Create(part))
        {
            xml.WriteStartDocument();
            xml.WriteStartElement(Prefix, "calcChain", Main2006SsNs);

            var reference = new char[10];
            foreach (var worksheet in workbook.WorksheetsInternal)
            {
                var formulas = worksheet.Internals.CellsCollection.FormulaSlice;
                if (formulas.IsEmpty)
                    continue;

                var sheetId = worksheet.SheetId.ToString(CultureInfo.InvariantCulture);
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
                            cellCount += WriteArrayFormula(xml, reference, sheetId, worksheet, formula.Range, point);
                            break;
                        default:
                            WriteCell(xml, reference, point, sheetId, array: false);
                            cellCount++;
                            break;
                    }
                }
            }

            xml.WriteEndElement();
        }

        if (cellCount == 0)
            workbookPart.DeletePart(part);
    }

    /// <summary>
    /// The first cell of an array formula is written twice: once marked as the array, then again
    /// with every other cell of the range.
    /// </summary>
    private static int WriteArrayFormula(XmlWriter xml, char[] reference, string sheetId, XLWorksheet worksheet,
        Area range, Point point)
    {
        if (range.FirstPoint != point)
            return 0;

        WriteCell(xml, reference, point, sheetId, array: true);
        var count = 1;
        foreach (var childCell in worksheet.Range(XLRangeAddress.FromSheetRange(worksheet, range)).Cells())
        {
            WriteCell(xml, reference, Point.FromAddress(childCell.Address), sheetId, array: false);
            count++;
        }

        return count;
    }

    private static void WriteCell(XmlWriter xml, char[] reference, Point point, string sheetId, bool array)
    {
        xml.WriteStartElement(Prefix, "c", Main2006SsNs);
        xml.WriteStartAttribute("r");
        xml.WriteChars(reference, 0, point.Format(reference));
        xml.WriteEndAttribute();
        xml.WriteAttributeString("i", sheetId);
        if (array)
            xml.WriteAttributeString("a", "1");

        xml.WriteEndElement();
    }
}
