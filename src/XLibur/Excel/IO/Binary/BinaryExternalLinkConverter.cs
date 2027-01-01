using System;
using System.Globalization;
using XLibur.Excel.Coordinates;
using XLibur.Extensions;

namespace XLibur.Excel.IO.Binary;

/// <summary>Writes an external link part of an .xlsx from one of an .xlsb.</summary>
internal static class BinaryExternalLinkConverter
{
    private const int Workbook = 0;
    private const int Dde = 1;

    /// <summary>Reads the names of the sheets and the defined names, which formulas name by number.</summary>
    internal static void ReadNames(BinaryRecordReader reader, BinaryLink link)
    {
        while (reader.Read())
        {
            var record = reader.Record;
            if (reader.Type == BinaryRecordType.SupTabs)
                link.SheetNames.AddRange(ReadSheetNames(ref record));
            else if (reader.Type == BinaryRecordType.SupNameStart)
                link.Names.Add(record.Text());
        }
    }

    internal static void Convert(BinaryRecordReader reader, BinaryXmlWriter xml, BinaryPartRelationships relationships)
    {
        string[] sheetNames = [];
        xml.StartRoot("externalLink");
        while (reader.Read())
        {
            var record = reader.Record;
            switch (reader.Type)
            {
                case BinaryRecordType.BeginSupBook when record.UInt16() is var kind and not Workbook:
                    StartSourceLink(kind, ref record, xml, relationships);
                    xml.EndDocument();
                    return;
                case BinaryRecordType.BeginSupBook:
                    xml.Start("externalBook");
                    record = reader.Record;
                    _ = record.UInt16();
                    WriteRelationship(xml, relationships, record.NullableText());
                    break;
                case BinaryRecordType.SupTabs:
                    sheetNames = ReadSheetNames(ref record);
                    xml.Start("sheetNames");
                    foreach (var name in sheetNames)
                    {
                        xml.Start("sheetName");
                        xml.Attribute("val", name);
                        xml.End();
                    }

                    xml.End();
                    break;
                case BinaryRecordType.SupNameStart:
                    ConvertNames(reader, xml, sheetNames);
                    if (reader.Type == BinaryRecordType.ExternTableStart)
                        ConvertTables(reader, xml);
                    break;
                case BinaryRecordType.ExternTableStart:
                    ConvertTables(reader, xml);
                    break;
            }
        }

        xml.EndDocument();
    }

    /// <summary>Writes a link to a DDE or OLE source, without its items, which are not read.</summary>
    private static void StartSourceLink(int kind, ref BinaryRecord record, BinaryXmlWriter xml, BinaryPartRelationships relationships)
    {
        xml.Start(kind == Dde ? "ddeLink" : "oleLink");
        var source = record.Text();
        var topic = record.NullableText() ?? "";
        if (kind == Dde)
        {
            xml.Attribute("ddeService", source);
            xml.Attribute("ddeTopic", topic);
        }
        else
        {
            WriteRelationship(xml, relationships, source);
            xml.Attribute("progId", topic);
        }
    }

    private static void WriteRelationship(BinaryXmlWriter xml, BinaryPartRelationships relationships, string? id)
    {
        if (relationships.Find(id) is { } found)
            xml.RelationshipId(found);
    }

    private static string[] ReadSheetNames(ref BinaryRecord record)
    {
        var names = new string[record.Count(itemLength: 4)];
        for (var i = 0; i < names.Length; i++)
            names[i] = record.Text();

        return names;
    }

    /// <summary>Writes the names from the current record on. Stops at the first cell table, if there is one.</summary>
    private static void ConvertNames(BinaryRecordReader reader, BinaryXmlWriter xml, string[] sheetNames)
    {
        xml.Start("definedNames");
        string? name = reader.Record.Text();
        string? formula = null;
        while (reader.Read() && reader.Type != BinaryRecordType.ExternTableStart)
        {
            var record = reader.Record;
            if (reader.Type == BinaryRecordType.SupNameFmla)
            {
                formula = ReadNameFormula(ref record, sheetNames);
            }
            else if (reader.Type == BinaryRecordType.SupNameStart)
            {
                WriteName();
                name = record.Text();
                formula = null;
            }
        }

        WriteName();
        xml.End();

        void WriteName()
        {
            xml.Start("definedName");
            xml.Attribute("name", name);
            xml.Attribute("refersTo", formula);
            xml.End();
        }
    }

    private static string? ReadNameFormula(ref BinaryRecord record, string[] sheetNames)
    {
        const int cell = 0x3A;
        const int area = 0x3B;
        if (record.UInt32() == 0)
            return null;

        var token = record.Byte();
        if (token is not (cell or area))
            return "=#REF!";

        var firstSheet = record.Int16();
        var lastSheet = record.Int16();
        if ((uint)firstSheet >= (uint)sheetNames.Length || (uint)lastSheet >= (uint)sheetNames.Length)
            return "=#REF!";

        var sheet = sheetNames[firstSheet].EscapeSheetName();
        if (firstSheet != lastSheet)
            sheet = $"'{sheetNames[firstSheet].Replace("'", "''")}:{sheetNames[lastSheet].Replace("'", "''")}'";

        var firstRow = record.UInt16();
        if (token == cell)
            return $"={sheet}!{Reference(firstRow, record.UInt16())}";

        var lastRow = record.UInt16();
        var firstColumn = record.UInt16();
        return $"={sheet}!{Reference(firstRow, firstColumn)}:{Reference(lastRow, record.UInt16())}";

        static string Reference(int row, int column)
        {
            var letters = XLHelper.GetColumnLetterFromNumber((column & 0x3FFF) + 1);
            var columnMark = (column & 0x4000) != 0 ? "" : "$";
            var rowMark = (column & 0x8000) != 0 ? "" : "$";
            return string.Create(CultureInfo.InvariantCulture, $"{columnMark}{letters}{rowMark}{row + 1}");
        }
    }

    /// <summary>Writes the values the workbook keeps of the other one, from the current record to the end.</summary>
    private static void ConvertTables(BinaryRecordReader reader, BinaryXmlWriter xml)
    {
        xml.Start("sheetDataSet");
        uint? row = null;
        do
        {
            var record = reader.Record;
            switch (reader.Type)
            {
                case BinaryRecordType.ExternTableStart:
                    xml.Open("sheetData", BinaryRecordType.ExternTableEnd);
                    xml.Attribute("sheetId", record.UInt32());
                    xml.Flag("refreshError", (record.Byte() & 1) != 0);
                    row = null;
                    break;
                case BinaryRecordType.ExternRowHdr:
                    EndRow();
                    row = record.UInt32();
                    xml.Start("row");
                    xml.Attribute("r", record.CellAt(row.Value, 0).Row);
                    break;
                case BinaryRecordType.ExternTableEnd:
                    EndRow();
                    xml.Close(BinaryRecordType.ExternTableEnd);
                    break;
                case BinaryRecordType.ExternCellReal or BinaryRecordType.ExternCellBool
                    or BinaryRecordType.ExternCellError or BinaryRecordType.ExternCellString when row is { } current:
                    var cell = record.CellAt(current, record.UInt32());
                    WriteCell(reader.Type, ref record, cell);
                    break;
            }
        } while (reader.Read());

        void EndRow()
        {
            if (row is not null)
                xml.End();

            row = null;
        }

        void WriteCell(int type, ref BinaryRecord record, Point cell)
        {
            var (typeName, value) = type switch
            {
                BinaryRecordType.ExternCellReal => (null, record.Double().ToString("R", CultureInfo.InvariantCulture)),
                BinaryRecordType.ExternCellBool => ("b", record.Byte() != 0 ? "1" : "0"),
                BinaryRecordType.ExternCellError => ("e", BinaryFormulaReader.ErrorText(record.Byte())),
                _ => ("str", record.NullableText() ?? ""),
            };
            xml.Start("cell");
            xml.Attribute("r", cell.ToString());
            xml.Attribute("t", typeName);
            xml.Element("v", value);
            xml.End();
        }
    }
}
