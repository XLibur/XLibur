using System.Collections.Generic;
using XLibur.Excel.Coordinates;

namespace XLibur.Excel.IO.Binary;

/// <summary>Writes a table part of an .xlsx from one of an .xlsb.</summary>
internal static class BinaryTableConverter
{
    private static readonly string[] TotalsFunctions =
        ["none", "average", "count", "countNums", "max", "min", "sum", "stdDev", "var", "custom"];

    /// <summary>Reads what a formula needs of a table: its number, its name and the names of its columns.</summary>
    internal static void ReadDefinition(BinaryRecordReader reader, Dictionary<uint, BinaryTable> tables)
    {
        List<string>? columns = null;
        while (reader.Read())
        {
            var record = reader.Record;
            if (reader.Type == BinaryRecordType.BeginList)
            {
                var table = ReadTable(ref record);
                columns = [];
                tables[table.Id] = new BinaryTable(table.DisplayName ?? table.Name ?? "", columns);
            }
            else if (reader.Type == BinaryRecordType.BeginListCol)
            {
                var column = ReadColumn(ref record);
                columns?.Add(column.Caption ?? column.UniqueName ?? "");
            }
        }
    }

    internal static void Convert(BinaryRecordReader reader, BinaryXmlWriter xml, BinaryFormulaReader formulas)
    {
        var origin = new Point(1, 1);
        xml.StartRoot("table");
        while (reader.Read())
        {
            if (BinaryFilterConverter.TryConvert(reader, xml))
                continue;

            var record = reader.Record;
            switch (reader.Type)
            {
                case BinaryRecordType.BeginList:
                    var table = ReadTable(ref record);
                    origin = table.Range.FirstPoint;
                    WriteTable(xml, table);
                    break;
                case BinaryRecordType.BeginListCols:
                    xml.Open("tableColumns", BinaryRecordType.EndListCols);
                    xml.Attribute("count", record.UInt32());
                    break;
                case BinaryRecordType.BeginListCol:
                    xml.Open("tableColumn", BinaryRecordType.EndListCol);
                    WriteColumn(xml, ReadColumn(ref record));
                    break;
                case BinaryRecordType.EndListCols or BinaryRecordType.EndListCol:
                    xml.Close(reader.Type);
                    break;
                case BinaryRecordType.ListCCFmla:
                    WriteFormula("calculatedColumnFormula", ref record);
                    break;
                case BinaryRecordType.ListTrFmla:
                    WriteFormula("totalsRowFormula", ref record);
                    break;
                case BinaryRecordType.TableStyleClient:
                    var flags = record.UInt16();
                    xml.Start("tableStyleInfo");
                    xml.Attribute("name", record.NullableText());
                    xml.Attribute("showFirstColumn", flags & 1);
                    xml.Attribute("showLastColumn", (flags >> 1) & 1);
                    xml.Attribute("showRowStripes", (flags >> 2) & 1);
                    xml.Attribute("showColumnStripes", (flags >> 3) & 1);
                    xml.End();
                    break;
            }
        }

        xml.EndDocument();

        void WriteFormula(string element, ref BinaryRecord record)
        {
            var isArray = (record.Byte() & 2) != 0;
            if (formulas.Read(ref record, origin, hasRelativeSheetReferences: false) is not { } text)
                return;

            xml.Start(element);
            xml.Flag("array", isArray);
            xml.Text(text);
            xml.End();
        }
    }

    private static void WriteTable(BinaryXmlWriter xml, Table table)
    {
        xml.Attribute("id", table.Id);
        xml.Attribute("name", table.Name);
        xml.Attribute("displayName", table.DisplayName ?? table.Name);
        if (!string.IsNullOrEmpty(table.Comment))
            xml.Attribute("comment", table.Comment);

        xml.Attribute("ref", table.Range);
        if (table.HeaderRows != 1)
            xml.Attribute("headerRowCount", table.HeaderRows);
        if (table.TotalsRows != 0)
            xml.Attribute("totalsRowCount", table.TotalsRows);

        xml.Flag("totalsRowShown", (table.Flags & 1) != 0, defaultValue: true);
        xml.FormatIndex("headerRowDxfId", table.HeaderFormat);
        xml.FormatIndex("dataDxfId", table.DataFormat);
        xml.FormatIndex("totalsRowDxfId", table.TotalsFormat);
        xml.FormatIndex("headerRowBorderDxfId", table.HeaderBorderFormat);
        xml.FormatIndex("tableBorderDxfId", table.BorderFormat);
        xml.FormatIndex("totalsRowBorderDxfId", table.TotalsBorderFormat);
        xml.Attribute("headerRowCellStyle", table.HeaderStyle);
        xml.Attribute("dataCellStyle", table.DataStyle);
        xml.Attribute("totalsRowCellStyle", table.TotalsStyle);
    }

    private static void WriteColumn(BinaryXmlWriter xml, Column column)
    {
        xml.Attribute("id", column.Id);
        xml.Attribute("name", column.Caption ?? column.UniqueName);
        if (column.TotalsFunction != 0)
            xml.Attribute("totalsRowFunction", BinaryXmlWriter.NameOf(TotalsFunctions, column.TotalsFunction));

        xml.Attribute("totalsRowLabel", column.TotalsLabel);
        xml.FormatIndex("headerRowDxfId", column.HeaderFormat);
        xml.FormatIndex("dataDxfId", column.DataFormat);
        xml.FormatIndex("totalsRowDxfId", column.TotalsFormat);
        xml.Attribute("headerRowCellStyle", column.HeaderStyle);
        xml.Attribute("dataCellStyle", column.DataStyle);
        xml.Attribute("totalsRowCellStyle", column.TotalsStyle);
    }

    private static Table ReadTable(ref BinaryRecord record)
    {
        var range = record.Range();
        _ = record.UInt32();
        var id = record.UInt32();
        var headerRows = record.UInt32();
        var totalsRows = record.UInt32();
        var flags = record.UInt32();
        var headerFormat = record.UInt32();
        var dataFormat = record.UInt32();
        var totalsFormat = record.UInt32();
        var borderFormat = record.UInt32();
        var headerBorderFormat = record.UInt32();
        var totalsBorderFormat = record.UInt32();
        _ = record.UInt32();
        return new Table(range, id, headerRows, totalsRows, flags, headerFormat, dataFormat, totalsFormat, borderFormat,
            headerBorderFormat, totalsBorderFormat, record.NullableText(), record.NullableText(), record.NullableText(),
            record.NullableText(), record.NullableText(), record.NullableText());
    }

    private static Column ReadColumn(ref BinaryRecord record)
    {
        var id = record.UInt32();
        var function = record.UInt32();
        var headerFormat = record.UInt32();
        var dataFormat = record.UInt32();
        var totalsFormat = record.UInt32();
        _ = record.UInt32();
        return new Column(id, function, headerFormat, dataFormat, totalsFormat, record.NullableText(),
            record.NullableText(), record.NullableText(), record.NullableText(), record.NullableText(),
            record.NullableText());
    }

    private sealed record Table(
        Area Range, uint Id, uint HeaderRows, uint TotalsRows, uint Flags, uint HeaderFormat, uint DataFormat,
        uint TotalsFormat, uint BorderFormat, uint HeaderBorderFormat, uint TotalsBorderFormat, string? Name,
        string? DisplayName, string? Comment, string? HeaderStyle, string? DataStyle, string? TotalsStyle);

    private sealed record Column(
        uint Id, uint TotalsFunction, uint HeaderFormat, uint DataFormat, uint TotalsFormat, string? UniqueName,
        string? Caption, string? TotalsLabel, string? HeaderStyle, string? DataStyle, string? TotalsStyle);
}
