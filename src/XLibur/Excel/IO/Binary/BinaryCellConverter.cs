using System.Collections.Generic;
using System.Globalization;
using XLibur.Excel.Coordinates;

namespace XLibur.Excel.IO.Binary;

/// <summary>Writes the rows and the cells of a sheet.</summary>
/// <remarks>
/// The metadata of a cell comes before its record and the formula it shares with other cells comes
/// after, so a cell is kept until the next record that is not about it.
/// </remarks>
internal sealed class BinaryCellConverter(
    BinaryXmlWriter xml, BinaryFormulaReader formulas, BinaryMetadata metadata, IReadOnlyList<BinaryFont> fonts)
{
    private const double TwipsPerPoint = 20;

    /// <summary>For the cell that holds a shared formula the number of the formula in the XML.</summary>
    private readonly Dictionary<Point, int> _sharedFormulas = [];

    private bool _isInRow;
    private uint _row;

    /// <summary>The column of the next cell, when its record is a short one.</summary>
    private uint _nextColumn;

    /// <summary>The font descent of the next row, whose record comes before that of the row.</summary>
    private double? _nextDescent;

    private int? _nextMetadata;
    private int? _nextValueMetadata;
    private DataTable? _nextDataTable;
    private Cell? _cell;

    /// <summary>The height of a row that does not state one, in twips.</summary>
    internal int DefaultRowHeight { get; set; }

    /// <summary>Converts the current record when it is one of the cells. Returns false for any other.</summary>
    internal bool TryConvert(BinaryRecordReader reader)
    {
        var record = reader.Record;
        switch (reader.Type)
        {
            case BinaryRecordType.BeginSheetData:
                xml.Open("sheetData", BinaryRecordType.EndSheetData);
                return true;
            case BinaryRecordType.EndSheetData:
                EndRow();
                xml.Close(BinaryRecordType.EndSheetData);
                return true;
            case BinaryRecordType.RwDescent:
                _nextDescent = record.UInt16() / TwipsPerPoint;
                return true;
            case BinaryRecordType.RowHdr:
                EndRow();
                StartRow(ref record);
                return true;
            case BinaryRecordType.CellMeta:
                WriteCell();
                _nextMetadata = metadata.CellIndexOf(record.UInt32());
                return true;
            case BinaryRecordType.ValueMeta:
                WriteCell();
                _nextValueMetadata = metadata.ValueIndexOf(record.UInt32());
                return true;
            case BinaryRecordType.ShrFmla:
                ReadSharedFormula(ref record);
                return true;
            case BinaryRecordType.ArrFmla:
                ReadArrayFormula(ref record);
                return true;
            case BinaryRecordType.Table:
                ReadDataTable(ref record);
                return true;
            case BinaryRecordType.CellRString:
                WriteCell();
                WriteRichText(ref record);
                return true;
            case BinaryRecordType.CellBlank or BinaryRecordType.CellRk or BinaryRecordType.CellError
                or BinaryRecordType.CellBool or BinaryRecordType.CellReal or BinaryRecordType.CellSt
                or BinaryRecordType.CellIsst or BinaryRecordType.FmlaString or BinaryRecordType.FmlaNum
                or BinaryRecordType.FmlaBool or BinaryRecordType.FmlaError:
                WriteCell();
                _cell = ReadCell(reader.Type, record.UInt32(), ref record);
                return true;
            case BinaryRecordType.ShortBlank or BinaryRecordType.ShortRk or BinaryRecordType.ShortError
                or BinaryRecordType.ShortBool or BinaryRecordType.ShortReal or BinaryRecordType.ShortSt
                or BinaryRecordType.ShortIsst:
                WriteCell();
                _cell = ReadCell(FullType(reader.Type), _nextColumn, ref record);
                return true;
            default:
                return false;
        }
    }

    private void StartRow(ref BinaryRecord record)
    {
        const int customFormat = 0x4000;
        const int customHeight = 0x2000;
        const int hidden = 0x1000;
        const int collapsed = 0x0800;
        _row = record.UInt32();
        _nextColumn = 0;
        var number = record.CellAt(_row, 0).Row;
        var style = record.UInt32();
        var height = record.UInt16();
        var flags = record.UInt16();
        var hasPhonetic = (record.Byte() & 1) != 0;

        xml.Start("row");
        xml.Attribute("r", number);
        if ((flags & customFormat) != 0)
        {
            xml.Attribute("s", style);
            xml.Attribute("customFormat", 1);
        }

        if (height != DefaultRowHeight || (flags & customHeight) != 0)
            xml.Attribute("ht", height / TwipsPerPoint);

        if (_nextDescent is { } descent)
            xml.FontDescent(descent);

        _nextDescent = null;
        xml.Flag("hidden", (flags & hidden) != 0);
        xml.Flag("customHeight", (flags & customHeight) != 0);
        var level = (flags >> 8) & 7;
        if (level != 0)
            xml.Attribute("outlineLevel", level);

        xml.Flag("collapsed", (flags & collapsed) != 0);
        xml.Flag("thickTop", (flags & 1) != 0);
        xml.Flag("thickBot", (flags & 2) != 0);
        xml.Flag("ph", hasPhonetic);
        _isInRow = true;
    }

    private void EndRow()
    {
        WriteCell();
        if (_isInRow)
            xml.End();

        _isInRow = false;
    }

    private CellPlace ReadPlace(uint column, ref BinaryRecord record)
    {
        if (!_isInRow)
            throw record.Malformed("it holds a cell outside a row");

        var style = record.UInt32();
        _nextColumn = column + 1;
        var place = new CellPlace(record.CellAt(_row, column), style & 0xFFFFFF, (style & 0x1000000) != 0,
            _nextMetadata, _nextValueMetadata);
        _nextMetadata = null;
        _nextValueMetadata = null;
        return place;
    }

    private static int FullType(int shortType) => shortType switch
    {
        BinaryRecordType.ShortBlank => BinaryRecordType.CellBlank,
        BinaryRecordType.ShortRk => BinaryRecordType.CellRk,
        BinaryRecordType.ShortError => BinaryRecordType.CellError,
        BinaryRecordType.ShortBool => BinaryRecordType.CellBool,
        BinaryRecordType.ShortReal => BinaryRecordType.CellReal,
        BinaryRecordType.ShortSt => BinaryRecordType.CellSt,
        _ => BinaryRecordType.CellIsst,
    };

    private Cell ReadCell(int type, uint column, ref BinaryRecord record)
    {
        var place = ReadPlace(column, ref record);
        var position = place.Position;
        var (typeName, value) = type switch
        {
            BinaryRecordType.CellBlank => (null, null),
            BinaryRecordType.CellRk => (null, Number(record.RkNumber())),
            BinaryRecordType.CellReal or BinaryRecordType.FmlaNum => (null, Number(record.Double())),
            BinaryRecordType.CellBool or BinaryRecordType.FmlaBool => ("b", record.Byte() != 0 ? "1" : "0"),
            BinaryRecordType.CellError or BinaryRecordType.FmlaError => ("e", BinaryFormulaReader.ErrorText(record.Byte())),
            BinaryRecordType.CellIsst => ("s", record.UInt32().ToString(CultureInfo.InvariantCulture)),
            BinaryRecordType.CellSt => ("inlineStr", record.Text()),
            _ => ("str", (string?)record.Text()),
        };

        var cell = new Cell(place, typeName, value);
        if (_nextDataTable is { } table && table.Range.FirstPoint == position)
            cell.DataTable = table;

        _nextDataTable = null;
        if (type is BinaryRecordType.FmlaString or BinaryRecordType.FmlaNum or BinaryRecordType.FmlaBool
            or BinaryRecordType.FmlaError)
        {
            cell.IsAlwaysCalculated = (record.UInt16() & 2) != 0;
            if (!BinaryFormulaReader.IsPartOfOther(record, out var master))
                cell.Formula = formulas.Read(ref record, position, hasRelativeSheetReferences: false);
            else if (_sharedFormulas.TryGetValue(master, out var number))
                cell.SharedFormula = number;
            else
                cell.Master = master;
        }

        return cell;

        static string? Number(double value) => value.ToString("R", CultureInfo.InvariantCulture);
    }

    /// <summary>Reads the formula of a range of cells, whose first cell is the one just read.</summary>
    private void ReadSharedFormula(ref BinaryRecord record)
    {
        if (_cell is not { } cell)
            throw record.Malformed("it holds a shared formula without a cell");

        cell.FormulaRange = record.Range();
        cell.Formula = formulas.Read(ref record, cell.Position, hasRelativeSheetReferences: false);
        cell.SharedFormula = _sharedFormulas.Count;
        _sharedFormulas[cell.Master ?? cell.Position] = _sharedFormulas.Count;
    }

    private void ReadArrayFormula(ref BinaryRecord record)
    {
        if (_cell is not { } cell)
            throw record.Malformed("it holds an array formula without a cell");

        cell.FormulaRange = record.Range();
        cell.IsArrayAlwaysCalculated = (record.Byte() & 1) != 0;
        cell.Formula = formulas.Read(ref record, cell.Position, hasRelativeSheetReferences: false);
        cell.IsArray = true;
    }

    /// <summary>Reads the data table whose first cell is the next one.</summary>
    private void ReadDataTable(ref BinaryRecord record)
    {
        WriteCell();
        var range = record.Range();
        var inputs = record;
        _ = record.Bytes(16);
        var flags = record.Byte();
        var isFirstDeleted = (flags & 4) != 0;
        var hasSecond = (flags & 2) != 0 && (flags & 8) == 0;

        // An input cell that was deleted, or that the table does not have, may be any number.
        var first = ReadInput(ref inputs, !isFirstDeleted);
        var second = ReadInput(ref inputs, hasSecond);
        _nextDataTable = new DataTable(range, first, second, flags);

        static Point ReadInput(ref BinaryRecord record, bool isUsed)
        {
            if (isUsed)
                return record.Cell();

            _ = record.Bytes(8);
            return new Point(1, 1);
        }
    }

    private void WriteCell()
    {
        if (_cell is not { } cell)
            return;

        _cell = null;
        Start(cell.Place, cell.Type);
        WriteFormula(cell);
        if (cell.Type == "inlineStr")
        {
            xml.Start("is");
            xml.Element("t", cell.Value!);
            xml.End();
        }
        else if (cell.Value is not null)
        {
            xml.Element("v", cell.Value);
        }

        xml.End();
    }

    private void WriteRichText(ref BinaryRecord record)
    {
        Start(ReadPlace(record.UInt32(), ref record), "inlineStr");
        xml.Start("is");
        BinaryRichText.Write(ref record, xml, fonts);
        xml.End();
        xml.End();
    }

    private void Start(CellPlace place, string? type)
    {
        xml.Start("c");
        xml.Attribute("r", place.Position.ToString());
        if (place.Style != 0)
            xml.Attribute("s", place.Style);

        xml.Attribute("t", type);
        if (place.CellMetadata is { } cellMetadata)
            xml.Attribute("cm", cellMetadata);
        if (place.ValueMetadata is { } valueMetadata)
            xml.Attribute("vm", valueMetadata);

        xml.Flag("ph", place.HasPhonetic);
    }

    private void WriteFormula(Cell cell)
    {
        if (cell.Formula is null && cell.SharedFormula is null && cell.DataTable is null)
            return;

        xml.Start("f");
        if (cell.DataTable is { } table)
        {
            xml.Attribute("t", "dataTable");
            xml.Attribute("ref", table.Range);
            xml.Attribute("dt2D", table.IsTwoDimensional ? 1 : 0);
            xml.Attribute("dtr", table.IsRow ? 1 : 0);
            xml.Attribute("r1", table.First.ToString());
            if (table.IsTwoDimensional)
                xml.Attribute("r2", table.Second.ToString());

            xml.Flag("del1", table.IsFirstDeleted);
            xml.Flag("del2", table.IsSecondDeleted);
        }
        else if (cell.IsArray)
        {
            xml.Attribute("t", "array");
            xml.Flag("aca", cell.IsArrayAlwaysCalculated);
            xml.Attribute("ref", cell.FormulaRange!.Value);
        }
        else if (cell.SharedFormula is { } number)
        {
            xml.Attribute("t", "shared");
            if (cell.FormulaRange is { } range)
                xml.Attribute("ref", range);

            xml.Attribute("si", number);
        }

        xml.Flag("ca", cell.IsAlwaysCalculated);
        if (cell.Formula is { } text)
            xml.Text(text);

        xml.End();
    }

    private readonly record struct CellPlace(
        Point Position, uint Style, bool HasPhonetic, int? CellMetadata, int? ValueMetadata);

    private sealed class Cell(CellPlace place, string? type, string? value)
    {
        internal CellPlace Place { get; } = place;
        internal Point Position => Place.Position;
        internal string? Type { get; } = type;
        internal string? Value { get; } = value;
        internal bool IsAlwaysCalculated { get; set; }
        internal string? Formula { get; set; }
        internal Area? FormulaRange { get; set; }
        internal int? SharedFormula { get; set; }

        /// <summary>The cell that holds the formula of this one, until that formula is read.</summary>
        internal Point? Master { get; set; }

        internal bool IsArray { get; set; }
        internal bool IsArrayAlwaysCalculated { get; set; }
        internal DataTable? DataTable { get; set; }
    }

    private sealed record DataTable(Area Range, Point First, Point Second, int Flags)
    {
        internal bool IsRow => (Flags & 1) != 0;
        internal bool IsTwoDimensional => (Flags & 2) != 0;
        internal bool IsFirstDeleted => (Flags & 4) != 0;
        internal bool IsSecondDeleted => (Flags & 8) != 0;
    }
}
