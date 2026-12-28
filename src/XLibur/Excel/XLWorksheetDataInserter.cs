using System;
using System.Collections.Generic;
using System.Linq;
using XLibur.Excel.Coordinates;
using XLibur.Excel.InsertData;
using XLibur.Excel.Tables;

namespace XLibur.Excel;

/// <summary>
/// Handles data and table insertion operations for a worksheet.
/// </summary>
internal sealed class XLWorksheetDataInserter(XLWorksheet worksheet)
{
    public IXLTable InsertTable(Point origin, IInsertDataReader reader, string? tableName, bool createTable, bool addHeadings, bool transpose)
    {
        if (createTable && worksheet.Tables.Any<XLTable>(t => t.Area.Contains(origin)))
            throw new InvalidOperationException($"This cell '{origin}' is already part of a table.");

        var range = InsertData(origin, reader, addHeadings, transpose);

        if (createTable)
            // Create a table and save it in the file
            return tableName == null ? range.CreateTable() : range.CreateTable(tableName);
        // Create a table but keep it in memory. Saved file will contain only "raw" data and column headers
        return tableName == null ? range.AsTable() : range.AsTable(tableName);
    }

    public XLRange InsertData(Point origin, IInsertDataReader reader, bool addHeadings, bool transpose)
    {
        var rows = PrepareRows(reader, addHeadings, transpose);
        // A transposed row holds a value of each record, and is already as wide as there are records.
        var minimumWidth = transpose ? 0 : reader.GetPropertiesCount();

        var valueSlice = worksheet.Internals.CellsCollection.ValueSlice;
        var styleSlice = worksheet.Internals.CellsCollection.StyleSlice;
        var formulaSlice = worksheet.Internals.CellsCollection.FormulaSlice;

        List<Area>? writtenAreas = null;
        if (formulaSlice.MayHoldMultiCellArray || formulaSlice.MayHoldDynamicArray)
        {
            // The data has to be read to know which cells it takes, and the reader gives it only once.
            var rowList = rows.Select(row => row.ToList()).ToList();
            writtenAreas = AreasOf(rowList, origin, minimumWidth);
            XLArrayFormulaPartGuard.RemoveWholeArrays(worksheet, writtenAreas);
            rows = rowList;
        }

        var rowBuffer = new List<XLCellValue>();
        var maximumColumn = origin.Column;
        var rowNumber = origin.Row;
        foreach (var row in rows)
        {
            rowBuffer.AddRange(row);

            for (var i = rowBuffer.Count; i < minimumWidth; ++i)
                rowBuffer.Add(Blank.Value);

            maximumColumn = Math.Max(origin.Column + rowBuffer.Count - 1, maximumColumn);
            if (maximumColumn > XLHelper.MaxColumnNumber || rowNumber > XLHelper.MaxRowNumber)
                throw new ArgumentException("Data would write out of the sheet.");

            WriteRow(rowBuffer, rowNumber, origin.Column, valueSlice, styleSlice, formulaSlice);

            rowBuffer.Clear();
            rowNumber++;
        }

        var lastRow = Math.Max(rowNumber - 1, origin.Row);
        var insertedArea = new Area(origin, new Point(lastRow, maximumColumn));

        foreach (var table in worksheet.Tables)
            table.RefreshFieldsFromCells(insertedArea);

        var engine = worksheet.Workbook.CalcEngine;
        if (writtenAreas is null)
            engine.MarkDirty(worksheet, insertedArea);
        else
            writtenAreas.ForEach(area => engine.OnCellsWritten(worksheet, area));

        return worksheet.Range(
            insertedArea.FirstPoint.Row,
            insertedArea.FirstPoint.Column,
            insertedArea.LastPoint.Row,
            insertedArea.LastPoint.Column);
    }

    /// <summary>
    /// The cells each row of the data is written to. What does not fit in the sheet is left out.
    /// </summary>
    private static List<Area> AreasOf(List<List<XLCellValue>> rows, Point origin, int minimumWidth)
    {
        var areas = new List<Area>(rows.Count);
        for (var i = 0; i < rows.Count && origin.Row + i <= XLHelper.MaxRowNumber; i++)
        {
            var width = Math.Max(rows[i].Count, minimumWidth);
            if (width == 0)
                continue;

            var row = origin.Row + i;
            var lastColumn = Math.Min(origin.Column + width - 1, XLHelper.MaxColumnNumber);

            // Rows of the same width make one area.
            if (areas.Count > 0 && areas[^1].BottomRow == row - 1 && areas[^1].RightColumn == lastColumn)
                areas[^1] = areas[^1].ExtendBelow(1);
            else
                areas.Add(new Area(row, origin.Column, row, lastColumn));
        }

        return areas;
    }

    private static IEnumerable<IEnumerable<XLCellValue>> PrepareRows(IInsertDataReader reader, bool addHeadings, bool transpose)
    {
        var rows = reader.GetRecords();
        var propCount = reader.GetPropertiesCount();
        if (addHeadings)
        {
            var headings = new XLCellValue[propCount];
            for (var i = 0; i < propCount; i++)
                headings[i] = reader.GetPropertyName(i);

            rows = new[] { headings }.Concat(rows);
        }

        if (transpose)
            rows = TransposeJaggedArray(rows);

        return rows;
    }

    private void WriteRow(List<XLCellValue> rowBuffer, int rowNumber, int startColumn,
        ValueSlice valueSlice, Slice<XLStyleValue?> styleSlice, FormulaSlice formulaSlice)
    {
        var column = startColumn;
        foreach (var t in rowBuffer)
        {
            var value = t;
            var point = new Point(rowNumber, column);
            var modifiedStyle = worksheet.GetStyleForValue(value, point);
            if (modifiedStyle is not null)
            {
                StripQuotePrefix(ref value);
                styleSlice.Set(point, modifiedStyle);
            }

            // The value takes the place of a formula, as one set through XLCell.Value does. A formula
            // left here would write its own value over the inserted one (#1566). The text of a
            // formula's result is inline, and the text of a value is not.
            bool? inline = null;
            if (formulaSlice.IsUsed(point))
            {
                formulaSlice.Set(point, null);
                inline = false;
            }

            valueSlice.SetCellValue(point, value.ZeroIfSubnormal(), inline);
            column++;
        }
    }

    /// <summary>
    /// Drops the leading apostrophe of a text value whose style was modified for it.
    /// </summary>
    private static void StripQuotePrefix(ref XLCellValue value)
    {
        if (!value.IsText)
            return;

        var text = value.GetText();
        if (text.Length > 0 && text[0] == '\'')
            value = text.Substring(1);
    }

    /// <summary>
    /// Turns records into rows of one value of each record. A record without that value gives a blank.
    /// </summary>
    // Rather memory inefficient, but the original code also materialized
    // data through Linq/required multiple enumerations.
    private static List<List<XLCellValue>> TransposeJaggedArray(IEnumerable<IEnumerable<XLCellValue>> enumerable)
    {
        var destination = new List<List<XLCellValue>>();

        var sourceRow = 1;
        foreach (var row in enumerable)
        {
            var sourceColumn = 1;
            foreach (var sourceValue in row)
            {
                // The original has `sourceValue` at [sourceRow, sourceColumn]
                var destinationRowCount = destination.Count;
                if (sourceColumn > destinationRowCount)
                    destination.Add([]);

                // There can be jagged arrays and the destination can have spaces between columns.
                var destinationRow = destination[sourceColumn - 1];
                while (destinationRow.Count < sourceRow - 1)
                    destinationRow.Add(Blank.Value);

                destinationRow.Add(sourceValue);
                sourceColumn++;
            }

            sourceRow++;
        }

        var recordCount = sourceRow - 1;
        foreach (var destinationRow in destination)
        {
            while (destinationRow.Count < recordCount)
                destinationRow.Add(Blank.Value);
        }

        return destination;
    }
}
