#nullable enable

using System.Collections.Generic;
using System.Data;
using XLibur.Excel;
using XLibur.Excel.Coordinates;
using System.Threading.Tasks;

namespace XLibur.Tests.Excel.CalcEngine;
/// <summary>
/// Test cases per <em>[MS-OI29500] 3.2.3.1.1 Structure References</em>.
/// </summary>
internal class StructuredReferenceTests
{
    public static IEnumerable<object[]> TestCases
    {
        get
        {
            // `table-name[]` refers to all cells in table-name except Header Row and Total Row.
            // `table-name[#Data]` refers to all table-name’s cells except Header Row and Total Row. It is equivalent to the form table-name[].
            yield return ["TableName[]", "E8:H10", "E8:H10"];
            yield return ["TableName[#Data]", "E8:H10", "E8:H10"];
            yield return ["tableName[]", "E8:H10", "E8:H10"];

            // table-name[#Headers] refers to all cells in table-name’s Header Row.
            yield return ["TableName[#Headers]", "E7:H7", "E7:H7"];

            // `table-name[#Total Row] refers to all cells in the table-name’s Total Row
            // No totals -> no area -> #REF!
            yield return ["TableName[#Totals]", "E11:H11", "#REF!"];

            // `table-name[#All]` refers to the entire table area. table-name[#All] is the union of
            // table-name[#Headers], table-name[#Data], and table-name[#Total Row]
            yield return ["TableName[#All]", "E7:H11", "E7:H10"];

            // table-name[column-name] refers to all cells in the column named column-name except
            // the cells from Header Row and Total Row.
            // table-name[[column-name]] refers to all cells in the column named column-name except
            // the cells from Header Row and Total Row.
            // table-name[[#Data],[column-name]] is equivalent to table-name[column-name]
            yield return ["TableName[Second]", "F8:F10", "F8:F10"];
            yield return ["TableName[second]", "F8:F10", "F8:F10"];
            yield return ["TableName[[Second]]", "F8:F10", "F8:F10"];
            yield return ["TableName[[#Data],[Second]]", "F8:F10", "F8:F10"];

            // table-name[[column-name1]:[column-name2]] refers to all cells from column named column-name1
            // through column named column-name2 except the cells from Header Row and Total Row.
            yield return ["TableName[[Second]:[Fourth]]", "F8:H10", "F8:H10"];
            yield return ["TableName[[Fourth]:[Second]]", "F8:H10", "F8:H10"];
            yield return ["tableName[[second]:[fourth]]", "F8:H10", "F8:H10"];

            // table-name[[keyword],[column-name]], where keyword is one of #Headers, #Total Row, #Data, #All,
            // refers to the intersection of the area defined by table-name[keyword] and all cells from the column
            // named column-name.
            yield return ["TableName[[#Headers],[Second]]", "F7:F7", "F7:F7"];
            yield return ["TableName[[#Totals],[Second]]", "F11:F11", "#REF!"];
            yield return ["TableName[[#Data],[Second]]", "F8:F10", "F8:F10"];
            yield return ["TableName[[#All],[Second]]", "F7:F11", "F7:F10"];

            // table-name[[keyword],[column-name1]:[column-name2]], where keyword is one of #Headers, #Total
            // Row, #Data, #All, refers to the intersection of the area defined by table-name[keyword] and all cells
            // from the table from column named column - name1 through column named column-name2.
            yield return ["TableName[[#Headers],[Second]:[Fourth]]", "F7:H7", "F7:H7"];
            yield return ["TableName[[#Totals],[Second]:[Fourth]]", "F11:H11", "#REF!"];
            yield return ["TableName[[#Data],[Second]:[Fourth]]", "F8:H10", "F8:H10"];
            yield return ["TableName[[#All],[Second]:[Fourth]]", "F7:H11", "F7:H10"];

            // table-name[[#Headers],[#Data],[column-name]] is the union of table-name[[#Headers],[column-name]]
            // and table-name[[#Data],[column-name]]
            yield return ["TableName[[#Headers],[#Data],[Third]]", "G7:G10", "G7:G10"];

            // table-name[[#Headers],[#Data],[column-name]] is the union of table-name[[#Headers],[column-name]]
            // and table-name[[#Data],[column-name]]
            yield return ["TableName[[#Data],[#Totals],[Third]]", "G8:G11", "G8:G10"];

            // table-name[[#Headers],[#Data],[column-name1]:[column-name2]] is the union of
            // table-name[[#Headers], [column-name1]:[column-name2]] and table-name[[#Data],
            // [column-name1]:[column - name2]]
            yield return ["TableName[[#Headers],[#Data],[Third]:[Fourth]]", "G7:H10", "G7:H10"];
            yield return ["TableName[[#Headers],[#Data],[Fourth]:[Third]]", "G7:H10", "G7:H10"];

            // table-name[[#Data],[#Total Row], [column-name1]:[column-name2]] is the union of
            // table-name[[#Data], [column-name1]:[column-name2]] and table-name[[#Total Row],
            // [column-name1]:[column-name2]]
            yield return ["TableName[[#Data],[#Totals],[Second]:[Third]]", "F8:G11", "F8:G10"];
            yield return ["TableName[[#Data],[#Totals],[Third]:[Second]]", "F8:G11", "F8:G10"];

            // Incorrect name of table or column returns #REF!
            yield return ["WrongName[]", "#REF!", "#REF!"];
            yield return ["TableName[[NonExistentCol]]", "#REF!", "#REF!"];
            yield return ["TableName[[First]:[NonExistentCol]]", "#REF!", "#REF!"];
            yield return ["TableName[[NonExistentCol]:[Fourth]]", "#REF!", "#REF!"];
            yield return ["TableName[[NonExistent1]:[NonExistent2]]", "#REF!", "#REF!"];
        }
    }

    [Test]
    [MethodDataSource(nameof(TestCases))]
    public async Task Structured_reference_is_resolved_to_reference(
        string structuredReference,
        string expectedWithTotals,
        string expectedWithoutTotals)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();

        var table = Add4X3Table(ws, "E7");
        table.ShowTotalsRow = true;

        await AssertRange(structuredReference, expectedWithTotals, ws);

        table.ShowTotalsRow = false;
        await AssertRange(structuredReference, expectedWithoutTotals, ws);
    }

    [Test]
    public async Task This_row_of_column_of_table_reference()
    {
        // table-name[[#This Row],[column-name]] refers to the cell in the intersection of table-name[column-
        // name] and the current row; for example, the row of the cell that contains the formula with the
        // structure reference. table-name[[#This Row],[column-name1]:[column-name2]]refers to the cells in
        // the intersection of table-name[[column - name]:[column - name2]] and the current row; for example,
        // the row of the cell that contains the formula with such structure reference.These two forms allow
        //formulas to perform implicit intersection using structure references.
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();

        Add4X3Table(ws, "E7");

        const string columnFormula = "TableName[[#This Row],[Second]]";
        await AssertRange(columnFormula, "F8:F8", ws, "D8");
        await AssertRange(columnFormula, "F10:F10", ws, "D10");

        const string columnsFormula = "TableName[[#This Row],[Second]:[Third]]";
        await AssertRange(columnsFormula, "F8:G8", ws, "D8");
        await AssertRange(columnsFormula, "F10:G10", ws, "D10");
    }

    [Test]
    [Arguments("TableName[[#This Row],[Second]]")]
    [Arguments("TableName[[#This Row],[Second]:[Fourth]]")]
    [Arguments("TableName[[#This Row],[Fourth]:[Second]]")]
    public async Task This_row_outside_data_area_of_table_reference(string formula)
    {
        // table-name[[#This Row],[column-name]] and table-name[[#This Row],[column-name1]:[column-name2]]
        // return #VALUE! when the row is not in data range of rows.
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();

        var table = Add4X3Table(ws, "E7");
        table.ShowTotalsRow = true;

        // Right above header row
        await Assert.That(ws.Evaluate(formula, "D6")).IsEqualTo(XLError.IncompatibleValue);

        // Header row
        await Assert.That(ws.Evaluate(formula, "D7")).IsEqualTo(XLError.IncompatibleValue);

        // Whether there is a totals row or not, the result is #VALUE!
        await Assert.That(ws.Evaluate(formula, "D11")).IsEqualTo(XLError.IncompatibleValue);

        table.ShowTotalsRow = false;
        await Assert.That(ws.Evaluate(formula, "D11")).IsEqualTo(XLError.IncompatibleValue);
    }

    /// <summary>
    /// A table name is workbook scoped, so a structured reference can be used from a sheet other
    /// than the one holding the table. It must resolve to the table's own sheet rather than to
    /// the same coordinates on the referencing sheet.
    /// </summary>
    [Test]
    public async Task Structured_reference_resolves_on_the_sheet_owning_the_table()
    {
        using var wb = new XLWorkbook();
        var data = wb.AddWorksheet("Data");
        var report = wb.AddWorksheet("Report");

        // Table at E7:H11 on Data, the `Second` column holding 10, 20, 30 in F8:F10.
        Add4X3Table(data, "E7");

        await Assert.That(report.Evaluate("SUM(TableName[Second])")).IsEqualTo(60.0);
        await Assert.That(report.Evaluate("COUNTA(TableName[#Headers])")).IsEqualTo(4.0);
    }

    private static IXLTable Add4X3Table(IXLWorksheet ws, string origin)
    {
        var dt = new DataTable("TableName");
        dt.Columns.AddRange([
            new DataColumn("First", typeof(int)),
            new DataColumn("Second", typeof(int)),
            new DataColumn("Third", typeof(int)),
            new DataColumn("Fourth", typeof(int))
        ]);

        for (var i = 1; i <= 3; ++i)
        {
            var row = dt.NewRow();
            row["First"] = i;
            row["Second"] = i * 10;
            row["Third"] = i * 100;
            row["Fourth"] = i * 1000;
            dt.Rows.Add(row);
        }

        var table = ws.Cell(origin).InsertTable(dt, "TableName")!;
        table.SetShowTotalsRow(true);
        return table;
    }

    /// <summary>
    /// Without a header row, the first row of the table is data. It used to be left out, as a header is.
    /// </summary>
    [Test]
    [Arguments("T[]", "F2:G3")]
    [Arguments("T[v]", "F2:F3")]
    [Arguments("T[#Data]", "F2:G3")]
    [Arguments("T[#All]", "F2:G4")]
    [Arguments("T[#Headers]", "#REF!")]
    [Arguments("T[[#Headers],[#Data],[v]]", "F2:F3")]
    [Arguments("T[[#Data],[#Totals],[v]]", "F2:F4")]
    [Arguments("T[[#This Row],[v]]", "F2:F2")]
    public async Task Table_without_a_header_row(string structuredReference, string expectedArea)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("F1").InsertTable(new[] { new { v = 1, w = 2 }, new { v = 3, w = 4 } }, "T", true);
        var table = ws.Table("T");
        table.ShowHeaderRow = false;
        table.ShowTotalsRow = true;

        await AssertRange(structuredReference, expectedArea, ws, "A2");
    }

    private static async Task AssertRange(string structureReference, string expectedArea, IXLWorksheet ws, string? formulaAddress = null)
    {
        if (expectedArea == "#REF!")
        {
            await Assert.That(ws.Evaluate(structureReference, formulaAddress)).IsEqualTo(XLError.CellReference);
            return;
        }

        var expected = Area.Parse(expectedArea);
        await Assert.That(ws.Evaluate($"COLUMN({structureReference})", formulaAddress)).IsEqualTo(expected.LeftColumn);
        await Assert.That(ws.Evaluate($"ROW({structureReference})", formulaAddress)).IsEqualTo(expected.TopRow);
        await Assert.That(ws.Evaluate($"ROWS({structureReference})", formulaAddress)).IsEqualTo(expected.Height);
        await Assert.That(ws.Evaluate($"COLUMNS({structureReference})", formulaAddress)).IsEqualTo(expected.Width);
    }
}
