using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.Tables;

/// <summary>
/// The formulas that name a table follow a rename of the table or of a column, and a deleted column, as
/// in Excel (#1586, #1587). The expected texts are the ones Excel 16 wrote for the same changes.
/// </summary>
public class TableRenameFormulaTests
{
    private static readonly string[] Formulas =
    [
        "SUM(Tbl[b])", "SUM(Tbl[[b]:[c]])", "SUM(Tbl[[#All],[b]])", "SUM(Tbl[[a]:[b]])",
        "COUNTA(Tbl[[#Headers],[b]])", "SUM(Tbl[[#Headers],[#Data],[b]:[d]])", "SUM(Tbl[a],Tbl[b])",
        "\"Tbl[b]\"&SUM(Tbl[b])", "SUM(Tbl[[b]:[b]])", "SUM(Tbl[#Data])", "SUM(Tbl[[a]:[c]])",
    ];

    [Test]
    [Arguments("new", "[new]", "[new]")]
    [Arguments("n w", "[n w]", "[n w]")]
    [Arguments(" lead", "[[ lead]]", "[ lead]")]
    [Arguments("a:b", "[a:b]", "[a:b]")]
    [Arguments("x[1]#'@", "[x'[1']'#''@]", "[x'[1']'#''@]")]
    [Arguments("B", "[B]", "[B]")]
    public async Task FormulasFollowARenamedColumn(string name, string alone, string inList)
    {
        foreach (var throughHeader in new[] { false, true })
        {
            using var wb = CreateBook();
            var ws = wb.Worksheet("Sheet");
            if (throughHeader)
                ws.Cell("B1").Value = name;
            else
                ws.Table("Tbl").Field("b").Name = name;

            await Assert.That(ReadFormulas(wb)).IsEquivalentTo(new[]
            {
                $"SUM(Tbl{alone}) 30", $"SUM(Tbl[{inList}:[c]]) 330", $"SUM(Tbl[[#All],{inList}]) 30",
                $"SUM(Tbl[[a]:{inList}]) 33", $"COUNTA(Tbl[[#Headers],{inList}]) 1",
                $"SUM(Tbl[[#Headers],[#Data],{inList}:[d]]) 3330", $"SUM(Tbl[a],Tbl{alone}) 33",
                $"\"Tbl[b]\"&SUM(Tbl{alone}) Tbl[b]30", $"SUM(Tbl[{inList}:{inList}]) 30",
                "SUM(Tbl[#Data]) 3333", "SUM(Tbl[[a]:[c]]) 333",
            });
            await Assert.That(wb.DefinedName("Total")!.RefersTo).IsEqualTo($"SUM(Tbl[{inList}:[c]])");
        }
    }

    [Test]
    public async Task FormulasFollowARenamedTable()
    {
        const string name = "Renamed";
        using var wb = CreateBook();
        var other = wb.Worksheet("Other");
        other.Cell("B1").FormulaA1 = "ROWS(Tbl)";
        other.Cell("B2").FormulaA1 = "Tbl2[b]";

        wb.Worksheet("Sheet").Table("Tbl").Name = name;

        await Assert.That(ReadFormulas(wb)).IsEquivalentTo(new[]
        {
            $"SUM({name}[b]) 30", $"SUM({name}[[b]:[c]]) 330", $"SUM({name}[[#All],[b]]) 30", $"SUM({name}[[a]:[b]]) 33",
            $"COUNTA({name}[[#Headers],[b]]) 1", $"SUM({name}[[#Headers],[#Data],[b]:[d]]) 3330",
            $"SUM({name}[a],{name}[b]) 33", $"\"Tbl[b]\"&SUM({name}[b]) Tbl[b]30", $"SUM({name}[[b]:[b]]) 30",
            $"SUM({name}[#Data]) 3333", $"SUM({name}[[a]:[c]]) 333",
        });
        await Assert.That(other.Cell("B1").FormulaA1).IsEqualTo($"ROWS({name}[])");
        await Assert.That(other.Cell("B2").FormulaA1).IsEqualTo("Tbl2[b]");
        await Assert.That(wb.DefinedName("Total")!.RefersTo).IsEqualTo($"SUM({name}[[b]:[c]])");
    }

    public static IEnumerable<Func<(string, Action<IXLWorksheet>)>> ColumnDeletes()
    {
        yield return () => ("field", ws => ws.Table("Tbl").Field("b").Delete());
        yield return () => ("sheet column", ws => ws.Column("B").Delete());
        yield return () => ("sheet columns", ws => ws.Columns("B:B").Delete());
        yield return () => ("cells", ws => ws.Range("B1:B3").Delete(XLShiftDeletedCells.ShiftCellsLeft));
    }

    [Test]
    [MethodDataSource(nameof(ColumnDeletes))]
    public async Task ReferenceToADeletedColumnIsBroken(string name, Action<IXLWorksheet> delete)
    {
        using var wb = CreateBook();

        delete(wb.Worksheet("Sheet"));

        string[] expected =
        [
            "SUM(#REF!) #REF!", "SUM(#REF!) #REF!", "SUM(#REF!) #REF!", "SUM(#REF!) #REF!", "COUNTA(#REF!) 1",
            "SUM(#REF!) #REF!", "SUM(Tbl[a],#REF!) #REF!", "\"Tbl[b]\"&SUM(#REF!) #REF!", "SUM(#REF!) #REF!",
            "SUM(Tbl[#Data]) 3303", "SUM(Tbl[[a]:[c]]) 303",
        ];
        await Assert.That(ReadFormulas(wb)).IsEquivalentTo(expected).Because(name);
        await Assert.That(wb.DefinedName("Total")!.RefersTo).IsEqualTo("SUM(#REF!)");

        // A column added later under the old name is another column.
        wb.Worksheet("Sheet").Table("Tbl").Field("c").Name = "b";
        await Assert.That(wb.Worksheet("Other").Cell("A1").FormulaA1).IsEqualTo("SUM(#REF!)");
    }

    /// <summary>No cell has the name of the column then.</summary>
    [Test]
    public async Task ReferenceToADeletedColumnIsBrokenWithoutAHeaderRow()
    {
        using var wb = CreateBook();
        var ws = wb.Worksheet("Sheet");
        ws.Table("Tbl").ShowHeaderRow = false;

        ws.Column("B").Delete();

        await Assert.That(wb.Worksheet("Other").Cell("A1").FormulaA1).IsEqualTo("SUM(#REF!)");
        await Assert.That(wb.Worksheet("Other").Cell("A7").FormulaA1).IsEqualTo("SUM(Tbl[a],#REF!)");
    }

    [Test]
    public async Task ResizeBreaksTheReferencesToTheColumnsItLeavesOut()
    {
        using var wb = CreateBook();
        var ws = wb.Worksheet("Sheet");

        ws.Table("Tbl").Resize(ws.Range("A1:B3"));

        await Assert.That(ReadFormulas(wb)).IsEquivalentTo(new[]
        {
            "SUM(Tbl[b]) 30", "SUM(#REF!) #REF!", "SUM(Tbl[[#All],[b]]) 30", "SUM(Tbl[[a]:[b]]) 33",
            "COUNTA(Tbl[[#Headers],[b]]) 1", "SUM(#REF!) #REF!", "SUM(Tbl[a],Tbl[b]) 33",
            "\"Tbl[b]\"&SUM(Tbl[b]) Tbl[b]30", "SUM(Tbl[[b]:[b]]) 30", "SUM(Tbl[#Data]) 33", "SUM(#REF!) #REF!",
        });
    }

    /// <summary>The columns keep their place, and the cells of the new header row name them.</summary>
    [Test]
    public async Task ResizeToAnotherHeaderRowRenamesTheColumns()
    {
        using var wb = CreateBook();
        var ws = wb.Worksheet("Sheet");
        ws.Cell("A11").InsertData(new object[] { new object[] { "p", "q", "r", "s" }, new object[] { 5, 6, 7, 8 } });

        ws.Table("Tbl").Resize(ws.Range("A11:D12"));

        await Assert.That(wb.Worksheet("Other").Cell("A1").FormulaA1).IsEqualTo("SUM(Tbl[q])");
        await Assert.That(wb.Worksheet("Other").Cell("A1").Value).IsEqualTo(6);
    }

    /// <summary>The space between two references is the intersection operator.</summary>
    [Test]
    public async Task SpaceAfterAReferenceStays()
    {
        using var wb = CreateBook();
        var table = wb.Worksheet("Sheet").Table("Tbl");
        var cell = wb.Worksheet("Other").Cell("D1");
        cell.FormulaA1 = "SUM(Tbl[b] Tbl[[a]:[c]])";
        await Assert.That(cell.Value).IsEqualTo(30);

        table.Field("b").Name = "new";
        await Assert.That(cell.FormulaA1).IsEqualTo("SUM(Tbl[new] Tbl[[a]:[c]])");
        await Assert.That(cell.Value).IsEqualTo(30);

        table.Field("new").Delete();
        await Assert.That(cell.FormulaA1).IsEqualTo("SUM(#REF! Tbl[[a]:[c]])");
    }

    /// <summary>A column always has a name. The reference would otherwise become the whole table.</summary>
    [Test]
    public async Task EmptiedHeaderGetsAName()
    {
        using var wb = CreateBook();
        var ws = wb.Worksheet("Sheet");

        ws.Cell("B1").Value = Blank.Value;

        await Assert.That(ws.Cell("B1").GetText()).IsEqualTo("Column2");
        await Assert.That(wb.Worksheet("Other").Cell("A1").FormulaA1).IsEqualTo("SUM(Tbl[Column2])");
        await Assert.That(wb.Worksheet("Other").Cell("A1").Value).IsEqualTo(30);
    }

    /// <summary>A reference without a table name means the table its formula is in.</summary>
    [Test]
    public async Task ReferenceWithoutATableNameFollowsTheTableAroundIt()
    {
        using var wb = CreateBook();
        var ws = wb.Worksheet("Sheet");
        ws.Cell("F1").InsertData(new object[] { new object[] { "b", "k" }, new object[] { 7, 0 } });
        ws.Range("F1:G2").CreateTable("Second");
        ws.Cell("D2").FormulaA1 = "[[#This Row],[b]]*2";
        ws.Cell("G2").FormulaA1 = "[[#This Row],[b]]*2";

        ws.Table("Tbl").Field("b").Name = "new";

        await Assert.That(ws.Cell("D2").FormulaA1).IsEqualTo("[[#This Row],[new]]*2");
        await Assert.That(ws.Cell("D2").Value).IsEqualTo(20);
        await Assert.That(ws.Cell("G2").FormulaA1).IsEqualTo("[[#This Row],[b]]*2");

        // Excel reads such a name only after the name of the table.
        ws.Table("Tbl").Field("new").Name = "n w";
        await Assert.That(ws.Cell("D2").FormulaA1).IsEqualTo("Tbl[[#This Row],[n w]]*2");
        await Assert.That(ws.Cell("D2").Value).IsEqualTo(20);
    }

    /// <summary>Excel does not open a file whose total names a column that the table does not have.</summary>
    [Test]
    [Arguments("new", "SUBTOTAL(109,[new])")]
    [Arguments("n w", "SUBTOTAL(109,Tbl[[n w]])")]
    [Arguments("x[1]#'", "SUBTOTAL(109,[x'[1']'#''])")]
    public async Task VisibleTotalFollowsItsRenamedColumn(string name, string expected)
    {
        using var wb = CreateBook();
        var ws = wb.Worksheet("Sheet");
        var table = ws.Table("Tbl");
        table.ShowTotalsRow = true;
        table.Field("b").TotalsRowFunction = XLTotalsRowFunction.Sum;
        table.Field("c").TotalsRowFormulaA1 = "MAX([b])";
        ws.Cell("H1").FormulaA1 = "B4+1";
        await Assert.That(ws.Cell("H1").Value).IsEqualTo(31);

        ws.Cell("B1").Value = name;

        await Assert.That(ws.Cell("B4").FormulaA1).IsEqualTo(expected);
        await Assert.That(ws.Cell("B4").Value).IsEqualTo(30);
        await Assert.That(ws.Cell("C4").Value).IsEqualTo(20);
        await Assert.That(ws.Cell("H1").Value).IsEqualTo(31);

        using var stream = new MemoryStream();
        wb.SaveAs(stream);
        using var loaded = new XLWorkbook(stream);
        await Assert.That(loaded.Worksheet("Sheet").Table("Tbl").Field(name).TotalsRowFunction)
            .IsEqualTo(XLTotalsRowFunction.Sum);
        await Assert.That(loaded.Worksheet("Sheet").Cell("B4").FormulaA1).IsEqualTo(expected);
    }

    /// <summary>Two sheets can have a table of one name here, and a formula means the first of them.</summary>
    [Test]
    public async Task TableThatTheNameDoesNotMeanLeavesItsFormulasAlone()
    {
        using var wb = CreateBook();
        var copy = wb.Worksheet("Sheet").CopyTo("Copy");
        var table = copy.Tables.Single();
        copy.Cell("D2").FormulaA1 = "[b]";

        await Assert.That(table.Name).IsEqualTo("Tbl");
        table.Field("b").Name = "new";
        table.Name = "Second";

        await Assert.That(copy.Cell("D2").FormulaA1).IsEqualTo("[new]");
        await Assert.That(wb.Worksheet("Other").Cell("A1").FormulaA1).IsEqualTo("SUM(Tbl[b])");
        await Assert.That(wb.Worksheet("Other").Cell("A1").Value).IsEqualTo(30);
    }

    [Test]
    public async Task PivotCacheKeepsItsRenamedTable()
    {
        using var wb = CreateBook();
        var table = wb.Worksheet("Sheet").Table("Tbl");
        var pivot = wb.AddWorksheet("Pivot").PivotTables.Add("P", wb.Worksheet("Pivot").Cell("A1"), table);
        pivot.RowLabels.Add("a");
        pivot.Values.Add("b");

        table.Name = "Renamed";

        pivot.PivotCache.Refresh();
        using var stream = new MemoryStream();
        wb.SaveAs(stream);
        using var loaded = new XLWorkbook(stream);
        loaded.PivotCaches.Single().Refresh();
        await Assert.That(loaded.PivotCaches.Single().FieldNames).IsEquivalentTo(new[] { "a", "b", "c", "d" });
    }

    private static XLWorkbook CreateBook()
    {
        var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet");
        ws.Cell("A1").InsertData(new object[]
        {
            new object[] { "a", "b", "c", "d" }, new object[] { 1, 10, 100, 1000 }, new object[] { 2, 20, 200, 2000 },
        });
        ws.Range("A1:D3").CreateTable("Tbl");

        var other = wb.AddWorksheet("Other");
        for (var i = 0; i < Formulas.Length; i++)
            other.Cell(i + 1, 1).FormulaA1 = Formulas[i];

        // Through a name, and through a cell. They have values before the change, so a stale one shows.
        wb.DefinedNames.Add("Total", "SUM(Tbl[[b]:[c]])");
        other.Cell("C1").FormulaA1 = "Total";
        other.Cell("C2").FormulaA1 = "A1";
        foreach (var cell in other.CellsUsed())
            _ = cell.Value;

        return wb;
    }

    /// <summary>The formulas with their values, and a check that what reads them has the new value too.</summary>
    private static List<string> ReadFormulas(XLWorkbook wb)
    {
        var other = wb.Worksheet("Other");
        var indirect = (other.Cell("C1").Value, other.Cell("C2").Value);
        if (indirect != (other.Cell("A2").Value, other.Cell("A1").Value))
            throw new InvalidOperationException($"Stale values {indirect}.");

        return Formulas.Select((_, i) => other.Cell(i + 1, 1)).Select(c => $"{c.FormulaA1} {c.Value}").ToList();
    }
}
