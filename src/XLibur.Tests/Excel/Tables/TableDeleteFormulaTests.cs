using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.Tables;

/// <summary>
/// The formulas that name a table that is deleted, or removed with its cells left, as in Excel (#1594).
/// The expected texts are the ones Excel 16 wrote for the same changes.
/// </summary>
public class TableDeleteFormulaTests
{
    /// <summary>Each formula, and what it is when the table is removed and its cells stay.</summary>
    private static readonly (string Formula, string Cells)[] Formulas =
    [
        ("SUM(Tab[b])", "SUM(Sheet!$C$4:$C$6)"),
        ("SUM(Tab[[b]:[c x]])", "SUM(Sheet!$C$4:$D$6)"),
        ("SUM(Tab[[c x]:[b]])", "SUM(Sheet!$C$4:$D$6)"),
        ("SUM(Tab[[#All],[b]])", "SUM(Sheet!$C$3:$C$6)"),
        ("COUNTA(Tab[#All])", "COUNTA(Sheet!$B$3:$E$6)"),
        ("SUM(Tab[#Data])", "SUM(Sheet!$B$4:$E$6)"),
        ("SUM(Tab[])", "SUM(Sheet!$B$4:$E$6)"),
        ("COUNTA(Tab[#Headers])", "COUNTA(Sheet!$B$3:$E$3)"),
        ("COUNTA(Tab[[#Headers],[b]])", "COUNTA(Sheet!$C$3)"),
        ("SUM(Tab[[#Headers],[#Data],[b]:[d]])", "SUM(Sheet!$C$3:$E$6)"),
        ("SUM(Tab[[#Data],[#Totals],[b]])", "SUM(Sheet!$C$4:$C$6)"),
        ("SUM(Tab[a],Tab[b])", "SUM(Sheet!$B$4:$B$6,Sheet!$C$4:$C$6)"),
        ("\"Tab[b]\"&SUM(Tab[b])", "\"Tab[b]\"&SUM(Sheet!$C$4:$C$6)"),
        ("LET(z,1,z+SUM(Tab[b]))", "_xlfn.LET(_xlpm.z,1,_xlpm.z+SUM(Sheet!$C$4:$C$6))"),
        ("SUM(Tab[a]:Tab[b])", "SUM(Sheet!$B$4:$B$6:Sheet!$C$4:$C$6)"),
        ("COUNT(Tab[a] Tab[#Data])", "COUNT(Sheet!$B$4:$B$6 Sheet!$B$4:$E$6)"),
        ("INDEX(Tab[b],2)", "INDEX(Sheet!$C$4:$C$6,2)"),
    ];

    [Test]
    public async Task RemovedTableLeavesTheCellsInTheFormulas()
    {
        using var wb = CreateBook();
        var before = Read(wb).Select(f => f.Value.ToString()).ToList();

        wb.Worksheet("Sheet").Tables.Remove("Tab");

        var after = Read(wb);
        await Assert.That(Lines(after.Select(f => f.Formula))).IsEqualTo(Lines(Formulas.Select(f => f.Cells)));
        await Assert.That(Lines(after.Select(f => f.Value.ToString()))).IsEqualTo(Lines(before));
        await Assert.That(wb.DefinedName("Total")!.RefersTo).IsEqualTo("SUM(Sheet!$C$4:$C$6)");
        await Assert.That(wb.Worksheet("Other").Cell("C1").Value).IsEqualTo(60);

        // The formulas follow the cells now, and not a new table with the old name.
        wb.Worksheet("Sheet").Cell("C4").Value = 110;
        wb.Worksheet("Sheet").Range("B3:E5").CreateTable("Tab");
        await Assert.That(wb.Worksheet("Other").Cell("A1").Value).IsEqualTo(160);
        await Assert.That(wb.Worksheet("Other").Cell("C1").Value).IsEqualTo(160);
        await Assert.That(wb.Worksheet("Other").Cell("C2").Value).IsEqualTo(161);
    }

    [Test]
    public async Task ReferenceWithoutBracketsBecomesTheDataRows()
    {
        using var wb = CreateBook();
        var cell = wb.Worksheet("Other").Cell("D1");
        cell.FormulaA1 = "ROWS(Tab)";

        wb.Worksheet("Sheet").Tables.Remove("Tab");

        await Assert.That(cell.FormulaA1).IsEqualTo("ROWS(Sheet!$B$4:$E$6)");
        await Assert.That(cell.Value).IsEqualTo(3);
    }

    /// <summary>A name that the formula itself defines is not the table.</summary>
    [Test]
    [Arguments("LET(Tab,1,Tab+1)", 2)]
    [Arguments("LAMBDA(Tab,Tab+1)(2)", 3)]
    public async Task VariableWithTheNameOfTheTableStays(string formula, int expected)
    {
        foreach (var keepsCells in new[] { false, true })
        {
            using var wb = CreateBook();
            var cell = wb.Worksheet("Other").Cell("D1");
            cell.FormulaA1 = formula;
            var stored = cell.FormulaA1;

            if (keepsCells)
                wb.Worksheet("Sheet").Tables.Remove("Tab");
            else
                wb.Worksheet("Sheet").Rows("3:6").Delete();

            await Assert.That(cell.FormulaA1).IsEqualTo(stored);
            await Assert.That(cell.Value).IsEqualTo(expected);
        }
    }

    /// <summary>The row stays relative, so the formula can still be filled down.</summary>
    [Test]
    public async Task ReferenceToTheRowOfTheFormulaKeepsARelativeRow()
    {
        using var wb = CreateBook("My Data");
        var ws = wb.Worksheet("My Data");
        var other = wb.Worksheet("Other");
        ws.Cell("E5").FormulaA1 = "[[#This Row],[b]]*2+SUM([a])";
        ws.Cell("D5").FormulaA1 = "SUM(Tab[[#This Row],[a]:[b]])";
        other.Cell("D4").FormulaA1 = "Tab[[#This Row],[b]]";
        other.Cell("D20").FormulaA1 = "Tab[[#This Row],[b]]";
        wb.DefinedNames.Add("RowValue", "Tab[[#This Row],[b]]");

        ws.Tables.Remove("Tab");

        await Assert.That(ws.Cell("E5").FormulaA1).IsEqualTo("'My Data'!$C5*2+SUM('My Data'!$B$4:$B$6)");
        await Assert.That(ws.Cell("E5").Value).IsEqualTo(46);
        await Assert.That(ws.Cell("D5").FormulaA1).IsEqualTo("SUM('My Data'!$B5:$C5)");
        await Assert.That(ws.Cell("D5").Value).IsEqualTo(22);
        await Assert.That(other.Cell("D4").FormulaA1).IsEqualTo("'My Data'!$C4");
        await Assert.That(wb.DefinedName("RowValue")!.RefersTo).IsEqualTo("'My Data'!$C1");

        // The row of this one has no row of the table, and its value stays an error.
        await Assert.That(other.Cell("D20").Value).IsEqualTo(XLError.IncompatibleValue);
    }

    [Test]
    public async Task ReferenceToARowTheTableDoesNotHaveStaysAnError()
    {
        using var wb = CreateBook();
        var other = wb.Worksheet("Other");
        other.Cell("D1").FormulaA1 = "SUM(Tab[#Totals])";
        other.Cell("D2").FormulaA1 = "SUM(Tab[nothing])";

        wb.Worksheet("Sheet").Tables.Remove("Tab");

        await Assert.That(other.Cell("D1").FormulaA1).IsEqualTo("SUM(#REF!)");
        await Assert.That(other.Cell("D2").FormulaA1).IsEqualTo("SUM(#REF!)");
    }

    [Test]
    public async Task TotalsOfARemovedTableKeepTheirValues()
    {
        using var wb = CreateBook();
        var ws = wb.Worksheet("Sheet");
        ws.Table("Tab").ShowTotalsRow = true;
        ws.Table("Tab").Field("b").TotalsRowFunction = XLTotalsRowFunction.Sum;
        wb.Worksheet("Other").Cell("D1").FormulaA1 = "Tab[[#Totals],[b]]";

        ws.Tables.Remove(0);

        await Assert.That(ws.Cell("C7").FormulaA1).IsEqualTo("SUBTOTAL(109,Sheet!$C$4:$C$6)");
        await Assert.That(wb.Worksheet("Other").Cell("D1").FormulaA1).IsEqualTo("Sheet!$C$7");
        await Assert.That(wb.Worksheet("Other").Cell("D1").Value).IsEqualTo(60);
    }

    /// <summary>No formula can read such a table, but it can be removed, and its header cells stay.</summary>
    [Test]
    public async Task TableWithTheSameHeaderTwiceCanBeRemoved()
    {
        using var wb = CreateBook();
        var ws = wb.Worksheet("Sheet");
        ws.Cell("H1").InsertData(new object[] { new object[] { "k", "k", 5 }, new object[] { 1, 2, 3 } });
        ws.Range("H1:J2").CreateTable("Twice");

        ws.Tables.Remove("Twice");

        await Assert.That(ws.Tables.Count()).IsEqualTo(1);
        await Assert.That(ws.Cell("J1").Value).IsEqualTo(5);
    }

    public static IEnumerable<Func<(string, Action<IXLWorksheet>)>> Deletes()
    {
        yield return () => ("table", ws => ws.Table("Tab").Delete(XLShiftDeletedCells.ShiftCellsUp));
        yield return () => ("table, left", ws => ws.Table("Tab").Delete(XLShiftDeletedCells.ShiftCellsLeft));
        yield return () => ("rows", ws => ws.Rows("3:6").Delete());
        yield return () => ("rows, many", ws => ws.Rows("2,3:6,9").Delete());
        yield return () => ("columns", ws => ws.Columns("B:E").Delete());
        yield return () => ("larger range", ws => ws.Range("A1:F8").Delete(XLShiftDeletedCells.ShiftCellsUp));
        yield return () => ("all rows", ws => ws.Rows().Delete());
        yield return () => ("all columns", ws => ws.Columns().Delete());
        yield return () => ("sheet", ws => ws.Delete());
    }

    [Test]
    [MethodDataSource(nameof(Deletes))]
    public async Task DeletedTableBreaksItsReferences(string name, Action<IXLWorksheet> delete)
    {
        using var wb = CreateBook();
        var other = wb.Worksheet("Other");
        other.Cell("F1").InsertData(new object[] { new object[] { "b" }, new object[] { 7 } });
        other.Range("F1:F2").CreateTable("Tab_2");
        other.Cell("D1").FormulaA1 = "SUM(Tab_2[b])+1";

        delete(wb.Worksheet("Sheet"));

        string[] expected =
        [
            "SUM(#REF!)", "SUM(#REF!)", "SUM(#REF!)", "SUM(#REF!)", "COUNTA(#REF!)", "SUM(#REF!)", "SUM(#REF!)",
            "COUNTA(#REF!)", "COUNTA(#REF!)", "SUM(#REF!)", "SUM(#REF!)", "SUM(#REF!,#REF!)", "\"Tab[b]\"&SUM(#REF!)",
            "_xlfn.LET(_xlpm.z,1,_xlpm.z+SUM(#REF!))", "SUM(#REF!:#REF!)", "COUNT(#REF! #REF!)", "INDEX(#REF!,2)",
        ];
        var formulas = Formulas.Select((_, i) => other.Cell(i + 1, 1).FormulaA1);
        await Assert.That(Lines(formulas)).IsEqualTo(Lines(expected)).Because(name);
        await Assert.That(other.Cell("A1").Value).IsEqualTo(XLError.CellReference);
        await Assert.That(wb.DefinedName("Total")!.RefersTo).IsEqualTo("SUM(#REF!)");
        await Assert.That(other.Cell("C1").Value).IsEqualTo(XLError.CellReference);
        await Assert.That(other.Cell("C2").Value).IsEqualTo(XLError.CellReference);
        await Assert.That(other.Cell("D1").FormulaA1).IsEqualTo("SUM(Tab_2[b])+1");
        await Assert.That(other.Cell("D1").Value).IsEqualTo(8);

        // A table added later under the old name is another table.
        other.Cell("H1").InsertData(new object[] { new object[] { "b" }, new object[] { 9 } });
        other.Range("H1:H2").CreateTable("Tab");
        await Assert.That(other.Cell("A1").Value).IsEqualTo(XLError.CellReference);
    }

    [Test]
    public async Task HiddenTotalOfAnotherTableChangesToo()
    {
        foreach (var keepsCells in new[] { false, true })
        {
            using var wb = CreateBook();
            var other = wb.Worksheet("Other");
            other.Cell("F1").InsertData(new object[] { new object[] { "k" }, new object[] { 7 } });
            var table = other.Range("F1:F2").CreateTable("Second");
            table.ShowTotalsRow = true;
            table.Field("k").TotalsRowFormulaA1 = "SUM(Tab[b])";
            table.ShowTotalsRow = false;

            if (keepsCells)
                wb.Worksheet("Sheet").Tables.Remove("Tab");
            else
                wb.Worksheet("Sheet").Delete();

            table.ShowTotalsRow = true;
            await Assert.That(other.Cell("F3").FormulaA1).IsEqualTo(keepsCells ? "SUM(Sheet!$C$4:$C$6)" : "SUM(#REF!)");
        }
    }

    /// <summary>Two sheets can have a table of one name here, and a formula means the first of them.</summary>
    [Test]
    public async Task TableThatTheNameDoesNotMeanLeavesOtherFormulasAlone()
    {
        foreach (var keepsCells in new[] { false, true })
        {
            using var wb = CreateBook();
            var copy = wb.Worksheet("Sheet").CopyTo("Copy");
            await Assert.That(copy.Tables.Single().Name).IsEqualTo("Tab");
            copy.Cell("E5").FormulaA1 = "SUM([b])";

            if (keepsCells)
                copy.Tables.Remove("Tab");
            else
                copy.Rows("3:6").Delete();

            await Assert.That(wb.Worksheet("Other").Cell("A1").FormulaA1).IsEqualTo("SUM(Tab[b])");
            await Assert.That(wb.Worksheet("Other").Cell("A1").Value).IsEqualTo(60);
            if (keepsCells)
                await Assert.That(copy.Cell("E5").FormulaA1).IsEqualTo("SUM(Copy!$C$4:$C$6)");
        }
    }

    [Test]
    public async Task PivotSourceBecomesTheCellsOfARemovedTable()
    {
        using var wb = CreateBook();
        var ws = wb.Worksheet("Sheet");
        var pivot = wb.AddWorksheet("Pivot").PivotTables.Add("P", wb.Worksheet("Pivot").Cell("A1"), ws.Table("Tab"));
        pivot.RowLabels.Add("a");
        pivot.Values.Add("b");

        ws.Tables.Remove("Tab");

        await Assert.That(pivot.PivotCache.SourceKind).IsEqualTo(XLPivotSourceKind.Range);
        await Assert.That(pivot.PivotCache.SourceRange!.RangeAddress.ToString()).IsEqualTo("B3:E6");
        pivot.PivotCache.Refresh();
    }

    private static XLWorkbook CreateBook(string sheet = "Sheet")
    {
        var wb = new XLWorkbook();
        var ws = wb.AddWorksheet(sheet);
        ws.Cell("B3").InsertData(new object[]
        {
            new object[] { "a", "b", "c x", "d" }, new object[] { 1, 10, 100, 1000 },
            new object[] { 2, 20, 200, 2000 }, new object[] { 3, 30, 300, 3000 },
        });
        ws.Range("B3:E6").CreateTable("Tab");

        var other = wb.AddWorksheet("Other");
        for (var i = 0; i < Formulas.Length; i++)
            other.Cell(i + 1, 1).FormulaA1 = Formulas[i].Formula;

        // Through a name, and through a cell. They have values before the change, so a stale one shows.
        wb.DefinedNames.Add("Total", "SUM(Tab[b])");
        other.Cell("C1").FormulaA1 = "Total";
        other.Cell("C2").FormulaA1 = "A1+1";
        foreach (var cell in other.CellsUsed())
            _ = cell.Value;

        return wb;
    }

    private static string Lines(IEnumerable<string> lines) => string.Join("\n", lines);

    private static List<(string Formula, XLCellValue Value)> Read(XLWorkbook wb)
        => Formulas.Select((_, i) => wb.Worksheet("Other").Cell(i + 1, 1)).Select(c => (c.FormulaA1, c.Value)).ToList();
}
