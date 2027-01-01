using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using XLibur.Excel;
using XLibur.Tests.Utils;

namespace XLibur.Tests.Excel.Tables;

/// <summary>
/// The totals of a table column while the totals row is off. The setters used to throw
/// <see cref="NullReferenceException"/>, and turning the row off and on again left its cells empty (#1580).
/// </summary>
public class HiddenTotalsRowTests
{
    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task TotalsSetWhileTheRowIsOffAreWrittenWhenItIsTurnedOn(bool isSaved)
    {
        using var created = CreateBook();
        var table = created.Worksheet("Sheet").Table("T");
        table.Field("a").TotalsRowLabel = "Total";
        table.Field("b").TotalsRowFunction = XLTotalsRowFunction.Sum;
        table.Field("c").TotalsRowFormulaA1 = "=MAX(C2:C3)+1";
        table.Field("d d").TotalsRowFormulaR1C1 = "SUM(R[-2]C:R[-1]C)";

        using var loaded = isSaved ? SaveAndLoad(created) : null;
        var ws = (loaded ?? created).Worksheet("Sheet");
        table = ws.Table("T");
        await Assert.That(table.ShowTotalsRow).IsFalse();
        await Assert.That(ws.Range("A4:D4").CellsUsed().Count()).IsEqualTo(0);
        await Assert.That(Totals(table)).IsEqualTo("None Total  | Sum  SUBTOTAL(109,[b]) | Custom  MAX(C2:C3)+1 | Custom  SUM(D2:D3)");
        await Assert.That(table.Field("d d").TotalsRowFormulaR1C1).IsEqualTo("SUM(R[-2]C:R[-1]C)");

        table.ShowTotalsRow = true;

        await Assert.That(Values(ws, "A4:D4")).IsEqualTo("Total,30,201,3000");
        await Assert.That(Totals(table)).IsEqualTo("None Total  | Sum  SUBTOTAL(109,[b]) | Custom  MAX(C2:C3)+1 | Custom  SUM(D2:D3)");
    }

    [Test]
    public async Task RowTurnedOffAndOnBringsItsTotalsBack()
    {
        using var wb = CreateBook();
        var ws = wb.Worksheet("Sheet");
        var table = ws.Table("T");
        table.ShowTotalsRow = true;
        table.Field("a").TotalsRowLabel = "Total";
        table.Field("b").TotalsRowFunction = XLTotalsRowFunction.Sum;
        table.Field("c").TotalsRowFormulaA1 = "MAX(C2:C3)+1";
        var expected = Totals(table);

        table.ShowTotalsRow = false;
        await Assert.That(ws.Range("A4:D4").CellsUsed().Count()).IsEqualTo(0);
        await Assert.That(Totals(table)).IsEqualTo(expected);

        table.ShowTotalsRow = true;
        await Assert.That(Totals(table)).IsEqualTo(expected);
        await Assert.That(Values(ws, "A4:D4")).IsEqualTo("Total,30,201,");
    }

    [Test]
    public async Task LastSettingWhileTheRowIsOffWins()
    {
        using var wb = CreateBook();
        var table = wb.Worksheet("Sheet").Table("T");
        table.ShowTotalsRow = true;
        table.Field("a").TotalsRowLabel = "Total";
        table.Field("b").TotalsRowFunction = XLTotalsRowFunction.Sum;
        table.Field("c").TotalsRowFormulaA1 = "1+1";
        table.Field("d d").TotalsRowFormulaA1 = "2+2";
        table.ShowTotalsRow = false;

        table.Field("a").TotalsRowFunction = XLTotalsRowFunction.Count;
        table.Field("b").TotalsRowLabel = "Label";
        table.Field("c").TotalsRowFunction = XLTotalsRowFunction.None;
        table.Field("d d").TotalsRowFormulaR1C1 = "";
        table.ShowTotalsRow = true;

        await Assert.That(Totals(table)).IsEqualTo("Count  SUBTOTAL(103,[a]) | None Label  | None   | Custom  ");
        await Assert.That(Values(wb.Worksheet("Sheet"), "A4:D4")).IsEqualTo("2,Label,,");
    }

    [Test]
    public async Task FunctionThatIsOffFollowsTheNamesOfItsTableAndColumn()
    {
        using var wb = CreateBook();
        var table = wb.Worksheet("Sheet").Table("T");
        table.Field("d d").TotalsRowFunction = XLTotalsRowFunction.Sum;

        table.Name = "Renamed";
        table.Field("d d").Name = "e e";
        table.ShowTotalsRow = true;

        await Assert.That(table.Worksheet.Cell("D4").FormulaA1).IsEqualTo("SUBTOTAL(109,Renamed[[e e]])");
        await Assert.That(table.Worksheet.Cell("D4").Value).IsEqualTo(3000);
    }

    /// <summary>A formula that is off changes as it does in a cell.</summary>
    public static IEnumerable<(string, Action<IXLWorksheet>)> FormulaChanges()
    {
        yield return ("nothing", _ => { });
        yield return ("insert rows above", ws => ws.Row(1).InsertRowsAbove(2));
        yield return ("insert a row in the table", ws => ws.Row(3).InsertRowsAbove(1));
        yield return ("insert a column", ws => ws.Column(1).InsertColumnsBefore(1));
        yield return ("delete a row", ws => ws.Row(2).Delete());
        yield return ("delete rows of the other sheet", ws => ws.Workbook.Worksheet("Other").Rows("1,3").Delete());
        yield return ("delete a column of the other sheet", ws => ws.Workbook.Worksheet("Other").Column(1).Delete());
        yield return ("rename the other sheet", ws => ws.Workbook.Worksheet("Other").Name = "New name");
        yield return ("delete the other sheet", ws => ws.Workbook.Worksheet("Other").Delete());
    }

    [Test]
    [MethodDataSource(nameof(FormulaChanges))]
    public async Task CustomFormulaThatIsOffChangesAsInACell(string name, Action<IXLWorksheet> change)
    {
        var formulas = new List<string>();
        foreach (var isOff in new[] { false, true })
        {
            using var wb = CreateBook();
            var ws = wb.Worksheet("Sheet");
            var table = ws.Table("T");
            table.ShowTotalsRow = true;
            table.Field("c").TotalsRowFormulaA1 = "SUM(C2:C3)+Other!B5+SUM(Sheet!B2:B3)+B4+A6";

            table.ShowTotalsRow = !isOff;
            change(ws);
            table.ShowTotalsRow = true;

            formulas.Add(table.Field("c").TotalsCell!.FormulaA1);
        }

        await Assert.That(formulas[1]).IsEqualTo(formulas[0]).Because(name);
    }

    [Test]
    public async Task CopiedSheetHasTheTotalsThatAreOff()
    {
        using var wb = CreateBook();
        var table = wb.Worksheet("Sheet").Table("T");
        table.Field("a").TotalsRowLabel = "Total";
        table.Field("c").TotalsRowFormulaA1 = "SUM(Sheet!C2:C3)+Other!B5";

        var copy = wb.Worksheet("Sheet").CopyTo("Copy").Tables.Single();
        copy.ShowTotalsRow = true;

        await Assert.That(copy.Field("a").TotalsCell!.Value).IsEqualTo("Total");
        await Assert.That(copy.Field("c").TotalsCell!.FormulaA1).IsEqualTo("SUM(Copy!C2:C3)+Other!B5");
        await Assert.That(table.Field("c").TotalsRowFormulaA1).IsEqualTo("SUM(Sheet!C2:C3)+Other!B5");
    }

    /// <summary>
    /// A total can refer to another cell of the totals row, which is not on the sheet while the row is off,
    /// and to a cell below the row, which moves when the row comes or goes.
    /// </summary>
    [Test]
    public async Task CustomFormulaKeepsItsReferencesToTheTotalsRow()
    {
        using var wb = CreateBook();
        var ws = wb.Worksheet("Sheet");
        ws.Cell("A4").Value = 5;
        var table = ws.Table("T");
        table.Field("b").TotalsRowFunction = XLTotalsRowFunction.Sum;
        table.Field("c").TotalsRowFormulaR1C1 = "RC[-1]*2";
        table.Field("d d").TotalsRowFormulaA1 = "C4+A5";

        table.ShowTotalsRow = true;
        await Assert.That(Values(ws, "A4:D5")).IsEqualTo(",30,60,65,5,,,");

        table.ShowTotalsRow = false;
        using var loaded = SaveAndLoad(wb);
        foreach (var sheet in new[] { ws, loaded.Worksheet("Sheet") })
        {
            await Assert.That(sheet.Cell("A4").Value).IsEqualTo(5);
            sheet.Table("T").ShowTotalsRow = true;
            await Assert.That(sheet.Cell("C4").FormulaA1).IsEqualTo("B4*2");
            await Assert.That(sheet.Cell("D4").FormulaA1).IsEqualTo("C4+A5");
            await Assert.That(Values(sheet, "A4:D5")).IsEqualTo(",30,60,65,5,,,");
        }
    }

    [Test]
    public async Task RowsAppendedWhileTheRowIsOffMoveTheReferencesToIt()
    {
        using var wb = CreateBook();
        var ws = wb.Worksheet("Sheet");
        var table = ws.Table("T");
        table.Field("b").TotalsRowFunction = XLTotalsRowFunction.Sum;
        table.Field("c").TotalsRowFormulaA1 = "B4*2";

        table.InsertRowsBelow(2);
        table.ShowTotalsRow = true;

        await Assert.That(ws.Cell("C6").FormulaA1).IsEqualTo("B6*2");
        await Assert.That(ws.Cell("C6").Value).IsEqualTo(60);
    }

    /// <summary>Only a file can have an array formula in a table, as XLibur refuses to create one there.</summary>
    [Test]
    public async Task ArrayFormulaThatIsOffStaysOne()
    {
        using var created = CreateBook();
        created.Worksheet("Sheet").Table("T").Field("c").TotalsRowFormulaA1 = "SUM(B2:B3*C2:C3)";
        using var stream = new MemoryStream();
        created.SaveAs(stream);
        stream.RewritePart("xl/tables/table1.xml", xml => xml.Replace("totalsRowFormula>SUM", "totalsRowFormula array=\"1\">SUM", StringComparison.Ordinal));
        stream.Position = 0;
        using var wb = new XLWorkbook(stream);

        using var loaded = SaveAndLoad(wb);
        foreach (var book in new[] { wb, loaded })
        {
            var sheet = book.Worksheet("Sheet");
            foreach (var _ in Enumerable.Range(0, 2))
            {
                sheet.Table("T").ShowTotalsRow = true;
                await Assert.That(sheet.Cell("C4").HasArrayFormula).IsTrue();
                await Assert.That(sheet.Cell("C4").Value).IsEqualTo(5000);
                sheet.Table("T").ShowTotalsRow = false;
            }
        }
    }

    [Test]
    public async Task ReplacedCustomFormulaIsForgotten()
    {
        using var wb = CreateBook();
        var table = wb.Worksheet("Sheet").Table("T");
        table.Field("a").TotalsRowFormulaA1 = "SUM(T[b])";
        table.Field("a").TotalsRowFunction = XLTotalsRowFunction.Sum;
        table.Field("c").TotalsRowFormulaA1 = "SUM(T[b])";
        table.Field("c").TotalsRowLabel = "Total";

        table.Field("b").Name = "new";

        await Assert.That(table.Field("a").TotalsRowFunction).IsEqualTo(XLTotalsRowFunction.Sum);
        table.Field("c").TotalsRowFunction = XLTotalsRowFunction.Custom;
        await Assert.That(table.Field("c").TotalsRowFormulaA1).IsEmpty();
    }

    /// <summary>The total is the only formula that uses the name, so it must not go with its sheet.</summary>
    [Test]
    public async Task NameOfADeletedSheetThatATotalUsesStays()
    {
        var formulas = new List<string>();
        foreach (var isOff in new[] { false, true })
        {
            using var wb = CreateBook();
            wb.Worksheet("Other").DefinedNames.Add("Local", "5+1");
            var table = wb.Worksheet("Sheet").Table("T");
            table.ShowTotalsRow = true;
            table.Field("c").TotalsRowFormulaA1 = "Other!Local*2";
            table.ShowTotalsRow = !isOff;

            wb.Worksheet("Other").Delete();
            table.ShowTotalsRow = true;

            formulas.Add(table.Field("c").TotalsCell!.FormulaA1 + " " + wb.DefinedNames.Count());
        }

        await Assert.That(formulas[1]).IsEqualTo(formulas[0]);
        await Assert.That(formulas[0]).EndsWith(" 1");
    }

    /// <summary>As in Excel, which keeps the total. The formula must not name a column the table does not have.</summary>
    [Test]
    public async Task CustomFormulaThatIsOffFollowsTheColumnItNames()
    {
        foreach (var isRenamed in new[] { false, true })
        {
            using var wb = CreateBook();
            var table = wb.Worksheet("Sheet").Table("T");
            table.Field("a").TotalsRowFormulaA1 = "SUM(T[b])";
            table.Field("c").TotalsRowFormulaA1 = "SUM(T[c])";
            table.Field("d d").TotalsRowFormulaA1 = "SUM(Else[b])&\"[b]\"";

            if (isRenamed)
                table.Field("b").Name = "new";
            else
                table.Field("b").Delete();

            await Assert.That(table.Field("a").TotalsRowFunction).IsEqualTo(XLTotalsRowFunction.Custom);
            await Assert.That(table.Field("a").TotalsRowFormulaA1).IsEqualTo(isRenamed ? "SUM(T[new])" : "SUM(#REF!)");
            await Assert.That(table.Field("c").TotalsRowFormulaA1).IsEqualTo("SUM(T[c])");
            await Assert.That(table.Field("d d").TotalsRowFormulaA1).IsEqualTo("SUM(Else[b])&\"[b]\"");
        }
    }

    [Test]
    public async Task TotalsThatAreOffAreInTheSavedTablePart()
    {
        using var wb = CreateBook();
        var table = wb.Worksheet("Sheet").Table("T");
        table.Field("a").TotalsRowLabel = "Total";
        table.Field("b").TotalsRowFunction = XLTotalsRowFunction.Sum;
        table.Field("c").TotalsRowFormulaA1 = "SEQUENCE(1)";
        using var stream = new MemoryStream();
        wb.SaveAs(stream);

        using var document = SpreadsheetDocument.Open(stream, false);
        var part = document.WorkbookPart!.WorksheetParts.SelectMany(p => p.TableDefinitionParts).Single().Table!;
        await Assert.That(part.TotalsRowCount).IsNull();
        await Assert.That(part.TotalsRowShown).IsNull();
        await Assert.That(part.OuterXml).Contains("totalsRowLabel=\"Total\"");
        await Assert.That(part.OuterXml).Contains("totalsRowFunction=\"sum\"");
        await Assert.That(part.OuterXml).Contains("_xlfn.SEQUENCE(1)</x:totalsRowFormula>");
        await Assert.That(new OpenXmlValidator().Validate(document).Select(e => e.Description)).IsEmpty();
    }

    /// <summary>What the caller took away does not come back from the loaded table part.</summary>
    [Test]
    public async Task TotalsRemovedAfterALoadAreNotSaved()
    {
        using var created = CreateBook();
        created.Worksheet("Sheet").Table("T").Field("b").TotalsRowFunction = XLTotalsRowFunction.Sum;
        using var loaded = SaveAndLoad(created);

        loaded.Worksheet("Sheet").Table("T").Field("b").TotalsRowFunction = XLTotalsRowFunction.None;

        using var again = SaveAndLoad(loaded);
        await Assert.That(again.Worksheet("Sheet").Table("T").Field("b").TotalsRowFunction).IsEqualTo(XLTotalsRowFunction.None);
    }

    private static XLWorkbook CreateBook()
    {
        var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet");
        ws.Cell("A1").InsertData(new object[]
        {
            new object[] { "a", "b", "c", "d d" },
            new object[] { 1, 10, 100, 1000 },
            new object[] { 2, 20, 200, 2000 },
        });
        ws.Range("A1:D3").CreateTable("T");
        wb.AddWorksheet("Other").Cell("B5").Value = 7;
        return wb;
    }

    private static XLWorkbook SaveAndLoad(XLWorkbook wb)
    {
        var stream = new MemoryStream();
        wb.SaveAs(stream);
        return new XLWorkbook(stream);
    }

    private static string Totals(IXLTable table)
        => string.Join(" | ", table.Fields.Select(f => $"{f.TotalsRowFunction} {f.TotalsRowLabel} {f.TotalsRowFormulaA1}"));

    private static string Values(IXLWorksheet ws, string range)
        => string.Join(",", ws.Range(range).Cells().Select(c => c.Value.ToString()));
}
