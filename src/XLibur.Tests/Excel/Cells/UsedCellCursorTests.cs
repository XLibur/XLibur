using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using XLibur.Excel;
using XLibur.Excel.Coordinates;

namespace XLibur.Tests.Excel.Cells;

public class UsedCellCursorTests
{
    [Test]
    [Arguments(1)]
    [Arguments(2)]
    [Arguments(3)]
    public async Task It_visits_the_cells_the_slices_enumerator_visits_and_holds_what_a_lookup_returns(int seed)
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet("S");
        Fill(ws, new Random(seed));
        var cells = ws.Internals.CellsCollection;

        var expected = new List<Point>();
        var enumerator = new XLCellsCollection.SlicesEnumerator(Area.Full, cells);
        while (enumerator.MoveNext())
            expected.Add(enumerator.Current);

        var visited = new List<Point>();
        var different = new List<Point>();
        var cursor = new UsedCellCursor(cells, Area.Full);
        while (cursor.MoveNext())
        {
            visited.Add(cursor.Point);
            if (!HoldsWhatALookupReturns(cursor, cells))
                different.Add(cursor.Point);
        }

        await Assert.That(expected.Count).IsGreaterThan(500);
        await Assert.That(visited).IsEquivalentTo(expected);
        await Assert.That(different).IsEmpty();
    }

    [Test]
    public async Task After_a_write_to_the_sheet_it_holds_what_the_sheet_now_has()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("S");
        ws.Cell("A1").Value = 1;
        ws.Cell("B1").Value = 2;
        ws.Cell("A2").Value = 3;
        ws.Cell("B2").Value = 4;
        var cells = ((XLWorksheet)ws).Internals.CellsCollection;

        var cursor = new UsedCellCursor(cells, Area.Full);
        await Assert.That(cursor.MoveNext()).IsTrue();

        // The first write grows row 1 past the array the cursor walks, and the others change cells
        // the cursor has not reached.
        ws.Cell("Z1").Value = "grown";
        ws.Cell("B1").Value = "changed";
        ws.Cell("B2").FormulaA1 = "1+1";
        ws.Cell("A2").Style.Font.Bold = true;

        var different = new List<Point>();
        var visited = new List<string>();
        while (cursor.MoveNext())
        {
            visited.Add(cursor.Point.ToString());
            if (!HoldsWhatALookupReturns(cursor, cells))
                different.Add(cursor.Point);
        }

        await Assert.That(visited).IsEquivalentTo(["B1", "A2", "B2"]);
        await Assert.That(different).IsEmpty();
    }

    /// <summary>
    /// A cell at column 33 or beyond stores its row in buckets. Clearing it empties the bucket the
    /// slices' enumerators have moved to.
    /// </summary>
    [Test]
    public async Task After_a_write_empties_the_bucket_ahead_it_visits_the_points_the_slices_enumerator_visits()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet("S");
        ws.Cell(1, 1).Value = 1;
        ws.Cell(1, 40).Value = 2;
        ws.Cell(2, 1).Value = 3;
        var cells = ws.Internals.CellsCollection;

        var enumerator = new XLCellsCollection.SlicesEnumerator(Area.Full, cells);
        var cursor = new UsedCellCursor(cells, Area.Full);
        enumerator.MoveNext();
        cursor.MoveNext();
        cells.ValueSlice.SetCellValue(new Point(1, 40), Blank.Value);

        var expected = new List<Point>();
        while (enumerator.MoveNext())
            expected.Add(enumerator.Current);

        var visited = new List<Point>();
        var different = new List<Point>();
        while (cursor.MoveNext())
        {
            visited.Add(cursor.Point);
            if (!HoldsWhatALookupReturns(cursor, cells))
                different.Add(cursor.Point);
        }

        await Assert.That(visited).IsEquivalentTo(expected);
        await Assert.That(visited).IsEquivalentTo([new Point(1, 40), new Point(2, 1)]);
        await Assert.That(different).IsEmpty();
    }

    private static bool HoldsWhatALookupReturns(UsedCellCursor cursor, XLCellsCollection cells)
    {
        var point = cursor.Point;
        return cursor.Value == cells.ValueSlice.GetEntry(point)
               && ReferenceEquals(cursor.Formula, cells.FormulaSlice.Get(point))
               && ReferenceEquals(cursor.Style, cells.StyleSlice[point])
               && cursor.Misc.HasPhonetic == cells.MiscSlice[point].HasPhonetic
               && ReferenceEquals(cursor.Misc.Comment, cells.MiscSlice[point].Comment);
    }

    private static void Fill(XLWorksheet ws, Random random)
    {
        for (var i = 0; i < 1500; i++)
        {
            var cell = ws.Cell(random.Next(1, 120), random.Next(4) == 0 ? random.Next(1, 200) : random.Next(1, 12));
            switch (random.Next(8))
            {
                case 0: cell.Value = random.NextDouble(); break;
                case 1: cell.Value = "text " + random.Next(50); break;
                case 2: cell.FormulaA1 = "1+" + random.Next(9); break;
                case 3: cell.Style.Font.Bold = true; break;
                case 4: cell.ShowPhonetic = true; break;
                case 5: cell.Value = random.Next(2) == 0; break;
                case 6: cell.CreateComment().AddText("note"); break;
                default: cell.Value = new DateTime(2020, 1, 1).AddDays(random.Next(1000)); break;
            }
        }
    }
}
