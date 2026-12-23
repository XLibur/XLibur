using XLibur.Excel;
using XLibur.Excel.CalcEngine;
using XLibur.Excel.CalcEngine.Exceptions;
using System;
using System.Diagnostics;
using System.IO;
using System.Threading.Tasks;

namespace XLibur.Tests.Excel.CalcEngine;
// SEQUENCE / UNIQUE / SORT / SORTBY / FILTER / XLOOKUP / XMATCH.
// Array results are exercised through legacy CSE array formulas (FormulaArrayA1) over a correctly
// sized range; scalar results (and the top-left collapse) through ws.Evaluate.
public class DynamicArrayFunctionTests
{
    private static IXLWorksheet NewSheet(out XLWorkbook wb)
    {
        wb = new XLWorkbook();
        return wb.AddWorksheet("Sheet1");
    }

    [Test]
    public async Task Sequence_FillsRowMajor()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Range("A1:B3").FormulaArrayA1 = "SEQUENCE(3, 2)";
            await Assert.That(ws.Cell("A1").Value).IsEqualTo(1);
            await Assert.That(ws.Cell("B1").Value).IsEqualTo(2);
            await Assert.That(ws.Cell("A2").Value).IsEqualTo(3);
            await Assert.That(ws.Cell("B2").Value).IsEqualTo(4);
            await Assert.That(ws.Cell("A3").Value).IsEqualTo(5);
            await Assert.That(ws.Cell("B3").Value).IsEqualTo(6);

            // Start and step.
            ws.Range("D1:D3").FormulaArrayA1 = "SEQUENCE(3, 1, 10, 5)";
            await Assert.That(ws.Cell("D1").Value).IsEqualTo(10);
            await Assert.That(ws.Cell("D2").Value).IsEqualTo(15);
            await Assert.That(ws.Cell("D3").Value).IsEqualTo(20);
        }
    }

    [Test]
    public async Task Sequence_ScalarContext_ReturnsTopLeft()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            await Assert.That(ws.Evaluate("SEQUENCE(3, 2)")).IsEqualTo(1);
        }
    }

    [Test]
    [Arguments("SEQUENCE(1048576,16384)")]
    [Arguments("SUM(SEQUENCE(1048576,16384))")]
    [Arguments("SEQUENCE(1048576,1048576)")]
    [Arguments("SEQUENCE(100000,100000)")]
    [Arguments("SEQUENCE(1048576,86)")]
    [Arguments("SEQUENCE(86,1048576)")]
    [Arguments("EXPAND(1,1048576,16384)")]
    [Arguments("MAKEARRAY(1048576,16384,LAMBDA(r,c,1))")]
    [Arguments("SUM(MMULT(SEQUENCE(1048576),SEQUENCE(1,16384)))")]
    [Arguments("SUM(MMULT(B:XFD,1))")]
    [Arguments("SUM(ABS(SEQUENCE(1048576)*SEQUENCE(1,16384)))")]
    [Arguments("ROWS(HSTACK(SEQUENCE(1048576)*SEQUENCE(1,100)))")]
    public async Task An_array_too_large_to_calculate_is_number_invalid(string formula)
    {
        // Excel 16 stops calculating the workbook ("Excel ran out of resources") for an array of more
        // than about 89 million elements, and gives no value (#1351).
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("A1").FormulaA1 = formula;
            await Assert.That(ws.Cell("A1").Value).IsEqualTo(XLError.NumberInvalid);
        }
    }

    [Test]
    public async Task Unique_ReturnsDistinctValuesInOrder()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("A1").Value = 1;
            ws.Cell("A2").Value = 2;
            ws.Cell("A3").Value = 2;
            ws.Cell("A4").Value = 3;
            ws.Cell("A5").Value = 1;

            ws.Range("C1:C3").FormulaArrayA1 = "UNIQUE(A1:A5)";
            await Assert.That(ws.Cell("C1").Value).IsEqualTo(1);
            await Assert.That(ws.Cell("C2").Value).IsEqualTo(2);
            await Assert.That(ws.Cell("C3").Value).IsEqualTo(3);
        }
    }

    [Test]
    public async Task Unique_ExactlyOnce_KeepsValuesAppearingOnce()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("A1").Value = 1;
            ws.Cell("A2").Value = 2;
            ws.Cell("A3").Value = 2;
            ws.Cell("A4").Value = 3;

            // by_col FALSE, exactly_once TRUE -> only 1 and 3.
            ws.Range("C1:C2").FormulaArrayA1 = "UNIQUE(A1:A4, FALSE, TRUE)";
            await Assert.That(ws.Cell("C1").Value).IsEqualTo(1);
            await Assert.That(ws.Cell("C2").Value).IsEqualTo(3);
        }
    }

    [Test]
    public async Task Sort_OrdersRows()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("A1").Value = 3;
            ws.Cell("A2").Value = 1;
            ws.Cell("A3").Value = 4;
            ws.Cell("A4").Value = 1;

            ws.Range("C1:C4").FormulaArrayA1 = "SORT(A1:A4)";
            await Assert.That(ws.Cell("C1").Value).IsEqualTo(1);
            await Assert.That(ws.Cell("C2").Value).IsEqualTo(1);
            await Assert.That(ws.Cell("C3").Value).IsEqualTo(3);
            await Assert.That(ws.Cell("C4").Value).IsEqualTo(4);

            // Descending.
            ws.Range("D1:D4").FormulaArrayA1 = "SORT(A1:A4, 1, -1)";
            await Assert.That(ws.Cell("D1").Value).IsEqualTo(4);
            await Assert.That(ws.Cell("D2").Value).IsEqualTo(3);
            await Assert.That(ws.Cell("D3").Value).IsEqualTo(1);
            await Assert.That(ws.Cell("D4").Value).IsEqualTo(1);
        }
    }

    [Test]
    [Arguments("SORT(B1:B3)")]
    [Arguments("SORTBY(B1:B3, B1:B3)")]
    public async Task Sort_OverACycle_ThrowsTheCycle(string formula)
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("A1").FormulaA1 = formula;
            ws.Cell("B1").FormulaA1 = "B1+1";
            ws.Cell("B2").Value = 2;
            ws.Cell("B3").Value = 1;

            await Assert.That(() => _ = ws.Cell("A1").Value).Throws<XLCircularReferenceException>();
        }
    }

    [Test]
    [Arguments("SORT(B1:B3)")]
    [Arguments("SORTBY(B1:B3, B1:B3)")]
    public async Task Sort_OverACycle_SavesWithTheSortLeftForExcel(string formula)
    {
        var ws = NewSheet(out var wb);
        using var stream = new MemoryStream();
        using (wb)
        {
            ws.Cell("A1").FormulaA1 = formula;
            ws.Cell("B1").FormulaA1 = "B1+1";
            ws.Cell("B2").Value = 2;
            ws.Cell("B3").Value = 1;
            ws.Cell("D1").FormulaA1 = "2+2";

            wb.SaveAs(stream, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        }

        using var reloaded = new XLWorkbook(stream);
        var sheet = reloaded.Worksheet("Sheet1");
        await Assert.That(sheet.Cell("A1").FormulaA1).EndsWith(formula);
        await Assert.That(sheet.Cell("A1").CachedValue).IsEqualTo(Blank.Value);
        await Assert.That(sheet.Cell("B2").Value).IsEqualTo(2);
        await Assert.That(sheet.Cell("D1").CachedValue).IsEqualTo(4);
    }

    [Test]
    public async Task SortBy_OneRowWithACyclicKey_ThrowsTheCycle()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("B1").Value = 1;
            ws.Cell("C1").FormulaA1 = "C1+1";
            ws.Cell("H1").FormulaA1 = "SORTBY(B1,C1)";

            var ex = await Assert.That(() => _ = ws.Cell("H1").Value).Throws<XLCircularReferenceException>();
            await Assert.That(ex!.Message).Contains("!$C1 ");
        }
    }

    [Test]
    public async Task SortBy_OneRowWithACyclicKey_SavesWithTheFormulaKept()
    {
        var ws = NewSheet(out var wb);
        using var stream = new MemoryStream();
        using (wb)
        {
            ws.Cell("B1").Value = 1;
            ws.Cell("C1").FormulaA1 = "C1+1";
            ws.Cell("H1").FormulaA1 = "SORTBY(B1,C1)";

            wb.SaveAs(stream, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        }

        using var reloaded = new XLWorkbook(stream);
        await Assert.That(reloaded.Worksheet("Sheet1").Cell("H1").FormulaA1).EndsWith("SORTBY(B1,C1)");
    }

    [Test]
    public async Task SortBy_CyclicLaterKeyWithoutTies_ThrowsTheCycle()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            FillCyclicLaterKey(ws);

            var ex = await Assert.That(() => _ = ws.Cell("H1").Value).Throws<XLCircularReferenceException>();
            await Assert.That(ex!.Message).Contains("!$D1 ");
        }
    }

    [Test]
    public async Task SortBy_CyclicLaterKeyWithoutTies_SavesWithTheFormulaKept()
    {
        var ws = NewSheet(out var wb);
        using var stream = new MemoryStream();
        using (wb)
        {
            FillCyclicLaterKey(ws);

            wb.SaveAs(stream, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        }

        using var reloaded = new XLWorkbook(stream);
        await Assert.That(reloaded.Worksheet("Sheet1").Cell("H1").FormulaA1)
            .EndsWith("SORTBY(B1:B3,C1:C3,1,D1:D3,1)");
    }

    [Test]
    [Arguments("SORT(B1:B4)")]
    [Arguments("SORTBY(B1:B4,B1:B4)")]
    public async Task Sort_OverKeysNotYetCalculated_RecalculateAllFormulasReturnsTheSortedKeys(string formula)
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("B1").FormulaA1 = "D1*2";
            ws.Cell("B2").FormulaA1 = "B1+D2";
            ws.Cell("B3").Value = 2;
            ws.Cell("B4").Value = 1;
            ws.Cell("D1").Value = 4;
            ws.Cell("D2").Value = 3;
            ws.Range("H1:H4").FormulaArrayA1 = formula;

            wb.RecalculateAllFormulas();

            await Assert.That(ws.Cell("H1").Value).IsEqualTo(1);
            await Assert.That(ws.Cell("H2").Value).IsEqualTo(2);
            await Assert.That(ws.Cell("H3").Value).IsEqualTo(8);
            await Assert.That(ws.Cell("H4").Value).IsEqualTo(11);
        }
    }

    private static void FillCyclicLaterKey(IXLWorksheet ws)
    {
        ws.Cell("B1").Value = "x";
        ws.Cell("B2").Value = "y";
        ws.Cell("B3").Value = "z";
        ws.Cell("C1").Value = 3;
        ws.Cell("C2").Value = 1;
        ws.Cell("C3").Value = 2;
        ws.Cell("D1").FormulaA1 = "D1+1";
        ws.Cell("D2").Value = 1;
        ws.Cell("D3").Value = 1;
        ws.Cell("H1").FormulaA1 = "SORTBY(B1:B3,C1:C3,1,D1:D3,1)";
    }

    [Test]
    public async Task SortBy_OrdersBySeparateKey()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("A1").Value = "c";
            ws.Cell("A2").Value = "a";
            ws.Cell("A3").Value = "b";
            ws.Cell("B1").Value = 3;
            ws.Cell("B2").Value = 1;
            ws.Cell("B3").Value = 2;

            ws.Range("C1:C3").FormulaArrayA1 = "SORTBY(A1:A3, B1:B3)";
            await Assert.That(ws.Cell("C1").Value).IsEqualTo("a");
            await Assert.That(ws.Cell("C2").Value).IsEqualTo("b");
            await Assert.That(ws.Cell("C3").Value).IsEqualTo("c");
        }
    }

    [Test]
    public async Task Filter_KeepsMatchingRows()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("A1").Value = 10;
            ws.Cell("A2").Value = 20;
            ws.Cell("A3").Value = 30;
            ws.Cell("A4").Value = 40;

            ws.Range("C1:C2").FormulaArrayA1 = "FILTER(A1:A4, A1:A4>25)";
            await Assert.That(ws.Cell("C1").Value).IsEqualTo(30);
            await Assert.That(ws.Cell("C2").Value).IsEqualTo(40);
        }
    }

    [Test]
    public async Task Filter_NoMatch_ReturnsIfEmpty()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("A1").Value = 1;
            ws.Cell("A2").Value = 2;
            await Assert.That(ws.Evaluate("FILTER(A1:A2, A1:A2>9, \"none\")")).IsEqualTo("none");
        }
    }

    [Test]
    public async Task XLookup_ExactMatch()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("A1").Value = "apple";
            ws.Cell("A2").Value = "banana";
            ws.Cell("A3").Value = "cherry";
            ws.Cell("B1").Value = 10;
            ws.Cell("B2").Value = 20;
            ws.Cell("B3").Value = 30;

            await Assert.That(ws.Evaluate("XLOOKUP(\"banana\", A1:A3, B1:B3)")).IsEqualTo(20);
            // Not found with a provided fallback.
            await Assert.That(ws.Evaluate("XLOOKUP(\"kiwi\", A1:A3, B1:B3, \"missing\")")).IsEqualTo("missing");
            // Not found without fallback -> #N/A.
            await Assert.That(ws.Evaluate("XLOOKUP(\"kiwi\", A1:A3, B1:B3)")).IsEqualTo(XLError.NoValueAvailable);
        }
    }

    [Test]
    public async Task XMatch_RegexSlowOnEveryElement_GivesValueErrorWithinOneBudgetForTheWholeScan()
    {
        // Each element takes about 18 ms, under the budget, but 500 of them take about 9 s.
        var budget = DynamicArray.RegexBudget;
        DynamicArray.RegexBudget = TimeSpan.FromMilliseconds(100);
        try
        {
            var ws = NewSheet(out var wb);
            using (wb)
            {
                ws.Range("A1:A500").Value = new string('a', 16) + "!";

                var clock = Stopwatch.StartNew();
                var result = ws.Evaluate("XMATCH(\"(a+)+$\", A1:A500, 3)");

                await Assert.That(result).IsEqualTo(XLError.IncompatibleValue);
                await Assert.That(clock.Elapsed).IsLessThan(TimeSpan.FromSeconds(2));
            }
        }
        finally
        {
            DynamicArray.RegexBudget = budget;
        }
    }

    [Test]
    public async Task XMatch_RegexAfterManyOtherPatterns_StillMatchesItsOwnPattern()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("A1").Value = "x";
            ws.Cell("A2").Value = "b42";

            for (var n = 0; n < 100; n++)
                await Assert.That(ws.Evaluate($"XMATCH(\"^b{n}$\", A1:A2, 3)")).IsEqualTo(n == 42 ? 2 : XLError.NoValueAvailable);
        }
    }

    [Test]
    public async Task XLookup_NextSmallerMatchMode()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("A1").Value = 1;
            ws.Cell("A2").Value = 3;
            ws.Cell("A3").Value = 5;
            ws.Cell("B1").Value = "low";
            ws.Cell("B2").Value = "mid";
            ws.Cell("B3").Value = "high";

            // 4 has no exact match; match mode -1 falls back to the next smaller (3 -> "mid").
            await Assert.That(ws.Evaluate("XLOOKUP(4, A1:A3, B1:B3, , -1)")).IsEqualTo("mid");
        }
    }

    [Test]
    public async Task XMatch_ReturnsPosition()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("A1").Value = "apple";
            ws.Cell("A2").Value = "banana";
            ws.Cell("A3").Value = "cherry";

            await Assert.That(ws.Evaluate("XMATCH(\"banana\", A1:A3)")).IsEqualTo(2);
            await Assert.That(ws.Evaluate("XMATCH(\"kiwi\", A1:A3)")).IsEqualTo(XLError.NoValueAvailable);

            ws.Cell("D1").Value = 1;
            ws.Cell("D2").Value = 3;
            ws.Cell("D3").Value = 5;
            // Next-smaller: 4 -> position of 3.
            await Assert.That(ws.Evaluate("XMATCH(4, D1:D3, -1)")).IsEqualTo(2);
        }
    }

    // Spec 37 — a cell reference in a scalar slot must work exactly like a literal. Each of these
    // was #VALUE! before the fix, because the argument was a single-cell reference rather than a
    // literal.

    [Test]
    public async Task Sequence_ReadsRowAndColumnCountsFromCellReferences()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("F1").Value = 3;
            ws.Cell("F2").Value = 2;
            ws.Range("A1:B3").FormulaArrayA1 = "SEQUENCE(F1, F2)";
            await Assert.That(ws.Cell("A1").Value).IsEqualTo(1);
            await Assert.That(ws.Cell("B1").Value).IsEqualTo(2);
            await Assert.That(ws.Cell("A3").Value).IsEqualTo(5);
            await Assert.That(ws.Cell("B3").Value).IsEqualTo(6);
        }
    }

    [Test]
    public async Task Sort_ReadsSortIndexFromACellReference()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("A1").Value = "b";
            ws.Cell("B1").Value = 2;
            ws.Cell("A2").Value = "a";
            ws.Cell("B2").Value = 1;
            ws.Cell("F1").Value = 2; // Sort by column 2 of the range.

            ws.Range("D1:E2").FormulaArrayA1 = "SORT(A1:B2, F1)";
            await Assert.That(ws.Cell("D1").Value).IsEqualTo("a");
            await Assert.That(ws.Cell("D2").Value).IsEqualTo("b");
        }
    }

    [Test]
    public async Task SortBy_ReadsOrderFromACellReference()
    {
        // The order argument's shape (scalar vs. a new by_array) is detected before it is reduced;
        // a single-cell reference must still be recognised as the order, not mistaken for another
        // by_array.
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("A1").Value = "a";
            ws.Cell("A2").Value = "b";
            ws.Cell("A3").Value = "c";
            ws.Cell("B1").Value = 1;
            ws.Cell("B2").Value = 2;
            ws.Cell("B3").Value = 3;
            ws.Cell("F1").Value = -1; // Descending.

            ws.Range("D1:D3").FormulaArrayA1 = "SORTBY(A1:A3, B1:B3, F1)";
            await Assert.That(ws.Cell("D1").Value).IsEqualTo("c");
            await Assert.That(ws.Cell("D2").Value).IsEqualTo("b");
            await Assert.That(ws.Cell("D3").Value).IsEqualTo("a");
        }
    }

    [Test]
    public async Task SortBy_ThirdArgumentIsTheSortOrderEvenWhenTheSortedRangeIsOneRow()
    {
        // Excel 16.0.20527 reads SORTBY's arguments by position, so C1 is sort_order1 and 2 is
        // not a valid order.
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("A1").Value = "only-row";
            ws.Cell("B1").Value = 1;
            ws.Cell("C1").Value = 2;

            ws.Cell("D1").FormulaA1 = "SORTBY(A1, B1, C1)";
            await Assert.That(ws.Cell("D1").Value).IsEqualTo(XLError.IncompatibleValue);
        }
    }

    [Test]
    public async Task XLookup_ArrayConstantInAScalarSlotUsesItsFirstElement()
    {
        // A scalar parameter handed a multi-element array reduces to that array's first element.
        // Excel would lift the array and spill one result per element; XLibur does not array-lift
        // the dynamic-array functions, so the choice is between the first element and #VALUE!, and
        // the first element is what the rest of the library has always done — DATE({2020;2021},1,1)
        // is 2020, and a cell holding a non-spilled =SEQUENCE(3) stores 1. Before the reduction
        // ladder was consolidated this slot rejected arrays instead; that split is the bug, not the
        // rule, so the 5 is dropped here rather than turning the whole call into an error.
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("A1").Value = 1;
            ws.Cell("A2").Value = 3;
            ws.Cell("A3").Value = 5;
            ws.Cell("B1").Value = "low";
            ws.Cell("B2").Value = "mid";
            ws.Cell("B3").Value = "high";

            await Assert.That(ws.Evaluate("XLOOKUP({3;5}, A1:A3, B1:B3)")).IsEqualTo("mid");
        }
    }

    [Test]
    public async Task SortBy_OrderRangeIsIntersectedAgainstTheCallingFormula()
    {
        // The order argument is a scalar parameter, so a range in that slot resolves by implicit
        // intersection against the calling formula's own address, like every other scalar parameter
        // in the library. C1:C3 cannot be a by_array for a two-row sort, so it is read as the order,
        // and the answer therefore depends on where the formula sits: row 2 sees C2.
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("A1").Value = "a";
            ws.Cell("A2").Value = "b";
            ws.Cell("B1").Value = 2;
            ws.Cell("B2").Value = 1;
            ws.Cell("C1").Value = 1;
            ws.Cell("C2").Value = 1;
            ws.Cell("C3").Value = 1;

            ws.Cell("E2").FormulaA1 = "SORTBY(A1:A2, B1:B2, C1:C3)";
            await Assert.That(ws.Cell("E2").Value).IsEqualTo("b"); // C2 = 1, ascending.

            // The same formula outside C1:C3's rows has nothing to intersect with, so it errors.
            // This position dependence is what implicit intersection is, not a SORTBY quirk.
            ws.Cell("E5").FormulaA1 = "SORTBY(A1:A2, B1:B2, C1:C3)";
            await Assert.That(ws.Cell("E5").Value).IsEqualTo(XLError.IncompatibleValue);
        }
    }

    [Test]
    public async Task Unique_ReadsByColumnFlagFromACellReference()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("A1").Value = 1;
            ws.Cell("B1").Value = 1;
            ws.Cell("A2").Value = 2;
            ws.Cell("B2").Value = 3;
            ws.Cell("H1").Value = true; // by_col.

            // Columns A and B differ (row 1 is 1,1 but row 2 is 2,3), so by-column UNIQUE keeps
            // both columns.
            ws.Range("D1:E2").FormulaArrayA1 = "UNIQUE(A1:B2, H1)";
            await Assert.That(ws.Cell("D1").Value).IsEqualTo(1);
            await Assert.That(ws.Cell("D2").Value).IsEqualTo(2);
            await Assert.That(ws.Cell("E1").Value).IsEqualTo(1);
            await Assert.That(ws.Cell("E2").Value).IsEqualTo(3);
        }
    }

    [Test]
    public async Task XLookup_ReadsMatchModeFromACellReference()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("A1").Value = 1;
            ws.Cell("A2").Value = 3;
            ws.Cell("A3").Value = 5;
            ws.Cell("B1").Value = "low";
            ws.Cell("B2").Value = "mid";
            ws.Cell("B3").Value = "high";
            ws.Cell("F1").Value = -1; // Next-smaller match mode.

            await Assert.That(ws.Evaluate("XLOOKUP(4, A1:A3, B1:B3, , F1)")).IsEqualTo("mid");
        }
    }

    [Test]
    public async Task XMatch_ReadsMatchModeFromACellReference()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("D1").Value = 1;
            ws.Cell("D2").Value = 3;
            ws.Cell("D3").Value = 5;
            ws.Cell("F1").Value = -1; // Next-smaller match mode.

            await Assert.That(ws.Evaluate("XMATCH(4, D1:D3, F1)")).IsEqualTo(2);
        }
    }

    // The shape matrix (spec 37): SEQUENCE's row-count argument, in every shape the reduction
    // ladder has to handle. A representative for the dynamic-array family — TAKE/DROP/SORT/etc. all
    // reduce their scalar arguments through the same ladder (AnyValue.TryReduceToScalar, via
    // TryReduceToInt/Number/Logical), so this exercises every step of it, not just SEQUENCE's own logic.

    [Test]
    public async Task Sequence_RowCount_Literal()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Range("A1:A3").FormulaArrayA1 = "SEQUENCE(3)";
            await Assert.That(ws.Cell("A3").Value).IsEqualTo(3);
        }
    }

    [Test]
    public async Task Sequence_RowCount_SingleCellReference()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("Z1").Value = 3;
            ws.Range("A1:A3").FormulaArrayA1 = "SEQUENCE(Z1)";
            await Assert.That(ws.Cell("A3").Value).IsEqualTo(3);
        }
    }

    [Test]
    public async Task Sequence_RowCount_OneCellArray()
    {
        // Excel 16.0.20625 lifts SEQUENCE over the array of one, and shows its first value in each cell (#1432).
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Range("A1:A3").FormulaArrayA1 = "SEQUENCE({3})";
            await Assert.That(ws.Cell("A3").Value).IsEqualTo(1);
        }
    }

    [Test]
    public async Task Sequence_RowCount_ColumnRangeLiftsOverEachCell()
    {
        // Excel 16.0.20527 calls SEQUENCE once for each cell and keeps the top-left value of each
        // result, so the column spills three 1s (#1270).
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("Z1").Value = 9;
            ws.Cell("Z2").Value = 3;
            ws.Cell("Z3").Value = 9;
            ws.Cell("B2").SetDynamicFormulaA1("SEQUENCE(Z1:Z3)");

            await Assert.That(ws.Cell("B2").Value).IsEqualTo(1);
            await Assert.That(ws.Cell("B4").Value).IsEqualTo(1);
            await Assert.That(ws.Cell("B5").Value.IsBlank).IsTrue();
        }
    }

    [Test]
    public async Task Sequence_RowCount_RowRangeLiftsOverEachCell()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("Y10").Value = 9;
            ws.Cell("Z10").Value = 9;
            ws.Cell("AA10").Value = 3;
            ws.Cell("AB10").Value = 9;
            ws.Cell("AA5").SetDynamicFormulaA1("SEQUENCE(Y10:AB10)");

            await Assert.That(ws.Cell("AA5").Value).IsEqualTo(1);
            await Assert.That(ws.Cell("AD5").Value).IsEqualTo(1);
            await Assert.That(ws.Cell("AA6").Value.IsBlank).IsTrue();
        }
    }

    [Test]
    public async Task Sequence_RowCount_MultiAreaReferenceIsIncompatibleValue()
    {
        var ws = NewSheet(out var wb);
        using (wb)
        {
            ws.Cell("Z1").Value = 3;
            ws.Cell("Z2").Value = 3;
            ws.Cell("A1").FormulaA1 = "SEQUENCE((Z1,Z2))";

            await Assert.That(ws.Cell("A1").Value).IsEqualTo(XLError.IncompatibleValue);
        }
    }
}
