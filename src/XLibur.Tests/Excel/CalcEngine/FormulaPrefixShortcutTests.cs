using System;
using System.Threading.Tasks;
using XLibur.Excel;
using XLibur.Excel.CalcEngine;

namespace XLibur.Tests.Excel.CalcEngine;

public class FormulaPrefixShortcutTests
{
    [Test]
    [Arguments("B2*1.1")]
    [Arguments("$B$2+ZZ1048576-(A1/2)")]
    [Arguments("Sheet_1", false)]
    [Arguments("ABC1", false)]
    [Arguments("B2+N", false)]
    [Arguments("ISERROR(SUM)", false)]
    [Arguments("T.TEST(A1:A2,B1:B2,1,1)", false)]
    [Arguments("B:B", false)]
    [Arguments("\u0131\u0131\u01311", false)]
    public async Task Only_a_formula_whose_names_all_read_as_cells_needs_no_prefix_check(string formula, bool expected = true)
        => await Assert.That(FormulaText.NamesOnlyCells(formula)).IsEqualTo(expected);

    [Test]
    public async Task Every_future_function_typed_beside_a_cell_gets_its_prefix()
    {
        using var wb = new XLWorkbook();
        var cell = wb.AddWorksheet().Cell("A1");
        foreach (var (name, prefixed) in XLConstants.FutureFunctionMap.Value)
        {
            cell.FormulaA1 = $"B2+{name.ToLowerInvariant()}(C3)";
            await Assert.That(cell.FormulaA1).IsEqualTo($"B2+{prefixed}(C3)");
        }
    }

    [Test]
    public async Task No_function_has_a_name_of_one_or_two_letters_and_a_number()
    {
        for (var letters = 1; letters <= 702; letters++)
        {
            for (var number = 0; number < 100; number++)
                await Assert.That(ExcelFunctionNames.IsBuiltIn(XLHelper.GetColumnLetterFromNumber(letters) + number)).IsFalse();
        }
    }

    [Test]
    public async Task Setting_a_formula_that_names_only_cells_allocates_nothing_for_the_prefix_check()
    {
        using var wb = new XLWorkbook();
        var cell = wb.AddWorksheet().Cell("A1");
        for (var i = 0; i < 100; i++)
            cell.FormulaA1 = "B2*1.1";

        const int count = 1000;
        var before = GC.GetAllocatedBytesForCurrentThread();
        for (var i = 0; i < count; i++)
            cell.FormulaA1 = "B2*1.1";

        var perFormula = (GC.GetAllocatedBytesForCurrentThread() - before) / (double)count;
        await Assert.That(perFormula).IsLessThan(100);
    }
}
