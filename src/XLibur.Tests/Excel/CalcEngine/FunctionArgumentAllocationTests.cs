using System;
using System.Threading.Tasks;
using XLibur.Excel;
using XLibur.Excel.CalcEngine;
using XLibur.Excel.CalcEngine.Visitors;
using XLibur.Excel.Coordinates;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>
/// The parser lends the arguments of a function as a span to a factory that takes one. A factory that
/// does not gets an array for each call, which is 32 bytes for one argument (#1510).
/// </summary>
public class FunctionArgumentAllocationTests
{
    private const int Walks = 1_000;

    /// <summary>
    /// Each pair of texts has the same length and the same operands. One has calls, and the other has
    /// unary operators in their place, so any difference is what the calls allocate.
    /// </summary>
    [Test]
    [Arguments("SUM(Sheet1!D1)", "+++(Sheet1!D1)")]
    [Arguments("ABS(SUM(Sheet1!D1))", "+++(+++(Sheet1!D1))")]
    public async Task A_visitor_that_collects_gets_no_array_for_a_call(string calls, string operators)
    {
        await Assert.That(BytesPerWalk(() => OtherSheetReferenceFinder.RefersToAnotherSheet(calls, "Sheet1")))
            .IsEqualTo(BytesPerWalk(() => OtherSheetReferenceFinder.RefersToAnotherSheet(operators, "Sheet1")));
    }

    /// <summary>
    /// A colon in a column name puts another factory between the parser and the visitor.
    /// </summary>
    [Test]
    public async Task A_visitor_gets_no_array_when_a_column_name_holds_a_colon()
    {
        await Assert.That(BytesPerWalk(() => Walk("SUM(Table1[a:b])")))
            .IsEqualTo(BytesPerWalk(() => Walk("+++(Table1[a:b])")));

        static bool Walk(string text)
            => FormulaText.TryWalk(text, string.Empty, Collector.Instance, FormulaNotation.A1, out _, out _);
    }

    [Test]
    [Arguments("SUM(RC[1])", "+++(RC[1])")]
    [Arguments("ABS(SUM(RC[1]))", "+++(+++(RC[1]))")]
    public async Task A_template_gets_no_array_for_a_call(string calls, string operators)
    {
        await Assert.That(BytesPerWalk(() => FormulaText.TryCreateA1Template(calls, out _, out _)))
            .IsEqualTo(BytesPerWalk(() => FormulaText.TryCreateA1Template(operators, out _, out _)));
    }

    /// <summary>
    /// The precedents of a call measured 32 bytes, the string of the function name. They were 64 bytes
    /// for one argument and 72 for four with the array.
    /// </summary>
    [Test]
    [Arguments("SUM(D1:H1)")]
    [Arguments("SUM(D1,E1,F1,G1)")]
    public async Task The_precedents_of_a_call_allocate_no_array(string formula)
    {
        using var wb = new XLWorkbook();
        wb.AddWorksheet("Sheet1");
        var context = new DependenciesContext(new SheetArea("Sheet1", Area.Parse("A1")), wb, new FormulaDependencies());
        var factory = new PrecedentsFactory();

        var perWalk = BytesPerWalk(() =>
        {
            context.Dependencies.Clear();
            return factory.TryCollect(formula, context);
        });

        await Assert.That(perWalk).IsLessThan(48);
    }

    private static long BytesPerWalk(Func<bool> walk)
    {
        for (var i = 0; i < Walks; i++)
            walk();

        var before = GC.GetAllocatedBytesForCurrentThread();
        for (var i = 0; i < Walks; i++)
            walk();

        return (GC.GetAllocatedBytesForCurrentThread() - before) / Walks;
    }

    private sealed class Collector : CollectVisitor<string>
    {
        internal static readonly Collector Instance = new();
    }
}
