using System.Globalization;
using System.Threading.Tasks;
using XLibur.Excel;
using XLibur.Excel.CalcEngine;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>
/// The parser shares the node of a number or a reference it has made recently, so formulas that repeat
/// a constant or a lookup table do not hold a copy each. Only an equal reference shares a node.
/// </summary>
public class RecentNodesTests
{
    [Test]
    [Arguments("$A$2:$D$201")]
    [Arguments("Products!$A$2:$D$201")]
    [Arguments("0.5")]
    [Arguments("TRUE")]
    public async Task ARepeatedOperandIsOneNode(string operand)
    {
        var engine = new XLCalcEngine(CultureInfo.InvariantCulture);

        var first = engine.Parse(operand).AstRoot;
        var second = engine.Parse(operand).AstRoot;

        await Assert.That(ReferenceEquals(first, second)).IsTrue();
    }

    [Test]
    [Arguments("A1", "$A$1")]
    [Arguments("A1", "A$1")]
    [Arguments("A1", "A1:A1")]
    [Arguments("A1", "Data!A1")]
    [Arguments("Data!A1", "Other!A1")]
    [Arguments("A:A", "A1:A1")]
    [Arguments("1", "2")]
    [Arguments("TRUE", "FALSE")]
    [Arguments("TRUE", "1")]
    public async Task OperandsThatDifferAreNotOneNode(string operand, string other)
    {
        var engine = new XLCalcEngine(CultureInfo.InvariantCulture);

        var first = engine.Parse(operand).AstRoot;
        var second = engine.Parse(other).AstRoot;

        await Assert.That(ReferenceEquals(first, second)).IsFalse();
    }

    [Test]
    public async Task ASharedReferenceReadsTheSheetOfEachFormula()
    {
        using var wb = new XLWorkbook();
        var one = wb.AddWorksheet("One");
        var two = wb.AddWorksheet("Two");
        one.Cell("A1").Value = 1;
        two.Cell("A1").Value = 2;
        one.Cell("B1").FormulaA1 = "A1*10";
        two.Cell("B1").FormulaA1 = "A1*10";
        one.Cell("B2").FormulaA1 = "Two!A1*10";
        two.Cell("B2").FormulaA1 = "One!A1*10";

        wb.RecalculateAllFormulas();

        await Assert.That(one.Cell("B1").CachedValue).IsEqualTo(10);
        await Assert.That(two.Cell("B1").CachedValue).IsEqualTo(20);
        await Assert.That(one.Cell("B2").CachedValue).IsEqualTo(20);
        await Assert.That(two.Cell("B2").CachedValue).IsEqualTo(10);
    }

    [Test]
    public async Task ASharedReferenceFollowsASheetThatIsDeletedAndAddedAgain()
    {
        using var wb = new XLWorkbook();
        var main = wb.AddWorksheet("Main");
        wb.AddWorksheet("Data").Cell("A1").Value = 1;
        main.Cell("A1").FormulaA1 = "Data!A1+1";
        wb.RecalculateAllFormulas();

        wb.Worksheet("Data").Delete();
        wb.AddWorksheet("Data").Cell("A1").Value = 5;
        main.Cell("A2").FormulaA1 = "Data!A1+1";
        wb.RecalculateAllFormulas();

        await Assert.That(main.Cell("A2").CachedValue).IsEqualTo(6);
    }
}
