using System;
using System.Globalization;
using System.Linq;
using System.Threading.Tasks;
using XLibur.Excel.CalcEngine;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>
/// <c>ReferenceNode.Address</c> is the display text of a parsed reference. Evaluation never reads
/// it, so the node builds it when it is read instead of for every reference it parses (#686).
/// </summary>
public class ReferenceNodeAddressTests
{
    private const int Parses = 1_000;

    /// <summary>
    /// Parsing <c>SUM(D1:H1)</c> measured 192 bytes on net10.0 and 224 on net8.0, with the text left
    /// unbuilt. Building it adds about 136. The ceiling sits between the two.
    /// </summary>
    private const long CeilingBytesPerParse = 290;

    [Test]
    [Arguments("D1:H1", "D1:H1")]
    [Arguments("$A$1", "$A$1")]
    [Arguments("A:B", "A:B")]
    [Arguments("3:5", "3:5")]
    public async Task Address_IsTheA1TextOfTheReference(string formula, string expected)
    {
        var engine = new XLCalcEngine(CultureInfo.InvariantCulture);

        var node = (ReferenceNode)engine.Parse(formula).AstRoot;

        await Assert.That(node.Address).IsEqualTo(expected);
    }

    [Test]
    public async Task Address_IsTheR1C1TextOfAnR1C1Reference()
    {
        var engine = new XLCalcEngine(CultureInfo.InvariantCulture);

        await Assert.That(engine.TryParseR1C1("R1C4:R1C8", out var formula)).IsTrue();

        var node = (ReferenceNode)formula!.AstRoot;
        await Assert.That(node.Address).IsEqualTo("R1C4:R1C8");
    }

    [Test]
    public async Task ParsingAFormula_DoesNotBuildTheAddressText()
    {
        var engine = new XLCalcEngine(CultureInfo.InvariantCulture);
        _ = engine.Parse("SUM(D1:H1)");

        // Different cells: the parser shares the node of a reference it has just made.
        var formulas = Enumerable.Range(1, Parses).Select(row => $"SUM(D{row}:H{row})").ToArray();

        GC.Collect();
        GC.WaitForPendingFinalizers();
        GC.Collect();

        var before = GC.GetAllocatedBytesForCurrentThread();
        foreach (var formula in formulas)
            engine.Parse(formula);
        var perParse = (GC.GetAllocatedBytesForCurrentThread() - before) / Parses;
        await Assert.That(perParse).IsLessThan(CeilingBytesPerParse);
    }
}
