using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>
/// How the comparison operators order values of every pair of types: a number is less than text, which
/// is less than a logical, and a blank cell compares as the empty value of the other operand's type.
/// </summary>
public class ComparisonOfTypesTests
{
    /// <remarks>Z9 is blank. <paramref name="order"/> is that of the left operand to the right one.</remarks>
    [Test]
    [Arguments("1", "2", -1)]
    [Arguments("2", "2", 0)]
    [Arguments("3", "2", 1)]
    [Arguments("1", "\"a\"", -1)]
    [Arguments("1", "FALSE", -1)]
    [Arguments("0", "Z9", 0)]
    [Arguments("-1", "Z9", -1)]
    [Arguments("1", "Z9", 1)]
    [Arguments("\"a\"", "1", 1)]
    [Arguments("\"a\"", "\"A\"", 0)]
    [Arguments("\"a\"", "\"b\"", -1)]
    [Arguments("\"a\"", "FALSE", -1)]
    [Arguments("\"\"", "Z9", 0)]
    [Arguments("\"a\"", "Z9", 1)]
    [Arguments("FALSE", "1", 1)]
    [Arguments("FALSE", "\"a\"", 1)]
    [Arguments("FALSE", "TRUE", -1)]
    [Arguments("TRUE", "TRUE", 0)]
    [Arguments("FALSE", "Z9", 0)]
    [Arguments("TRUE", "Z9", 1)]
    [Arguments("Z9", "Z8", 0)]
    [Arguments("Z9", "0", 0)]
    [Arguments("Z9", "1", -1)]
    [Arguments("Z9", "-1", 1)]
    [Arguments("Z9", "\"\"", 0)]
    [Arguments("Z9", "\"a\"", -1)]
    [Arguments("Z9", "FALSE", 0)]
    [Arguments("Z9", "TRUE", -1)]
    public async Task EachOperatorFollowsTheOrderOfTheOperands(string left, string right, int order)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();

        await Assert.That(ws.Evaluate($"{left}={right}")).IsEqualTo(order == 0);
        await Assert.That(ws.Evaluate($"{left}<>{right}")).IsEqualTo(order != 0);
        await Assert.That(ws.Evaluate($"{left}<{right}")).IsEqualTo(order < 0);
        await Assert.That(ws.Evaluate($"{left}<={right}")).IsEqualTo(order <= 0);
        await Assert.That(ws.Evaluate($"{left}>{right}")).IsEqualTo(order > 0);
        await Assert.That(ws.Evaluate($"{left}>={right}")).IsEqualTo(order >= 0);
    }

    [Test]
    [Arguments("#N/A>=1", XLError.NoValueAvailable)]
    [Arguments("1>=#N/A", XLError.NoValueAvailable)]
    [Arguments("\"a\"=#DIV/0!", XLError.DivisionByZero)]
    [Arguments("TRUE=#DIV/0!", XLError.DivisionByZero)]
    [Arguments("Z9=#DIV/0!", XLError.DivisionByZero)]
    [Arguments("#N/A=#DIV/0!", XLError.NoValueAvailable)]
    [Arguments("#DIV/0!=#N/A", XLError.DivisionByZero)]
    public async Task TheFirstErrorIsTheResult(string formula, XLError expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();

        await Assert.That(ws.Evaluate(formula)).IsEqualTo(expected);
    }
}
