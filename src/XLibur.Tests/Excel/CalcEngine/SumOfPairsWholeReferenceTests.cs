using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.CalcEngine;

[SetCulture("en-US")]
public class SumOfPairsWholeReferenceTests
{
    [Test]
    public async Task SumXMy2_OverWholeColumns_SumsThePairs()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        ws.Cell("A1").Value = 1;
        ws.Cell("A2").Value = 2;
        ws.Cell("B1").Value = 4;
        ws.Cell("B2").Value = 7;

        await Assert.That(ws.Evaluate("SUMXMY2(A:A,B:B)")).IsEqualTo((XLCellValue)34);
    }

    [Test]
    public async Task SumXMy2_WholeSheetAgainstAColumn_IsNotAvailableBecauseTheCountsDiffer()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        ws.Cell("A1").Value = 1;

        await Assert.That(ws.Evaluate("SUMXMY2(A:XFD,A:A)")).IsEqualTo((XLCellValue)XLError.NoValueAvailable);
    }
}
