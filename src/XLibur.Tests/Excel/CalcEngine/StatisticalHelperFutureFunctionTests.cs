using System.IO;
using System.Threading.Tasks;
using XLibur.Excel;
using XLibur.Tests.Utils;

namespace XLibur.Tests.Excel.CalcEngine;

public class StatisticalHelperFutureFunctionTests
{
    [Test]
    [Arguments("PHI(0)", "_xlfn.PHI(0)", 0.3989422804014327)]
    [Arguments("GAUSS(2)", "_xlfn.GAUSS(2)", 0.4772498680518208)]
    [Arguments("PERMUTATIONA(3,2)", "_xlfn.PERMUTATIONA(3,2)", 9d)]
    [Arguments("BINOM.DIST.RANGE(10,0.5,3,3)", "_xlfn.BINOM.DIST.RANGE(10,0.5,3,3)", 0.1171875)]
    public async Task An_Excel_2013_function_is_saved_with_the_xlfn_prefix_and_loads_back(
        string typed, string saved, double expected)
    {
        using var wb = new XLWorkbook();
        wb.AddWorksheet().Cell("A1").FormulaA1 = typed;
        using var stream = new MemoryStream();
        wb.SaveAs(stream);

        await Assert.That(stream.Sheet1Xml()).Contains(saved);

        stream.Position = 0;
        using var reloaded = new XLWorkbook(stream);
        var cell = reloaded.Worksheet(1).Cell("A1");
        await Assert.That(cell.FormulaA1).IsEqualTo(saved);
        await Assert.That(cell.Value.GetNumber()).IsEqualTo(expected);
    }
}
