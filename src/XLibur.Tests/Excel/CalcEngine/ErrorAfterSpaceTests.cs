using System.IO;
using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>
/// An error value after a space. Excel writes <c>COUNT(#REF! #REF!)</c> when it deletes the cells of both operands of an
/// intersection. The values are those Excel 16 gives for the formula in a file.
/// </summary>
public class ErrorAfterSpaceTests
{
    [Test]
    [Arguments("SUM(#REF! #REF!)")]
    [Arguments("SUM(A1:B2 #REF!)")]
    [Arguments("SUM((A1:B2) #REF!)")]
    [Arguments("SUM(#REF! #REF! #REF!)")]
    [Arguments("A1 #REF!")]
    [Arguments(" #REF!")]
    public async Task ReferenceErrorAfterSpaceIsTheValue(string formula)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("D5").FormulaA1 = formula;

        await Assert.That(ws.Cell("D5").Value).IsEqualTo(XLError.CellReference);
    }

    [Test]
    public async Task CountSkipsTheErrorOfAnIntersection()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("D5").FormulaA1 = "COUNT(#REF! #REF!)";

        await Assert.That(ws.Cell("D5").Value).IsEqualTo(0);
    }

    [Test]
    public async Task FormulaCanStartWithSpaceAndError()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("D5").FormulaA1 = " #N/A";

        await Assert.That(ws.Cell("D5").Value).IsEqualTo(XLError.NoValueAvailable);
    }

    /// <summary>The cells of both operands are deleted, then a row is inserted above the formula, and the workbook is saved.</summary>
    [Test]
    public async Task FormulaWithDeletedOperandsIsCalculatedAndMovedAndLoaded()
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("Sheet");
            ws.Cell("B2").InsertData(new object[] { new object[] { 1, 2 }, new object[] { 3, 4 } });
            ws.Cell("A1").Value = 1;
            ws.Cell("A9").FormulaA1 = "SUM(B2:B3 B2:C3)+A1";
            await Assert.That(ws.Cell("A9").Value).IsEqualTo(5);

            ws.Rows(2, 3).Delete();
            await Assert.That(ws.Cell("A7").FormulaA1).IsEqualTo("SUM(#REF! #REF!)+A1");
            await Assert.That(ws.Cell("A7").Value).IsEqualTo(XLError.CellReference);

            ws.Row(1).InsertRowsAbove(1);
            await Assert.That(ws.Cell("A8").FormulaA1).IsEqualTo("SUM(#REF! #REF!)+A2");
            await Assert.That(ws.Cell("A8").Value).IsEqualTo(XLError.CellReference);
            wb.SaveAs(stream);
        }

        stream.Position = 0;
        using var loaded = new XLWorkbook(stream);
        loaded.RecalculateAllFormulas();
        await Assert.That(loaded.Worksheet("Sheet").Cell("A8").Value).IsEqualTo(XLError.CellReference);
    }
}
