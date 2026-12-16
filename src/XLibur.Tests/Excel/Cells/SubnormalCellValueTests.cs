using System.IO;
using System.IO.Compression;
using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.Cells;

/// <summary>
/// Excel 16 stores a subnormal number as 0, whether it is set as a cell value or read from a
/// file's <c>&lt;v&gt;</c>, a formula's cached value included. A formula result keeps it (#1367).
/// </summary>
public class SubnormalCellValueTests
{
    [Test]
    [Arguments(1E-310)]
    [Arguments(-1E-308)]
    [Arguments(double.Epsilon)]
    public async Task Value_set_to_a_subnormal_number_is_0(double number)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = number;
        ws.Cell("B1").FormulaA1 = "A1=0";

        await Assert.That(ws.Cell("A1").GetDouble()).IsEqualTo(0d);
        await Assert.That(ws.Cell("B1").GetBoolean()).IsTrue();
    }

    [Test]
    public async Task SetCellValue_to_a_subnormal_number_is_0()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.SetCellValue(1, 1, 1E-310);

        await Assert.That(ws.Cell("A1").GetDouble()).IsEqualTo(0d);
    }

    [Test]
    public async Task Inserted_subnormal_number_is_0()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[] { 1E-310, 2 });

        await Assert.That(ws.Cell("A1").GetDouble()).IsEqualTo(0d);
        await Assert.That(ws.Cell("A2").GetDouble()).IsEqualTo(2d);
    }

    [Test]
    public async Task Smallest_normal_number_is_kept()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = 2.2250738585072014E-308;

        await Assert.That(ws.Cell("A1").GetDouble()).IsEqualTo(2.2250738585072014E-308);
    }

    [Test]
    public async Task Formula_result_keeps_a_subnormal_number()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = 2.505210450011216E-293;
        ws.Cell("B1").Value = 2.5052104500112176E-293;
        ws.Cell("C1").FormulaA1 = "(A1-B1)";

        await Assert.That(ws.Cell("C1").GetDouble()).IsEqualTo(-1.668805393880401E-308);
    }

    [Test]
    public async Task Subnormal_number_loaded_from_a_file_is_0()
    {
        using var original = new XLWorkbook();
        var ws = original.AddWorksheet("Sheet1");
        ws.Cell("A1").Value = 12345;
        ws.Cell("B1").FormulaA1 = "A1*1";
        using var saved = new MemoryStream();
        original.SaveAs(saved, new SaveOptions { EvaluateFormulasBeforeSaving = true });

        using var patched = ReplaceInSheet(saved, ">12345<", ">1E-310<");
        using var loaded = new XLWorkbook(patched);
        var sheet = loaded.Worksheet("Sheet1");

        await Assert.That(sheet.Cell("A1").GetDouble()).IsEqualTo(0d);
        await Assert.That(sheet.Cell("B1").CachedValue.GetNumber()).IsEqualTo(0d);
    }

    private static MemoryStream ReplaceInSheet(MemoryStream package, string oldText, string newText)
    {
        var result = new MemoryStream();
        package.Position = 0;
        package.CopyTo(result);
        using (var zip = new ZipArchive(result, ZipArchiveMode.Update, leaveOpen: true))
        {
            var entry = zip.GetEntry("xl/worksheets/sheet1.xml")!;
            string xml;
            using (var reader = new StreamReader(entry.Open()))
                xml = reader.ReadToEnd();

            if (!xml.Contains(oldText))
                throw new InvalidDataException($"The saved sheet has no {oldText}.");

            entry.Delete();
            using var writer = new StreamWriter(zip.CreateEntry("xl/worksheets/sheet1.xml").Open());
            writer.Write(xml.Replace(oldText, newText));
        }

        result.Position = 0;
        return result;
    }
}
