using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using TUnit.Assertions.Enums;
using XLibur.Excel;
using XLibur.Excel.IO;
using XLibur.Tests.Utils;

namespace XLibur.Tests.Excel.PivotTables;

/// <summary>
/// A pivot cache value is spelled the same way by the shared items and the records, and read back
/// the same way (spec 41). The records part is checked against the definition that declares it.
/// </summary>
public class PivotCacheValueCodecTests
{
    private static readonly XLCellValue[] EveryValueType =
    [
        Blank.Value,
        true,
        1.5,
        "text",
        XLError.DivisionByZero,
        XLError.NoValueAvailable,
        XLError.CellReference,
        new DateTime(2024, 1, 2),
    ];

    private static MemoryStream SavePivotOver(XLCellValue[] values)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Data");
        ws.Cell("A1").Value = "Field";
        ws.Cell("B1").Value = "Amount";
        for (var i = 0; i < values.Length; i++)
        {
            ws.Cell(i + 2, 1).Value = values[i];
            ws.Cell(i + 2, 2).Value = i + 1;
        }

        var pt = ws.PivotTables.Add("pt", ws.Cell("E2"), ws.Range(1, 1, values.Length + 1, 2));
        pt.RowLabels.Add("Field");
        pt.Values.Add("Amount");

        var ms = new MemoryStream();
        wb.SaveAs(ms);
        return ms;
    }

    [Test]
    public async Task EveryValueTypeSurvivesASaveAndReload()
    {
        using var saved = SavePivotOver(EveryValueType);

        using var reloaded = new XLWorkbook(saved);
        var cache = (XLPivotCache)reloaded.PivotCaches.Single();
        var fieldValues = cache.GetFieldValues(0);

        await Assert.That(fieldValues.GetCellValues().ToArray())
            .IsEquivalentTo(EveryValueType, CollectionOrdering.Matching);
        await Assert.That(fieldValues.SharedItems.GetCellValues().ToArray())
            .IsEquivalentTo(EveryValueType, CollectionOrdering.Matching);
    }

    [Test]
    public async Task EveryValueTypeSurvivesASecondSave()
    {
        using var first = SavePivotOver(EveryValueType);
        using var wb = new XLWorkbook(first);
        using var second = new MemoryStream();
        wb.SaveAs(second);

        using var reloaded = new XLWorkbook(second);
        var fieldValues = ((XLPivotCache)reloaded.PivotCaches.Single()).GetFieldValues(0);
        await Assert.That(fieldValues.GetCellValues().ToArray())
            .IsEquivalentTo(EveryValueType, CollectionOrdering.Matching);
    }

    [Test]
    public async Task ErrorValuesAreWrittenAsErrorElementsInSharedItemsAndRecords()
    {
        using var saved = SavePivotOver(EveryValueType);

        var records = saved.ReadPartUnder("pivotCache/pivotCacheRecords");
        var definition = saved.ReadPartUnder("pivotCache/pivotCacheDefinition");
        await Assert.That(records).Contains("<e v=\"#DIV/0!\"");
        await Assert.That(records).Contains("<e v=\"#N/A\"");
        await Assert.That(records).Contains("<e v=\"#REF!\"");
        await Assert.That(records).DoesNotContain("<b v=\"#");
        await Assert.That(definition).Contains("<e v=\"#DIV/0!\"");
    }

    /// <summary>
    /// After any save, the fields the definition declares as database fields are the columns every
    /// record carries.
    /// </summary>
    [Test]
    public async Task DefinitionAndRecordsAgreeAboutTheNumberOfColumns()
    {
        using var saved = SavePivotOver(EveryValueType);

        saved.Position = 0;
        using var document = SpreadsheetDocument.Open(saved, false);
        var definitionPart = document.WorkbookPart!.PivotTableCacheDefinitionParts.Single();
        var databaseFields = definitionPart.PivotCacheDefinition!.CacheFields!.Elements<CacheField>()
            .Count(f => f.DatabaseField?.Value != false);
        var records = definitionPart.PivotTableCacheRecordsPart!.PivotCacheRecords!
            .Elements<PivotCacheRecord>().ToList();

        await Assert.That(records.Count).IsEqualTo(EveryValueType.Length);
        foreach (var record in records)
            await Assert.That(record.ChildElements.Count).IsEqualTo(databaseFields);
    }

    [Test]
    public async Task ItemsToRetainSetBackToAutomaticIsWrittenAsAutomatic()
    {
        using var first = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("Data");
            ws.Cell("A1").Value = "Field";
            ws.Cell("A2").Value = "x";
            ws.Cell("B1").Value = "Amount";
            ws.Cell("B2").Value = 1;
            var pt = ws.PivotTables.Add("pt", ws.Cell("E2"), ws.Range("A1:B2"));
            pt.RowLabels.Add("Field");
            pt.Values.Add("Amount");
            pt.PivotCache.ItemsToRetainPerField = XLItemsToRetain.None;
            wb.SaveAs(first);
        }

        using var second = new MemoryStream();
        using (var wb = new XLWorkbook(first))
        {
            var cache = wb.PivotCaches.Single();
            await Assert.That(cache.ItemsToRetainPerField).IsEqualTo(XLItemsToRetain.None);
            cache.ItemsToRetainPerField = XLItemsToRetain.Automatic;
            wb.SaveAs(second);
        }

        using var reloaded = new XLWorkbook(second);
        await Assert.That(reloaded.PivotCaches.Single().ItemsToRetainPerField).IsEqualTo(XLItemsToRetain.Automatic);
    }

    [Test]
    [Arguments("pivotCacheDefinition", "(<sharedItems[^>]*>)", "$1<!--c-->")]
    [Arguments("pivotCacheRecords", "<r>", "<r><!--c-->")]
    [Arguments("pivotCacheRecords", "(<r>.*?)</r>", "$1<?pi?></r>")]
    [Arguments("pivotTable", "</rowFields>", """</rowFields><rowItems count="1"><!--c--><i><x/></i></rowItems>""")]
    [Arguments("pivotTable", "</rowFields>", """</rowFields><rowItems count="1"><i><!--c--><x/></i></rowItems>""")]
    [Arguments("pivotTable", "(<pivotFields[^>]*>)", "$1<!--c-->")]
    public async Task A_comment_in_a_pivot_list_is_ignored(string part, string pattern, string replacement)
    {
        XLCellValue[] values = ["b", "a", "b"];
        using var saved = SavePivotOver(values);
        using var commented = Rewrite(saved, part, pattern, replacement);

        using var reloaded = new XLWorkbook(commented);
        var fieldValues = ((XLPivotCache)reloaded.PivotCaches.Single()).GetFieldValues(0);

        await Assert.That(fieldValues.GetCellValues().ToArray()).IsEquivalentTo(values, CollectionOrdering.Matching);
    }

    [Test]
    [Arguments("<r>", "<r><n v=\"1\"/>")]
    [Arguments("<r><[^>]+/>", "<r><!--c-->")]
    public async Task A_record_with_one_column_too_many_or_too_few_is_refused(string pattern, string replacement)
    {
        using var saved = SavePivotOver(["b", "a", "b"]);
        using var changed = Rewrite(saved, "pivotCacheRecords", pattern, replacement);

        await Assert.That(() => new XLWorkbook(changed).PivotCaches.Count()).Throws<PartStructureException>();
    }

    private static MemoryStream Rewrite(MemoryStream package, string part, string pattern, string replacement)
    {
        var output = new MemoryStream();
        package.Position = 0;
        package.CopyTo(output);
        using (var zip = new ZipArchive(output, ZipArchiveMode.Update, leaveOpen: true))
        {
            var entry = zip.Entries.Single(e => e.FullName.Contains($"/{part}") && e.FullName.EndsWith(".xml"));
            string xml;
            using (var reader = new StreamReader(entry.Open()))
                xml = reader.ReadToEnd();
            var rewritten = new Regex(pattern).Replace(xml, replacement, 1);
            if (rewritten == xml)
                throw new InvalidOperationException($"No '{pattern}' in {entry.FullName}.");
            entry.Delete();
            using var writer = new StreamWriter(zip.CreateEntry(entry.FullName).Open());
            writer.Write(rewritten);
        }

        output.Position = 0;
        return output;
    }
}
