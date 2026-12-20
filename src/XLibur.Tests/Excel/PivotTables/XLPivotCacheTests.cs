using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Threading.Tasks;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using TUnit.Assertions.Enums;
using XLibur.Excel;

namespace XLibur.Tests.Excel.PivotTables;

public class XLPivotCacheTests
{
    private static readonly string[] PivotCacheFieldNamePie = ["Name", "Pie"];
    private static readonly string[] PivotCacheFieldNameOnly = ["Name"];
    private static readonly string[] PivotCacheFieldPastry = ["Pastry"];

    /// <summary>
    /// Each <c>pivotCacheDefinition</c> part loads as its own cache, even when several of them name
    /// the same source.
    /// </summary>
    /// <remarks>
    /// Stated as a test because a comment claiming the opposite stood in the reader for years and
    /// was read, reasonably, as meaning the caches were shared. They are not:
    /// <c>XLPivotCaches.Add(IXLPivotSource)</c> constructs one every time it is called. The fixture
    /// carries five parts all sourced from the <c>PastrySalesData</c> table, which is the shape that
    /// would show the difference if there were one.
    /// </remarks>
    [Test]
    public async Task Each_cache_part_loads_as_its_own_cache_even_on_a_shared_source()
    {
        using var stream = TestHelper.GetStreamFromResource(
            TestHelper.GetResourcePath(@"Other\PivotTableReferenceFiles\PivotMixedDataTypesInTableColumn\input.xlsx"));
        using var wb = new XLWorkbook(stream);

        var caches = wb.PivotCaches.ToList();

        await Assert.That(caches.Count).IsEqualTo(5);
        await Assert.That(caches.Select(c => c.SourceName).Distinct().Single()).IsEqualTo("PastrySalesData");

        // Each cache holds the relationship of the part it was read from, which is how the save
        // path finds that part again. Sharing one cache between parts would leave four of the five
        // relationships unrecorded.
        var relIds = caches.Cast<XLPivotCache>().Select(c => c.WorkbookCacheRelId).ToList();
        await Assert.That(relIds.Any(string.IsNullOrEmpty)).IsFalse();
        await Assert.That(relIds.Distinct().Count()).IsEqualTo(5);
    }

    [Test]
    public async Task FieldNames_KeepNamesEvenWhenSourceChange()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var range = ws.FirstCell().InsertData(PivotCacheFieldNamePie);

        var pivotCache = wb.PivotCaches.Add(range!);
        ws.Cell("A1").Value = "Pastry";

        await Assert.That(pivotCache.FieldNames).IsEquivalentTo(PivotCacheFieldNameOnly, CollectionOrdering.Matching);
    }

    [Test]
    public async Task Refresh_UpdatesFieldNames()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var range = ws.FirstCell().InsertData(PivotCacheFieldNamePie);

        var pivotCache = wb.PivotCaches.Add(range!);
        ws.Cell("A1").Value = "Pastry";
        pivotCache.Refresh();

        await Assert.That(pivotCache.FieldNames).IsEquivalentTo(PivotCacheFieldPastry, CollectionOrdering.Matching);
    }

    [Test]
    public async Task Refresh_RetainsSetOptions()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var range = ws.FirstCell().InsertData(PivotCacheFieldNamePie);

        var pivotCache = wb.PivotCaches.Add(range!);

        pivotCache.ItemsToRetainPerField = XLItemsToRetain.None;
        pivotCache.SaveSourceData = false;
        pivotCache.RefreshDataOnOpen = true;

        pivotCache.Refresh();

        await Assert.That(pivotCache.ItemsToRetainPerField).IsEqualTo(XLItemsToRetain.None);
        await Assert.That(pivotCache.SaveSourceData).IsFalse();
        await Assert.That(pivotCache.RefreshDataOnOpen).IsTrue();
    }

    /// <summary>
    /// A calculated field is no source column, but a refresh keeps it, after the columns. Before,
    /// its index stayed marked as calculated, so a column refreshed into that position took its
    /// formula and lost its records.
    /// </summary>
    [Test]
    public async Task Refresh_KeepsCalculatedFieldAfterTheSourceColumns()
    {
        using var stream = TestHelper.GetStreamFromResource(
            TestHelper.GetResourcePath(@"Other\PivotTable\pivottable_customfield.xlsx"));
        using var saved = new MemoryStream();
        using (var wb = new XLWorkbook(stream))
        {
            var ws = wb.Worksheet("data");
            ws.Cell("D1").Value = "extra";
            ws.Range("D2:D38").Value = 1;

            var pivotCache = (XLPivotCache)wb.PivotCaches.Single();
            pivotCache.SetSourceRange(ws.Range("A1:D38"));
            pivotCache.Refresh();

            await Assert.That(pivotCache.FieldNames).IsEquivalentTo(
                ["datum", "weekdag", "verbruik", "extra", "Field1"], CollectionOrdering.Matching);
            await Assert.That(pivotCache.IsCalculatedField(3)).IsFalse();
            await Assert.That(pivotCache.GetCalculatedFieldFormula(4)).IsEqualTo("verbruik*2");
            await Assert.That(pivotCache.DatabaseFieldCount).IsEqualTo(4);
            wb.SaveAs(saved);
        }

        saved.Position = 0;
        using var reloaded = new XLWorkbook(saved);
        var reloadedCache = (XLPivotCache)reloaded.PivotCaches.Single();
        await Assert.That(reloadedCache.FieldNames).IsEquivalentTo(
            ["datum", "weekdag", "verbruik", "extra", "Field1"], CollectionOrdering.Matching);
        await Assert.That(reloadedCache.GetCalculatedFieldFormula(4)).IsEqualTo("verbruik*2");
        await Assert.That(reloadedCache.GetFieldValues(3).Count).IsEqualTo(37);
    }

    /// <summary>
    /// The <c>cacheId</c> a pivot table part writes is a position in the workbook's
    /// <c>pivotCaches</c> element, not a property of the cache, so the two have to agree.
    /// With more than one cache in play a mix-up points each pivot table at the wrong source
    /// instead of merely writing an odd number.
    /// </summary>
    [Test]
    public async Task SavedPivotTables_ReferenceTheCacheIdTheWorkbookListsForTheirOwnCache()
    {
        using var wb = BuildWorkbookWithTwoCaches();
        using var ms = new MemoryStream();
        wb.SaveAs(ms);

        await AssertCacheIdsAgreeWithWorkbook(ms);
    }

    /// <summary>
    /// Cache ids are assigned per save. Saving twice has to renumber from scratch rather than
    /// continue where the previous save left off.
    /// </summary>
    [Test]
    public async Task SavingTwice_AssignsTheSameCacheIdsAgain()
    {
        using var wb = BuildWorkbookWithTwoCaches();

        using var first = new MemoryStream();
        wb.SaveAs(first);

        using var second = new MemoryStream();
        wb.SaveAs(second);

        await AssertCacheIdsAgreeWithWorkbook(first);
        await AssertCacheIdsAgreeWithWorkbook(second);
        await Assert.That(ReadCacheIds(second)).IsEquivalentTo(ReadCacheIds(first), CollectionOrdering.Matching);
    }

    private static XLWorkbook BuildWorkbookWithTwoCaches()
    {
        var wb = new XLWorkbook();
        var data = wb.AddWorksheet("Data");
        var pastries = data.FirstCell().InsertData(new object[]
        {
            ("Pastry", "Sold"),
            ("Waffle", 3),
            ("Donut", 5),
        });
        var doughs = data.Cell("D1").InsertData(new object[]
        {
            ("Dough", "Batches"),
            ("Puff", 2),
            ("Choux", 7),
        });

        var pivots = wb.AddWorksheet("Pivots");
        var byPastry = pivots.PivotTables.Add("byPastry", pivots.Cell("A1"), pastries!);
        byPastry.RowLabels.Add("Pastry");
        byPastry.Values.Add("Sold");

        var byDough = pivots.PivotTables.Add("byDough", pivots.Cell("F1"), doughs!);
        byDough.RowLabels.Add("Dough");
        byDough.Values.Add("Batches");

        return wb;
    }

    /// <summary>
    /// Every <c>cacheId</c> written by a pivot table part, in part order.
    /// </summary>
    private static List<uint> ReadCacheIds(MemoryStream saved)
    {
        saved.Position = 0;
        using var doc = SpreadsheetDocument.Open(saved, false);
        return doc.WorkbookPart!.WorksheetParts
            .SelectMany(wsp => wsp.GetPartsOfType<PivotTablePart>())
            .Select(part => part.PivotTableDefinition!.CacheId!.Value)
            .OrderBy(id => id)
            .ToList();
    }

    private static async Task AssertCacheIdsAgreeWithWorkbook(MemoryStream saved)
    {
        saved.Position = 0;
        using var doc = SpreadsheetDocument.Open(saved, false);

        var declared = doc.WorkbookPart!.Workbook!.PivotCaches!
            .Elements<PivotCache>()
            .Select(cache => cache.CacheId!.Value)
            .ToList();

        var referenced = doc.WorkbookPart.WorksheetParts
            .SelectMany(wsp => wsp.GetPartsOfType<PivotTablePart>())
            .Select(part => part.PivotTableDefinition!.CacheId!.Value)
            .ToList();

        await Assert.That(declared).IsEquivalentTo(new uint[] { 0, 1 }, CollectionOrdering.Matching);
        await Assert.That(referenced.Count).IsEqualTo(2);

        // Each pivot table must point at a declared cache, and at a different one from the
        // other: the two were built from separate source ranges.
        await Assert.That(referenced.Distinct().Count()).IsEqualTo(2);
        foreach (var cacheId in referenced)
            await Assert.That(declared).Contains(cacheId);
    }

    [Test]
    public async Task SaveSourceData_false_writes_no_records_part_and_no_relationship_to_one()
    {
        using var wb = BuildWorkbookWithOneCache(rows: 1000);
        wb.PivotCaches.Single().SaveSourceData = false;
        using var saved = new MemoryStream();
        wb.SaveAs(saved);

        await AssertCacheHasNoRecords(saved);
    }

    [Test]
    public async Task SaveSourceData_true_writes_records_that_the_definition_points_at()
    {
        using var wb = BuildWorkbookWithOneCache(rows: 1000);
        using var saved = new MemoryStream();
        wb.SaveAs(saved);

        saved.Position = 0;
        using var doc = SpreadsheetDocument.Open(saved, false);
        var definitionPart = doc.WorkbookPart!.PivotTableCacheDefinitionParts.Single();
        var recordsPart = definitionPart.PivotTableCacheRecordsPart;

        await Assert.That(recordsPart).IsNotNull();
        await Assert.That(definitionPart.PivotCacheDefinition!.Id?.Value).IsEqualTo(definitionPart.GetIdOfPart(recordsPart!));
        await Assert.That(recordsPart!.PivotCacheRecords!.Elements<PivotCacheRecord>().Count()).IsEqualTo(1000);
    }

    [Test]
    public async Task SaveSourceData_false_removes_the_records_part_a_loaded_file_had()
    {
        using var stream = TestHelper.GetStreamFromResource(
            TestHelper.GetResourcePath(@"Other\PivotTable\pivottable_customfield.xlsx"));
        using (var input = SpreadsheetDocument.Open(stream, false))
            await Assert.That(input.WorkbookPart!.PivotTableCacheDefinitionParts.Single().PivotTableCacheRecordsPart).IsNotNull();

        stream.Position = 0;
        using var saved = new MemoryStream();
        using (var wb = new XLWorkbook(stream))
        {
            wb.PivotCaches.Single().SaveSourceData = false;
            wb.SaveAs(saved);
        }

        await AssertCacheHasNoRecords(saved);

        saved.Position = 0;
        using var reloaded = new XLWorkbook(saved);
        await Assert.That(reloaded.PivotCaches.Single().SaveSourceData).IsFalse();
    }

    /// <summary>
    /// Excel wrote this file with <c>saveData="0"</c> and no records part. The save used to add an
    /// empty records part the definition did not name.
    /// </summary>
    [Test]
    public async Task A_loaded_cache_without_records_saves_without_records()
    {
        using var stream = TestHelper.GetStreamFromResource(
            TestHelper.GetResourcePath(@"Other\PivotTableReferenceFiles\PivotCacheWithoutSourceData-input.xlsx"));
        using var saved = new MemoryStream();
        using (var wb = new XLWorkbook(stream))
            wb.SaveAs(saved);

        await AssertCacheHasNoRecords(saved);
    }

    private static XLWorkbook BuildWorkbookWithOneCache(int rows)
    {
        var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Data");
        ws.Cell(1, 1).Value = "Group";
        ws.Cell(1, 2).Value = "Amount";
        for (var r = 2; r <= rows + 1; r++)
        {
            ws.Cell(r, 1).Value = $"G{r % 7}";
            ws.Cell(r, 2).Value = r;
        }

        var table = ws.Range(1, 1, rows + 1, 2).CreateTable("Data");
        var pivotSheet = wb.AddWorksheet("Pivot");
        var pivot = pivotSheet.PivotTables.Add("Pivot", pivotSheet.Cell(1, 1), table);
        pivot.RowLabels.Add("Group");
        pivot.Values.Add("Amount");
        return wb;
    }

    private static async Task AssertCacheHasNoRecords(MemoryStream saved)
    {
        saved.Position = 0;
        using (var zip = new ZipArchive(saved, ZipArchiveMode.Read, leaveOpen: true))
        {
            var recordEntries = zip.Entries.Where(e => e.FullName.Contains("pivotCacheRecords")).Select(e => e.FullName).ToList();
            await Assert.That(recordEntries).IsEmpty();
        }

        saved.Position = 0;
        using var doc = SpreadsheetDocument.Open(saved, false);
        var definitionPart = doc.WorkbookPart!.PivotTableCacheDefinitionParts.Single();
        var definition = definitionPart.PivotCacheDefinition!;

        await Assert.That(definitionPart.PivotTableCacheRecordsPart).IsNull();
        await Assert.That(definition.Id?.Value).IsNull();
        await Assert.That(definition.SaveData?.Value).IsFalse();
    }

    [Test]
    public async Task Refresh_RenamedFieldIsRemovedFromPivotTable()
    {
        // Pivot table has only field for Pastry, the dough is no longer in the pivot table after refresh
        await TestHelper.CreateAndCompare(wb =>
        {
            var ws = wb.AddWorksheet();
            var range = ws.FirstCell().InsertData(new object[]
            {
                ("Pastry", "Dough"),
                ("Waffles", "Puff")
            });

            var table = range!.CreateTable();

            var pivotTable = ws.PivotTables.Add("pvt", ws.Cell("D1"), table);
            pivotTable.RowLabels.Add("Pastry");
            pivotTable.RowLabels.Add("Dough");
            pivotTable.Values.Add("Pastry").SetSummaryFormula(XLPivotSummary.Count);

            ws.Cell("B1").Value = "Mixture";
            pivotTable.PivotCache.Refresh();
        }, @"Other\PivotTableReferenceFiles\RenamedFieldIsRemovedFromPivotTable-output.xlsx");
    }

    [Test]
    public async Task Preserve_field_statistics_even_without_source_data()
    {
        // Even though the pivot table cache has no records in the workbook, it does contain
        // statistics about each field (e.g. types and min/max values). These are preserved
        // through load/save.
        // The cache fields in the file don't have any shared values or records, only stats,
        // and load/save preserves all Contains* flags and Min/Max values.
        await TestHelper.LoadAndAssert(async wb =>
        {
            await Assert.That(wb.Worksheets.Count).IsGreaterThan(0);
        }, @"Other\PivotTableReferenceFiles\PivotCacheWithoutSourceData-input.xlsx");

        await TestHelper.LoadSaveAndCompare(
            @"Other\PivotTableReferenceFiles\PivotCacheWithoutSourceData-input.xlsx",
            @"Other\PivotTableReferenceFiles\PivotCacheWithoutSourceData-output.xlsx");
    }
}
