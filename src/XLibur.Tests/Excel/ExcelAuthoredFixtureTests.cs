using System;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using TUnit.Assertions.Enums;
using XLibur.Excel;
using XLibur.Excel.ConditionalFormats;
using XLibur.Excel.IO;
using XLibur.Tests.Utils;

namespace XLibur.Tests.Excel;

/// <summary>
/// Files authored in Excel itself (over COM, with Excel 365): inputs XLibur's own writer cannot
/// produce, so a reader written against that writer cannot be tested with them (specs 41 and 48).
/// </summary>
/// <remarks>
/// Provenance: <c>Resource/Other/ExcelAuthored</c>. <c>ConditionalFormats.xlsx</c> holds three
/// rules over the values -5, -2, 0, 3, 6: a solid data bar whose negative fill is the same as the
/// positive (A), a bordered data bar with an axis in the middle and a different negative border (B)
/// and a 3Flags icon set (C). The pivot files pivot a 24-row sheet "Data" with columns Date (every
/// 37 days from 2025-01-15), Amount, Cat and Mixed (alternating dates and numbers):
/// <c>PivotGroupedByMonths</c> groups Date by months and years, <c>PivotWithErrorValues</c> pivots
/// Cat, which holds #N/A and #DIV/0!, and <c>PivotMixedDatesAndNumbers</c> pivots Mixed.
/// <c>SparklineThemeAxisColor.xlsx</c> has sheet "S" with the values in A1:C3 and one sparkline
/// group in E1:E3 whose horizontal axis is shown and coloured Accent1 darker by 25 percent.
/// <c>PivotChartFormats.xlsx</c> and <c>PivotFilters.xlsx</c> pivot a 24-row sheet "Data" with
/// columns Date (every 37 days from 2025-01-15), Region (North, South, East, West in turn), Product
/// (Apples, Pears, Plums in turn) and Amount (10 to 240) into "Pivot". The first has Region on
/// rows, Product on columns and a clustered column pivot chart, whose Apples series is filled red
/// and whose second Pears point is filled green. The second has Region, Product and Date on rows
/// with a label filter (Region begins with "N"), a value filter (top 2 Products by Sum of Amount)
/// and a date filter (Date after 2025-06-30).
/// <c>AutoFilterFeb29DateGroup.xlsx</c> has the serials 59 to 62 in A2:A5 under an autofilter that
/// keeps the day 1900-02-29 (serial 60), as a standard <c>dateGroupItem</c> Excel wrote on a resave.
/// <c>AutoFilterRichDataItems.xlsx</c> has "a", 60, 45000, 61, "b", 59, 367 and 397 in A2:A9 under
/// an autofilter set over COM to keep the text "a", the days 1900-02-29 and 2023-03-15 and the
/// month 1901-01. A filter with date items set in Excel is written only into the <c>xlrd2</c>
/// extension of <c>filterColumn</c>, text values included. Excel shows rows 2, 3, 4, 8 and 9.
/// </remarks>
public class ExcelAuthoredFixtureTests
{
    private static MemoryStream Open(string name)
    {
        using var source = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(@"Other\ExcelAuthored\" + name));
        var copy = new MemoryStream();
        source.CopyTo(copy);
        copy.Position = 0;
        return copy;
    }

    private static MemoryStream Resave(string name)
    {
        using var source = Open(name);
        using var wb = new XLWorkbook(source);
        var saved = new MemoryStream();
        wb.SaveAs(saved);
        saved.Position = 0;
        return saved;
    }

    private static XLConditionalFormat[] DataBarsAndIconSet(XLWorkbook wb)
        => wb.Worksheet("CF").ConditionalFormats.Cast<XLConditionalFormat>()
            .OrderBy(cf => cf.Ranges.First().RangeAddress.FirstAddress.ColumnNumber).ToArray();

    #region Conditional formats

    [Test]
    public async Task DataBarWithNegativeFillSameAsPositiveLoadsAndKeepsItsAttributes()
    {
        using var source = Open("ConditionalFormats.xlsx");
        using var wb = new XLWorkbook(source);

        var bar = DataBarsAndIconSet(wb)[0];
        await Assert.That(bar.ConditionalFormatType).IsEqualTo(XLConditionalFormatType.DataBar);
        await Assert.That(bar.NegativeBarColorSameAsPositive).IsTrue();
        await Assert.That(bar.Gradient).IsFalse();
        await Assert.That(bar.BarAxisPosition).IsEqualTo(XLDataBarAxisPosition.None);
        await Assert.That(bar.BarMinLength).IsEqualTo(0u);
        await Assert.That(bar.BarMaxLength).IsEqualTo(100u);
    }

    [Test]
    public async Task BorderedDataBarKeepsItsBorderColoursAndFlags()
    {
        using var source = Open("ConditionalFormats.xlsx");
        using var wb = new XLWorkbook(source);

        var bar = DataBarsAndIconSet(wb)[1];
        await Assert.That(bar.BarBorder).IsTrue();
        await Assert.That(bar.BarBorderColor).IsEqualTo(XLColor.FromArgb(0xFF, 0x00, 0xFF, 0x00));
        await Assert.That(bar.NegativeBarBorderColor).IsEqualTo(XLColor.FromArgb(0xFF, 0x00, 0x00, 0xFF));
        await Assert.That(bar.NegativeBarBorderColorSameAsPositive).IsFalse();
        await Assert.That(bar.BarAxisPosition).IsEqualTo(XLDataBarAxisPosition.Middle);
    }

    [Test]
    public async Task IconSetLoads()
    {
        using var source = Open("ConditionalFormats.xlsx");
        using var wb = new XLWorkbook(source);

        var icons = DataBarsAndIconSet(wb)[2];
        await Assert.That(icons.IconSetStyle).IsEqualTo(XLIconSetStyle.ThreeFlags);
        await Assert.That(icons.ContentTypes.Count).IsEqualTo(3);
    }

    [Test]
    public async Task ConditionalFormatsAreEqualAfterALoadSaveLoad()
    {
        using var source = Open("ConditionalFormats.xlsx");
        using var first = new XLWorkbook(source);
        using var saved = Resave("ConditionalFormats.xlsx");
        using var second = new XLWorkbook(saved);

        var before = DataBarsAndIconSet(first);
        var after = DataBarsAndIconSet(second);
        await Assert.That(after.Length).IsEqualTo(before.Length);
        for (var i = 0; i < before.Length; i++)
        {
            // The ranges belong to a workbook each, so they are compared by address.
            await Assert.That(XLConditionalFormat.NoRangeComparer.Equals(before[i], after[i])).IsTrue();
            await Assert.That(after[i].Ranges.Select(r => r.RangeAddress.ToStringRelative()))
                .IsEquivalentTo(before[i].Ranges.Select(r => r.RangeAddress.ToStringRelative()));
        }
    }

    #endregion

    #region Sparklines

    [Test]
    public async Task SparklineGroupWithAThemeColouredAxisLoadsAndSurvivesASave()
    {
        using var source = Open("SparklineThemeAxisColor.xlsx");
        using var wb = new XLWorkbook(source);

        var group = wb.Worksheet("S").SparklineGroups.Single();
        await Assert.That(group.Count()).IsEqualTo(3);
        await Assert.That(group.HorizontalAxis.IsVisible).IsTrue();
        await Assert.That(group.HorizontalAxis.Color.ColorType).IsEqualTo(XLColorType.Theme);
        await Assert.That(group.HorizontalAxis.Color.ThemeColor).IsEqualTo(XLThemeColor.Accent1);

        using var saved = Resave("SparklineThemeAxisColor.xlsx");
        await Assert.That(saved.Sheet1Xml()).Contains("<x14:colorAxis theme=\"4\" tint=\"-0.249977111117893\"");
        saved.Position = 0;
        using var reloaded = new XLWorkbook(saved);
        var again = reloaded.Worksheet("S").SparklineGroups.Single();
        await Assert.That(again.Count()).IsEqualTo(3);
        await Assert.That(again.HorizontalAxis.Color).IsEqualTo(group.HorizontalAxis.Color);
    }

    #endregion

    #region Pivot cache

    [Test]
    public async Task PivotOverErrorValuesKeepsTheErrorsAsErrorItems()
    {
        using var saved = Resave("PivotWithErrorValues.xlsx");

        var definition = saved.ReadPartUnder("xl/pivotCache/pivotCacheDefinition");
        await Assert.That(definition).Contains("<x:e v=\"#N/A\"");
        await Assert.That(definition).Contains("<x:e v=\"#DIV/0!\"");

        saved.Position = 0;
        using var reloaded = new XLWorkbook(saved);
        await Assert.That(reloaded.Worksheet("Pivot").PivotTables.Count()).IsEqualTo(1);
    }

    [Test]
    public async Task RecordsPartStatesTheNumberOfRecordsExcelWrote()
    {
        foreach (var name in new[] { "PivotWithErrorValues.xlsx", "PivotMixedDatesAndNumbers.xlsx", "PivotGroupedByMonths.xlsx" })
        {
            using var saved = Resave(name);
            await Assert.That(saved.ReadPartUnder("xl/pivotCache/pivotCacheRecords")).Contains(" count=\"24\"");
        }
    }

    /// <summary>
    /// For a field that mixes dates and numbers Excel writes the dates' range as <c>minDate</c> and
    /// <c>maxDate</c> with the numbers read as serial dates and no <c>minValue</c>, <c>maxValue</c> or
    /// <c>containsNumber</c> (checked in the fixture): the writer folding the numbers into the date
    /// range is what Excel does, so there is no numeric range to keep.
    /// </summary>
    [Test]
    public async Task FieldMixingDatesAndNumbersIsWrittenAsExcelWritesIt()
    {
        using var saved = Resave("PivotMixedDatesAndNumbers.xlsx");

        var definition = saved.ReadPartUnder("xl/pivotCache/pivotCacheDefinition");
        var mixed = Regex.Match(definition, "<x:cacheField name=\"Mixed\".*?</x:cacheField>", RegexOptions.Singleline).Value;
        await Assert.That(mixed).Contains("containsDate=\"1\"");
        await Assert.That(mixed).Contains("containsMixedTypes=\"1\"");
        await Assert.That(mixed).Contains("minDate=");
        await Assert.That(mixed).Contains("maxDate=");
        await Assert.That(mixed).DoesNotContain("containsNumber");
        await Assert.That(mixed).DoesNotContain("minValue");
        await Assert.That(mixed).DoesNotContain("maxValue");
        await Assert.That(mixed).Contains("<x:n v=\"4.5\"");
        await Assert.That(mixed).Contains("<x:d v=\"2025-01-15T00:00:00\"");

        saved.Position = 0;
        using var reloaded = new XLWorkbook(saved);
        await Assert.That(reloaded.Worksheet("Pivot").PivotTables.Count()).IsEqualTo(1);
    }

    [Test]
    [Arguments("PivotGroupedByMonths.xlsx")]
    [Arguments("PivotWithErrorValues.xlsx")]
    [Arguments("PivotMixedDatesAndNumbers.xlsx")]
    public async Task EveryRecordHasOneColumnPerDatabaseFieldDeclared(string name)
    {
        using var saved = Resave(name);
        var definition = saved.ReadPartUnder("xl/pivotCache/pivotCacheDefinition");
        var records = saved.ReadPartUnder("xl/pivotCache/pivotCacheRecords");

        var fieldCount = Regex.Count(definition, "<x:cacheField ");
        var nonDatabase = Regex.Count(definition, "<x:cacheField [^>]*databaseField=\"0\"");
        var firstRecord = Regex.Match(records, "<r>(.*?)</r>", RegexOptions.Singleline).Groups[1].Value;
        var columns = Regex.Count(firstRecord, "<[a-z] ");
        await Assert.That(columns).IsEqualTo(fieldCount - nonDatabase);
    }

    /// <summary>
    /// The set of non-database fields is filled while loading, so it may hold an index outside the
    /// fields or the same index twice. Neither may disturb which fields have a record column.
    /// </summary>
    [Test]
    public async Task DatabaseFieldIndexesAgreeWithTheirCountForAMalformedSet()
    {
        using var source = Open("PivotWithErrorValues.xlsx");
        using var wb = new XLWorkbook(source);
        var cache = (XLPivotCache)wb.PivotCaches.Single();
        var fieldCount = cache.FieldCount;

        cache.SetNonDatabaseField(fieldCount + 5);
        cache.SetNonDatabaseField(1);
        cache.SetNonDatabaseField(1);

        var indexes = cache.GetDatabaseFieldIndexes();
        await Assert.That(indexes).IsEquivalentTo(Enumerable.Range(0, fieldCount).Where(i => i != 1).ToArray());
        await Assert.That(cache.DatabaseFieldCount).IsEqualTo(indexes.Length);
    }

    #endregion

    #region Pivot chart formats and filters

    private static XLPivotTable OnlyPivotTable(XLWorkbook wb)
        => (XLPivotTable)wb.Worksheet("Pivot").PivotTables.Single();

    /// <summary>
    /// Excel writes one record for each series of a pivot chart, formatted or not, and one more for
    /// the single point formatted by hand. The point's area names the data field, a Region and a
    /// Product, where a series' area names only the data field and the Product.
    /// </summary>
    [Test]
    public async Task PivotChartFormatsExcelWroteLoad()
    {
        using var source = Open("PivotChartFormats.xlsx");
        using var wb = new XLWorkbook(source);

        var chartFormats = OnlyPivotTable(wb).ChartFormats;
        await Assert.That(chartFormats.Select(f => (f.Chart, f.Format, f.Series)).ToArray())
            .IsEquivalentTo(new[] { (0u, 0u, true), (0u, 1u, true), (0u, 2u, true), (0u, 3u, false) }, CollectionOrdering.Matching);

        var point = chartFormats[3].PivotArea.References;
        await Assert.That(point.Select(r => r.Field).ToArray())
            .IsEquivalentTo(new uint?[] { 4294967294, 1, 2 }, CollectionOrdering.Matching);
        await Assert.That(point.Select(r => r.FieldItems.Single()).ToArray())
            .IsEquivalentTo(new uint[] { 0, 1, 1 }, CollectionOrdering.Matching);
    }

    /// <summary>
    /// Excel numbers a pivot filter by the order it was added and lists them by field: the date
    /// filter on Date (field 0) came third, the label filter on Region (1) first and the top 2 on
    /// Product (2) second, measured by the first data field. Excel writes evaluation order -1 for
    /// all three.
    /// </summary>
    [Test]
    public async Task PivotFiltersExcelWroteLoad()
    {
        using var source = Open("PivotFilters.xlsx");
        using var wb = new XLWorkbook(source);

        var filters = OnlyPivotTable(wb).PivotFilters;
        await Assert.That(filters.Select(f => (f.Field, f.Id, f.Type, f.EvaluationOrder)).ToArray())
            .IsEquivalentTo(new[] { (0u, 3u, "dateNewerThan", -1), (1u, 1u, "captionBeginsWith", -1), (2u, 2u, "count", -1) },
                CollectionOrdering.Matching);
        await Assert.That(filters[1].StringValue1).IsEqualTo("N");
        await Assert.That(filters[2].MeasureField).IsEqualTo(0u);
        await Assert.That(filters.Select(f => f.AutoFilter.Columns.Count).ToArray()).IsEquivalentTo(new[] { 1, 1, 1 });
    }

    /// <summary>
    /// The <paramref name="name"/> element of the only pivot table definition in
    /// <paramref name="package"/>. See <see cref="Normalized"/>.
    /// </summary>
    private static XElement PivotDefinitionElement(Stream package, string name)
    {
        package.Position = 0;
        using var doc = SpreadsheetDocument.Open(package, false);
        var part = doc.WorkbookPart!.WorksheetParts.SelectMany(p => p.PivotTableParts).Single();
        return Normalized(part, XName.Get(name, OpenXmlConst.Main2006SsNs));
    }

    /// <summary>
    /// The <paramref name="name"/> element of the only chart part in <paramref name="package"/>.
    /// See <see cref="Normalized"/>.
    /// </summary>
    private static XElement ChartElement(Stream package, string name)
    {
        package.Position = 0;
        using var doc = SpreadsheetDocument.Open(package, false);
        var part = doc.WorkbookPart!.WorksheetParts.Select(p => p.DrawingsPart).OfType<DrawingsPart>()
            .SelectMany(p => p.ChartParts).Single();
        return Normalized(part, XName.Get(name, "http://schemas.openxmlformats.org/drawingml/2006/chart"));
    }

    /// <summary>
    /// The first <paramref name="name"/> element of <paramref name="part"/>, without namespace
    /// declarations and with each element's attributes sorted, so that a prefix or an attribute
    /// order alone does not make two elements differ.
    /// </summary>
    private static XElement Normalized(OpenXmlPart part, XName name)
    {
        using var stream = part.GetStream();
        var element = new XElement(XDocument.Load(stream).Descendants(name).FirstOrDefault()
            ?? throw new InvalidOperationException($"No {name.LocalName} element."));
        foreach (var node in element.DescendantsAndSelf())
            node.ReplaceAttributes(node.Attributes().Where(a => !a.IsNamespaceDeclaration).OrderBy(a => a.Name.ToString()).ToArray());

        return element;
    }

    /// <summary>
    /// None of the three filters puts <c>filter</c> and <c>dateGroupItem</c> in one <c>filters</c>
    /// element, the shape the validator wrongly rejects (#316), so the validator has a say here.
    /// </summary>
    /// <remarks>
    /// Only the pivot table definition is validated. The chart part Excel wrote fails the
    /// validator on a <c>c:ext</c> before XLibur touches it, and XLibur passes that part through.
    /// </remarks>
    [Test]
    [Arguments("PivotChartFormats.xlsx")]
    [Arguments("PivotFilters.xlsx")]
    public async Task ResavedPivotTableDefinitionIsSchemaValid(string fixture)
    {
        using var saved = Resave(fixture);
        using var doc = SpreadsheetDocument.Open(saved, false);
        var pivotTablePart = doc.WorkbookPart!.WorksheetParts.SelectMany(p => p.PivotTableParts).Single();
        var errors = new OpenXmlValidator(FileFormatVersions.Office2010)
            .Validate(pivotTablePart)
            .Select(error => $"{error.Path?.XPath}: {error.Description}")
            .ToList();

        await Assert.That(errors).IsEmpty();
    }

    [Test]
    [Arguments("PivotChartFormats.xlsx", "chartFormats")]
    [Arguments("PivotFilters.xlsx", "filters")]
    public async Task PivotElementExcelWroteSurvivesARoundTripUnchanged(string fixture, string name)
    {
        using var source = Open(fixture);
        var excel = PivotDefinitionElement(source, name);

        using var saved = Resave(fixture);
        var xlibur = PivotDefinitionElement(saved, name);

        await Assert.That(XNode.DeepEquals(xlibur, excel)).IsTrue()
            .Because($"Excel wrote{Environment.NewLine}{excel}{Environment.NewLine}XLibur wrote{Environment.NewLine}{xlibur}");
    }

    /// <summary>
    /// The other half of the link: the chart part names the pivot table it draws in
    /// <c>pivotSource</c> and holds the formatting records in <c>pivotFmts</c>. Keeping
    /// <c>chartFormats</c> is no use if a save loses either.
    /// </summary>
    [Test]
    [Arguments("pivotSource")]
    [Arguments("pivotFmts")]
    public async Task PivotChartPartElementSurvivesARoundTripUnchanged(string name)
    {
        using var source = Open("PivotChartFormats.xlsx");
        var excel = ChartElement(source, name);

        using var saved = Resave("PivotChartFormats.xlsx");
        var xlibur = ChartElement(saved, name);

        await Assert.That(XNode.DeepEquals(xlibur, excel)).IsTrue()
            .Because($"Excel wrote{Environment.NewLine}{excel}{Environment.NewLine}XLibur wrote{Environment.NewLine}{xlibur}");
    }

    #endregion

    #region Auto filters

    [Test]
    public async Task DateGroupFilterOn1900_02_29LoadsAndKeepsOnlySerial60()
    {
        using var source = Open("AutoFilterFeb29DateGroup.xlsx");
        using var wb = new XLWorkbook(source);
        var ws = wb.Worksheet(1);

        ws.AutoFilter.Reapply();

        var visible = ws.Rows(2, 5).Select(row => !row.IsHidden);
        await Assert.That(visible).IsEquivalentTo([false, true, false, false], CollectionOrdering.Matching);
    }

    [Test]
    public async Task DateGroupFilterOn1900_02_29SurvivesARoundTrip()
    {
        using var saved = Resave("AutoFilterFeb29DateGroup.xlsx");
        using var doc = SpreadsheetDocument.Open(saved, false);
        var item = doc.WorkbookPart!.WorksheetParts.Single().Worksheet!
            .Descendants<DocumentFormat.OpenXml.Spreadsheet.DateGroupItem>().Single();

        await Assert.That((item.Year?.Value, item.Month?.Value, item.Day?.Value, item.Hour?.Value))
            .IsEqualTo(((ushort?)1900, (ushort?)2, (ushort?)29, (ushort?)null));
        await Assert.That(item.DateTimeGrouping?.Value).IsEqualTo(DocumentFormat.OpenXml.Spreadsheet.DateTimeGroupingValues.Day);
    }

    [Test]
    public async Task FilterItemsOnlyInTheRichDataExtensionAreApplied()
    {
        using var source = Open("AutoFilterRichDataItems.xlsx");
        using var wb = new XLWorkbook(source);
        var ws = wb.Worksheet(1);

        ws.AutoFilter.Reapply();

        var visible = ws.Rows(2, 9).Select(row => !row.IsHidden);
        await Assert.That(visible).IsEquivalentTo([true, true, true, false, false, false, true, true],
            CollectionOrdering.Matching);
    }

    [Test]
    public async Task FilterItemsOnlyInTheRichDataExtensionSurviveARoundTrip()
    {
        using var source = Open("AutoFilterRichDataItems.xlsx");
        using var saved = Resave("AutoFilterRichDataItems.xlsx");

        var excel = FilterColumn(source);
        var xlibur = FilterColumn(saved);

        await Assert.That(xlibur.Elements().Select(e => e.Name.LocalName)).IsEquivalentTo(["extLst"]);
        await Assert.That(XNode.DeepEquals(RichDataFilterColumn(xlibur), RichDataFilterColumn(excel))).IsTrue()
            .Because($"Excel wrote{Environment.NewLine}{excel}{Environment.NewLine}XLibur wrote{Environment.NewLine}{xlibur}");

        static XElement FilterColumn(Stream stream)
        {
            using var doc = SpreadsheetDocument.Open(stream, false);
            return XElement.Parse(doc.WorkbookPart!.WorksheetParts.Single().Worksheet!
                .Descendants<DocumentFormat.OpenXml.Spreadsheet.FilterColumn>().Single().OuterXml);
        }

        static XElement RichDataFilterColumn(XElement filterColumn)
            => filterColumn.Descendants(XName.Get("filterColumn", OpenXmlConst.RichData2Ns)).Single();
    }

    #endregion
}
