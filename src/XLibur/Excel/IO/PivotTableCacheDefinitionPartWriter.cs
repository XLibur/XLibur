using System;
using System.Diagnostics;
using System.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using XLibur.Extensions;
using XLibur.Utils;
using static XLibur.Excel.XLWorkbook;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;

namespace XLibur.Excel.IO;

internal static class PivotTableCacheDefinitionPartWriter
{
    /// <summary>
    /// The extension URI Excel uses for the pivot cache identifier a slicer cache binds to.
    /// </summary>
    private const string PivotCacheDefinitionExtensionUri = "{725AE2AE-9491-48be-B2B4-4EB974FC3084}";

    internal static void GenerateContent(
        PivotTableCacheDefinitionPart pivotTableCacheDefinitionPart,
        XLPivotCache pivotCache,
        SaveContext context)
    {
        var pivotCacheDefinition = pivotTableCacheDefinitionPart.PivotCacheDefinition;

        if (pivotCacheDefinition == null)
        {
            pivotCacheDefinition = new PivotCacheDefinition();

            pivotCacheDefinition.AddNamespaceDeclaration("r", OpenXmlConst.RelationshipsNs);
            pivotTableCacheDefinitionPart.PivotCacheDefinition = pivotCacheDefinition;
        }

        #region CreatedVersion

        var createdVersion = XLConstants.PivotTable.CreatedVersion;

        if (pivotCacheDefinition.CreatedVersion?.HasValue ?? false)
            pivotCacheDefinition.CreatedVersion = Math.Max(createdVersion, pivotCacheDefinition.CreatedVersion.Value);
        else
            pivotCacheDefinition.CreatedVersion = createdVersion;

        #endregion CreatedVersion

        #region RefreshedVersion

        var refreshedVersion = XLConstants.PivotTable.RefreshedVersion;
        if (pivotCacheDefinition.RefreshedVersion?.HasValue ?? false)
            pivotCacheDefinition.RefreshedVersion = Math.Max(refreshedVersion, pivotCacheDefinition.RefreshedVersion.Value);
        else
            pivotCacheDefinition.RefreshedVersion = refreshedVersion;

        #endregion RefreshedVersion

        #region MinRefreshableVersion

        byte minRefreshableVersion = 3;
        if (pivotCacheDefinition.MinRefreshableVersion?.HasValue ?? false)
            pivotCacheDefinition.MinRefreshableVersion = Math.Max(minRefreshableVersion, pivotCacheDefinition.MinRefreshableVersion.Value);
        else
            pivotCacheDefinition.MinRefreshableVersion = minRefreshableVersion;

        #endregion MinRefreshableVersion

        pivotCacheDefinition.SaveData = pivotCache.SaveSourceData;
        pivotCacheDefinition.RefreshOnLoad = pivotCache.RefreshDataOnOpen;

        if (pivotCache.ItemsToRetainPerField == XLItemsToRetain.None)
            pivotCacheDefinition.MissingItemsLimit = 0U;
        else if (pivotCache.ItemsToRetainPerField == XLItemsToRetain.Max)
            pivotCacheDefinition.MissingItemsLimit = XLHelper.MaxRowNumber;
        else if (pivotCacheDefinition.MissingItemsLimit?.Value is 0U or XLHelper.MaxRowNumber)
            pivotCacheDefinition.MissingItemsLimit = null; // Automatic: the attribute the part was loaded with is stale.

        pivotCacheDefinition.CacheSource = BuildCacheSource(pivotCache);

        // Begin CacheFields
        var cacheFields = pivotCacheDefinition.CacheFields;
        if (cacheFields == null)
        {
            cacheFields = new CacheFields();
            pivotCacheDefinition.CacheFields = cacheFields;
        }

        WriteCacheFields(pivotCache, cacheFields);
        WriteCacheFieldNumberFormats(pivotCache, cacheFields, context);

        // End CacheFields

        WritePivotCacheId(pivotCacheDefinition, pivotCache);
    }

    /// <summary>
    /// Writes the <c>x14:pivotCacheDefinition</c> extension carrying the identifier a slicer cache
    /// binds to, when a slicer has asked for one.
    /// </summary>
    /// <remarks>
    /// <para>
    /// Only written when <see cref="XLPivotCache.PivotCacheId"/> is set, which happens either
    /// because the file already carried one or because a slicer was created against this cache.
    /// A pivot cache no slicer touches keeps the extension list it arrived with, empty or not.
    /// </para>
    /// <para>
    /// A cache read from a file already has its own extension in the DOM being patched, and it is
    /// updated in place rather than duplicated: two <c>x14:pivotCacheDefinition</c> elements under
    /// one extension list is not something Excel will accept.
    /// </para>
    /// </remarks>
    private static void WritePivotCacheId(PivotCacheDefinition pivotCacheDefinition, XLPivotCache pivotCache)
    {
        if (pivotCache.PivotCacheId is not { } pivotCacheId)
            return;

        var existing = pivotCacheDefinition.Descendants<X14.PivotCacheDefinition>().FirstOrDefault();
        if (existing is not null)
        {
            existing.PivotCacheId = pivotCacheId;
            return;
        }

        var extension = new PivotCacheDefinitionExtension { Uri = PivotCacheDefinitionExtensionUri };
        extension.AddNamespaceDeclaration("x14", OpenXmlConst.X14Main2009SsNs);
        extension.AppendChild(new X14.PivotCacheDefinition { PivotCacheId = pivotCacheId });

        var extensionList = pivotCacheDefinition.GetFirstChild<PivotCacheDefinitionExtensionList>();
        if (extensionList is null)
        {
            extensionList = new PivotCacheDefinitionExtensionList();
            pivotCacheDefinition.AppendChild(extensionList);
        }

        extensionList.AppendChild(extension);
    }

    private static CacheSource BuildCacheSource(XLPivotCache pivotCache)
    {
        var cacheSource = new CacheSource();

        if (pivotCache.Source is XLPivotSourceReference localSource)
        {
            // Do not quote worksheet name with whitespace here - issue #955
            var worksheetSource = localSource.UsesName
                ? new WorksheetSource { Name = XmlEncoder.EncodeString(localSource.Name) }
                : new WorksheetSource { Reference = localSource.Area.Value.Area.ToString(), Sheet = XmlEncoder.EncodeString(localSource.Area.Value.Name) };
            cacheSource.Type = SourceValues.Worksheet;
            cacheSource.AddChild(worksheetSource);
        }
        else if (pivotCache.Source is XLPivotSourceExternalWorkbook externalSource)
        {
            var worksheetSource = externalSource.UsesName
                ? new WorksheetSource { Id = externalSource.RelId, Name = XmlEncoder.EncodeString(externalSource.TableOrName) }
                : new WorksheetSource { Id = externalSource.RelId, Sheet = XmlEncoder.EncodeString(externalSource.Area.Value.Name), Reference = externalSource.Area.Value.Area.ToString() };
            cacheSource.Type = SourceValues.Worksheet;
            cacheSource.AddChild(worksheetSource);
        }
        else if (pivotCache.Source is XLPivotSourceConnection connectionSource)
        {
            cacheSource.Type = SourceValues.External;
            cacheSource.ConnectionId = connectionSource.ConnectionId;
        }
        else if (pivotCache.Source is XLPivotSourceConsolidation consolidationSource)
        {
            BuildConsolidationCacheSource(cacheSource, consolidationSource);
        }
        else if (pivotCache.Source is XLPivotSourceScenario)
        {
            cacheSource.Type = SourceValues.Scenario;
        }
        else
        {
            throw new UnreachableException();
        }

        return cacheSource;
    }

    private static void BuildConsolidationCacheSource(CacheSource cacheSource, XLPivotSourceConsolidation consolidationSource)
    {
        cacheSource.Type = SourceValues.Consolidation;
        var consolidation = new Consolidation
        {
            AutoPage = consolidationSource.AutoPage
        };

        // OpenXML SDK has few bugs here. Use AppendChild to add more children, AddChild keeps only one child.
        if (consolidationSource.Pages.Count > 0)
            consolidation.AddChild(BuildConsolidationPages(consolidationSource));

        consolidation.AddChild(BuildConsolidationRangeSets(consolidationSource));
        cacheSource.AddChild(consolidation);
    }

    private static Pages BuildConsolidationPages(XLPivotSourceConsolidation consolidationSource)
    {
        var pages = new Pages();
        foreach (var xlPageFilter in consolidationSource.Pages)
        {
            var page = new Page();
            foreach (var xlPageItem in xlPageFilter.PageItems)
                page.AppendChild(new PageItem { Name = XmlEncoder.EncodeString(xlPageItem) });

            pages.AppendChild(page);
        }

        return pages;
    }

    private static RangeSets BuildConsolidationRangeSets(XLPivotSourceConsolidation consolidationSource)
    {
        var rangeSets = new RangeSets();
        foreach (var xlRangeSet in consolidationSource.RangeSets)
            rangeSets.AppendChild(CreateRangeSet(xlRangeSet));

        return rangeSets;
    }

    private static RangeSet CreateRangeSet(XLPivotCacheSourceConsolidationRangeSet xlRangeSet)
    {
        var indexes = xlRangeSet.Indexes;
        var rangeSet = new RangeSet
        {
            FieldItemIndexPage1 = indexes.Count > 0 ? indexes[0] : null,
            FieldItemIndexPage2 = indexes.Count > 1 ? indexes[1] : null,
            FieldItemIndexPage3 = indexes.Count > 2 ? indexes[2] : null,
            FieldItemIndexPage4 = indexes.Count > 3 ? indexes[3] : null,
        };

        // Properties can't be set to null and be skipped, OpenXML SDK would
        // write out empty string. Don't touch them unless setting a value.
        if (xlRangeSet.RelId is not null)
            rangeSet.Id = xlRangeSet.RelId;

        if (xlRangeSet.UsesName)
        {
            rangeSet.Name = XmlEncoder.EncodeString(xlRangeSet.TableOrName);
        }
        else
        {
            var rangeArea = xlRangeSet.Area.Value;
            rangeSet.Sheet = XmlEncoder.EncodeString(rangeArea.Name);
            rangeSet.Reference = rangeArea.Area.ToString();
        }

        return rangeSet;
    }

    private static void WriteCacheFields(XLPivotCache pivotCache, CacheFields cacheFields)
    {
        for (var fieldIdx = 0; fieldIdx < pivotCache.FieldCount; ++fieldIdx)
        {
            var cacheFieldName = XmlEncoder.EncodeString(pivotCache.FieldNames[fieldIdx]);

            // Calculated fields have a formula and no database records or shared items.
            if (pivotCache.GetCalculatedFieldFormula(fieldIdx) is { } formula)
            {
                WriteCalculatedCacheField(cacheFields, cacheFieldName, XmlEncoder.EncodeString(formula));
                continue;
            }

            WriteRegularCacheField(pivotCache, cacheFields, fieldIdx, cacheFieldName);
        }
    }

    private static void WriteCacheFieldNumberFormats(XLPivotCache pivotCache, CacheFields cacheFields,
        SaveContext context)
    {
        foreach (var cacheField in cacheFields.Elements<CacheField>())
        {
            if (XmlEncoder.DecodeOrNull(cacheField.Name?.Value) is { } name &&
                pivotCache.TryGetFieldIndex(name, out var fieldIndex) &&
                context.GetNumberFormat(pivotCache.GetFieldNumberFormat(fieldIndex)) is { } numberFormatId)
                cacheField.NumberFormatId = checked((uint)numberFormatId);
        }
    }

    private static void WriteCalculatedCacheField(CacheFields cacheFields, string cacheFieldName, string formula)
    {
        var calcField = cacheFields
            .Elements<CacheField>()
            .FirstOrDefault(f => f.Name == cacheFieldName);

        if (calcField == null)
        {
            calcField = new CacheField
            {
                Name = cacheFieldName,
                Formula = formula,
                DatabaseField = false,
            };
            cacheFields.AppendChild(calcField);
        }
        else
        {
            calcField.Formula = formula;
            calcField.DatabaseField = false;
            calcField.SharedItems?.Remove();
        }
    }

    private static void WriteRegularCacheField(XLPivotCache pivotCache, CacheFields cacheFields, int fieldIdx, string cacheFieldName)
    {
        var fieldValues = pivotCache.GetFieldValues(fieldIdx);
        var xlSharedItems = pivotCache.GetFieldSharedItems(fieldIdx);

        // .CacheFields is cleared when workbook is begin saved
        // So if there are any entries, it would be from previous pivot tables
        // with an identical source range.
        // When pivot sources get its refactoring, this will not be necessary
        var cacheField = cacheFields
            .Elements<CacheField>()
            .FirstOrDefault(f => f.Name == cacheFieldName);

        if (cacheField == null)
        {
            cacheField = new CacheField { Name = cacheFieldName };
            cacheFields.AppendChild(cacheField);
        }

        // A grouping field (the months of a date field, or items grouped by hand) has no records,
        // and the reader of the records part counts on this attribute to know it.
        var isGroupingField = pivotCache.IsNonDatabaseField(fieldIdx);
        if (isGroupingField)
            cacheField.DatabaseField = false;

        // Excel writes no shared items for a grouping field: its items are the group items.
        if (isGroupingField && fieldValues.SharedCount == 0)
            cacheField.SharedItems?.Remove();
        else
            WriteSharedItems(cacheField, fieldValues, xlSharedItems);

        if (pivotCache.GetFieldGroupXml(fieldIdx) is { } fieldGroupXml)
            cacheField.FieldGroup = new FieldGroup(fieldGroupXml);
    }

    private static void WriteSharedItems(CacheField cacheField, XLPivotCacheValues fieldValues, XLPivotCacheSharedItems xlSharedItems)
    {
        cacheField.SharedItems ??= new SharedItems();
        var sharedItems = cacheField.SharedItems;
        sharedItems.RemoveAllChildren();

        sharedItems.Count = fieldValues.SharedCount != 0 ? checked((uint)xlSharedItems.Count) : null;

        WriteSharedItemStats(sharedItems, fieldValues.Stats);

        for (uint index = 0; index < xlSharedItems.Count; ++index)
        {
            var value = xlSharedItems.GetValue(index);
            var text = value.Type == XLPivotCacheValueType.String ? xlSharedItems.GetStringValue(index) : null;
            sharedItems.AppendChild(PivotCacheValueCodec.ToSharedItem(value, text, xlSharedItems.IsUnused(index)));
        }
    }

    private static void WriteSharedItemStats(SharedItems sharedItems, XLPivotCacheValuesStats stats)
    {
        // https://docs.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.shareditems?view=openxml-2.8.1#remarks
        // The following attributes are not required or used if there are no items in sharedItems.
        // - containsBlank
        // - containsSemiMixedTypes
        // - containsMixedTypes
        // - longText

        // Specifies a boolean value that indicates whether this field contains a blank value.
        sharedItems.ContainsBlank = OpenXmlHelper.GetBooleanValue(stats.ContainsBlank, false);

        sharedItems.ContainsDate = OpenXmlHelper.GetBooleanValue(stats.ContainsDate, false);

        // ISO29500: Specifies a boolean value that indicates whether this field contains more than one data type.
        // MS-OI29500: In Office, the containsMixedTypes attribute assumes that boolean and error shall be considered part of the string type.
        sharedItems.ContainsMixedTypes = OpenXmlHelper.GetBooleanValue(CountTypes(stats) > 1, false);

        // ISO29500: Specifies a boolean value that indicates that the field contains at least one value that is not a date.
        sharedItems.ContainsNonDate = OpenXmlHelper.GetBooleanValue(stats.ContainsNonDate, true);

        // Excel will have to repair the cache definition, if both @containsNumber and @containsDate are specified. Likely because
        // ultimately they are both numbers, but date has preference.
        if (stats.ContainsDate)
            WriteSharedItemDateStats(sharedItems, stats);
        else if (stats.ContainsNumber)
            WriteSharedItemNumberStats(sharedItems, stats);

        // ISO29500: A value of 1 or true indicates at least one text value, and can also contain a mix of other data types and blank values.
        // MS-OI29500: Office expects that the containsSemiMixedTypes attribute is true when the field contains text, blank, boolean or error values.
        var containsSemiMixedTypes = stats.ContainsString || stats.ContainsBlank;
        sharedItems.ContainsSemiMixedTypes = OpenXmlHelper.GetBooleanValue(containsSemiMixedTypes, true);

        // MS-OI29500: In Office, boolean and error are considered strings in the context of the containsString attribute.
        sharedItems.ContainsString = OpenXmlHelper.GetBooleanValue(stats.ContainsString, true);

        sharedItems.LongText = OpenXmlHelper.GetBooleanValue(stats.LongText, false);
    }

    /// <summary>
    /// The number of OOXML data types the field holds. Remember: Blank is not a type in OOXML, but is a value.
    /// </summary>
    private static int CountTypes(in XLPivotCacheValuesStats stats)
    {
        var typesCount = 0;
        if (stats.ContainsNumber)
            typesCount++;

        if (stats.ContainsString)
            typesCount++;

        if (stats.ContainsDate)
            typesCount++;

        return typesCount;
    }

    private static void WriteSharedItemDateStats(SharedItems sharedItems, in XLPivotCacheValuesStats stats)
    {
        // If the field contains a date, the number values are considered serial date times.

        // This is an exception to the "1900 is a leap year". Values are saved correctly, i.e starting at 1899-12-30.
        long? minValueAsDateTime = stats.MinValue is not null ? DateTime.FromOADate(stats.MinValue.Value).Ticks : null;
        long? maxValueAsDateTime = stats.MaxValue is not null ? PivotCacheMaxDate.ToAttribute(DateTime.FromOADate(stats.MaxValue.Value)).Ticks : null;

        var minDateTicks = NullableMin(stats.MinDate?.Ticks, minValueAsDateTime);
        var maxDateTicks = NullableMax(stats.MaxDate?.Ticks, maxValueAsDateTime);

        // @minDate/@maxDate can be present, only if at least one child is a d element.
        sharedItems.MinDate = minDateTicks is not null ? new DateTime(minDateTicks.Value, DateTimeKind.Unspecified) : null;
        sharedItems.MaxDate = maxDateTicks is not null ? new DateTime(maxDateTicks.Value, DateTimeKind.Unspecified) : null;
    }

    private static void WriteSharedItemNumberStats(SharedItems sharedItems, in XLPivotCacheValuesStats stats)
    {
        // Don't indicate that date field with numbers contains numbers, Excel would refuse to load the file
        sharedItems.ContainsNumber = OpenXmlHelper.GetBooleanValue(stats.ContainsNumber, false);

        // @containsInteger has a prerequisite @containsNumber, MS-OI29500: In Office, @containsNumber shall be 1 or true when @containsInteger is specified.
        // MS-OI29500: In Office, a value of 1 or true for the containsInteger attribute indicates this field contains only integer values and does not contain non - integer numeric values.
        sharedItems.ContainsInteger = OpenXmlHelper.GetBooleanValue(stats.ContainsInteger, false);

        sharedItems.MinValue = stats.MinValue;
        sharedItems.MaxValue = stats.MaxValue;
    }

    private static long? NullableMin(long? val1, long? val2)
    {
        if (val1 is null || val2 is null)
            return val1 ?? val2;

        return Math.Min(val1.Value, val2.Value);
    }

    private static long? NullableMax(long? val1, long? val2)
    {
        if (val1 is null || val2 is null)
            return val1 ?? val2;

        return Math.Max(val1.Value, val2.Value);
    }
}
