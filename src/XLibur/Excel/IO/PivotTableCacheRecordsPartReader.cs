using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;

namespace XLibur.Excel.IO;

/// <summary>
/// Reads the records part of a pivot cache into the fields the definition declared. The counterpart of
/// <see cref="PivotTableCacheRecordsPartWriter"/>, so the two can be tested against each other.
/// </summary>
internal static class PivotTableCacheRecordsPartReader
{
    internal static void Read(PivotCacheRecords recordsPart, XLPivotCache pivotCache)
    {
        // Number of records can be rather large, preallocate capacity to avoid reallocation.
        var recordCount = recordsPart.Count?.Value is not null
            ? checked((int)recordsPart.Count.Value)
            : 0;
        pivotCache.AllocateRecordCapacity(recordCount);

        // Non-database fields (calculated and grouping) don't have records — only database fields do.
        var databaseFields = pivotCache.GetDatabaseFieldIndexes();
        foreach (var record in recordsPart.Elements<PivotCacheRecord>())
        {
            // Record column i holds the value of the i-th database field. A comment or processing
            // instruction is not a column.
            var recordColIdx = 0;
            foreach (var recordItem in record.ChildElements)
            {
                if (recordItem is OpenXmlMiscNode)
                    continue;
                if (recordColIdx == databaseFields.Length)
                    throw PartStructureException.IncorrectElementsCount();

                var fieldValues = pivotCache.GetFieldValues(databaseFields[recordColIdx++]);

                // Don't add values to the shared items of a cache when record value is added, because we want 1:1
                // read/write. Read them from definition. Whatever is in shared items now should be written out,
                // unless there is a cache refresh. Basically trust the author of the workbook that it is valid.
                AddRecordItem(fieldValues, recordItem);
            }

            if (recordColIdx != databaseFields.Length)
                throw PartStructureException.IncorrectElementsCount();
        }
    }

    private static void AddRecordItem(XLPivotCacheValues fieldValues, OpenXmlElement recordItem)
    {
        // Only a record can hold an index (`x`) into the shared items; every other item is a value.
        if (recordItem is FieldItem indexItem)
            fieldValues.AddIndex(GetFieldIndex(indexItem, fieldValues.SharedCount));
        else
            PivotCacheValueCodec.ReadValue(fieldValues, recordItem);
    }

    private static uint GetFieldIndex(FieldItem indexItem, int sharedCount)
    {
        var index = indexItem.Val?.Value ?? throw PartStructureException.MissingAttribute();
        if (index >= sharedCount)
            throw PartStructureException.IncorrectAttributeValue();

        return index;
    }
}
