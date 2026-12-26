using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using DocumentFormat.OpenXml.Packaging;
using XLibur.Excel.Coordinates;
using XLibur.Excel.Drawings;
using XLibur.Excel.IO;
using XLibur.Excel.IO.Packaging;
using XLibur.Excel.Tables;

namespace XLibur.Excel;

public partial class XLWorkbook
{
    #region Nested type: SaveContext

    internal sealed class SaveContext
    {
        public SaveContext()
        {
            DifferentialFormats = new Dictionary<XLStyleValue, int>();
            ColorFilterDxfIds = new Dictionary<(XLColorKey, bool), int>();
            RelIdGenerator = new RelIdGenerator();
            SharedFonts = new Dictionary<(XLFontValue, XLFontElements), FontInfo>();
            SharedNumberFormats = new Dictionary<XLNumberFormatValue, NumberFormatInfo>();
            SharedStyles = new Dictionary<XLStyleValue, StyleInfo>();
            TableNames = [];
            PivotCacheIds = new Dictionary<XLPivotCache, uint>();
        }

        public Dictionary<XLStyleValue, int> DifferentialFormats { get; private set; }

        /// <summary>
        /// Maps (color key, byCellColor) to a dxf index for auto-filter color filters.
        /// </summary>
        public Dictionary<(XLColorKey Color, bool ByCellColor), int> ColorFilterDxfIds { get; private set; }

        public Dictionary<string, int> LoadedDxfIds { get; } = new(StringComparer.Ordinal);

        public RelIdGenerator RelIdGenerator { get; private set; }
        /// <summary>
        /// The font id of each font, with the elements of the loaded font it came from, if any (#978).
        /// </summary>
        public Dictionary<(XLFontValue Font, XLFontElements Elements), FontInfo> SharedFonts { get; private set; }
        public Dictionary<XLNumberFormatValue, NumberFormatInfo> SharedNumberFormats { get; private set; }
        public Dictionary<XLStyleValue, StyleInfo> SharedStyles { get; private set; }
        public HashSet<string> TableNames { get; private set; }

        /// <summary>
        /// Whether this save has already run a full recalculation of the workbook, while
        /// calculating dirty formulas for their cached values. After it, every formula is either
        /// calculated or left dirty by it, so no later formula of the same save needs another pass.
        /// </summary>
        public bool FormulasRecalculated { get; set; }

        /// <summary>
        /// The id each pivot cache is written under, assigned while the <c>pivotCaches</c>
        /// element of workbook.xml is rebuilt and read back when each pivot table part writes
        /// its <c>cacheId</c> attribute. The id is a position in that rebuilt element, so it
        /// belongs to the save rather than to the cache, and is only meaningful within one.
        /// </summary>
        public Dictionary<XLPivotCache, uint> PivotCacheIds { get; private set; }

        /// <summary>
        /// The <c>table/@id</c> each table is written under, assigned before any table part is
        /// written and read back when a table slicer's cache names the table it filters.
        /// </summary>
        /// <remarks>
        /// A loaded table keeps the id it was loaded with, because a slicer cache the save does not
        /// rewrite names the table by it (#903).
        /// </remarks>
        public Dictionary<XLTable, uint> TableIds { get; } = new();

        internal LoadedDifferentialFormats? LoadedDxfs { get; set; }

        /// <summary>
        /// Whether the save wrote a hyperlink whose target the SDK holds through a stand-in
        /// (<see cref="IO.Packaging.StandInTargets"/>): one copied or opened from a loaded workbook.
        /// </summary>
        public bool WroteStandIn { get; set; }

        /// <summary>
        /// The targets that parts copied from a template hold through a stand-in, by the stand-in,
        /// or null when the save copied none (<see cref="TemplateSheetSource"/>).
        /// </summary>
        public Dictionary<string, string>? CopiedTargetsByStandIn { get; set; }

        /// <summary>
        /// A map of shared string ids. The index is the actual index from sharedStringId, and
        /// the value is a mapped stringId to write to a file. The mapped stringId has no gaps
        /// between ids.
        /// </summary>
        public int[] SstMap { get; set; } = null!;

        private bool? _sharedStringsAtFileIndices;

        /// <summary>
        /// Does this save write every loaded text at the index the file had it (see
        /// <see cref="SharedStringTable.WritesTextsAtFileIndices"/>)? Asked once per save, and only
        /// when a sheet could keep its cells.
        /// </summary>
        internal bool SharedStringsAtFileIndices(SharedStringTable sst)
            => _sharedStringsAtFileIndices ??= sst.WritesTextsAtFileIndices(SstMap);

        /// <summary>
        /// Whether the package being saved already had a styles part. Its <c>cellXfs</c> are kept
        /// and only appended to, so a cell kept from the file still names the same format; a new
        /// styles part numbers them afresh.
        /// </summary>
        public bool StylesheetWasLoaded { get; set; }

        /// <summary>
        /// Whether this save put none or gray125 at fill position 0 or 1, which Excel reserves for
        /// them, where the package had another fill or none. A <c>cellXf</c> kept from the file that
        /// names that position then names a different fill, so no cell can be kept as the file had it.
        /// </summary>
        public bool ReservedFillsReplaced { get; set; }

        /// <summary>
        /// Each worksheet part this save wrote or left as it was, with the part minus its cells and
        /// the cells as saved, for the next save to compare against (#719). The cells are null when
        /// the sheet's record of them still holds or it has none, and the checksum is null when the part
        /// needs no check (<see cref="XLWorksheet.SavedPartChecksum"/>). The workbook takes these only once the destination
        /// of this save is the source of the next one (<see cref="KeepWhatTheSaveWrote"/>).
        /// </summary>
        internal List<(XLWorksheet Sheet, byte[] Markup, SheetDataBaseline? Cells, Func<PartChecksum?>? Checksum)>
            PartsForNextSave { get; } = [];

        /// <summary>
        /// The checksums the new package has once it is written, by entry name, or null when the save
        /// edits a package.
        /// </summary>
        internal Dictionary<string, PartChecksum>? NewPartChecksums { get; init; }

        /// <summary>The package this save edits, or null when it writes a new one.</summary>
        internal XLZipPackage? EditedPackage { get; init; }

        /// <summary>Does the package being edited still have <paramref name="part"/> as <paramref name="checksum"/> records it?</summary>
        internal bool FileStillHas(OpenXmlPart part, PartChecksum checksum) =>
            EditedPackage is { } package && package.PartExists(part.Uri)
            && package.GetPart(part.Uri) is XLZipPackagePart inFile && inFile.ChecksumInFile == checksum;

        /// <summary>
        /// Each free-floating picture this save wrote, with the drawing id and image link it was
        /// written under. A save renumbers the drawing ids, and the next save finds a picture's anchor
        /// by both, so the picture takes them, but only once the destination of this save is the
        /// source of the next one (<see cref="KeepWhatTheSaveWrote"/>). A save that fails leaves the
        /// old ones, which are what the old source still has (#781).
        /// </summary>
        internal List<(XLPicture Picture, int Id, string RelId, string PictureXml)> PictureIdsForNextSave { get; } = [];

        /// <summary>
        /// What the model takes from this save once its destination is the source of the next one
        /// (<see cref="KeepWhatTheSaveWrote"/>): the drawing id each shape was written under, and the
        /// end of each drawing id repair (spec 15, #859). A save that fails runs none of them.
        /// </summary>
        internal List<Action> KeepAfterSave { get; } = [];

        /// <summary>
        /// 1-based index into <c>cellMetadata</c> records for the XLDAPR (dynamic array)
        /// metadata type. When <c>null</c>, no dynamic array formulas are present.
        /// </summary>
        public uint? DynamicArrayMetaIndex { get; set; }

        /// <summary>
        /// The rich values this save writes, and the vm index of each cell that names one. Null when the
        /// workbook keeps the rich data it loaded as the file has it, and each cell its vm index.
        /// </summary>
        internal RichValuePlan? RichValues { get; set; }

        /// <summary>
        /// How many extended charts (<c>chartEx</c> parts) this save has written. Their part names
        /// are numbered from it, so they start again at <c>chartEx1</c> in every save.
        /// </summary>
        public int ExtendedChartCount { get; set; }

        internal int GetSharedStringId(XLCell xlCell, string text)
        {
            return GetSharedStringId(xlCell.MemorySstId, xlCell.SheetPoint);
        }

        internal int GetSharedStringId(int memorySstId, Point point)
        {
            var sharedStringId = SstMap[memorySstId];
            if (sharedStringId < 0)
            {
                throw new UnreachableException($"Unable to find SST id {memorySstId} in shared string table for cell {point}. " +
                                               "That likely means reference counting is broken. As a stop-gap, try to set the " +
                                               "text value to an unused cell to increase number of references for the text.");
            }

            return sharedStringId;
        }

        /// <summary>
        /// The id <paramref name="pivotCache"/> is written under. Every cache reachable from a
        /// pivot table is registered while <c>pivotCaches</c> is rebuilt, which happens before
        /// any pivot table part is written, so a miss means the two have gone out of step.
        /// </summary>
        internal uint GetPivotCacheId(XLPivotCache pivotCache)
        {
            if (!PivotCacheIds.TryGetValue(pivotCache, out var cacheId))
            {
                throw new UnreachableException(
                    "Pivot cache was not assigned an id while the workbook pivotCaches element was rebuilt. " +
                    "Every cache used by a pivot table is registered there before any pivot table part is " +
                    "written, so the pivot table being written references a cache the workbook does not list.");
            }

            return cacheId;
        }

        internal int? GetNumberFormat(XLNumberFormatValue? numberFormat)
        {
            if (numberFormat is null)
                return null;

            return SharedNumberFormats.TryGetValue(numberFormat, out var customFormat)
                ? customFormat.NumberFormatId
                : numberFormat.NumberFormatId;
        }
    }

    #endregion Nested type: SaveContext

    #region Nested type: RelType

    internal enum RelType
    {
        Workbook
    }

    #endregion Nested type: RelType

    #region Nested type: RelIdGenerator

    internal sealed class RelIdGenerator
    {
        private readonly Dictionary<RelType, HashSet<string>> _relIds = new();

        private void AddValues(IEnumerable<string> values, RelType relType)
        {
            if (!_relIds.TryGetValue(relType, out var set))
            {
                set = new HashSet<string>();
                _relIds.Add(relType, set);
            }

            set.UnionWith(values);
        }

        /// <summary>
        /// Add all existing rel ids present on the parts or workbook to the generator, so they are not duplicated again.
        /// </summary>
        public void AddExistingValues(WorkbookPart workbookPart, XLWorkbook xlWorkbook)
        {
            AddValues(workbookPart.Parts.Select(p => p.RelationshipId), RelType.Workbook);
            AddValues(xlWorkbook.WorksheetsInternal.Cast<XLWorksheet>().Where(ws => !string.IsNullOrWhiteSpace(ws.RelId)).Select(ws => ws.RelId!), RelType.Workbook);
            AddValues(xlWorkbook.WorksheetsInternal.Cast<XLWorksheet>().Where(ws => !string.IsNullOrWhiteSpace(ws.LegacyDrawingId)).Select(ws => ws.LegacyDrawingId!), RelType.Workbook);
            AddValues(xlWorkbook.WorksheetsInternal
                .Cast<XLWorksheet>()
                .SelectMany(ws => ws.Tables.Cast<XLTable>())
                .Where(t => !string.IsNullOrWhiteSpace(t.RelId))
                .Select(t => t.RelId!), RelType.Workbook);

            foreach (var xlWorksheet in xlWorkbook.WorksheetsInternal.Cast<XLWorksheet>())
            {
                // if the worksheet is new, it doesn't have RelId yet.
                if (string.IsNullOrEmpty(xlWorksheet.RelId) || !workbookPart.TryGetPartById(xlWorksheet.RelId, out var part))
                    continue;

                var worksheetPart = (WorksheetPart)part;
                AddValues(worksheetPart.HyperlinkRelationships.Select(hr => hr.Id), RelType.Workbook);
                AddValues(worksheetPart.Parts.Select(p => p.RelationshipId), RelType.Workbook);
                if (worksheetPart.DrawingsPart != null)
                    AddValues(worksheetPart.DrawingsPart.Parts.Select(p => p.RelationshipId), RelType.Workbook);
            }
        }

        public string GetNext(RelType relType)
        {
            if (!_relIds.TryGetValue(relType, out var set))
            {
                set = [];
                _relIds.Add(relType, set);
            }

            var id = set.Count + 1;
            while (true)
            {
                var relId = string.Concat("rId", id);
                if (set.Add(relId))
                {
                    return relId;
                }
                id++;
            }
        }

        /// <summary>
        /// Record an ID the caller keeps from an earlier load or save, so <see cref="GetNext"/>
        /// never hands it to another relationship in this save.
        /// </summary>
        public void Reserve(RelType relType, string relId)
        {
            AddValues([relId], relType);
        }

        public void Reset(RelType relType)
        {
            _relIds.Remove(relType);
        }
    }

    #endregion Nested type: RelIdGenerator

    #region Nested type: FontInfo

    internal struct FontInfo
    {
        public XLFontValue Font;
        public XLFontElements FontElements;
        public uint FontId;
    }

    #endregion Nested type: FontInfo

    #region Nested type: FillInfo

    internal struct FillInfo
    {
        public XLFillValue Fill;
        public uint FillId;
    }

    #endregion Nested type: FillInfo

    #region Nested type: BorderInfo

    internal struct BorderInfo
    {
        public XLBorderValue Border;
        public uint BorderId;
    }

    #endregion Nested type: BorderInfo

    #region Nested type: NumberFormatInfo

    internal struct NumberFormatInfo
    {
        public XLNumberFormatValue NumberFormat;
        public int NumberFormatId;
    }

    #endregion Nested type: NumberFormatInfo

    #region Nested type: StyleInfo

    internal struct StyleInfo
    {
        public uint BorderId;
        public uint FillId;
        public uint FontId;
        public bool IncludeQuotePrefix;
        public int NumberFormatId;
        public XLStyleValue Style;
        public uint StyleId;

        /// <summary>
        /// The named cell style the style is written in: its own, when the stylesheet has it, or
        /// <c>null</c> for Normal (#977).
        /// </summary>
        public string? CellStyleName;

        /// <summary>The <c>xfId</c> of <see cref="CellStyleName"/>, which a new cell format is written with.</summary>
        public uint CellStyleFormatId;
    }

    #endregion Nested type: StyleInfo
}
