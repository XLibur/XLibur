using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Xml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using XLibur.Excel.ContentManagers;
using XLibur.Excel.Coordinates;
using XLibur.Excel.Exceptions;
using XLibur.Excel.IO.Packaging;
using XLibur.Excel.Tables;
using static XLibur.Excel.IO.OpenXmlConst;
using static XLibur.Excel.XLWorkbook;

namespace XLibur.Excel.IO;

internal static class WorksheetPartWriter
{
    internal static void GenerateWorksheetPartContent(
        bool partIsEmpty,
        WorksheetPart worksheetPart,
        XLWorksheet xlWorksheet,
        SaveOptions options,
        SaveContext context)
    {
        // Taken whether or not it is used: once this save has written the part, the markup kept from
        // the load or the last save describes a part that no longer exists. The save hands the next
        // one the markup of the part it leaves instead (#719).
        var loadedMarkup = xlWorksheet.TakePartWithoutSheetData();

        // Another workbook or program may have written the file since the last save. Markup kept from
        // that save could then name drawings and tables the file no longer has.
        if (xlWorksheet.SavedPartChecksum is { } checksum && !context.FileStillHas(worksheetPart, checksum))
            loadedMarkup = null;

        var worksheetDom = GetWorksheetDom(partIsEmpty, worksheetPart, xlWorksheet, loadedMarkup, options, context);

        // Only a part the load or the last save kept can be kept, whole or only its cells.
        if (partIsEmpty || loadedMarkup is null || !LoadedSheetData.CanKeepCells(xlWorksheet, options, context))
        {
            WriteFromModel(worksheetDom, worksheetPart, xlWorksheet, loadedMarkup is not null, options, context);
            return;
        }

        // From here the cells have not changed since the sheet recorded them (CellsChangedSinceLoad),
        // so that record still describes the cells this save leaves, kept or written from the model.
        // The next save compares against it: null keeps it.

        // Tier 1 of #702: the part is not opened, so the package keeps it as the file had it, and the
        // markup that described it still does.
        if (WritesAsLoaded(worksheetDom, loadedMarkup))
        {
            context.PartsForNextSave.Add((xlWorksheet, loadedMarkup, null, null));
            return;
        }

        // Tier 2: read before StreamToPart replaces the part.
        using var loadedSheetData = LoadedSheetData.TryRead(worksheetPart, loadedMarkup, worksheetDom);
        var (rewritten, _) = StreamToPart(worksheetDom, worksheetPart, xlWorksheet, loadedSheetData, context, options);
        if (rewritten is not null)
            context.PartsForNextSave.Add((xlWorksheet, rewritten, null, null));
    }

    /// <summary>
    /// Writes the part with every cell from the model, and hands the markup of the part to the next save.
    /// </summary>
    private static void WriteFromModel(Worksheet worksheetDom, WorksheetPart worksheetPart, XLWorksheet xlWorksheet,
        bool hasLoadedMarkup, SaveOptions options, SaveContext context)
    {
        var (written, writtenChecksum) = StreamToPart(worksheetDom, worksheetPart, xlWorksheet, null, context, options);

        // A sheet with no kept part, such as one made in code, hands on its markup only. The next
        // save then does not read this part back, but still writes every cell from the model. An
        // older record of the cells may not describe the part just written, so it is dropped.
        if (!hasLoadedMarkup)
            xlWorksheet.ForgetLoadedCells();

        // The cells are recorded once they are written: writing them can evaluate formulas.
        if (written is not null)
        {
            var cells = xlWorksheet.HasRecordedCells ? SheetDataBaseline.Capture(xlWorksheet) : null;
            context.PartsForNextSave.Add((xlWorksheet, written, cells, cells is null ? ChecksumOnceSaved(worksheetPart, writtenChecksum, context) : null));
        }
    }

    /// <summary>
    /// Gives the checksum of the part once the package is closed: the one <paramref name="taken"/> as an
    /// edited package's part was written, or the one the new package computed.
    /// </summary>
    private static Func<PartChecksum?> ChecksumOnceSaved(WorksheetPart part, PartChecksum? taken, SaveContext context)
    {
        if (context.NewPartChecksums is not { } checksums)
            return () => taken;

        var entryName = part.Uri.OriginalString.TrimStart('/');
        return () => checksums.TryGetValue(entryName, out var checksum) ? checksum : null;
    }

    /// <summary>
    /// Would the part be written as the load read it, apart from its cells? Compares the markup the
    /// save would write around the cells with the markup the load kept.
    /// </summary>
    /// <param name="worksheet">The DOM the save writes, with its <c>&lt;sheetData&gt;</c> empty.</param>
    /// <param name="loadedMarkup">The part as the load read it, with its <c>&lt;sheetData&gt;</c> emptied.</param>
    /// <remarks>
    /// The comparison is by <see cref="XmlInfoset"/>, not by bytes. A file XLibur or ClosedXML wrote
    /// can differ from what a save writes in how it spells the same thing, such as where the root
    /// declares its namespaces. Every change outside the cells shows up: views, columns, merges,
    /// conditional formats, page setup, and the relationship ids that hyperlinks, drawings, comments
    /// and tables are written with. A sheet from Excel seldom matches, because XLibur writes more
    /// defaults than Excel does; it keeps its cells through tier 2.
    /// <para>
    /// A kept part is taken as the one the load read. The package being saved is a copy of the one
    /// the workbook was loaded from, and every part a save does not write, such as images or
    /// printer settings, is taken from it on the same trust. Checking the part would mean opening
    /// it, and an opened part is compressed again.
    /// </para>
    /// </remarks>
    private static bool WritesAsLoaded(Worksheet worksheet, byte[] loadedMarkup)
    {
        using var regenerated = new MemoryStream();
        using (var xml = PartXmlWriter.Create(regenerated, closeOutput: false))
        {
            WriteRootStartTag(xml, worksheet);
            foreach (var child in worksheet.ChildElements)
                child.WriteTo(xml);

            xml.WriteEndElement();
        }

        regenerated.Position = 0;
        using var loaded = new MemoryStream(loadedMarkup, writable: false);
        return XmlInfoset.AreEquivalent(loaded, regenerated);
    }

    /// <summary>
    /// Reads the existing worksheet part into a detached DOM, substituting an empty
    /// <see cref="SheetData"/> for the stored one.
    /// </summary>
    /// <remarks>
    /// Reading the part as it stands and calling <c>LoadCurrentElement</c> on
    /// <c>&lt;worksheet&gt;</c> materialises the entire part — every <c>&lt;row&gt;</c> and every
    /// <c>&lt;c&gt;</c> as an OpenXML object — and <see cref="StreamToPart"/> then discards all of
    /// it, because cells are streamed from the value slices instead. On a workbook holding
    /// 20,000 x 21 cells that discarded DOM was most of the ~1.3 s and ~278 MB it took to save a
    /// file nobody had changed; even on a template whose sheets hold 100 rows it was 41% of save
    /// time. It also defeated the memory intent already recorded against the SheetData region
    /// below.
    /// <para>
    /// An empty <see cref="SheetData"/> satisfies everything downstream: it is what
    /// <c>Elements&lt;SheetData&gt;().First()</c> finds, what the content manager anchors
    /// insertions on, and what <see cref="StreamToPart"/> matches to know where to splice the
    /// streamed cells in.
    /// </para>
    /// <para>
    /// Accessing the part through <c>worksheetPart.Worksheet</c> is not an option: that creates an
    /// attached DOM which the SDK tracks and writes back to the part on its own.
    /// </para>
    /// <para>
    /// When the load kept the part with its cells already cut out
    /// (<see cref="XLWorksheet.TakePartWithoutSheetData"/>), that copy is read instead, and the part
    /// is not read at all.
    /// </para>
    /// </remarks>
    private static Worksheet ReadWorksheetDomWithoutSheetData(WorksheetPart worksheetPart, byte[]? loadedMarkup)
    {
        using var withoutRows = loadedMarkup is not null
            ? new MemoryStream(loadedMarkup, writable: false)
            : CopyPartWithEmptySheetData(worksheetPart);
        using var reader = new OpenXmlPartReader(withoutRows, worksheetPart.Features, default);

        // Create reads the XML declaration only, so the first Read lands on <worksheet>.
        if (!reader.Read())
            throw new ArgumentException("Worksheet part should contain worksheet xml, but is empty.");

        return (Worksheet)reader.LoadCurrentElement()!;
    }

    /// <summary>
    /// Copies the worksheet part into memory with <c>&lt;sheetData&gt;</c> reduced to an empty
    /// element, leaving every other byte of markup as it was.
    /// </summary>
    /// <remarks>
    /// The DOM is still built by a single <c>LoadCurrentElement</c> over a single document, and
    /// that is what makes this safe. Loading the top-level children individually instead — each
    /// appended to a hand-built root — is faster still, but it changes what gets written: a child
    /// parsed on its own records the namespace declarations it needs rather than inheriting the
    /// root's, so a part whose root uses a default namespace round-trips its
    /// <c>mc:AlternateContent</c> subtrees as <c>&lt;controls xmlns="…"&gt;</c> where the file had
    /// <c>&lt;x:controls&gt;</c>. Equivalent XML, different bytes, and this library holds itself to
    /// byte-level round-trip fidelity.
    /// <para>
    /// The expensive part is skipped either way: rows are tokenised once by a raw reader instead
    /// of being materialised into OpenXML objects the caller discards. What gets copied twice is
    /// everything *except* <c>&lt;sheetData&gt;</c>, which on any sheet worth optimising is a
    /// rounding error.
    /// </para>
    /// </remarks>
    private static MemoryStream CopyPartWithEmptySheetData(WorksheetPart worksheetPart)
    {
        var buffer = new MemoryStream();

        using (var partStream = worksheetPart.GetStream(FileMode.Open, FileAccess.Read))
        using (var reader = PartXmlReader.CreateVerbatim(partStream))
        using (var writer = PartXmlWriter.Create(buffer, closeOutput: false))
        {
            if (reader.MoveToContent() != XmlNodeType.Element)
                throw new ArgumentException("Worksheet part should contain worksheet xml, but is empty.");

            writer.WriteStartElement(reader.Prefix, reader.LocalName, reader.NamespaceURI);
            writer.WriteAttributes(reader, defattr: true);

            if (!reader.IsEmptyElement)
            {
                reader.Read(); // Into the first child.

                // WriteNode and Skip both leave the reader on the next node, so nothing in this
                // loop calls Read again.
                while (!reader.EOF && reader.NodeType != XmlNodeType.EndElement)
                {
                    if (reader.NodeType == XmlNodeType.Element &&
                        reader.LocalName == "sheetData" &&
                        reader.NamespaceURI == Main2006SsNs)
                    {
                        writer.WriteStartElement(reader.Prefix, reader.LocalName, reader.NamespaceURI);
                        writer.WriteEndElement();
                        reader.Skip();
                    }
                    else
                    {
                        writer.WriteNode(reader, defattr: true);
                    }
                }
            }

            writer.WriteEndElement();
        }

        buffer.Position = 0;
        return buffer;
    }

    private static Worksheet GetWorksheetDom(
        bool partIsEmpty,
        WorksheetPart worksheetPart,
        XLWorksheet xlWorksheet,
        byte[]? loadedMarkup,
        SaveOptions options,
        SaveContext context)
    {
        if (options.ConsolidateConditionalFormatRanges)
        {
            xlWorksheet.ConditionalFormats.Consolidate();
        }

        #region Worksheet

        var worksheet = partIsEmpty ? new Worksheet() : ReadWorksheetDomWithoutSheetData(worksheetPart, loadedMarkup);

        // First, so the default namespace is the first declaration, as Excel writes it. A loaded root
        // that binds the namespace to a prefix, such as x:, keeps it.
        ExcelNamespaceConvention.Apply(worksheet);

        if (worksheet.NamespaceDeclarations.All(ns => ns.Value != RelationshipsNs))
            worksheet.AddNamespaceDeclaration("r", RelationshipsNs);

        // We store the x14ac:dyDescent attribute (if set by a xlRow) in a row element. It's an optional attribute, and it
        // needs a declared namespace. To avoid writing namespace to each <x:row> element during streaming, write it to
        // every sheet part ahead of time. The namespace has to be marked as ignorable, because OpenXML SDK validator will
        // refuse to validate it because it's an optional extension (see ISO29500 part 3).
        // A loaded part gets them only when a row has the attribute, so a file that had no use for
        // them is not given them (#722).
        if (worksheet.NamespaceDeclarations.All(ns => ns.Value != X14Ac2009SsNs)
            && (partIsEmpty || HasRowWithDyDescent(xlWorksheet)))
        {
            worksheet.AddNamespaceDeclaration("x14ac", X14Ac2009SsNs);
            if (worksheet.NamespaceDeclarations.All(ns => ns.Value != MarkupCompatibilityNs))
                worksheet.AddNamespaceDeclaration("mc", MarkupCompatibilityNs);

            worksheet.SetAttribute(new OpenXmlAttribute("mc", "Ignorable", MarkupCompatibilityNs, "x14ac"));
        }

        #endregion Worksheet

        var cm = new XLWorksheetContentManager(worksheet);

        SheetViewWriter.WriteSheetProperties(worksheet, cm, xlWorksheet);
        SheetViewWriter.WriteSheetDimension(worksheet, cm, xlWorksheet);
        SheetViewWriter.WriteSheetViews(worksheet, cm, xlWorksheet);

        var maxOutlineColumn = 0;
        if (xlWorksheet.ColumnCount() > 0)
            maxOutlineColumn = xlWorksheet.GetMaxColumnOutline();

        var maxOutlineRow = 0;
        if (xlWorksheet.RowCount() > 0)
            maxOutlineRow = xlWorksheet.GetMaxRowOutline();

        SheetViewWriter.WriteSheetFormatProperties(worksheet, cm, xlWorksheet,
            maxOutlineColumn, maxOutlineRow);

        ColumnWriter.WriteColumns(worksheet, cm, xlWorksheet, context.SharedStyles, partIsEmpty);

        #region SheetData

        if (!worksheet.Elements<SheetData>().Any())
        {
            var previousElement = cm.GetPreviousElementFor(XLWorksheetContents.SheetData);
            worksheet.InsertAfter(new SheetData(), previousElement);
        }

        var sheetData = worksheet.Elements<SheetData>().First();
        cm.SetElement(XLWorksheetContents.SheetData, sheetData);

        // Sheet data is not updated in the Worksheet DOM here, because it is later being streamed directly to the file
        // without an intermediate DOM representation. This is done to save memory, which is especially problematic
        // for large sheets.

        #endregion SheetData

        SheetProtectionWriter.WriteSheetProtection(worksheet, cm, xlWorksheet);
        AutoFilterWriter.WriteAutoFilter(worksheet, cm, xlWorksheet, context);

        WriteMergeCells(worksheet, cm, xlWorksheet);

        ConditionalFormattingWriter.WriteConditionalFormatting(worksheet, cm, xlWorksheet, context);
        ConditionalFormattingWriter.WriteSparklines(worksheet, cm, xlWorksheet);
        DataValidationWriter.WriteDataValidations(worksheet, cm, xlWorksheet, options);
        PageSetupWriter.WriteHyperlinks(worksheet, cm, xlWorksheet, worksheetPart, context);
        PageSetupWriter.WritePrintOptions(worksheet, cm, xlWorksheet);
        PageSetupWriter.WritePageMargins(worksheet, cm, xlWorksheet);
        PageSetupWriter.WritePageSetup(worksheet, cm, xlWorksheet);
        PageSetupWriter.WriteHeaderFooter(worksheet, cm, xlWorksheet);
        PageSetupWriter.WriteRowBreaks(worksheet, cm, xlWorksheet);
        PageSetupWriter.WriteColumnBreaks(worksheet, cm, xlWorksheet);

        PopulateTablePartReferences(xlWorksheet.Tables, worksheet, cm);

        PictureWriter.WriteDrawings(worksheet, cm, xlWorksheet, worksheetPart, context);
        ChartWriter.WriteCharts(worksheet, cm, xlWorksheet, worksheetPart, context);
        SlicerWriter.WriteSlicers(worksheet, cm, xlWorksheet, worksheetPart, context);
        TimelineWriter.WriteTimelines(worksheet, cm, xlWorksheet, worksheetPart, context);
        PictureWriter.WriteLegacyDrawing(worksheet, cm, xlWorksheet);
        HeaderFooterImageWriter.WriteHeaderFooterImages(worksheet, cm, xlWorksheet, worksheetPart, context);

        return worksheet;
    }

    private static bool HasRowWithDyDescent(XLWorksheet xlWorksheet)
    {
        foreach (var row in xlWorksheet.Internals.RowsCollection.Values)
        {
            if (row.DyDescent is not null)
                return true;
        }

        return false;
    }

    /// <summary>
    /// Does <paramref name="mergeCells"/> hold the sheet's merged ranges, each once, in any order,
    /// with a count that matches?
    /// </summary>
    private static bool MergesAsLoaded(MergeCells mergeCells, XLWorksheet xlWorksheet)
    {
        var merged = xlWorksheet.Internals.MergedRanges;
        var loaded = mergeCells.Elements<MergeCell>().ToList();
        // A count the file spelled so it does not parse is written again rather than read.
        if (loaded.Count != merged.Count
            || mergeCells.Count is { } count && (!count.HasValue || count.Value != loaded.Count))
            return false;

        var areas = new HashSet<Area>();
        foreach (var range in merged)
            areas.Add(Area.FromRangeAddress(range.RangeAddress));

        foreach (var mergeCell in loaded)
        {
            if (mergeCell.Reference?.Value is not { } reference || !Area.TryParse(reference, out var area)
                                                                || !areas.Remove(area))
                return false;
        }

        return areas.Count == 0;
    }

    private static void WriteMergeCells(Worksheet worksheet, XLWorksheetContentManager cm, XLWorksheet xlWorksheet)
    {
        if ((xlWorksheet).Internals.MergedRanges.Count > 0)
        {
            if (!worksheet.Elements<MergeCells>().Any())
            {
                var previousElement = cm.GetPreviousElementFor(XLWorksheetContents.MergeCells);
                worksheet.InsertAfter(new MergeCells(), previousElement);
            }

            var mergeCells = worksheet.Elements<MergeCells>().First();
            cm.SetElement(XLWorksheetContents.MergeCells, mergeCells);

            // The file's merges stay in the order it wrote them while they are the sheet's (#722).
            if (MergesAsLoaded(mergeCells, xlWorksheet))
                return;

            mergeCells.RemoveAllChildren<MergeCell>();

            foreach (var mergeCell in xlWorksheet.Internals.MergedRanges
                         .Select(m => m.RangeAddress.FirstAddress + ":" + m.RangeAddress.LastAddress)
                         .Select(merged => new MergeCell { Reference = merged }))
                mergeCells.AppendChild(mergeCell);

            mergeCells.Count = (uint)mergeCells.ChildElements.Count;
        }
        else
        {
            worksheet.RemoveAllChildren<MergeCells>();
            cm.SetElement(XLWorksheetContents.MergeCells, null);
        }
    }

    private static void PopulateTablePartReferences(XLTables xlTables, Worksheet worksheet,
        XLWorksheetContentManager cm)
    {
        var emptyTable = xlTables.FirstOrDefault<XLTable>(t => t.DataRange is null);
        if (emptyTable != null)
            throw new EmptyTableException($"Table '{emptyTable.Name}' should have at least 1 row.");

        xlTables.Deleted.Clear();

        // A sheet with no tables has no <tableParts>, as Excel writes it, unless the file had one
        // with no table in it.
        var tableParts = worksheet.Elements<TableParts>().FirstOrDefault();
        var loadedEmpty = tableParts is not null && !tableParts.HasChildren;
        if (xlTables.Count == 0 && !loadedEmpty)
        {
            worksheet.RemoveAllChildren<TableParts>();
            cm.SetElement(XLWorksheetContents.TableParts, null);
            return;
        }

        if (tableParts is null)
        {
            var previousElement = cm.GetPreviousElementFor(XLWorksheetContents.TableParts);
            tableParts = new TableParts();
            worksheet.InsertAfter(tableParts, previousElement);
        }

        cm.SetElement(XLWorksheetContents.TableParts, tableParts);

        tableParts.RemoveAllChildren();
        foreach (var xlTable in xlTables.Cast<XLTable>())
        {
            tableParts.AppendChild(new TablePart { Id = xlTable.RelId });
        }

        tableParts.Count = (uint)xlTables.Count;
    }

    /// <summary>
    /// Stream detached worksheet DOM to the worksheet part of the stream.
    /// Replaces the content of the part.
    /// </summary>
    /// <remarks>
    /// Writes directly via <see cref="XmlWriter"/> over the part's stream rather than going
    /// through <c>OpenXmlPartWriter</c>. Walking the source DOM by top-level child and
    /// substituting <see cref="SheetData"/> with the streaming writer lets us avoid the
    /// element-wrapping ceremony of <c>OpenXmlPartWriter</c> in the SheetData hot path
    /// without reaching into its private state via reflection.
    /// <para>
    /// When <paramref name="loadedSheetData"/> is given, the cells are copied from it as the file
    /// had them instead of being streamed from the model.
    /// </para>
    /// <para>
    /// Returns the part as written with its <c>&lt;sheetData&gt;</c> emptied, or null when it could not
    /// be recorded (<see cref="PartWithoutSheetDataRecorder"/>), and the checksum of the
    /// whole part when the next save needs it and the package does not compute it.
    /// </para>
    /// </remarks>
    private static (byte[]? Markup, PartChecksum? Checksum) StreamToPart(Worksheet worksheet, WorksheetPart worksheetPart, XLWorksheet xlWorksheet,
        LoadedSheetData? loadedSheetData, SaveContext context, SaveOptions options)
    {
        // The worksheet part might have stale content; FileMode.Create truncates it. The stream is
        // held here, not left to the writer, so kept cells can be copied to it directly.
        using var partStream = worksheetPart.GetStream(FileMode.Create);

        // The zip writer of a new package computes the checksum itself (ChecksumOnceSaved), and a sheet
        // with recorded cells needs none.
        var takeChecksum = context.NewPartChecksums is null && !xlWorksheet.HasRecordedCells;
        using var recorder = new PartWithoutSheetDataRecorder(partStream, takeChecksum);

        using (var xml = PartXmlWriter.Create(recorder, closeOutput: false))
        {
            xml.WriteStartDocument(true);
            WriteRootStartTag(xml, worksheet);

            foreach (var child in worksheet.ChildElements)
            {
                if (child is not SheetData)
                {
                    child.WriteTo(xml);
                    continue;
                }

                recorder.SheetDataStarts(xml);
                if (loadedSheetData is not null)
                    loadedSheetData.WriteTo(xml, recorder);
                else
                    SheetDataWriter.StreamSheetData(xml, recorder, xlWorksheet, context, options);

                recorder.SheetDataEnded(xml);
            }

            xml.WriteEndElement(); // worksheet
            xml.WriteEndDocument();
        }

        return (recorder.ToPartWithoutSheetData(), recorder.Checksum);
    }

    /// <summary>
    /// Opens <c>&lt;worksheet&gt;</c> with the prefix <see cref="ExcelNamespaceConvention.WritePrefix"/>
    /// gives, and the attributes and namespace declarations of the DOM.
    /// </summary>
    /// <remarks>
    /// An unprefixed root gets its <c>xmlns</c> written first, as Excel writes it. Left to
    /// <c>WriteStartElement</c> it would come after the attributes. The loop skips the empty key, so
    /// the declaration is not written twice.
    /// </remarks>
    private static void WriteRootStartTag(XmlWriter xml, Worksheet worksheet)
    {
        var prefix = ExcelNamespaceConvention.WritePrefix(worksheet);
        xml.WriteStartElement(prefix, worksheet.LocalName, worksheet.NamespaceUri);
        if (prefix.Length == 0)
            xml.WriteAttributeString("xmlns", worksheet.NamespaceUri);

        foreach (var ns in worksheet.NamespaceDeclarations)
        {
            if (string.IsNullOrEmpty(ns.Key))
                continue;
            xml.WriteAttributeString("xmlns", ns.Key, null, ns.Value);
        }

        foreach (var attr in worksheet.GetAttributes())
            xml.WriteAttributeString(attr.Prefix, attr.LocalName, attr.NamespaceUri, attr.Value);
    }
}
