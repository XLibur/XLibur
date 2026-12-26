using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using XLibur.Excel.AutoFilters;
using XLibur.Excel.ConditionalFormats;
using XLibur.Excel.Coordinates;
using XLibur.Excel.Tables;
using XLibur.Utils;
using static XLibur.Excel.XLWorkbook;
using EnumerableExtensions = XLibur.Extensions.EnumerableExtensions;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using X15 = DocumentFormat.OpenXml.Office2013.Excel;

namespace XLibur.Excel.IO;

internal static class WorkbookStylesPartWriter
{
    internal static void GenerateContent(Stylesheet stylesheet, XLWorkbook workbook,
        SaveContext context)
    {
        stylesheet.CellStyles ??= new CellStyles();

        var defaultFormatId = ResolveDefaultFormatId(stylesheet);

        var (workbookStyles, pivotCustomFormats) = CollectWorkbookStyles(workbook);
        var xlStyles = WithDefaultStyleFirst(stylesheet, workbookStyles);
        var cellStyleNames = StylesheetData.CellStyleNames(stylesheet.CellStyles);

        uint fontCount = 0;
        uint fillCount = 3;
        uint borderCount = 1;

        // The default font comes before the styles' fonts, used or not, so a new stylesheet gets it
        // at index 0 and its columns are measured in the default font's digits (#802). The fonts of
        // the texts' phonetic properties follow, so the shared strings and the worksheets, written
        // after this part, read each one's id from the map (#801).
        foreach (var font in xlStyles.Select(s => (s.Font, s.FontElements))
                     .Prepend((DefaultStyleValue.Font, XLFontElements.None))
                     .Concat(workbook.SharedStringTable.GetPhoneticFonts().Select(f => (f, XLFontElements.None)))
                     .Distinct())
        {
            context.SharedFonts.Add(font,
                new FontInfo { FontId = fontCount++, Font = font.Item1, FontElements = font.Item2 });
        }

        var sharedFills = xlStyles.Select(s => s.Fill).Distinct().ToDictionary(
            f => f, f => new FillInfo { FillId = fillCount++, Fill = f });

        var sharedBorders = xlStyles.Select(s => s.Border).Distinct().ToDictionary(
            b => b, b => new BorderInfo { BorderId = borderCount++, Border = b });

        var customNumberFormats = CollectCustomNumberFormats(xlStyles, pivotCustomFormats);

        var allSharedNumberFormats = ResolveNumberFormats(stylesheet, customNumberFormats, defaultFormatId);
        foreach (var nf in allSharedNumberFormats)
            context.SharedNumberFormats.Add(nf.Key, nf.Value);

        ResolveFonts(stylesheet, context.SharedFonts);
        var allSharedFills = ResolveFills(stylesheet, sharedFills, out var reservedFillsReplaced);
        context.ReservedFillsReplaced = reservedFillsReplaced;
        var allSharedBorders = ResolveBorders(stylesheet, sharedBorders);

        BuildSharedStyleMappings(context, xlStyles, allSharedNumberFormats, allSharedFills, allSharedBorders,
            cellStyleNames);

        ResolveCellStyleFormats(stylesheet, context);
        ResolveRest(stylesheet, context, cellStyleNames);

        if (!stylesheet.CellStyles.Elements<CellStyle>().Any(c =>
                c.BuiltinId != null && c.BuiltinId.HasValue && c.BuiltinId.Value == 0U))
            stylesheet.CellStyles.AppendChild(new CellStyle
            { Name = "Normal", FormatId = defaultFormatId, BuiltinId = 0U });

        stylesheet.CellStyles.Count = (uint)stylesheet.CellStyles.ChildElements.Count;

        RemapStyleIds(stylesheet, context, cellStyleNames);

        AddDifferentialFormats(stylesheet, workbook, context);
    }

    /// <summary>
    /// Styles part for the forward-only streaming writer.
    /// </summary>
    /// <remarks>
    /// The normal path collects the workbook's styles into a set, writes deduplicated
    /// <c>cellXf</c>s and then reads the final ids back out. The streaming writer cannot work
    /// that way: it hands a style id to a cell the moment that cell is written, long before the
    /// styles part exists, and that sheet XML is already in the package by the time this runs.
    /// So the ids are the input, not the output - one <c>cellXf</c> per style in exactly the
    /// order the ids were handed out, no deduplication and no remap, which makes index i the
    /// style at <paramref name="orderedStyles"/>[i] by construction.
    /// <paramref name="orderedStyles"/>[0] must be the default style.
    /// <para>
    /// Takes no <c>SaveContext</c>: it needs three of that type's ten members and the caller
    /// discards all of them, so the bag was a signature to satisfy rather than state to carry.
    /// </para>
    /// </remarks>
    internal static void GenerateStreamingContent(Stylesheet stylesheet,
        IReadOnlyList<XLStyleValue> orderedStyles)
    {
        stylesheet.CellStyles ??= new CellStyles();

        // Only the font map outlives its loop: ResolveFonts rewrites it with the ids it assigned,
        // and the cellXf loop reads those back. The number-format and style maps the SaveContext
        // used to carry were write-only even then, which is why this overload no longer takes one.
        var sharedFonts = new Dictionary<(XLFontValue, XLFontElements), FontInfo>();

        var defaultStyle = DefaultStyleValue;
        sharedFonts.Add((defaultStyle.Font, defaultStyle.FontElements),
            new FontInfo { FontId = 0, Font = defaultStyle.Font, FontElements = defaultStyle.FontElements });

        uint fontCount = 1;

        foreach (var style in orderedStyles)
        {
            if (sharedFonts.TryAdd((style.Font, style.FontElements),
                    new FontInfo { FontId = fontCount, Font = style.Font, FontElements = style.FontElements }))
                fontCount++;
        }

        var sharedFills = new Dictionary<XLFillValue, FillInfo>();
        var sharedBorders = new Dictionary<XLBorderValue, BorderInfo>();
        var customNumberFormats = new HashSet<XLNumberFormatValue>();
        CollectStreamingFillsBordersAndFormats(orderedStyles, sharedFills, sharedBorders, customNumberFormats);

        var allSharedNumberFormats = ResolveNumberFormats(stylesheet, customNumberFormats, 0);

        ResolveFonts(stylesheet, sharedFonts);
        var allSharedFills = ResolveFills(stylesheet, sharedFills, out _);
        var allSharedBorders = ResolveBorders(stylesheet, sharedBorders);

        // A single cellStyleXf holding the default format; every cellXf points at it via FormatId 0.
        // Its ids of 0 are the default style's own, unlike in the normal path (#792): the streaming
        // writer always starts from a fresh stylesheet, and orderedStyles[0] is the default style, so
        // its font and border are the first ResolveFonts and ResolveBorders write, and fill 0 is none.
        stylesheet.CellStyleFormats ??= new CellStyleFormats();
        stylesheet.CellStyleFormats.AppendChild(new CellFormat
        {
            NumberFormatId = 0,
            FontId = 0,
            FillId = 0,
            BorderId = 0
        });
        stylesheet.CellStyleFormats.Count = (uint)stylesheet.CellStyleFormats.ChildElements.Count;

        stylesheet.CellFormats ??= new CellFormats();
        for (var styleId = 0; styleId < orderedStyles.Count; styleId++)
        {
            var style = orderedStyles[styleId];
            var numberFormatId = style.NumberFormat.NumberFormatId >= 0
                ? style.NumberFormat.NumberFormatId
                : allSharedNumberFormats[style.NumberFormat].NumberFormatId;

            var styleInfo = new StyleInfo
            {
                StyleId = (uint)styleId,
                Style = style,
                FontId = sharedFonts[(style.Font, style.FontElements)].FontId,
                FillId = allSharedFills[style.Fill].FillId,
                BorderId = allSharedBorders[style.Border].BorderId,
                NumberFormatId = numberFormatId,
                IncludeQuotePrefix = style.IncludeQuotePrefix
            };

            stylesheet.CellFormats.AppendChild(BuildCellFormat(styleInfo));
        }

        stylesheet.CellFormats.Count = (uint)stylesheet.CellFormats.ChildElements.Count;

        stylesheet.CellStyles.AppendChild(new CellStyle { Name = "Normal", FormatId = 0U, BuiltinId = 0U });
        stylesheet.CellStyles.Count = (uint)stylesheet.CellStyles.ChildElements.Count;
    }

    /// <summary>
    /// Assigns each distinct fill and border of <paramref name="orderedStyles"/> a provisional id in
    /// first-seen order, and collects the number formats that have no built-in id.
    /// </summary>
    private static void CollectStreamingFillsBordersAndFormats(IReadOnlyList<XLStyleValue> orderedStyles,
        Dictionary<XLFillValue, FillInfo> sharedFills,
        Dictionary<XLBorderValue, BorderInfo> sharedBorders,
        HashSet<XLNumberFormatValue> customNumberFormats)
    {
        uint fillCount = 3;
        uint borderCount = 1;
        foreach (var style in orderedStyles)
        {
            if (!sharedFills.ContainsKey(style.Fill))
                sharedFills.Add(style.Fill, new FillInfo { FillId = fillCount++, Fill = style.Fill });

            if (!sharedBorders.ContainsKey(style.Border))
                sharedBorders.Add(style.Border, new BorderInfo { BorderId = borderCount++, Border = style.Border });

            if (style.NumberFormat.NumberFormatId == -1)
                customNumberFormats.Add(style.NumberFormat);
        }
    }

    /// <summary>
    /// The workbook's styles, led by the default style when the stylesheet is new or something
    /// uses it.
    /// </summary>
    /// <remarks>
    /// In a new stylesheet the default style comes first, so its <c>cellXf</c> is index 0. A loaded
    /// stylesheet keeps its order, so index 0 there can hold another font or border than the
    /// default style's. The default style's ids are looked up like every other style's, never
    /// assumed to be 0 (#792), and it is written only when a cell, row, column or sheet uses it:
    /// otherwise it would add an unused <c>cellXf</c> to the file.
    /// </remarks>
    private static List<XLStyleValue> WithDefaultStyleFirst(Stylesheet stylesheet,
        HashSet<XLStyleValue> workbookStyles)
    {
        var defaultStyle = DefaultStyleValue;
        var stylesheetIsNew = stylesheet.CellFormats is null || !stylesheet.CellFormats.HasChildren;

        var styles = new List<XLStyleValue>(workbookStyles.Count + 1);
        if (stylesheetIsNew || workbookStyles.Contains(defaultStyle))
            styles.Add(defaultStyle);

        styles.AddRange(workbookStyles.Where(s => !s.Equals(defaultStyle)));
        return styles;
    }

    /// <summary>
    /// Determine the default workbook style by looking for the style with builtInId = 0.
    /// </summary>
    private static uint ResolveDefaultFormatId(Stylesheet stylesheet)
    {
        var cellStyles = stylesheet.CellStyles!;

        if (cellStyles.Elements<CellStyle>()
            .Any(c => c.BuiltinId != null && c.BuiltinId.HasValue && c.BuiltinId.Value == 0))
        {
            // Possible to have duplicate default cell styles - occurs when file gets saved under different cultures.
            // We prefer the style named Normal
            var normalCellStyles = cellStyles.Elements<CellStyle>()
                .Where(c => c.BuiltinId != null && c.BuiltinId.HasValue && c.BuiltinId.Value == 0)
                .OrderBy(c => c.Name != null && c.Name.HasValue && c.Name.Value == "Normal");

            return normalCellStyles.Last().FormatId!.Value;
        }

        if (cellStyles.Elements<CellStyle>().Any())
            return cellStyles.Elements<CellStyle>().Max(c => c.FormatId!.Value) + 1;

        return 0;
    }

    /// <summary>
    /// Collect all distinct styles and pivot table custom number formats from every worksheet.
    /// </summary>
    private static (HashSet<XLStyleValue> styles, HashSet<string> pivotCustomFormats) CollectWorkbookStyles(
        XLWorkbook workbook)
    {
        var pivotCustomFormats = new HashSet<string>();
        var styles = new HashSet<XLStyleValue>();

        foreach (var worksheet in workbook.WorksheetsInternal)
        {
            styles.Add(worksheet.StyleValue);

            foreach (var s in worksheet.Internals.ColumnsCollection.Select(c => c.Value.StyleValue))
                styles.Add(s);

            foreach (var s in worksheet.Internals.RowsCollection.Select(r => r.Value.StyleValue))
                styles.Add(s);

            // A cell without a style record takes its row's, its column's or the sheet's style, all
            // added above, so only the records can add a style. They are read in the order the cells
            // are, which keeps the order of the set and so the order of the cellXfs.
            XLStyleValue? previous = null;
            var records = new Slice<XLStyleValue?>.Enumerator(worksheet.Internals.CellsCollection.StyleSlice, Area.Full);
            while (records.MoveNext())
            {
                var style = records.Current;
                if (style is not null && !ReferenceEquals(style, previous))
                {
                    styles.Add(style);
                    previous = style;
                }
            }

            var xlPivotTableDataFieldFormats = worksheet.PivotTables
                .SelectMany<XLPivotTable, XLPivotDataField>(pt => pt.DataFields)
                .Where(x => x.NumberFormatValue is not null && !string.IsNullOrEmpty(x.NumberFormatValue.Format))
                .Select(x => x.NumberFormatValue!.Format);
            pivotCustomFormats.UnionWith(xlPivotTableDataFieldFormats);

            var xlPivotTableFieldFormats = worksheet.PivotTables
                .SelectMany<XLPivotTable, XLPivotTableField>(pt => pt.PivotFields)
                .Where(x => x.NumberFormatValue is not null && !string.IsNullOrEmpty(x.NumberFormatValue.Format))
                .Select(x => x.NumberFormatValue!.Format);
            pivotCustomFormats.UnionWith(xlPivotTableFieldFormats);
        }

        pivotCustomFormats.UnionWith(workbook.PivotCachesInternal
            .SelectMany<XLPivotCache, XLNumberFormatValue>(cache => cache.FieldNumberFormats)
            .Where(numberFormat => !string.IsNullOrEmpty(numberFormat.Format))
            .Select(numberFormat => numberFormat.Format));

        return (styles, pivotCustomFormats);
    }

    private static HashSet<XLNumberFormatValue> CollectCustomNumberFormats(
        List<XLStyleValue> xlStyles,
        HashSet<string> pivotCustomFormats)
    {
        var customNumberFormats = xlStyles
            .Select(s => s.NumberFormat)
            .Distinct()
            .Where(nf => nf.NumberFormatId == -1)
            .ToHashSet();

        foreach (var pivotNumberFormat in pivotCustomFormats)
        {
            var numberFormatKey = XLNumberFormatKey.ForFormat(pivotNumberFormat);
            var numberFormat = XLNumberFormatValue.FromKey(ref numberFormatKey);
            customNumberFormats.Add(numberFormat);
        }

        return customNumberFormats;
    }

    /// <summary>
    /// Map each collected style to a <see cref="StyleInfo"/> with resolved font/fill/border/number-format IDs.
    /// </summary>
    private static void BuildSharedStyleMappings(
        SaveContext context,
        List<XLStyleValue> xlStyles,
        Dictionary<XLNumberFormatValue, NumberFormatInfo> sharedNumberFormats,
        Dictionary<XLFillValue, FillInfo> sharedFills,
        Dictionary<XLBorderValue, BorderInfo> sharedBorders,
        Dictionary<uint, string> cellStyleNames)
    {
        var cellStyleFormatIds = new Dictionary<string, uint>(StringComparer.Ordinal);
        foreach (var (xfId, name) in cellStyleNames)
            cellStyleFormatIds.TryAdd(name, xfId);

        uint styleCount = 1;
        foreach (var xlStyle in xlStyles)
        {
            var numberFormatId = xlStyle.NumberFormat.NumberFormatId >= 0
                ? xlStyle.NumberFormat.NumberFormatId
                : sharedNumberFormats[xlStyle.NumberFormat].NumberFormatId;

            // A style named after a cell style the stylesheet lacks, as one copied from another
            // workbook can be, is written in Normal.
            var cellStyleName = xlStyle.CellStyleName;
            if (cellStyleName is null || !cellStyleFormatIds.TryGetValue(cellStyleName, out var cellStyleFormatId))
            {
                cellStyleName = null;
                cellStyleFormatId = 0;
            }

            if (!context.SharedStyles.ContainsKey(xlStyle))
                context.SharedStyles.Add(xlStyle,
                    new StyleInfo
                    {
                        StyleId = styleCount++,
                        Style = xlStyle,
                        FontId = context.SharedFonts[(xlStyle.Font, xlStyle.FontElements)].FontId,
                        FillId = sharedFills[xlStyle.Fill].FillId,
                        BorderId = sharedBorders[xlStyle.Border].BorderId,
                        NumberFormatId = numberFormatId,
                        IncludeQuotePrefix = xlStyle.IncludeQuotePrefix,
                        CellStyleName = cellStyleName,
                        CellStyleFormatId = cellStyleFormatId,
                    });
        }
    }

    /// <summary>
    /// Match each shared style against the CellFormats in the part and assign the final style ID.
    /// </summary>
    private static void RemapStyleIds(Stylesheet stylesheet, SaveContext context,
        Dictionary<uint, string> cellStyleNames)
    {
        var newSharedStyles = new Dictionary<XLStyleValue, StyleInfo>();
        foreach (var ss in context.SharedStyles)
        {
            var styleId = -1;
            foreach (var openXmlElement in stylesheet.CellFormats!)
            {
                var f = (CellFormat)openXmlElement;
                styleId++;
                if (CellXfsAreEqual(f, ss.Value, cellStyleNames))
                    break;
            }

            if (styleId == -1)
                styleId = 0;
            var si = ss.Value;
            si.StyleId = (uint)styleId;
            newSharedStyles.Add(ss.Key, si);
        }

        context.SharedStyles.Clear();
        EnumerableExtensions.ForEach(newSharedStyles, kp => context.SharedStyles.Add(kp.Key, kp.Value));
    }

    /// <summary>
    /// Rebuilds <c>&lt;dxfs&gt;</c> from the live workbook, and fills
    /// <see cref="SaveContext.DifferentialFormats"/> with the style-to-index map that every
    /// <c>dxfId</c> reference is then written from.
    /// </summary>
    /// <remarks>
    /// <para>
    /// The collection is rebuilt wholesale rather than appended to, so a dxf that nothing
    /// references any longer does not survive the save. Every <c>dxfId</c> XLibur emits is
    /// re-derived here from the object model in the same pass — conditional-format rules and
    /// pivot formats through <see cref="SaveContext.DifferentialFormats"/>, or through
    /// <see cref="SaveContext.LoadedDxfIds"/> while they keep the dxf they were loaded with (#949, #979),
    /// table fields through the same map, and auto-filter colour filters through
    /// <see cref="SaveContext.ColorFilterDxfIds"/>.
    /// Custom table, slicer and timeline styles are not in the object model: <c>&lt;tableStyles&gt;</c>
    /// and the <c>extLst</c> style lists are written as loaded, so their ids are remapped onto the
    /// rebuilt collection instead (#901, #966). A table part's
    /// formats that the model does not hold are carried over from the loaded file, and
    /// <see cref="SaveContext.LoadedDxfs"/> appends each dxf they name once they are written (#904).
    /// </para>
    /// <para>
    /// Until this was fixed the method opened by clearing the collection and then calling a
    /// <c>FillDifferentialFormatsCollection</c> helper that iterated it to build a reuse map from
    /// "the differential formats currently in the file". It iterated the collection emptied on the
    /// line above, so the map was always empty and the reuse never happened — the rebuild below is
    /// what has always actually run. The helper is gone rather than repaired: arming it would mean
    /// keeping existing dxfs and their indices, which is a different save contract, not a bug fix.
    /// </para>
    /// </remarks>
    private static void AddDifferentialFormats(Stylesheet stylesheet, XLWorkbook workbook,
        SaveContext context)
    {
        stylesheet.DifferentialFormats ??= new DifferentialFormats();

        var differentialFormats = stylesheet.DifferentialFormats;
        context.LoadedDxfs = new LoadedDifferentialFormats(stylesheet);
        var loadedDxfs = differentialFormats.Elements<DifferentialFormat>().ToList();
        differentialFormats.RemoveAllChildren();

        foreach (var ws in workbook.WorksheetsInternal)
        {
            AddConditionalFormatDxfs(differentialFormats, ws, context);
            AddTableFieldDxfs(differentialFormats, ws, context);
            AddPivotTableDxfs(differentialFormats, ws, context);
            AddAutoFilterColorFilterDxfs(differentialFormats, ws, context);
        }

        RemapCustomStyleDxfIds(differentialFormats, stylesheet, loadedDxfs);

        differentialFormats.Count = (uint)differentialFormats.ChildElements.Count;
        if (differentialFormats.Count == 0)
            stylesheet.DifferentialFormats = null;
    }

    /// <summary>
    /// Custom table, slicer and timeline styles are written as loaded, so each loaded dxf they name
    /// is appended to the rebuilt collection once and their ids are pointed at it (#901, #966).
    /// </summary>
    private static void RemapCustomStyleDxfIds(DifferentialFormats differentialFormats, Stylesheet stylesheet,
        List<DifferentialFormat> loadedDxfs)
    {
        var newIds = new Dictionary<uint, uint>();
        foreach (var element in stylesheet.TableStyles?.Descendants<TableStyleElement>() ?? [])
            element.FormatId = Remap(element.FormatId);

        var extensions = stylesheet.StylesheetExtensionList;
        foreach (var element in extensions?.Descendants<X14.SlicerStyleElement>() ?? [])
            element.FormatId = Remap(element.FormatId);

        foreach (var element in extensions?.Descendants<X15.TimelineStyleElement>() ?? [])
            element.FormatId = Remap(element.FormatId);

        UInt32Value? Remap(UInt32Value? formatId)
        {
            if (formatId is null || formatId.Value >= loadedDxfs.Count)
                return formatId;

            if (!newIds.TryGetValue(formatId.Value, out var newId))
            {
                newId = (uint)differentialFormats.ChildElements.Count;
                differentialFormats.Append(loadedDxfs[(int)formatId.Value]);
                newIds.Add(formatId.Value, newId);
            }

            return newId;
        }
    }

    private static void AddConditionalFormatDxfs(DifferentialFormats differentialFormats, XLWorksheet ws,
        SaveContext context)
    {
        foreach (var cf in ws.ConditionalFormats.Cast<XLConditionalFormat>())
        {
            if (AddLoadedDxf(differentialFormats, cf.UnchangedLoadedDxfXml, context))
                continue;

            var styleValue = cf.StyleValue;
            if (!styleValue.Equals(DefaultStyleValue) && !context.DifferentialFormats.ContainsKey(styleValue))
                AddConditionalDifferentialFormat(differentialFormats, cf, context);
        }
    }

    /// <summary>
    /// Writes a dxf as it was loaded, once for every reference to the same XML, and tells whether
    /// there was one.
    /// </summary>
    private static bool AddLoadedDxf(DifferentialFormats differentialFormats, string? dxfXml, SaveContext context)
    {
        if (dxfXml is null)
            return false;

        if (!context.LoadedDxfIds.ContainsKey(dxfXml))
        {
            // The XML of a loaded element declares the namespaces in scope where it was; the
            // stylesheet already declares the main one.
            var dxf = new DifferentialFormat(dxfXml);
            foreach (var prefix in dxf.NamespaceDeclarations.Where(ns => ns.Value == differentialFormats.NamespaceUri)
                         .Select(ns => ns.Key).ToList())
                dxf.RemoveNamespaceDeclaration(prefix);

            differentialFormats.Append(dxf);
            context.LoadedDxfIds.Add(dxfXml, differentialFormats.ChildElements.Count - 1);
        }

        return true;
    }

    private static void AddTableFieldDxfs(DifferentialFormats differentialFormats, XLWorksheet ws,
        SaveContext context)
    {
        foreach (var tf in ws.Tables.SelectMany<XLTable, IXLTableField>(t => t.Fields))
        {
            if (!tf.IsConsistentStyle())
                continue;

            var style = ((XLStyle)tf.Column.Cells()
                .Skip(tf.Table.ShowHeaderRow ? 1 : 0)
                .First()
                .Style).Value;

            if (!style.Equals(DefaultStyleValue) && !context.DifferentialFormats.ContainsKey(style))
                AddStyleAsDifferentialFormat(differentialFormats, style, context);
        }
    }

    private static void AddPivotTableDxfs(DifferentialFormats differentialFormats, XLWorksheet ws,
        SaveContext context)
    {
        foreach (var pt in ws.PivotTables)
        {
            AddPivotTableStyleFormatDxfs(differentialFormats, pt, context);
            AddPivotTableFormatDxfs(differentialFormats, pt, context);
            AddPivotTableConditionalFormatDxfs(differentialFormats, pt, context);
        }
    }

    private static void AddPivotTableStyleFormatDxfs(DifferentialFormats differentialFormats,
        XLPivotTable pt, SaveContext context)
    {
        foreach (var styleFormat in pt.AllStyleFormats)
        {
            var xlStyle = (XLStyle)styleFormat.Style;
            if (!xlStyle.Value.Equals(DefaultStyleValue) &&
                !context.DifferentialFormats.ContainsKey(xlStyle.Value))
                AddStyleAsDifferentialFormat(differentialFormats, xlStyle.Value, context);
        }
    }

    private static void AddPivotTableFormatDxfs(DifferentialFormats differentialFormats,
        XLPivotTable pt, SaveContext context)
    {
        foreach (var format in pt.Formats)
        {
            if (AddLoadedDxf(differentialFormats, format.UnchangedLoadedDxfXml, context))
                continue;

            var styleValue = format.DxfStyleValue;
            if (!styleValue.Equals(XLStyleValue.Default) && !context.DifferentialFormats.ContainsKey(styleValue))
                AddStyleAsDifferentialFormat(differentialFormats, styleValue, context);
        }
    }

    private static void AddPivotTableConditionalFormatDxfs(DifferentialFormats differentialFormats,
        XLPivotTable pt, SaveContext context)
    {
        foreach (var xlConditionalStyle in pt.ConditionalFormats)
        {
            if (AddLoadedDxf(differentialFormats, xlConditionalStyle.Format.UnchangedLoadedDxfXml, context))
                continue;

            var xlStyle = (XLStyle)xlConditionalStyle.Format.Style;
            if (!xlStyle.Value.Equals(XLStyleValue.Default) &&
                !context.DifferentialFormats.ContainsKey(xlStyle.Value))
                AddStyleAsDifferentialFormat(differentialFormats, xlStyle.Value, context);
        }
    }

    private static void AddAutoFilterColorFilterDxfs(DifferentialFormats differentialFormats, XLWorksheet ws,
        SaveContext context)
    {
        AddColorFilterDxfs(differentialFormats, ws.AutoFilter, context);

        foreach (var table in ws.Tables.Cast<XLTable>())
            AddColorFilterDxfs(differentialFormats, table.AutoFilter, context);
    }

    private static void AddColorFilterDxfs(DifferentialFormats differentialFormats, XLAutoFilter autoFilter,
        SaveContext context)
    {
        foreach (var (_, xlFilterColumn) in autoFilter.Columns)
        {
            if (xlFilterColumn.FilterType != XLFilterType.Color)
                continue;

            var key = (xlFilterColumn.FilterColor.Key, xlFilterColumn.FilterByCellColor);
            if (context.ColorFilterDxfIds.ContainsKey(key))
                continue;

            var differentialFormat = CreateColorDifferentialFormat(xlFilterColumn);
            differentialFormats.Append(differentialFormat);
            context.ColorFilterDxfIds.Add(key, differentialFormats.ChildElements.Count - 1);
        }
    }

    private static DifferentialFormat CreateColorDifferentialFormat(XLFilterColumn xlFilterColumn)
    {
        var differentialFormat = new DifferentialFormat();
        if (xlFilterColumn.FilterByCellColor)
        {
            var fillKey = new XLFillKey
            {
                PatternType = XLFillPatternValues.Solid,
                BackgroundColor = xlFilterColumn.FilterColor.Key,
                PatternColor = XLColor.FromIndex(64).Key,
            };
            var fillValue = XLFillValue.FromKey(ref fillKey);
            var fill = GetNewFill(new FillInfo { Fill = fillValue }, differentialFillFormat: true);
            differentialFormat.Append(fill);
        }
        else
        {
            var fontKey = XLFontValue.Default.Key with
            {
                FontColor = xlFilterColumn.FilterColor.Key,
            };
            var fontValue = XLFontValue.FromKey(ref fontKey);
            var font = GetNewFont(new FontInfo { Font = fontValue }, false);
            if (font?.HasChildren ?? false)
                differentialFormat.Append(font);
        }

        return differentialFormat;
    }

    /// <summary>
    /// A conditional format's style as a dxf. It differs from <see cref="AddStyleAsDifferentialFormat"/>
    /// only in leaving out alignment: a conditional format cannot change alignment in Excel, and
    /// XLibur has never written it for one.
    /// </summary>
    private static void AddConditionalDifferentialFormat(DifferentialFormats differentialFormats,
        XLConditionalFormat cf,
        SaveContext context)
    {
        var styleValue = ((XLStyle)cf.Style).Value;
        differentialFormats.Append(BuildDifferentialFormat(differentialFormats, styleValue, includeAlignment: false));
        context.DifferentialFormats.Add(styleValue, differentialFormats.ChildElements.Count - 1);
    }

    private static void AddStyleAsDifferentialFormat(DifferentialFormats differentialFormats, XLStyleValue style,
        SaveContext context)
    {
        differentialFormats.Append(BuildDifferentialFormat(differentialFormats, style, includeAlignment: true));
        context.DifferentialFormats.Add(style, differentialFormats.ChildElements.Count - 1);
    }

    /// <summary>
    /// The one builder for a style written as a dxf, in <c>CT_Dxf</c> order: font, numFmt, fill,
    /// border, then alignment when <paramref name="includeAlignment"/> is set. Every dxf goes through
    /// <see cref="GetNewDifferentialNumberFormat"/>, so custom <c>numFmtId</c>s share one numbering
    /// scheme and built-in ids are kept.
    /// </summary>
    private static DifferentialFormat BuildDifferentialFormat(DifferentialFormats differentialFormats,
        XLStyleValue style, bool includeAlignment)
    {
        var differentialFormat = new DifferentialFormat();

        var diffFont = GetNewFont(new FontInfo { Font = style.Font }, false);
        if (diffFont?.HasChildren ?? false)
            differentialFormat.Append(diffFont);

        var numberFormat = GetNewDifferentialNumberFormat(differentialFormats, style.NumberFormat);
        if (numberFormat is not null)
            differentialFormat.Append(numberFormat);

        var diffFill = GetNewFill(new FillInfo { Fill = style.Fill }, differentialFillFormat: true);
        if (diffFill?.HasChildren ?? false)
            differentialFormat.Append(diffFill);

        var diffBorder = GetNewBorder(new BorderInfo { Border = style.Border }, false);
        if (diffBorder?.HasChildren ?? false)
            differentialFormat.Append(diffBorder);

        if (includeAlignment)
        {
            var diffAlignment = GetNewDifferentialAlignment(style.Alignment);
            if (diffAlignment is not null)
                differentialFormat.Append(diffAlignment);
        }

        return differentialFormat;
    }

    /// <summary>
    /// The <c>&lt;numFmt&gt;</c> of a style written as a dxf, or <c>null</c> when the style has the
    /// General format and nothing needs to be written. A custom format is numbered after the custom
    /// formats already written into <paramref name="differentialFormats"/>.
    /// </summary>
    private static NumberingFormat? GetNewDifferentialNumberFormat(DifferentialFormats differentialFormats,
        XLNumberFormatValue styleNumberFormat)
    {
        if (string.IsNullOrWhiteSpace(styleNumberFormat.Format) && styleNumberFormat.NumberFormatId == 0)
            return null;

        var numberFormat = new NumberingFormat();

        if (styleNumberFormat.NumberFormatId == -1)
        {
            numberFormat.FormatCode = XmlEncoder.EncodeString(styleNumberFormat.Format);
            numberFormat.NumberFormatId = (uint)(XLConstants.NumberOfBuiltInStyles +
                                                 differentialFormats
                                                     .Descendants<DifferentialFormat>()
                                                     .Count(df =>
                                                         df.NumberingFormat != null &&
                                                         df.NumberingFormat.NumberFormatId != null &&
                                                         df.NumberingFormat.NumberFormatId.Value >=
                                                         XLConstants.NumberOfBuiltInStyles));
        }
        else
        {
            numberFormat.NumberFormatId = (uint)(styleNumberFormat.NumberFormatId);
            if (!string.IsNullOrEmpty(styleNumberFormat.Format))
                numberFormat.FormatCode = XmlEncoder.EncodeString(styleNumberFormat.Format);
            else if (TryGetDifferentialFormatCode(styleNumberFormat.NumberFormatId, out var formatCode))
                numberFormat.FormatCode = formatCode;
            else
                // CT_NumFmt requires formatCode, and Excel refuses to open a dxf <numFmt> without
                // one. An id with no known code (a locale-specific built-in) is left out instead.
                return null;
        }

        return numberFormat;
    }

    /// <summary>
    /// The <c>formatCode</c> a dxf <c>&lt;numFmt&gt;</c> is written with for the built-in format
    /// <paramref name="numberFormatId"/>, or <c>false</c> for an id with no known code.
    /// </summary>
    internal static bool TryGetDifferentialFormatCode(int numberFormatId, [NotNullWhen(true)] out string? formatCode)
    {
        return XLPredefinedFormat.FormatCodes.TryGetValue(numberFormatId, out formatCode)
               || DifferentialOnlyFormatCodes.TryGetValue(numberFormatId, out formatCode);
    }

    /// <summary>
    /// The en-US codes of the built-in currency and accounting formats that
    /// <see cref="XLPredefinedFormat.FormatCodes"/> does not list, as Excel writes them into a dxf.
    /// A dxf <c>&lt;numFmt&gt;</c> must carry a <c>formatCode</c> even for a built-in id.
    /// </summary>
    private static readonly Dictionary<int, string> DifferentialOnlyFormatCodes = new()
    {
        { 5, "$#,##0_);($#,##0)" },
        { 6, "$#,##0_);[Red]($#,##0)" },
        { 8, "$#,##0.00_);[Red]($#,##0.00)" },
        { 41, "_(* #,##0_);_(* \\(#,##0\\);_(* \"-\"_);_(@_)" },
        { 42, "_(\"$\"* #,##0_);_(\"$\"* \\(#,##0\\);_(\"$\"* \"-\"_);_(@_)" },
        { 43, "_(* #,##0.00_);_(* \\(#,##0.00\\);_(* \"-\"??_);_(@_)" },
        { 44, "_(\"$\"* #,##0.00_);_(\"$\"* \\(#,##0.00\\);_(\"$\"* \"-\"??_);_(@_)" },
    };

    private static void ResolveRest(Stylesheet stylesheet, SaveContext context,
        Dictionary<uint, string> cellStyleNames)
    {
        stylesheet.CellFormats ??= new CellFormats();

        foreach (var styleInfo in context.SharedStyles.Values)
        {
            var info = styleInfo;
            var foundOne =
                stylesheet.CellFormats.Cast<CellFormat>()
                    .Any(f => CellXfsAreEqual(f, info, cellStyleNames));

            if (foundOne) continue;

            stylesheet.CellFormats.AppendChild(BuildCellFormat(styleInfo));
        }

        stylesheet.CellFormats.Count = (uint)stylesheet.CellFormats.ChildElements.Count;
    }

    /// <summary>
    /// Build the <c>cellXf</c> for a style, including its alignment and (when applicable)
    /// protection children.
    /// </summary>
    private static CellFormat BuildCellFormat(StyleInfo styleInfo)
    {
        var cellFormat = GetCellFormat(styleInfo);
        cellFormat.FormatId = styleInfo.CellStyleFormatId;
        var alignment = new Alignment
        {
            Horizontal = styleInfo.Style.Alignment.Horizontal.ToOpenXml(),
            Vertical = styleInfo.Style.Alignment.Vertical.ToOpenXml(),
            Indent = (uint)styleInfo.Style.Alignment.Indent,
            ReadingOrder = (uint)styleInfo.Style.Alignment.ReadingOrder,
            WrapText = styleInfo.Style.Alignment.WrapText,
            TextRotation = (uint)GetOpenXmlTextRotation(styleInfo.Style.Alignment),
            ShrinkToFit = styleInfo.Style.Alignment.ShrinkToFit,
            RelativeIndent = styleInfo.Style.Alignment.RelativeIndent,
            JustifyLastLine = styleInfo.Style.Alignment.JustifyLastLine
        };
        cellFormat.AppendChild(alignment);

        if (cellFormat.ApplyProtection!.Value)
            cellFormat.AppendChild(GetProtection(styleInfo));

        return cellFormat;
    }

    private static int GetOpenXmlTextRotation(XLAlignmentValue alignment)
    {
        var textRotation = alignment.TextRotation;
        return textRotation >= 0
            ? textRotation
            : 90 - textRotation;
    }

    private static void ResolveCellStyleFormats(Stylesheet stylesheet,
        SaveContext context)
    {
        stylesheet.CellStyleFormats ??= new CellStyleFormats();

        foreach (var styleInfo in context.SharedStyles.Values)
        {
            var info = styleInfo;
            var foundOne =
                stylesheet.CellStyleFormats.Cast<CellFormat>()
                    .Any(f => CellFormatsAreEqual(f, info, compareAlignment: false));

            if (foundOne) continue;

            var cellStyleFormat = GetCellFormat(styleInfo);

            if (cellStyleFormat.ApplyProtection!.Value)
                cellStyleFormat.AppendChild(GetProtection(styleInfo));

            stylesheet.CellStyleFormats.AppendChild(cellStyleFormat);
        }

        stylesheet.CellStyleFormats.Count =
            (uint)stylesheet.CellStyleFormats.ChildElements.Count;
    }

    private static bool ApplyFill(StyleInfo styleInfo)
    {
        return styleInfo.Style.Fill.PatternType.ToOpenXml() == PatternValues.None;
    }

    private static bool ApplyBorder(StyleInfo styleInfo)
    {
        var opBorder = styleInfo.Style.Border;
        return (opBorder.BottomBorder.ToOpenXml() != BorderStyleValues.None
                || opBorder.DiagonalBorder.ToOpenXml() != BorderStyleValues.None
                || opBorder.RightBorder.ToOpenXml() != BorderStyleValues.None
                || opBorder.LeftBorder.ToOpenXml() != BorderStyleValues.None
                || opBorder.TopBorder.ToOpenXml() != BorderStyleValues.None);
    }

    private static bool ApplyProtection(StyleInfo styleInfo)
    {
        return styleInfo.Style.Protection != null;
    }

    private static CellFormat GetCellFormat(StyleInfo styleInfo)
    {
        var cellFormat = new CellFormat
        {
            NumberFormatId = (uint)styleInfo.NumberFormatId,
            FontId = styleInfo.FontId,
            FillId = styleInfo.FillId,
            BorderId = styleInfo.BorderId,
            QuotePrefix = OpenXmlHelper.GetBooleanValue(styleInfo.IncludeQuotePrefix, false),
            ApplyNumberFormat = true,
            ApplyAlignment = true,
            ApplyFill = ApplyFill(styleInfo),
            ApplyBorder = ApplyBorder(styleInfo),
            ApplyProtection = ApplyProtection(styleInfo)
        };
        return cellFormat;
    }

    private static Protection GetProtection(StyleInfo styleInfo)
    {
        return new Protection
        {
            Locked = styleInfo.Style.Protection.Locked,
            Hidden = styleInfo.Style.Protection.Hidden
        };
    }

    /// <summary>
    /// Check if two styles are equivalent.
    /// </summary>
    /// <param name="f">Style in the OpenXML format.</param>
    /// <param name="styleInfo">Style in the XLibur format.</param>
    /// <param name="compareAlignment">Flag specifying whether compare the alignments of two styles.
    /// Styles in the x:cellStyleXfs section do not include alignment, so we don't have to compare it in this case.
    /// Styles in the x:cellXfs section, on the opposite, do include alignments, and we must compare them.
    /// </param>
    /// <returns>True if two formats are equivalent, false otherwise.</returns>
    private static bool CellFormatsAreEqual(CellFormat f, StyleInfo styleInfo, bool compareAlignment)
    {
        return
            f.BorderId != null && styleInfo.BorderId == f.BorderId
                               && f.FillId != null && styleInfo.FillId == f.FillId
                               && f.FontId != null && styleInfo.FontId == f.FontId
                               && f.NumberFormatId != null && styleInfo.NumberFormatId == f.NumberFormatId
                               && QuotePrefixesAreEqual(f.QuotePrefix, styleInfo.IncludeQuotePrefix)
                               && (f.ApplyFill == null && styleInfo.Style.Fill == XLFillValue.Default ||
                                   f.ApplyFill != null && f.ApplyFill == ApplyFill(styleInfo))
                               // An xf that applies its border has the border at its borderId, matched
                               // above, even when that border is none (#965).
                               && (f.ApplyBorder is null
                                   ? styleInfo.Style.Border == XLBorderValue.Default
                                   : f.ApplyBorder.Value || !ApplyBorder(styleInfo))
                               && (!compareAlignment || AlignmentsAreEqual(f.Alignment, styleInfo.Style.Alignment))
                               && ProtectionsAreEqual(f.Protection, styleInfo.Style.Protection)
            ;
    }

    /// <summary>
    /// Whether the <c>cellXf</c> <paramref name="f"/> has the style's format, alignment included, and
    /// is in its named cell style. Two cell formats of one format in different cell styles are
    /// different formats to Excel: a later change to the cell style reaches only the cells in it (#977).
    /// </summary>
    private static bool CellXfsAreEqual(CellFormat f, StyleInfo styleInfo, Dictionary<uint, string> cellStyleNames)
    {
        return CellFormatsAreEqual(f, styleInfo, compareAlignment: true)
               && string.Equals(cellStyleNames.GetValueOrDefault(f.FormatId?.Value ?? 0), styleInfo.CellStyleName,
                   StringComparison.Ordinal);
    }

    private static bool ProtectionsAreEqual(Protection? protection, XLProtectionValue xlProtection)
    {
        var p = XLProtectionValue.Default.Key;
        if (protection is not null)
            p = StyleDecoder.ProtectionKey(protection, p);

        return p.Equals(xlProtection.Key);
    }

    private static bool QuotePrefixesAreEqual(BooleanValue? quotePrefix, bool includeQuotePrefix)
    {
        return OpenXmlHelper.GetBooleanValueAsBool(quotePrefix, false) == includeQuotePrefix;
    }

    private static bool AlignmentsAreEqual(Alignment? alignment, XLAlignmentValue xlAlignment)
    {
        if (alignment is null) return XLStyle.Default.Value.Alignment.Equals(xlAlignment);
        var a = StyleDecoder.AlignmentKey(alignment, XLAlignmentValue.Default.Key);
        return a.Equals(xlAlignment.Key);
    }

    private static Dictionary<XLBorderValue, BorderInfo> ResolveBorders(Stylesheet stylesheet,
        Dictionary<XLBorderValue, BorderInfo> sharedBorders)
    {
        stylesheet.Borders ??= new Borders();

        var allSharedBorders = new Dictionary<XLBorderValue, BorderInfo>();
        foreach (var borderInfo in sharedBorders.Values)
        {
            var borderId = 0;
            var foundOne = false;
            foreach (var openXmlElement in stylesheet.Borders)
            {
                var f = (Border)openXmlElement;
                if (BordersAreEqual(f, borderInfo.Border))
                {
                    foundOne = true;
                    break;
                }

                borderId++;
            }

            if (!foundOne)
            {
                var border = GetNewBorder(borderInfo);
                stylesheet.Borders.AppendChild(border);
            }

            allSharedBorders.Add(borderInfo.Border,
                borderInfo with { BorderId = (uint)borderId });
        }

        stylesheet.Borders.Count = (uint)stylesheet.Borders.ChildElements.Count;
        return allSharedBorders;
    }

    private static Border GetNewBorder(BorderInfo borderInfo, bool ignoreMod = true)
    {
        var border = new Border();
        if (borderInfo.Border.DiagonalUp != XLBorderValue.Default.DiagonalUp || ignoreMod)
            border.DiagonalUp = borderInfo.Border.DiagonalUp;

        if (borderInfo.Border.DiagonalDown != XLBorderValue.Default.DiagonalDown || ignoreMod)
            border.DiagonalDown = borderInfo.Border.DiagonalDown;

        AppendBorderSideWithColor<LeftBorder>(border, borderInfo.Border.LeftBorder, XLBorderValue.Default.LeftBorder,
            borderInfo.Border.LeftBorderColor, XLBorderValue.Default.LeftBorderColor, ignoreMod);
        AppendBorderSideWithColor<RightBorder>(border, borderInfo.Border.RightBorder, XLBorderValue.Default.RightBorder,
            borderInfo.Border.RightBorderColor, XLBorderValue.Default.RightBorderColor, ignoreMod);
        AppendBorderSideWithColor<TopBorder>(border, borderInfo.Border.TopBorder, XLBorderValue.Default.TopBorder,
            borderInfo.Border.TopBorderColor, XLBorderValue.Default.TopBorderColor, ignoreMod);
        AppendBorderSideWithColor<BottomBorder>(border, borderInfo.Border.BottomBorder, XLBorderValue.Default.BottomBorder,
            borderInfo.Border.BottomBorderColor, XLBorderValue.Default.BottomBorderColor, ignoreMod);

        if (borderInfo.Border.DiagonalBorder != XLBorderValue.Default.DiagonalBorder || ignoreMod)
        {
            var diagonalBorder = new DiagonalBorder { Style = borderInfo.Border.DiagonalBorder.ToOpenXml() };
            if ((borderInfo.Border.DiagonalBorderColor != XLBorderValue.Default.DiagonalBorderColor || ignoreMod)
                && borderInfo.Border.DiagonalBorderColor != null)
            {
                var diagonalBorderColor = new Color().FromXLiburColor<Color>(borderInfo.Border.DiagonalBorderColor);
                diagonalBorder.AppendChild(diagonalBorderColor);
            }

            border.AppendChild(diagonalBorder);
        }

        return border;
    }

    private static Alignment? GetNewDifferentialAlignment(XLAlignmentValue alignment)
    {
        var d = XLAlignmentValue.Default;
        if (HasDefaultAlignmentAttributes(alignment, d))
            return null;

        var result = new Alignment();
        if (alignment.Horizontal != d.Horizontal)
            result.Horizontal = alignment.Horizontal.ToOpenXml();
        if (alignment.Vertical != d.Vertical)
            result.Vertical = alignment.Vertical.ToOpenXml();
        if (alignment.Indent != d.Indent)
            result.Indent = (uint)alignment.Indent;
        if (alignment.ReadingOrder != d.ReadingOrder)
            result.ReadingOrder = alignment.ReadingOrder.ToOpenXml();
        if (alignment.WrapText != d.WrapText)
            result.WrapText = alignment.WrapText;
        if (alignment.TextRotation != d.TextRotation)
            result.TextRotation = TextRotationAttribute(alignment.TextRotation);
        if (alignment.ShrinkToFit != d.ShrinkToFit)
            result.ShrinkToFit = alignment.ShrinkToFit;
        if (alignment.RelativeIndent != d.RelativeIndent)
            result.RelativeIndent = alignment.RelativeIndent;
        if (alignment.JustifyLastLine != d.JustifyLastLine)
            result.JustifyLastLine = alignment.JustifyLastLine;

        return result;
    }

    /// <summary>
    /// Whether every attribute a dxf <c>&lt;alignment&gt;</c> can carry is at its default, so the
    /// element would be empty.
    /// </summary>
    private static bool HasDefaultAlignmentAttributes(XLAlignmentValue alignment, XLAlignmentValue d)
    {
        return alignment.Horizontal == d.Horizontal &&
               alignment.Vertical == d.Vertical &&
               alignment.Indent == d.Indent &&
               alignment.ReadingOrder == d.ReadingOrder &&
               alignment.WrapText == d.WrapText &&
               alignment.TextRotation == d.TextRotation &&
               alignment.ShrinkToFit == d.ShrinkToFit &&
               alignment.RelativeIndent == d.RelativeIndent &&
               alignment.JustifyLastLine == d.JustifyLastLine;
    }

    /// <summary>
    /// Encodes a text rotation the way <c>alignment/@textRotation</c> stores it: a negative angle
    /// is written as 90 plus its magnitude.
    /// </summary>
    private static uint TextRotationAttribute(int textRotation)
    {
        return (uint)(textRotation >= 0 ? textRotation : 90 - textRotation);
    }

    private static void AppendBorderSideWithColor<TSide>(Border border,
        XLBorderStyleValues sideStyle, XLBorderStyleValues defaultStyle,
        XLColor sideColor, XLColor defaultColor, bool ignoreMod)
        where TSide : BorderPropertiesType, new()
    {
        if (sideStyle == defaultStyle && !ignoreMod)
            return;

        var side = new TSide { Style = sideStyle.ToOpenXml() };
        if (sideColor != defaultColor || ignoreMod)
        {
            var color = new Color().FromXLiburColor<Color>(sideColor);
            side.AppendChild(color);
        }

        border.AppendChild(side);
    }

    private static bool BordersAreEqual(Border border, XLBorderValue xlBorder)
    {
        var convertedBorder = StyleDecoder.BorderKey(
            border,
            XLBorderValue.Default.Key);
        return convertedBorder.Equals(xlBorder.Key);
    }

    /// <param name="stylesheet">The stylesheet the fills are resolved into.</param>
    /// <param name="sharedFills">The fills the workbook's styles use.</param>
    /// <param name="reservedFillsReplaced">
    /// Set when position 0 or 1 did not hold none or gray125, and now does. A cell format already in
    /// the stylesheet that names that position then no longer means what it did.
    /// </param>
    private static Dictionary<XLFillValue, FillInfo> ResolveFills(Stylesheet stylesheet,
        Dictionary<XLFillValue, FillInfo> sharedFills, out bool reservedFillsReplaced)
    {
        stylesheet.Fills ??= new Fills();

        var fills = stylesheet.Fills;

        // Pattern idx 0 and idx 1 are hardcoded to Excel with values None (0) and Gray125. Excel will ignore
        // values from the file. Every file has had these values inside to keep the first available idx at 2.
        reservedFillsReplaced = ResolveFillWithPattern(fills, 0, PatternValues.None);
        reservedFillsReplaced |= ResolveFillWithPattern(fills, 1, PatternValues.Gray125);

        var allSharedFills = new Dictionary<XLFillValue, FillInfo>();
        foreach (var fillInfo in sharedFills.Values)
        {
            var fillId = 0;
            var foundOne = false;
            foreach (var openXmlElement in fills)
            {
                var f = (Fill)openXmlElement;
                if (FillsAreEqual(f, fillInfo.Fill, fromDifferentialFormat: false))
                {
                    foundOne = true;
                    break;
                }

                fillId++;
            }

            if (!foundOne)
            {
                var fill = GetNewFill(fillInfo, differentialFillFormat: false);
                fills.AppendChild(fill);
            }

            allSharedFills.Add(fillInfo.Fill, fillInfo with { FillId = (uint)fillId });
        }

        fills.Count = (uint)fills.ChildElements.Count;
        return allSharedFills;
    }

    /// <summary>
    /// Puts a fill of <paramref name="patternValues"/> at <paramref name="index"/>. Returns whether
    /// it had to: the position was empty or held another fill.
    /// </summary>
    private static bool ResolveFillWithPattern(Fills fills, int index, PatternValues patternValues)
    {
        var fill = (Fill?)fills.ElementAtOrDefault(index);
        if (fill is null)
        {
            fills.InsertAt(new Fill { PatternFill = new PatternFill { PatternType = patternValues } }, index);
            return true;
        }

        var fillHasExpectedValue =
            fill.PatternFill?.PatternType?.Value == patternValues &&
            fill.PatternFill.ForegroundColor is null &&
            fill.PatternFill.BackgroundColor is null;

        if (fillHasExpectedValue)
            return false;

        fill.PatternFill = new PatternFill { PatternType = patternValues };
        return true;
    }

    private static Fill GetNewFill(FillInfo fillInfo, bool differentialFillFormat)
    {
        var fill = new Fill();

        var patternFill = new PatternFill
        {
            PatternType = fillInfo.Fill.PatternType.ToOpenXml()
        };

        switch (fillInfo.Fill.PatternType)
        {
            case XLFillPatternValues.None:
                break;

            case XLFillPatternValues.Solid:
                AppendSolidFillColors(patternFill, fillInfo.Fill, differentialFillFormat);
                break;

            // Every remaining pattern (the Dark*, Light*, Gray* and MediumGray family) writes both
            // colors the same way, so they share the default arm rather than being listed as empty
            // fall-through labels.
            default:
                AppendPatternFillColors(patternFill, fillInfo.Fill);
                break;
        }

        if (patternFill.HasChildren)
            fill.AppendChild(patternFill);

        return fill;
    }

    private static void AppendSolidFillColors(PatternFill patternFill, XLFillValue xlFill, bool differentialFillFormat)
    {
        if (differentialFillFormat)
        {
            patternFill.AppendChild(new ForegroundColor { Auto = true });
            var backgroundColor =
                new BackgroundColor().FromXLiburColor<BackgroundColor>(xlFill.BackgroundColor, true);
            if (backgroundColor.HasAttributes)
                patternFill.AppendChild(backgroundColor);
        }
        else
        {
            // XLibur Background color to be populated into OpenXML fgColor
            var foregroundColor =
                new ForegroundColor().FromXLiburColor<ForegroundColor>(xlFill.BackgroundColor);
            if (foregroundColor.HasAttributes)
                patternFill.AppendChild(foregroundColor);
        }
    }

    private static void AppendPatternFillColors(PatternFill patternFill, XLFillValue xlFill)
    {
        var foregroundColor = new ForegroundColor().FromXLiburColor<ForegroundColor>(xlFill.PatternColor);
        if (foregroundColor.HasAttributes)
            patternFill.AppendChild(foregroundColor);

        var backgroundColor =
            new BackgroundColor().FromXLiburColor<BackgroundColor>(xlFill.BackgroundColor);
        if (backgroundColor.HasAttributes)
            patternFill.AppendChild(backgroundColor);
    }

    private static bool FillsAreEqual(Fill f, XLFillValue xlFill, bool fromDifferentialFormat)
    {
        // Was a throwaway XLFill mutated through the load-side decoder purely to reach its key -
        // the same shape spec 28 removes everywhere else. One decode, straight to the key.
        return StyleDecoder.FillKey(f, fromDifferentialFormat, XLFillValue.Default.Key)
            .Equals(xlFill.Key);
    }

    /// <summary>
    /// Gives each font the id of a font in the stylesheet, appending the fonts it lacks.
    /// </summary>
    /// <remarks>
    /// A font loaded from the file takes a font of its value that states the same elements, which is
    /// the one it was loaded from. Failing that, as for a font made through the API, it takes the
    /// first font of its value that states at least its elements. A font that leaves an element out
    /// decodes to the default value for it, so it can have the value of one that states the default
    /// and still not be the same font (#978).
    /// </remarks>
    private static void ResolveFonts(Stylesheet stylesheet,
        Dictionary<(XLFontValue, XLFontElements), FontInfo> sharedFonts)
    {
        stylesheet.Fonts ??= new Fonts();

        var fonts = stylesheet.Fonts.Elements<Font>()
            .Select(f => (Key: StyleDecoder.FontKey(f, XLFontValue.Default.Key), Elements: StyleDecoder.FontElements(f)))
            .ToList();

        var newFonts = new Dictionary<(XLFontValue, XLFontElements), FontInfo>();
        foreach (var (key, fontInfo) in sharedFonts)
        {
            var value = fontInfo.Font.Key;
            var elements = fontInfo.FontElements;
            var fontId = fonts.FindIndex(f => f.Elements == elements && f.Key.Equals(value));
            if (fontId < 0)
                fontId = fonts.FindIndex(f => (f.Elements & elements) == elements && f.Key.Equals(value));

            if (fontId < 0)
            {
                var font = GetNewFont(fontInfo);
                stylesheet.Fonts.AppendChild(font);
                fontId = fonts.Count;
                fonts.Add((StyleDecoder.FontKey(font, XLFontValue.Default.Key), StyleDecoder.FontElements(font)));
            }

            newFonts.Add(key, fontInfo with { FontId = (uint)fontId });
        }

        sharedFonts.Clear();
        foreach (var kp in newFonts)
            sharedFonts.Add(kp.Key, kp.Value);

        stylesheet.Fonts.Count = (uint)stylesheet.Fonts.ChildElements.Count;
    }

    private static Font GetNewFont(FontInfo fontInfo, bool ignoreMod = true)
    {
        var font = new Font();
        var f = fontInfo.Font;
        var d = XLFontValue.Default;

        AppendFontFlagElements(font, f, d, ignoreMod);
        AppendFontScalarElements(font, f, d, ignoreMod);

        return font;
    }

    private static void AppendFontFlagElements(Font font, XLFontValue f, XLFontValue d, bool ignoreMod)
    {
        if (ShouldAppendFontElement(f.Bold != d.Bold, ignoreMod, f.Bold))
            font.AppendChild(new Bold());

        if (ShouldAppendFontElement(f.Italic != d.Italic, ignoreMod, f.Italic))
            font.AppendChild(new Italic());

        if (ShouldAppendFontElement(f.Underline != d.Underline, ignoreMod, f.Underline != XLFontUnderlineValues.None))
            font.AppendChild(new Underline { Val = f.Underline.ToOpenXml() });

        if (ShouldAppendFontElement(f.Strikethrough != d.Strikethrough, ignoreMod, f.Strikethrough))
            font.AppendChild(new Strike());

        if (ShouldAppendFontElement(f.VerticalAlignment != d.VerticalAlignment, ignoreMod))
            font.AppendChild(new VerticalTextAlignment { Val = f.VerticalAlignment.ToOpenXml() });

        if (ShouldAppendFontElement(f.Shadow != d.Shadow, ignoreMod, f.Shadow))
            font.AppendChild(new Shadow());
    }

    private static void AppendFontScalarElements(Font font, XLFontValue f, XLFontValue d, bool ignoreMod)
    {
        if (ShouldAppendFontElement(!XLHelper.AreEqual(f.FontSize, d.FontSize), ignoreMod))
            font.AppendChild(new FontSize { Val = f.FontSize });

        if (ShouldAppendFontElement(f.FontColor != d.FontColor, ignoreMod))
            font.AppendChild(new Color().FromXLiburColor<Color>(f.FontColor));

        if (ShouldAppendFontElement(f.FontName != d.FontName, ignoreMod))
            font.AppendChild(new FontName { Val = XmlEncoder.EncodeString(f.FontName) });

        if (ShouldAppendFontElement(f.FontFamilyNumbering != d.FontFamilyNumbering, ignoreMod))
            font.AppendChild(new FontFamilyNumbering { Val = (int)f.FontFamilyNumbering });

        if (ShouldAppendFontElement(f.FontCharSet != d.FontCharSet, ignoreMod, f.FontCharSet != XLFontCharSet.Default))
            font.AppendChild(new FontCharSet { Val = (int)f.FontCharSet });

        if (ShouldAppendFontElement(f.FontScheme != d.FontScheme, ignoreMod, f.FontScheme != XLFontScheme.None))
            font.AppendChild(new FontScheme { Val = f.FontScheme.ToOpenXmlEnum() });
    }

    /// <summary>
    /// A font child is written when its value differs from the default font's (or
    /// <paramref name="ignoreMod"/> asks for every value), and only if the value is one the element
    /// can express - <paramref name="expressible"/> is false for, say, a bold flag that is off.
    /// </summary>
    private static bool ShouldAppendFontElement(bool differsFromDefault, bool ignoreMod, bool expressible = true)
    {
        return (differsFromDefault || ignoreMod) && expressible;
    }

    private static Dictionary<XLNumberFormatValue, NumberFormatInfo> ResolveNumberFormats(
        Stylesheet stylesheet,
        HashSet<XLNumberFormatValue> customNumberFormats,
        uint defaultFormatId)
    {
        if (stylesheet.NumberingFormats == null)
        {
            stylesheet.NumberingFormats = new NumberingFormats();
            stylesheet.NumberingFormats.AppendChild(new NumberingFormat
            {
                NumberFormatId = 0,
                FormatCode = ""
            });
        }

        var allSharedNumberFormats = new Dictionary<XLNumberFormatValue, NumberFormatInfo>();
        var partNumberingFormats = stylesheet.NumberingFormats;

        // number format ids in the part can have holes in the sequence, and the first id can be greater than the last built-in style id.
        // In some cases, there are also existing number formats with id below the last built-in style id.
        var availableNumberFormatId = partNumberingFormats.Any()
            ? Math.Max(partNumberingFormats.Cast<NumberingFormat>().Max(nf => nf.NumberFormatId!.Value) + 1,
                XLConstants.NumberOfBuiltInStyles)
            : XLConstants.NumberOfBuiltInStyles; // 0-based

        // Merge custom formats used in the workbook that are not already present in the part to the part and assign ids
        foreach (var customNumberFormat in customNumberFormats.Where(nf => nf.NumberFormatId != defaultFormatId))
        {
            NumberingFormat? partNumberFormat = null;
            foreach (var nf in stylesheet.NumberingFormats.Cast<NumberingFormat>())
            {
                if (!CustomNumberFormatsAreEqual(nf, customNumberFormat)) continue;
                partNumberFormat = nf;
                break;
            }

            if (partNumberFormat is null)
            {
                partNumberFormat = new NumberingFormat
                {
                    NumberFormatId = availableNumberFormatId++,
                    FormatCode = XmlEncoder.EncodeString(customNumberFormat.Format)
                };
                stylesheet.NumberingFormats.AppendChild(partNumberFormat);
            }

            allSharedNumberFormats.Add(customNumberFormat,
                new NumberFormatInfo
                {
                    NumberFormat = customNumberFormat,
                    NumberFormatId = (int)partNumberFormat.NumberFormatId!.Value
                });
        }

        stylesheet.NumberingFormats.Count =
            (uint)stylesheet.NumberingFormats.ChildElements.Count;
        return allSharedNumberFormats;
    }

    private static bool CustomNumberFormatsAreEqual(NumberingFormat nf, XLNumberFormatValue xlNumberFormat)
    {
        if (nf.FormatCode != null && !string.IsNullOrWhiteSpace(nf.FormatCode.Value))
            return string.Equals(xlNumberFormat.Format, XmlEncoder.DecodeString(nf.FormatCode.Value));

        return false;
    }
}
