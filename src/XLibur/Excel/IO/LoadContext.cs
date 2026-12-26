using System;
using System.Collections.Generic;
using System.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;
using XLibur.Excel.ConditionalFormats;
using XLibur.Utils;

namespace XLibur.Excel.IO;

/// <summary>
/// Bundles the stylesheet and its sub-collections that are always passed together during loading.
/// </summary>
internal sealed record StylesheetData(
    Stylesheet? Stylesheet,
    NumberingFormats? NumberingFormats,
    Fills? Fills,
    Borders? Borders,
    Fonts? Fonts,
    Dictionary<int, DifferentialFormat> DifferentialFormats)
{
    /// <summary>The stylesheet of a workbook's styles part, or of a workbook that has none.</summary>
    internal static StylesheetData From(Stylesheet? stylesheet)
    {
        var differentialFormats = stylesheet?.DifferentialFormats
            ?.Elements<DifferentialFormat>()
            .Select((df, i) => (df, i))
            .ToDictionary(x => x.i, x => x.df)
            ?? new Dictionary<int, DifferentialFormat>();

        return new StylesheetData(stylesheet, stylesheet?.NumberingFormats, stylesheet?.Fills, stylesheet?.Borders,
            stylesheet?.Fonts, differentialFormats);
    }

    /// <summary>
    /// <c>numFmtId</c> → format code for every custom format the workbook declares. Built once, so
    /// resolving a style's number format is a dictionary hit rather than a scan of
    /// <see cref="NumberingFormats"/> per style.
    /// </summary>
    /// <remarks>
    /// Derived from <see cref="NumberingFormats"/> in the initialiser rather than passed in, so it
    /// cannot fall out of step with the element it summarises. <c>StylesheetData</c> is
    /// constructed once per workbook load, so this is built once per load and not per worksheet.
    /// </remarks>
    internal Dictionary<int, string> CustomNumberFormats { get; } =
        BuildCustomNumberFormats(NumberingFormats);

    // The children of each list a style index points into, taken once. A list of the SDK's is a
    // linked list of its children, so ElementAt walked it from the first child for every lookup:
    // each of a workbook's n cell formats walked its fonts, fills and borders, and the cell format
    // lists themselves, which made decoding the stylesheet quadratic in its size.
    private OpenXmlElement[]? _cellFormats;
    private OpenXmlElement[]? _cellStyleFormats;
    private OpenXmlElement[]? _fills;
    private OpenXmlElement[]? _borders;
    private OpenXmlElement[]? _fonts;

    /// <summary>The child of <c>&lt;cellXfs&gt;</c> at <paramref name="index"/>, or <c>null</c> when there is none.</summary>
    internal OpenXmlElement? CellFormatAt(int index) =>
        ChildOrDefault(Children(Stylesheet?.CellFormats, ref _cellFormats), index);

    /// <summary>The child of <c>&lt;cellStyleXfs&gt;</c> at <paramref name="index"/>, or <c>null</c> when there is none.</summary>
    internal OpenXmlElement? CellStyleFormatAt(int index) =>
        ChildOrDefault(Children(Stylesheet?.CellStyleFormats, ref _cellStyleFormats), index);

    private Dictionary<uint, string>? _cellStyleNames;
    private XLFontElements[]? _fontElements;

    /// <summary>
    /// The elements the <c>&lt;font&gt;</c> at <paramref name="index"/> states, when another font of
    /// the stylesheet decodes to the same value and states other elements, or
    /// <see cref="XLFontElements.None"/> when none does.
    /// </summary>
    /// <remarks>
    /// Only such a font needs its elements recorded: the save writes a style to a font of its value
    /// that states them, which is the one it was loaded from (#978). A font no other font shares a
    /// value with leaves the style as one made through the API, so it stays equal to it.
    /// </remarks>
    internal XLFontElements FontElementsAt(int index)
    {
        _fontElements ??= AmbiguousFontElements(Children(Fonts, ref _fonts));
        return (uint)index < (uint)_fontElements.Length ? _fontElements[index] : XLFontElements.None;
    }

    private static XLFontElements[] AmbiguousFontElements(OpenXmlElement[] fonts)
    {
        var decoded = fonts
            .Select(f => f is Font font
                ? (Key: StyleDecoder.FontKey(font, XLFontValue.Default.Key), Elements: StyleDecoder.FontElements(font))
                : ((XLFontKey Key, XLFontElements Elements)?)null)
            .ToArray();

        var elementsOfValue = new Dictionary<XLFontKey, XLFontElements>();
        var ambiguous = new HashSet<XLFontKey>();
        foreach (var (key, elements) in decoded.OfType<(XLFontKey, XLFontElements)>())
        {
            if (!elementsOfValue.TryAdd(key, elements) && elementsOfValue[key] != elements)
                ambiguous.Add(key);
        }

        return decoded
            .Select(d => d is { } font && ambiguous.Contains(font.Key) ? font.Elements : XLFontElements.None)
            .ToArray();
    }

    /// <summary>
    /// The name of the cell style whose format is the <c>&lt;cellStyleXfs&gt;</c> entry at
    /// <paramref name="xfId"/>, or <c>null</c> for Normal (<c>builtinId</c> 0) and for an entry no
    /// cell style names.
    /// </summary>
    internal string? CellStyleName(uint xfId)
    {
        _cellStyleNames ??= CellStyleNames(Stylesheet?.CellStyles);
        return _cellStyleNames.GetValueOrDefault(xfId);
    }

    /// <summary>
    /// Maps each <c>xfId</c> to the first cell style that names it. Normal is left out, so a cell in
    /// it has no name, as a cell made through the API has none. The save reads names with the same map.
    /// </summary>
    internal static Dictionary<uint, string> CellStyleNames(CellStyles? cellStyles)
    {
        var names = new Dictionary<uint, string>();
        if (cellStyles is null)
            return names;

        var normalXfIds = cellStyles.Elements<CellStyle>()
            .Where(c => c.BuiltinId?.Value == 0 && c.FormatId is not null)
            .Select(c => c.FormatId!.Value)
            .ToHashSet();

        foreach (var cellStyle in cellStyles.Elements<CellStyle>())
        {
            if (cellStyle.FormatId?.Value is not { } xfId || normalXfIds.Contains(xfId)
                                                         || cellStyle.Name?.Value is not { Length: > 0 } name)
                continue;

            names.TryAdd(xfId, name);
        }

        return names;
    }

    /// <summary>The child of <c>&lt;fills&gt;</c> at <paramref name="index"/>.</summary>
    /// <exception cref="ArgumentOutOfRangeException">There is no such child, as <c>ElementAt</c> threw.</exception>
    internal OpenXmlElement FillAt(int index) => Child(Children(Fills, ref _fills), index);

    /// <summary>The child of <c>&lt;borders&gt;</c> at <paramref name="index"/>.</summary>
    /// <exception cref="ArgumentOutOfRangeException">There is no such child, as <c>ElementAt</c> threw.</exception>
    internal OpenXmlElement BorderAt(int index) => Child(Children(Borders, ref _borders), index);

    /// <summary>The child of <c>&lt;fonts&gt;</c> at <paramref name="index"/>.</summary>
    /// <exception cref="ArgumentOutOfRangeException">There is no such child, as <c>ElementAt</c> threw.</exception>
    internal OpenXmlElement FontAt(int index) => Child(Children(Fonts, ref _fonts), index);

    /// <summary>
    /// Every child element of <paramref name="list"/>, taken the first time they are asked for. A
    /// comment or processing instruction is not one: Excel does not count it in a style index (#1460).
    /// A load decodes styles on one thread, so this needs no lock.
    /// </summary>
    private static OpenXmlElement[] Children(OpenXmlElement? list, ref OpenXmlElement[]? children) =>
        children ??= list is null ? [] : [.. list.ChildElements.Where(c => c is not OpenXmlMiscNode)];

    private static OpenXmlElement? ChildOrDefault(OpenXmlElement[] children, int index) =>
        (uint)index < (uint)children.Length ? children[index] : null;

    private static OpenXmlElement Child(OpenXmlElement[] children, int index) =>
        ChildOrDefault(children, index) ?? throw new ArgumentOutOfRangeException(nameof(index), index,
            "The style list has no element at that index.");

    private static Dictionary<int, string> BuildCustomNumberFormats(NumberingFormats? numberingFormats)
    {
        var map = new Dictionary<int, string>();
        if (numberingFormats is null)
            return map;

        foreach (var nf in numberingFormats.Elements<NumberingFormat>())
            AddCustomNumberFormat(map, checked((int?)nf.NumberFormatId?.Value), XmlEncoder.DecodeOrNull(nf.FormatCode?.Value));

        return map;
    }

    /// <summary>
    /// Admits an entry only when it has both an id and a non-empty format code, and keeps the
    /// first of any duplicated id.
    /// </summary>
    /// <remarks>
    /// Both rules preserve what the code this replaced did. Skipping a <c>&lt;numFmt&gt;</c> with
    /// no format code is equivalent to the scan it replaces, which accepted such an element and
    /// then fell through to the built-in-id branch because its format code was empty; a lookup
    /// that never admits the entry falls through by missing instead, and lands in the same place.
    /// Keeping the first of a duplicated id matches the scan's <c>FirstOrDefault</c> — and is why
    /// this uses <c>TryAdd</c>: the per-load dictionary this replaces used <c>Add</c>, so a file
    /// declaring the same <c>numFmtId</c> twice threw.
    /// </remarks>
    internal static void AddCustomNumberFormat(Dictionary<int, string> map, int? numberFormatId, string? formatCode)
    {
        if (numberFormatId is null || string.IsNullOrEmpty(formatCode))
            return;

        map.TryAdd(numberFormatId.Value, formatCode);
    }
}

internal sealed class LoadContext
{
    /// <summary>
    /// Conditional formats for pivot tables, loaded from sheets. Key is sheet name, value is the
    /// conditional formats.
    /// </summary>
    private readonly Dictionary<string, List<XLConditionalFormat>> _pivotCfs = new(XLHelper.SheetComparer);

    internal void AddPivotTableCf(string sheetName, XLConditionalFormat conditionalFormat)
    {
        if (!_pivotCfs.TryGetValue(sheetName, out var list))
        {
            list = new List<XLConditionalFormat>();
            _pivotCfs[sheetName] = list;
        }

        list.Add(conditionalFormat);
    }

    internal XLConditionalFormat GetPivotCf(string sheetName, int priority)
    {
        if (!_pivotCfs.TryGetValue(sheetName, out var list))
            throw PivotCfNotFoundException(sheetName, priority);

        var pivotCf = list.SingleOrDefault(x => x.Priority == priority);
        if (pivotCf is null)
            throw PivotCfNotFoundException(sheetName, priority);

        return pivotCf;
    }

    internal XLNumberFormatValue? GetNumberFormat(int? numberFormatId)
    {
        if (numberFormatId is not { } id)
            return null;

        var key = StyleDecoder.NumberFormatKey(id, Styles.CustomNumberFormats, XLNumberFormatValue.Default.Key);
        return XLNumberFormatValue.FromKey(ref key);
    }

    private StyleValueCache? _styleCache;

    /// <summary>
    /// The column widths the worksheet being loaded states, for its drawings to be measured
    /// against (<see cref="AnchorGrid"/>). Replaced for each worksheet.
    /// </summary>
    internal StatedColumnWidths SheetColumnWidths { get; set; } = new();

    /// <summary>
    /// The stylesheet and its sub-collections, populated once from the workbook styles part.
    /// </summary>
    internal StylesheetData Styles { get; set; } = null!;

    /// <summary>
    /// Per-workbook cache of style values resolved from <c>cellXfs</c> indexes. Shared by every
    /// worksheet because <see cref="Styles"/> is workbook-global.
    /// </summary>
    internal StyleValueCache StyleCache => _styleCache ??= new StyleValueCache(Styles);

    /// <summary>
    /// Whether the workbook has a rich value part: a cell with a <c>vm</c> index can then hold an
    /// image or an error newer than Excel 2007. Set by <see cref="RichDataReader"/>.
    /// </summary>
    internal bool HasRichData { get; set; }

    /// <summary>
    /// Which sheets leave their cells unread, set once the workbook's shared strings and styles
    /// are loaded.
    /// </summary>
    internal CellDeferral? CellDeferral { get; set; }

    /// <summary>
    /// Maps 1-based vm (value metadata) index to cell image info loaded from rich data parts.
    /// Populated by <see cref="RichDataReader"/>.
    /// </summary>
    internal Dictionary<uint, XLCellImage>? RichValueImages { get; set; }

    /// <summary>
    /// The set of 1-based cell-metadata (<c>cm</c>) indexes that reference the <c>XLDAPR</c>
    /// dynamic-array future-metadata type. A cell whose <c>cm</c> is in this set carries a
    /// dynamic-array formula (as opposed to a legacy CSE array). <c>null</c> when the workbook
    /// has no dynamic-array metadata. Populated once from the cell-metadata part.
    /// </summary>
    internal HashSet<uint>? DynamicArrayCmIndexes { get; set; }

    /// <summary>
    /// Populate <see cref="DynamicArrayCmIndexes"/> from the workbook's cell-metadata part by
    /// finding every cell-metadata record that references the <c>XLDAPR</c> type.
    /// </summary>
    internal void LoadDynamicArrayMetadata(Metadata? metadata)
    {
        if (metadata?.MetadataTypes is not { } metadataTypes)
            return;

        var xldaprTypeIndex = FindMetadataTypeIndex(metadataTypes, "XLDAPR");
        if (xldaprTypeIndex == 0 || metadata.GetFirstChild<CellMetadata>() is not { } cellMetadata)
            return;

        uint cmIndex = 0;
        foreach (var block in cellMetadata.Elements<MetadataBlock>())
        {
            cmIndex++;

            // A block may hold several records; it is a dynamic-array cell if any of them
            // references the XLDAPR type (add the block index at most once).
            if (BlockReferencesType(block, xldaprTypeIndex))
                (DynamicArrayCmIndexes ??= new HashSet<uint>()).Add(cmIndex);
        }
    }

    /// <summary>
    /// The 1-based index of the first metadata type with the given name, or 0 when there is none.
    /// </summary>
    private static uint FindMetadataTypeIndex(MetadataTypes metadataTypes, string name)
    {
        uint typeIndex = 0;
        foreach (var metadataType in metadataTypes.Elements<MetadataType>())
        {
            typeIndex++;
            if (metadataType.Name?.Value == name)
                return typeIndex;
        }

        return 0;
    }

    private static bool BlockReferencesType(MetadataBlock block, uint typeIndex)
    {
        foreach (var record in block.Elements<MetadataRecord>())
        {
            if (record.TypeIndex?.Value == typeIndex)
                return true;
        }

        return false;
    }

    private static Exception PivotCfNotFoundException(string sheetName, int priority)
    {
        return PartStructureException.ExpectedElementNotFound($"conditional formatting for pivot table in sheet {sheetName} with priority {priority}");
    }
}
