using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Xml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;
using XLibur.Excel.CalcEngine;
using XLibur.Excel.Coordinates;
using XLibur.Excel.RichText;
using XLibur.Excel.Rows;
using XLibur.Extensions;
using XLibur.Utils;
using static XLibur.Excel.XLPredefinedFormat.DateTime;

namespace XLibur.Excel.IO;

/// <summary>
/// Reads cell and row data from a worksheet part, including formula handling.
/// </summary>
/// <remarks>
/// Style decoding lives in <see cref="StyleDecoder"/> and the <c>&lt;cols&gt;</c> element in
/// <see cref="WorksheetColumnReader"/>; neither is sheet data. What remains here uses a resolved
/// style rather than decoding one.
/// </remarks>
internal static class WorksheetSheetDataReader
{
    /// <summary>
    /// Loop-invariant parameters for sheet data reading. The read writes the sheet's rows and cells
    /// from these and the bytes of <c>&lt;sheetData&gt;</c>, and takes the styles a cell inherits
    /// from <see cref="Inherited"/>, not from the worksheet.
    /// </summary>
    /// <remarks>
    /// One path still reads the worksheet as it is at the time: a rich text, shared or inline, is
    /// built through an <see cref="XLCell"/>, whose font is the cell's style then. So a sheet that
    /// could hold one has its cells read at load (<see cref="CellDeferral.TryDefer"/>).
    /// </remarks>
    internal readonly struct SheetDataReadContext(
        LoadedCellContext cells,
        XLWorksheet worksheet,
        InheritedStyles inherited)
    {
        public readonly XLWorksheet Worksheet = worksheet;
        public readonly InheritedStyles Inherited = inherited;
        public readonly SharedStringEntry[]? SharedStrings = cells.SharedStrings;
        public readonly Dictionary<uint, SharedFormula> SharedFormulas = new();
        public readonly StyleValueCache StyleCache = cells.StyleCache;

        /// <summary>
        /// Memoizes the <see cref="XLDataType"/> derived from a cell's number format
        /// (see <see cref="GetNumberDataType"/>). Keyed by the interned
        /// <see cref="XLNumberFormatValue"/>, so it holds one entry per distinct format
        /// rather than recomputing the format-string scan for every numeric cell.
        /// </summary>
        public readonly Dictionary<XLNumberFormatValue, XLDataType> NumberDataTypeCache = new();

        public readonly bool Use1904DateSystem = cells.Use1904DateSystem;

        /// <summary>
        /// 1-based cell-metadata (<c>cm</c>) indexes that mark a formula as a dynamic array.
        /// <c>null</c> when the workbook has no dynamic-array metadata.
        /// </summary>
        public readonly HashSet<uint>? DynamicArrayCmIndexes = cells.DynamicArrayCmIndexes;

        /// <summary>
        /// Scratch buffer for reading cell attribute values and <c>&lt;v&gt;</c> content as characters
        /// rather than strings. Every cell carries an <c>r</c> attribute and most carry a value, so
        /// materializing them would cost several short-lived strings per cell — millions on a large
        /// sheet — that are parsed to a number or point and immediately discarded.
        /// </summary>
        public readonly char[] ValueBuffer = new char[ValueBufferLength];
    }

    /// <summary>
    /// Mutable tracking state across rows during sheet data reading.
    /// </summary>
    internal struct SheetDataReadState
    {
        public int LastRow;
        public int LastColumnNumber;

        /// <summary>
        /// Cached inherited style for the current row (combines sheet + row styles).
        /// Recomputed once per row in <see cref="LoadRowXml"/> to avoid per-cell
        /// dictionary lookups into <c>RowsCollection</c>.
        /// </summary>
        public XLStyleValue? CachedRowInheritedStyle;

        /// <summary>
        /// Is the current row formatted? A cell of a formatted row inherits the row's style alone.
        /// </summary>
        public bool CachedRowIsFormatted;
    }

    /// <summary>
    /// Parsed row-level attributes from a &lt;row&gt; element, used to transport
    /// custom properties to <see cref="ApplyRowCustomProps"/> without a long parameter list.
    /// Stack-allocated (readonly record struct) to avoid per-row GC pressure.
    /// </summary>
    private readonly record struct RowProperties(
        double? Height,
        bool CustomHeight,
        double? DyDescent,
        bool Hidden,
        bool Collapsed,
        int? OutlineLevel,
        bool ShowPhonetic,
        bool CustomFormat,
        int? StyleIndex)
    {
        public bool HasCustomProps =>
            Height is not null || DyDescent is not null || Hidden || Collapsed
            || OutlineLevel > 0 || ShowPhonetic || CustomFormat;
    }

    /// <summary>
    /// Parsed cell-level attributes from a &lt;c&gt; element. <see cref="HasMisc"/> records whether any
    /// of the attributes that live in the misc slice were present, so a cell carrying none of them --
    /// the overwhelming majority -- skips writing to that slice entirely.
    /// Stack-allocated (readonly record struct) to avoid per-cell GC pressure.
    /// </summary>
    private readonly record struct CellProperties(
        int StyleIndex,
        Point? CellRef,
        CellValues DataType,
        bool ShowPhonetic,
        uint? CellMetaIndex,
        uint? ValueMetaIndex,
        bool HasMisc);

    /// <summary>
    /// Capacity of <see cref="SheetDataReadContext.ValueBuffer"/>. Comfortably exceeds every value
    /// read through it: a cell reference is at most 10 characters (<c>XFD1048576</c>), a style or
    /// metadata index at most 10 digits, and a round-tripped double at most 24. Longer content still
    /// reads correctly — it just falls back to a materialized string.
    /// <para>
    /// Internal because the test that covers that fallback sizes its padding from it, so raising the
    /// capacity keeps the test on the spill path instead of quietly taking it off.
    /// </para>
    /// </summary>
    internal const int ValueBufferLength = 64;

    /// <summary>
    /// The ISO 8601 forms a date cell (<c>t="d"</c>) is read in. The seconds take an optional
    /// fraction, and the time an optional <c>Z</c>; a date with neither seconds nor fraction failed
    /// the load (#1097).
    /// </summary>
    private static readonly string[] DateCellFormats =
    [
        "yyyy'-'MM'-'dd'T'HH':'mm':'ss.FFFFFFF", "yyyy'-'MM'-'dd'T'HH':'mm':'ss.FFFFFFF'Z'",
        "yyyy'-'MM'-'dd'T'HH':'mm", "yyyy'-'MM'-'dd'T'HH':'mm'Z'", "yyyy'-'MM'-'dd"
    ];

    /// <summary>
    /// The time of day alone that ECMA-376 Part 1 §18.17.4 also allows in a date cell. Excel reads
    /// it as the serial of that time on day zero, so <c>12:00</c> is 0.5 (#1154).
    /// </summary>
    private static readonly string[] TimeCellFormats = ["HH':'mm':'ss.FFFFFFF", "HH':'mm"];

    /// <summary>The most fraction digits <see cref="DateCellFormats"/> can parse.</summary>
    private const int MaxFractionDigits = 7;

    /// <summary>
    /// The earliest date a cell holds: <see cref="DateTime.ToOADate"/> refuses an earlier one.
    /// </summary>
    private static readonly DateTime MinCellDate = new(100, 1, 1, 0, 0, 0, DateTimeKind.Unspecified);

    // ---------------------------------------------------------------------------------------
    // Raw System.Xml.XmlReader sheet-data reading path.
    //
    // The DocumentFormat.OpenXml OpenXmlPartReader rebuilds a ReadOnlyCollection<OpenXmlAttribute>
    // for every <c>/<row>/<f> element and materializes text nodes through its object model, which
    // dominates load time and allocations for large sheets (~4x slower / ~5x more garbage than a
    // raw XmlReader doing the equivalent traversal). These methods read the <sheetData> hot path
    // directly from a System.Xml.XmlReader while reusing the reader-agnostic value/style/formula
    // helpers below. Structural elements (cols, merges, views, ...) still load via the SDK DOM
    // path in XLWorkbook_Load, which reads them before this runs, so column styles are available.
    //
    // Positioning contract: each LoadXxxXml enters positioned on the element's start node and
    // returns positioned on the node immediately after that element's end tag. That node need not
    // be a tag: callers move past anything else with SkipToTag before they look at it (#738).
    // ---------------------------------------------------------------------------------------

    /// <summary>
    /// A reader over a worksheet part for <see cref="MoveToLocatedSheetData"/> and
    /// <see cref="LoadSheetDataRows"/>. It keeps whitespace: a formula's cached text can be nothing
    /// but whitespace, and a reader that ignores whitespace loaded it as empty (#1078).
    /// </summary>
    internal static XmlReader CreateReader(Stream stream) => PartXmlReader.Create(stream, ignoreWhitespace: false);

    /// <summary>
    /// Moves to the first element named <c>sheetData</c> and confirms it is the one
    /// <see cref="SheetDataLocator"/> found: in the main namespace, a child of the root, and written
    /// with the same prefix.
    /// </summary>
    internal static bool MoveToLocatedSheetData(XmlReader reader, string prefix)
    {
        while (reader.Read())
        {
            if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "sheetData")
                continue;

            return OpenXmlConst.IsMainSsNs(reader.NamespaceURI) && reader.Depth == 1 && reader.Prefix == prefix;
        }

        return false;
    }

    /// <summary>
    /// Reads all <c>&lt;row&gt;</c> children of <c>&lt;sheetData&gt;</c> from a raw
    /// <see cref="XmlReader"/>. The reader must be positioned on the first child of
    /// <c>&lt;sheetData&gt;</c>, or on <c>&lt;/sheetData&gt;</c> when it has none, and returns on
    /// <c>&lt;/sheetData&gt;</c>.
    /// </summary>
    /// <remarks>
    /// A child that is not a row is skipped, subtree and all, and the rows after it are read.
    /// </remarks>
    internal static void LoadSheetDataRows(XmlReader reader, LoadedCellContext cells, XLWorksheet worksheet,
        InheritedStyles inherited)
    {
        var context = new SheetDataReadContext(cells, worksheet, inherited);
        var state = new SheetDataReadState();
        while (MoveToChildElement(reader))
        {
            if (IsMainElement(reader, "row"))
                LoadRowXml(reader, in context, ref state);
            else
                reader.Skip();
        }
    }

    /// <summary>
    /// Moves the reader to the next child element of the element it is in, past anything that is not
    /// a tag (see <see cref="SkipToTag"/>). Returns false, on the parent's end tag or at the end of
    /// the input, when there is none.
    /// </summary>
    private static bool MoveToChildElement(XmlReader reader)
    {
        SkipToTag(reader);
        return reader.NodeType == XmlNodeType.Element;
    }

    /// <summary>
    /// Moves the reader past every node that is not a start or end tag, or to the end of the input.
    /// </summary>
    /// <remarks>
    /// The reader reports the whitespace between elements (see <see cref="CreateReader"/>), and a
    /// reader told to ignore it still reports a run longer than its buffer (about 4,096 characters)
    /// as a text node (#738). A loop that stopped at the first node that was not the element it
    /// expected dropped every row or cell after such a run without an error. Text that is not
    /// whitespace has no place between these elements either, and is passed over the same way.
    /// </remarks>
    private static void SkipToTag(XmlReader reader)
    {
        while (reader.NodeType is not (XmlNodeType.Element or XmlNodeType.EndElement))
        {
            if (!reader.Read())
                return;
        }
    }

    /// <summary>
    /// Whether the reader is on a start element with the given local name in the SpreadsheetML
    /// main namespace. Matches the namespace strictness of the SDK reader path so foreign-namespace
    /// elements (e.g. markup-compatibility content) are never mistaken for cells/rows/values.
    /// </summary>
    private static bool IsMainElement(XmlReader reader, string localName)
        => reader.NodeType == XmlNodeType.Element
           && reader.LocalName == localName
           && OpenXmlConst.IsMainSsNs(reader.NamespaceURI);

    /// <summary>
    /// Reads the attributes of a <c>&lt;row&gt;</c>, leaving the reader back on the element itself.
    /// <paramref name="rowIndex"/> comes back as zero when the row carried no <c>r</c>, which means
    /// it follows on from the previous one.
    /// </summary>
    private static RowProperties ReadRowAttributes(XmlReader reader, char[] buffer, out int rowIndex)
    {
        rowIndex = 0;
        double? height = null;
        double? dyDescent = null;
        bool customHeight = false, hidden = false, collapsed = false, showPhonetic = false, customFormat = false;
        int? outlineLevel = null;
        int? styleIndex = null;

        if (!reader.HasAttributes)
            return new RowProperties(height, customHeight, dyDescent, hidden, collapsed, outlineLevel, showPhonetic, customFormat, styleIndex);

        while (reader.MoveToNextAttribute())
        {
            var ns = reader.NamespaceURI;
            var localName = reader.LocalName;

            if (!IsKnownRowAttribute(ns, localName))
                continue;

            // Read as characters — none of these attributes is retained as a string.
            var value = ReadValueSpan(reader, buffer);

            switch (localName)
            {
                case "r":
                    // A malformed r leaves rowIndex at zero, which the caller reads as "no r" and
                    // resolves to the next sequential row. Discarding the result is the behaviour.
                    _ = TryParseOoxmlNonNegativeInt(value, out rowIndex);
                    break;
                case "ht":
                    height = double.Parse(value, NumberStyles.Float, XLHelper.ParseCulture);
                    break;
                case "customHeight":
                    customHeight = ParseXmlBool(value);
                    break;
                case "dyDescent":
                    dyDescent = double.Parse(value, NumberStyles.Float, XLHelper.ParseCulture);
                    break;
                case "hidden":
                    hidden = ParseXmlBool(value);
                    break;
                case "collapsed":
                    collapsed = ParseXmlBool(value);
                    break;
                case "outlineLevel":
                    outlineLevel = int.Parse(value, CultureInfo.InvariantCulture);
                    break;
                case "ph":
                    showPhonetic = ParseXmlBool(value);
                    break;
                case "customFormat":
                    customFormat = ParseXmlBool(value);
                    break;
                case "s":
                    styleIndex = int.Parse(value, CultureInfo.InvariantCulture);
                    break;
            }
        }

        reader.MoveToElement();
        return new RowProperties(height, customHeight, dyDescent, hidden, collapsed, outlineLevel, showPhonetic, customFormat, styleIndex);
    }

    /// <summary>
    /// Whether a <c>&lt;row&gt;</c> attribute is one <see cref="ReadRowAttributes"/> reads: the
    /// unqualified ones it models, plus <c>x14ac:dyDescent</c>.
    /// </summary>
    private static bool IsKnownRowAttribute(string ns, string localName)
    {
        return ns.Length == 0
            ? localName is "r" or "ht" or "customHeight" or "hidden" or "collapsed" or "outlineLevel"
                or "ph" or "customFormat" or "s"
            : localName == "dyDescent" && ns == OpenXmlConst.X14Ac2009SsNs;
    }

    private static void LoadRowXml(XmlReader reader, in SheetDataReadContext context,
        ref SheetDataReadState state)
    {
        Debug.Assert(reader is { NodeType: XmlNodeType.Element, LocalName: "row" });

        var isEmptyRow = reader.IsEmptyElement;
        var rowProps = ReadRowAttributes(reader, context.ValueBuffer, out var rowIndex);

        if (rowIndex == 0)
            rowIndex = ++state.LastRow;
        state.LastRow = rowIndex;

        if (rowProps.HasCustomProps)
            ApplyRowCustomProps(in rowProps, in context, rowIndex);

        // Where rows are hidden by default, a <row> is what shows a row, empty or not.
        if (context.Worksheet.RowsHiddenByDefault)
            GetOrAddRow(in context, rowIndex).IsHidden = rowProps.Hidden;

        var hasRow = context.Worksheet.Internals.RawRows.TryGetValue(rowIndex, out var r);
        state.CachedRowInheritedStyle = hasRow ? r!.StyleValue : context.Inherited.SheetStyle;
        state.CachedRowIsFormatted = hasRow && r!.IsFormattedIn(context.Inherited.SheetStyle);
        state.LastColumnNumber = 0;

        if (isEmptyRow)
        {
            reader.Read();
            return;
        }

        reader.Read(); // Move into the row's children (first <c> or </row>).

        // A row can also contain extLst, which is skipped, as is any other child that is not a cell.
        while (MoveToChildElement(reader))
        {
            if (IsMainElement(reader, "c"))
                LoadCellXml(reader, in context, rowIndex, ref state);
            else
                reader.Skip();
        }

        reader.Read(); // Move past </row>.
    }

    private static void LoadCellXml(XmlReader reader, in SheetDataReadContext context, int rowIndex,
        ref SheetDataReadState state)
    {
        Debug.Assert(reader is { NodeType: XmlNodeType.Element, LocalName: "c" });

        var isEmptyCell = reader.IsEmptyElement;
        var cellProps = ReadCellAttributes(reader, context.ValueBuffer);
        var dataType = cellProps.DataType;
        var cellMetaIndex = cellProps.CellMetaIndex;

        var cellAddress = cellProps.CellRef ?? new Point(rowIndex, state.LastColumnNumber + 1);
        state.LastColumnNumber = cellAddress.Column;

        var cellStyleValue = context.StyleCache.Resolve(cellProps.StyleIndex);

        var ws = context.Worksheet;
        ref readonly var slices = ref ws.Internals.CellsCollection.RawSlices;
        var inherited = GetInheritedStyleFast(context.Inherited, state.CachedRowInheritedStyle!, state.CachedRowIsFormatted, cellAddress.Column);
        var styleMatchesInherited = ReferenceEquals(cellStyleValue, inherited);
        if (!styleMatchesInherited)
            slices.StyleSlice.SetNonDefault(cellAddress.Row, cellAddress.Column, cellStyleValue);

        if (cellProps.HasMisc)
        {
            var misc = new XLMiscSliceContent
            {
                HasPhonetic = cellProps.ShowPhonetic,
                CellMetaIndex = cellMetaIndex,
                ValueMetaIndex = cellProps.ValueMetaIndex
            };
            slices.MiscSlice.Set(cellAddress, in misc);
        }

        if (isEmptyCell)
        {
            // <c/> with no content. Only string-typed cells materialize an empty value.
            if (dataType == CellValues.SharedString || dataType == CellValues.String)
                slices.ValueSlice.SetCellValueDuringLoad(cellAddress, string.Empty, false);

            if (styleMatchesInherited)
                EnsureStyleForBlankCell(slices, cellAddress, cellStyleValue);

            reader.Read(); // Move past <c/>.
            return;
        }

        reader.Read(); // Move into the cell's children (first <f>/<v>/<is> or </c>).
        LoadCellContentXml(reader, in context, dataType, cellAddress, cellStyleValue, ws, slices, cellMetaIndex);

        if (styleMatchesInherited)
            EnsureStyleForBlankCell(slices, cellAddress, cellStyleValue);

        reader.Read(); // Move past </c>.
    }

    /// <summary>
    /// Reads the attributes of a <c>&lt;c&gt;</c>, leaving the reader back on the element itself.
    /// A missing <c>r</c> leaves <see cref="CellProperties.CellRef"/> null, meaning the cell follows
    /// on from the previous one in the row.
    /// </summary>
    private static CellProperties ReadCellAttributes(XmlReader reader, char[] buffer)
    {
        int styleIndex = 0;
        Point? cellRef = null;
        var dataType = CellValues.Number; // Matches an absent t attribute.
        bool showPhonetic = false;
        uint? cellMetaIndex = null;
        uint? valueMetaIndex = null;
        bool hasMisc = false;

        if (!reader.HasAttributes)
            return new CellProperties(styleIndex, cellRef, dataType, showPhonetic, cellMetaIndex, valueMetaIndex, hasMisc);

        while (reader.MoveToNextAttribute())
        {
            if (reader.NamespaceURI.Length != 0)
                continue;

            // LocalName comes from the reader's name table, so it costs nothing; the value is
            // read as characters because none of these attributes is retained as a string.
            var localName = reader.LocalName;
            if (localName is not ("r" or "s" or "t" or "ph" or "cm" or "vm"))
                continue;

            var value = ReadValueSpan(reader, buffer);

            switch (localName)
            {
                case "r":
                    cellRef = Point.Parse(value);
                    break;
                case "s":
                    // A malformed s leaves styleIndex at zero, the default style. Discarding the
                    // result is the behaviour.
                    _ = TryParseOoxmlNonNegativeInt(value, out styleIndex);
                    break;
                case "t":
                    dataType = ParseCellDataType(value);
                    break;
                case "ph":
                    showPhonetic = ParseXmlBool(value);
                    hasMisc |= showPhonetic;
                    break;
                case "cm":
                    cellMetaIndex = uint.Parse(value, CultureInfo.InvariantCulture);
                    hasMisc = true;
                    break;
                case "vm":
                    valueMetaIndex = uint.Parse(value, CultureInfo.InvariantCulture);
                    hasMisc = true;
                    break;
            }
        }

        reader.MoveToElement();
        return new CellProperties(styleIndex, cellRef, dataType, showPhonetic, cellMetaIndex, valueMetaIndex, hasMisc);
    }

#pragma warning disable S107 // One parameter per cell attribute read from sheetData
    private static void LoadCellContentXml(XmlReader reader, in SheetDataReadContext context,
        CellValues dataType, Point cellAddress, XLStyleValue cellStyleValue,
        XLWorksheet ws, in CellSlices slices, uint? cellMetaIndex)
#pragma warning restore S107
    {
        // Positioned on the first child of <c> or on </c>. Each child is looked for in schema order,
        // and the reader is moved to the next tag after each one read.
        SkipToTag(reader);
        XLCellFormula? formula = null;
        if (IsMainElement(reader, "f"))
        {
            formula = SetCellFormulaXml(reader, context.ValueBuffer, ws, cellAddress, context.SharedFormulas,
                cellMetaIndex, context.DynamicArrayCmIndexes);
            SkipToTag(reader);
        }

        // A formula result string is stored in <v>, never in the shared string table. That is true
        // of the formula's own cell and equally of a cell carrying only a cached result: the spilled
        // cells of a dynamic array and the non-master cells of an array formula have t="str" and no
        // <f>. Sharing their text would write them back as t="s" constants, which Excel reads as
        // content blocking the spill.
        var formulaInline = formula is not null || dataType == CellValues.String;

        var cellValueWasSet = LoadCellValueXml(reader, in context, dataType, cellAddress, cellStyleValue,
            slices, formulaInline);

        // The calc engine learns that the load left formulas clean when the load ends (#504).
        if (formula is not null && cellValueWasSet)
            formula.MarkClean();

        if (IsMainElement(reader, "is"))
            LoadInlineStringXml(reader, dataType, slices, cellAddress, ws);

        if (context.Use1904DateSystem && dataType == CellValues.Number)
            Adjust1904DateSystem(slices, cellAddress);

        // Ensure we land on </c>: skip any unrecognized trailing child elements.
        while (MoveToChildElement(reader))
            reader.Skip();
    }

    /// <summary>
    /// Reads the cell's <c>&lt;v&gt;</c>, if the reader is on one, or gives a string-typed cell
    /// without one its empty value. A <c>&lt;v&gt;</c> read leaves the reader on the next tag.
    /// </summary>
    /// <returns>Whether the cell's value was set.</returns>
    private static bool LoadCellValueXml(XmlReader reader, in SheetDataReadContext context,
        CellValues dataType, Point cellAddress, XLStyleValue cellStyleValue,
        in CellSlices slices, bool formulaInline)
    {
        if (IsMainElement(reader, "v"))
        {
            // Reads <v> content and moves past </v>, without a string for the numeric and
            // shared-string cases that dominate a sheet.
            var text = ReadElementContentSpan(reader, context.ValueBuffer, context.Worksheet, cellAddress);

            SetCellValue(dataType, text, slices, cellAddress, cellStyleValue, context.Worksheet,
                context.SharedStrings, formulaInline, context.NumberDataTypeCache);
            SkipToTag(reader);
            return true;
        }

        if (dataType == CellValues.SharedString || dataType == CellValues.String)
        {
            slices.ValueSlice.SetCellValueDuringLoad(cellAddress, string.Empty, formulaInline);
            return true;
        }

        return false;
    }

    private static XLCellFormula? SetCellFormulaXml(XmlReader reader, char[] buffer, XLWorksheet ws, Point cellAddress,
        Dictionary<uint, SharedFormula> sharedFormulas, uint? cellMetaIndex, HashSet<uint>? dynamicArrayCmIndexes)
    {
        var attrs = ReadFormulaAttributes(reader, buffer);

        var formulaText = reader.ReadElementContentAsString(); // Reads <f> text and moves past </f>.

        var formulaSlice = ws.Internals.CellsCollection.RawSlices.FormulaSlice;
        XLCellFormula? formula = null;
        if (attrs.Type == CellFormulaValues.Normal)
        {
            formula = XLCellFormula.NormalA1(formulaText);
            formulaSlice.SetDuringLoad(cellAddress, formula);
        }
        else if (attrs.Type == CellFormulaValues.Array && attrs.Ref is not null)
        {
            formula = LoadArrayFormulaXml(formulaText, attrs.Ref, attrs.Aca, cellAddress, cellMetaIndex, dynamicArrayCmIndexes, formulaSlice);
        }
        else if (attrs.Type == CellFormulaValues.Shared && attrs.SharedIndex is { } si)
        {
            formula = LoadSharedFormula(formulaText, cellAddress, si, sharedFormulas, formulaSlice);
        }
        else if (attrs.Type == CellFormulaValues.DataTable && attrs.Ref is not null)
        {
            formula = LoadDataTableFormulaXml(attrs.Ref, attrs.R1, attrs.R2, attrs.Dt2D, attrs.Del1, attrs.Del2, attrs.Dtr,
                cellAddress, formulaSlice);
        }

        return formula;
    }

    /// <summary>
    /// Attributes of an <c>&lt;f&gt;</c> element. A mutable struct filled in place while the reader walks
    /// the attributes, so a formula cell costs no heap allocation beyond the retained strings.
    /// </summary>
    private struct FormulaAttributes
    {
        public CellFormulaValues Type;
        public string? Ref;
        public string? R1;
        public string? R2;
        public bool Aca;
        public bool Dt2D;
        public bool Del1;
        public bool Del2;
        public bool Dtr;
        public uint? SharedIndex;
    }

    /// <summary>
    /// Reads the attributes of an <c>&lt;f&gt;</c> element and returns the reader to the element.
    /// </summary>
    private static FormulaAttributes ReadFormulaAttributes(XmlReader reader, char[] buffer)
    {
        var attrs = new FormulaAttributes { Type = CellFormulaValues.Normal }; // Matches an absent t attribute.
        if (!reader.HasAttributes)
            return attrs;

        while (reader.MoveToNextAttribute())
        {
            if (reader.NamespaceURI.Length != 0)
                continue;

            ReadFormulaAttribute(reader, buffer, ref attrs);
        }

        reader.MoveToElement();
        return attrs;
    }

    private static void ReadFormulaAttribute(XmlReader reader, char[] buffer, ref FormulaAttributes attrs)
    {
        // LocalName comes from the reader's name table, so it costs nothing.
        var localName = reader.LocalName;

        // ref, r1 and r2 are the only values kept as text, for the reference parsers. Only
        // the master cell of an array, a data table or a shared group carries one, so a
        // string for them is paid once per formula rather than once per cell.
        switch (localName)
        {
            case "ref": attrs.Ref = reader.Value; return;
            case "r1": attrs.R1 = reader.Value; return;
            case "r2": attrs.R2 = reader.Value; return;
        }

        // bx attribute of cell formula is never used, per MS-OI29500 2.1.620.
        if (localName is not ("t" or "si" or "aca" or "dt2D" or "del1" or "del2" or "dtr"))
            return;

        // Read as characters: Excel writes t="shared" and an si on every cell of a shared
        // formula, and neither is retained as a string -- the type becomes an enum and the
        // index a number, so materializing them allocated two strings per cell that were
        // thrown away immediately (#558).
        var value = ReadValueSpan(reader, buffer);

        switch (localName)
        {
            case "t": attrs.Type = ParseFormulaType(value); break;
            case "si": attrs.SharedIndex = uint.Parse(value, CultureInfo.InvariantCulture); break;
            case "aca": attrs.Aca = ParseXmlBool(value); break;
            case "dt2D": attrs.Dt2D = ParseXmlBool(value); break;
            case "del1": attrs.Del1 = ParseXmlBool(value); break;
            case "del2": attrs.Del2 = ParseXmlBool(value); break;
            case "dtr": attrs.Dtr = ParseXmlBool(value); break;
        }
    }

    /// <summary>
    /// Loads a classic or dynamic array formula from a master <c>&lt;f t="array"&gt;</c> cell.
    /// Child cells of an array may have an array type but no <c>ref</c> (reserved for the master cell);
    /// callers only invoke this when <c>ref</c> is present.
    /// </summary>
    private static XLCellFormula LoadArrayFormulaXml(string formulaText, string refAttr, bool aca,
        Point cellAddress, uint? cellMetaIndex, HashSet<uint>? dynamicArrayCmIndexes,
        FormulaSlice formulaSlice)
    {
        var arrayArea = Area.Parse(refAttr);
        var isDynamicArray = cellMetaIndex is { } cm &&
                             dynamicArrayCmIndexes is not null &&
                             dynamicArrayCmIndexes.Contains(cm);
        if (isDynamicArray)
        {
            var formula = XLCellFormula.DynamicArrayA1(formulaText);
            formula.Range = arrayArea;
            formulaSlice.SetDuringLoad(cellAddress, formula);
            return formula;
        }

        var arrayFormula = XLCellFormula.Array(formulaText, arrayArea, aca);
        formulaSlice.SetArray(arrayArea, arrayFormula);
        return arrayFormula;
    }

#pragma warning disable S107 // One parameter per data-table formula attribute
    private static XLCellFormula LoadDataTableFormulaXml(string refAttr, string? r1Attr, string? r2Attr,
        bool is2D, bool input1Deleted, bool input2Deleted, bool isRowDataTable,
        Point cellAddress, FormulaSlice formulaSlice)
#pragma warning restore S107
    {
        var dataTableArea = Area.Parse(refAttr);
        var input1 = r1Attr is not null ? Point.Parse(r1Attr) : throw MissingRequiredAttr("r1");
        XLCellFormula formula;
        if (is2D)
        {
            var input2 = r2Attr is not null ? Point.Parse(r2Attr) : throw MissingRequiredAttr("r2");
            formula = XLCellFormula.DataTable2D(dataTableArea, input1, input1Deleted, input2, input2Deleted);
        }
        else
        {
            formula = XLCellFormula.DataTable1D(dataTableArea, input1, input1Deleted, isRowDataTable);
        }

        formulaSlice.SetDuringLoad(cellAddress, formula);
        return formula;
    }

    /// <summary>
    /// The deepest an element may sit below <c>&lt;is&gt;</c>. The SDK parses an inline string
    /// recursively, so a string nested a few thousand deep overflowed the stack and killed the
    /// process (#1073): about 2,000 levels on a 1 MB stack, 300 on a 256 KB one. Rich text nests
    /// four.
    /// </summary>
    private const int MaxInlineStringDepth = 64;

    private static void LoadInlineStringXml(XmlReader reader, CellValues dataType,
        in CellSlices slices, Point cellAddress, XLWorksheet ws)
    {
        if (dataType != CellValues.InlineString)
        {
            reader.Skip(); // Moves past </is>.
            return;
        }

        slices.ValueSlice.SetShareString(cellAddress, false);

        if (reader.IsEmptyElement)
        {
            reader.Read();
            slices.ValueSlice.SetCellValue(cellAddress, string.Empty);
            return;
        }

        var isTag = StartTag.Read(reader);
        var maxDepth = reader.Depth + MaxInlineStringDepth;
        reader.Read();

        InlineString? inlineString;
        if (MoveToChildElement(reader) && IsMainElement(reader, "t"))
        {
            var tTag = StartTag.Read(reader);
            var tClosed = TryReadText(reader, out var text);
            if (tClosed && !MoveToChildElement(reader))
            {
                reader.Read();
                slices.ValueSlice.SetCellValue(cellAddress, XmlEncoder.DecodeString(text));
                return;
            }

            // Plain text followed by a phonetic guide, or text that holds markup.
            inlineString = ReadRestOfInlineString(reader, isTag, tTag, text, tClosed, maxDepth);
        }
        else
        {
            inlineString = ReadRestOfInlineString(reader, isTag, tTag: null, tText: null, tClosed: false, maxDepth);
        }

        if (inlineString is null)
            throw PartStructureException.InlineStringTooDeep(CellName(ws, cellAddress), MaxInlineStringDepth);

        // A phonetic guide is read as a shared string's is (#1072).
        if (inlineString.Text is not null && !inlineString.Elements<PhoneticRun>().Any())
        {
            slices.ValueSlice.SetCellValue(cellAddress, XmlEncoder.DecodeString(inlineString.Text.Text));
        }
        else if (inlineString.HasChildren)
        {
            var xlCell = new XLCell(ws, cellAddress);
            SetCellText(xlCell, inlineString);
        }
        else
        {
            slices.ValueSlice.SetCellValue(cellAddress, string.Empty);
        }
    }

    /// <summary>
    /// Reads the element the reader is on when it holds nothing but text, and moves past its end
    /// tag. Returns false when it holds anything else, such as CDATA or an element, with the text
    /// read so far and the reader on the first node that is not text.
    /// </summary>
    private static bool TryReadText(XmlReader reader, out string text)
    {
        text = string.Empty;
        if (reader.IsEmptyElement)
        {
            reader.Read();
            return true;
        }

        reader.Read();
        StringBuilder? builder = null;
        while (reader.NodeType is XmlNodeType.Text or XmlNodeType.Whitespace or XmlNodeType.SignificantWhitespace)
        {
            if (reader.NodeType == XmlNodeType.Whitespace)
            {
                // Insignificant whitespace is not text of an inline string (see CreateReader).
                reader.Read();
                continue;
            }

            if (text.Length == 0)
                text = reader.Value;
            else
                (builder ??= new StringBuilder(text)).Append(reader.Value);

            reader.Read();
        }

        if (builder is not null)
            text = builder.ToString();

        if (reader.NodeType != XmlNodeType.EndElement)
            return false;

        reader.Read();
        return true;
    }

    /// <summary>
    /// Writes the <c>&lt;is&gt;</c> the reader is in back out as XML, from the start tags and text
    /// already read and the rest of the reader, moves past <c>&lt;/is&gt;</c>, and parses the XML
    /// with the SDK. Returns null, with the reader inside the string, when an element sits deeper
    /// than <paramref name="maxDepth"/>. <paramref name="tClosed"/> says whether the reader is past
    /// the <c>&lt;/t&gt;</c> of <paramref name="tTag"/> rather than inside it.
    /// </summary>
    /// <remarks>
    /// The SDK reads markup inside a <c>&lt;t&gt;</c> by rules no simpler than its own code, so
    /// every inline string other than plain text goes to it as before. The writer is the one
    /// <see cref="XmlReader.ReadOuterXml"/> uses, so the SDK gets the characters it always got.
    /// </remarks>
    private static InlineString? ReadRestOfInlineString(XmlReader reader, StartTag isTag, StartTag? tTag,
        string? tText, bool tClosed, int maxDepth)
    {
        var xml = new StringWriter(CultureInfo.InvariantCulture);
        using (var writer = new XmlTextWriter(xml))
        {
            isTag.WriteTo(writer);
            if (tTag is { } t)
            {
                t.WriteTo(writer);
                writer.WriteString(tText);
                if (tClosed)
                    writer.WriteFullEndElement();
                else if (!CopyToEndTag(reader, writer, maxDepth))
                    return null;
            }

            if (!CopyToEndTag(reader, writer, maxDepth))
                return null;
        }

        return new InlineString(xml.ToString());
    }

    /// <summary>
    /// Copies the nodes the reader is on, up to the end tag of the element they are in, then that
    /// end tag, and moves past it. Returns false, and stops, at an element deeper than
    /// <paramref name="maxDepth"/>.
    /// </summary>
    /// <remarks>
    /// <see cref="XmlWriter.WriteNode(XmlReader, bool)"/> copies an element's whole subtree at
    /// once, so an element with content is copied here a tag at a time, as WriteNode copies it,
    /// to see each depth.
    /// </remarks>
    private static bool CopyToEndTag(XmlReader reader, XmlWriter writer, int maxDepth)
    {
        var open = 0;
        while (true)
        {
            if (reader.NodeType == XmlNodeType.Element && reader.Depth > maxDepth)
                return false;

            if (reader.NodeType is XmlNodeType.EndElement or XmlNodeType.None)
            {
                writer.WriteFullEndElement();
                reader.Read();
                if (open-- == 0)
                    return true;
            }
            else if (reader is { NodeType: XmlNodeType.Element, IsEmptyElement: false })
            {
                writer.WriteStartElement(reader.Prefix, reader.LocalName, reader.NamespaceURI);
                writer.WriteAttributes(reader, true);
                reader.Read();
                open++;
            }
            else if (reader.NodeType == XmlNodeType.Whitespace)
            {
                // The SDK gets the markup it got when the reader ignored whitespace (see CreateReader).
                reader.Read();
            }
            else
            {
                writer.WriteNode(reader, true);
            }
        }
    }

    /// <summary>A start tag, kept so it can be written again after the reader has moved on.</summary>
    private readonly record struct StartTag(string Prefix, string LocalName, string NamespaceUri, TagAttribute[] Attributes)
    {
        public static StartTag Read(XmlReader reader)
        {
            var attributes = reader.HasAttributes ? new TagAttribute[reader.AttributeCount] : [];
            for (var i = 0; i < attributes.Length; i++)
            {
                reader.MoveToAttribute(i);
                attributes[i] = new TagAttribute(reader.Prefix, reader.LocalName, reader.NamespaceURI, reader.Value);
            }

            reader.MoveToElement();
            return new StartTag(reader.Prefix, reader.LocalName, reader.NamespaceURI, attributes);
        }

        public void WriteTo(XmlWriter writer)
        {
            writer.WriteStartElement(Prefix, LocalName, NamespaceUri);
            foreach (var attribute in Attributes)
                writer.WriteAttributeString(attribute.Prefix, attribute.LocalName, attribute.NamespaceUri, attribute.Value);
        }
    }

    private readonly record struct TagAttribute(string Prefix, string LocalName, string NamespaceUri, string Value);

    private static bool ParseXmlBool(ReadOnlySpan<char> value)
        => value.SequenceEqual("1") || value.Equals("true", StringComparison.OrdinalIgnoreCase);

    /// <summary>
    /// <see cref="ReadValueIntoBuffer"/> as a span: over <paramref name="buffer"/> when the value
    /// fit, over the overflow string when it did not.
    /// </summary>
    private static ReadOnlySpan<char> ReadValueSpan(XmlReader reader, char[] buffer)
    {
        var length = ReadValueIntoBuffer(reader, buffer, out var overflow);
        return length >= 0 ? buffer.AsSpan(0, length) : overflow.AsSpan();
    }

    /// <summary>
    /// <see cref="ReadElementContentIntoBuffer"/>'s result for content that holds an element, apart
    /// from the -1 of content that overflowed the buffer.
    /// </summary>
    private const int ContentHasElement = -2;

    /// <summary>
    /// <see cref="ReadElementContentIntoBuffer"/> as a span, on the same terms as
    /// <see cref="ReadValueSpan"/>, for the <c>&lt;v&gt;</c> of the cell at <paramref name="cellAddress"/>.
    /// </summary>
    private static ReadOnlySpan<char> ReadElementContentSpan(XmlReader reader, char[] buffer, XLWorksheet ws,
        Point cellAddress)
    {
        var length = ReadElementContentIntoBuffer(reader, buffer, out var overflow);
        if (length == ContentHasElement)
            throw PartStructureException.ElementInCellValue(CellName(ws, cellAddress));

        return length >= 0 ? buffer.AsSpan(0, length) : overflow.AsSpan();
    }

    /// <summary>A cell as a load error names it: <c>'Sheet'!A1</c>.</summary>
    private static string CellName(XLWorksheet ws, Point cellAddress) => $"'{ws.Name}'!{cellAddress}";

    /// <summary>
    /// Copies the value of the node the reader is positioned on (an attribute or a text node) into
    /// <paramref name="buffer"/> without materializing a string, returning the number of characters
    /// written. When the value does not fit, the whole value is materialized into
    /// <paramref name="overflow"/> instead and -1 is returned; the reader is fully drained either
    /// way, so callers must never fall back to <see cref="XmlReader.Value"/>.
    /// </summary>
    private static int ReadValueIntoBuffer(XmlReader reader, char[] buffer, out string? overflow)
    {
        overflow = null;

        var length = 0;
        int read;
        while ((read = reader.ReadValueChunk(buffer, length, buffer.Length - length)) > 0)
        {
            length += read;
            if (HasRoomForSurrogatePair(buffer, length))
                continue;

            var builder = new StringBuilder(buffer.Length * 2).Append(buffer, 0, length);
            while ((read = reader.ReadValueChunk(buffer, 0, buffer.Length)) > 0)
                builder.Append(buffer, 0, read);

            overflow = builder.ToString();
            return -1;
        }

        return length;
    }

    /// <summary>
    /// Reads the text content of the element the reader is positioned on into
    /// <paramref name="buffer"/>, following the same contract as
    /// <see cref="ReadValueIntoBuffer"/>. This is the allocation-free counterpart of
    /// <see cref="XmlReader.ReadElementContentAsString()"/>. The reader returns positioned on the
    /// node immediately after the element's end tag. Returns <see cref="ContentHasElement"/>, with
    /// the reader on that element, when the content holds an element.
    /// </summary>
    /// <remarks>
    /// Read past, an element left the reader inside <c>&lt;v&gt;</c> while the cell and row loops
    /// took its end tag for theirs, and the rest of the sheet was lost without an error (#1090).
    /// </remarks>
    private static int ReadElementContentIntoBuffer(XmlReader reader, char[] buffer, out string? overflow)
    {
        overflow = null;

        if (reader.IsEmptyElement)
        {
            reader.Read(); // Move past <v/>.
            return 0;
        }

        reader.Read(); // Move into the element's content.

        var length = 0;
        StringBuilder? builder = null;

        while (reader.NodeType is XmlNodeType.Text or XmlNodeType.CDATA
               or XmlNodeType.SignificantWhitespace or XmlNodeType.Whitespace)
        {
            int read;
            while ((read = reader.ReadValueChunk(buffer, length, buffer.Length - length)) > 0)
            {
                length += read;
                if (HasRoomForSurrogatePair(buffer, length))
                    continue;

                // Content longer than the scratch buffer: spill into a builder and keep going.
                builder ??= new StringBuilder(buffer.Length * 2);
                builder.Append(buffer, 0, length);
                length = 0;
            }

            reader.Read(); // Move past the text node.
        }

        if (reader.NodeType != XmlNodeType.EndElement)
            return ContentHasElement;

        reader.Read(); // Move past the element's end tag.

        if (builder is null)
            return length;

        if (length > 0)
            builder.Append(buffer, 0, length);

        overflow = builder.ToString();
        return -1;
    }

    /// <summary>
    /// Whether <paramref name="buffer"/>, filled to <paramref name="length"/>, can take another
    /// <see cref="XmlReader.ReadValueChunk"/>. The reader stops a chunk short rather than split a
    /// surrogate pair, then refuses a request for one character when a pair comes next (#1077).
    /// </summary>
    private static bool HasRoomForSurrogatePair(char[] buffer, int length) => buffer.Length - length >= 2;

    /// <summary>
    /// Fast inherited style lookup using pre-cached row style. When the worksheet has no
    /// custom column styles (the common case for data sheets), returns the row style directly,
    /// avoiding a per-cell lookup of the column.
    /// </summary>
    private static XLStyleValue GetInheritedStyleFast(InheritedStyles inherited, XLStyleValue rowStyle,
        bool rowIsFormatted, int column)
    {
        if (rowIsFormatted || !inherited.HasColumnStyles)
            return rowStyle;

        return inherited.OfColumn(column);
    }

    /// <summary>
    /// Maps the <c>t</c> attribute to a data type. Dispatches on length first so the single-character
    /// forms — which is all Excel writes for the bulk of a sheet — avoid any sequence comparison.
    /// An absent attribute is handled by the caller's <see cref="CellValues.Number"/> default.
    /// </summary>
    private static CellValues ParseCellDataType(ReadOnlySpan<char> typeAttribute)
    {
        switch (typeAttribute.Length)
        {
            case 1:
                switch (typeAttribute[0])
                {
                    case 's': return CellValues.SharedString;
                    case 'n': return CellValues.Number;
                    case 'b': return CellValues.Boolean;
                    case 'e': return CellValues.Error;
                    case 'd': return CellValues.Date;
                }

                break;

            case 3:
                if (typeAttribute.SequenceEqual("str"))
                    return CellValues.String;
                break;

            case 9:
                if (typeAttribute.SequenceEqual("inlineStr"))
                    return CellValues.InlineString;
                break;
        }

        throw new FormatException("Unknown cell type.");
    }

    /// <summary>
    /// Maps the <c>t</c> attribute of an <c>&lt;f&gt;</c> to a formula type. An absent attribute means
    /// <see cref="CellFormulaValues.Normal"/> and is handled by the caller's default. <c>shared</c>
    /// comes first because Excel writes it on every cell of a filled-down column.
    /// </summary>
    private static CellFormulaValues ParseFormulaType(ReadOnlySpan<char> typeAttribute)
    {
        if (typeAttribute.SequenceEqual("shared"))
            return CellFormulaValues.Shared;
        if (typeAttribute.SequenceEqual("array"))
            return CellFormulaValues.Array;
        if (typeAttribute.SequenceEqual("normal"))
            return CellFormulaValues.Normal;
        if (typeAttribute.SequenceEqual("dataTable"))
            return CellFormulaValues.DataTable;

        throw new NotSupportedException("Unknown formula type.");
    }

    /// <summary>
    /// Write cell value directly to <see cref="ValueSlice"/> during loading,
    /// bypassing <see cref="XLCell"/> allocation and <c>CalcEngine.MarkDirty</c>.
    /// An <see cref="XLCell"/> is only created for the rare rich-text shared-string path.
    /// </summary>
#pragma warning disable S107 // One parameter per cell attribute needed to set the value
    internal static void SetCellValue(CellValues dataType, ReadOnlySpan<char> cellValue,
        in CellSlices slices, Point cellAddress, XLStyleValue cellStyleValue,
        XLWorksheet ws, SharedStringEntry[]? sharedStrings, bool inline,
        Dictionary<XLNumberFormatValue, XLDataType>? numberDataTypeCache = null)
#pragma warning restore S107
    {
        // Number and SharedString are the bulk of any sheet and parse straight from the characters.
        // String keeps the text, so it materializes one either way. Error and Date are rare enough
        // that materializing a string for them is not worth a span-based parser.
        if (dataType == CellValues.Number)
            SetNumberCellValue(cellValue, slices, cellAddress, cellStyleValue, inline, numberDataTypeCache);
        else if (dataType == CellValues.SharedString)
            SetSharedStringCellValue(cellValue, slices, cellAddress, cellStyleValue, ws, sharedStrings, inline);
        else if (dataType == CellValues.String)
            slices.ValueSlice.SetCellValueDuringLoad(cellAddress, XmlEncoder.DecodeString(cellValue.ToString()), inline);
        else if (dataType == CellValues.Boolean)
            SetBooleanCellValue(cellValue, slices, cellAddress, inline);
        else if (dataType == CellValues.Error)
            SetErrorCellValue(cellValue.ToString(), slices, cellAddress, inline);
        else if (dataType == CellValues.Date)
            SetDateCellValue(cellValue.ToString(), slices, cellAddress, ws, inline);
    }

    /// <summary>
    /// Parses the cell value for normal or rich text.
    /// Input element should either be a shared string or inline string.
    /// </summary>
    /// <exception cref="PartStructureException">
    /// A run has no text, or a phonetic run lacks its text or position or lies outside the text.
    /// </exception>
    internal static void SetCellText(XLCell xlCell, RstType element)
    {
        var runs = element.Elements<Run>();
        var hasRuns = false;
        var textLength = 0;
        XLFont? colorlessCellFont = null;
        foreach (var run in runs)
        {
            hasRuns = true;
            var runProperties = run.RunProperties;
            if (run.Text is null)
                throw MalformedCellText(xlCell, "A run has no text.");

            var text = XmlEncoder.DecodeString(run.Text.InnerText);
            textLength += text.Length;

            if (runProperties == null)
            {
                // No rPr at all: the run inherits the cell font (ECMA-376 CT_RElt). Record it as
                // stating no formatting of its own, so the save writes it back without an rPr rather
                // than materializing the inherited font - including a color the cell font may only
                // carry because it was itself defaulted to black.
                xlCell.GetRichText().AddInheritedText(text);
            }
            else
            {
                // Start from the cell font with the color stripped: an rPr that omits <color> means
                // automatic, so inheriting the cell's color here would be wrong and would materialize
                // an explicit one on save. LoadFont puts a color back whenever the rPr carries one.
                //
                // The run is added with its whole font in one write. Written a property at a time,
                // every write re-interned the cell's whole rich text in the shared string table.
                var colorless = ColorlessFont(xlCell.Style.Font, ref colorlessCellFont);
                var font = StyleDecoder.RunFontKey(runProperties, colorless.Key);
                xlCell.GetRichText().AddText(text, new XLFont(font), StyleDecoder.StatedRunProperties(runProperties));
            }
        }

        if (!hasRuns)
        {
            var text = XmlEncoder.DecodeString(element.Text?.InnerText);
            textLength = text.Length;
            xlCell.SetOnlyValue(text);
        }

        LoadPhonetics(xlCell, element, textLength);

        if (!hasRuns)
            DemoteSyntheticRun(xlCell);
    }

    /// <summary>
    /// <paramref name="cellFont"/> with its color left unset, cached for the lifetime of one shared
    /// string. Runs are seeded with this rather than being recolored after the fact, because every
    /// mutation of a run re-interns the whole rich text in the shared string table.
    /// </summary>
    private static XLFont ColorlessFont(IXLFontBase cellFont, ref XLFont? cached)
    {
        return cached ??= new XLFont(XLFont.GenerateKey(cellFont) with { FontColor = XLColor.Automatic.Key });
    }

    /// <summary>
    /// A string that is plain text but carries a phonetic guide (<c>&lt;t&gt;</c> + <c>&lt;rPh&gt;</c>,
    /// common in Japanese workbooks) has no rich-text runs. Reading its phonetics goes through the
    /// mutable rich text API, which promotes the text into a synthetic run carrying the cell font.
    /// Drop that run again so the runless shape - and with it the absence of any run formatting -
    /// survives the round-trip.
    /// </summary>
    private static void DemoteSyntheticRun(XLCell xlCell)
    {
        var richText = xlCell.SliceRichText;
        if (richText is not null)
            xlCell.SliceRichText = richText.WithoutRuns();
    }

    /// <summary>
    /// Resolves the <see cref="XLDataType"/> for a numeric cell's number format, memoizing the
    /// result per interned <see cref="XLNumberFormatValue"/>. <see cref="GetNumberDataType"/>
    /// scans the format string, so caching avoids repeating that work for every numeric cell that
    /// shares a format (the common case for data sheets). A <c>null</c> cache falls back to a
    /// direct computation.
    /// </summary>
    private static XLDataType GetCachedNumberDataType(XLNumberFormatValue numberFormat,
        Dictionary<XLNumberFormatValue, XLDataType>? cache)
    {
        if (cache is null)
            return GetNumberDataType(numberFormat);

        if (!cache.TryGetValue(numberFormat, out var dataType))
        {
            dataType = GetNumberDataType(numberFormat);
            cache[numberFormat] = dataType;
        }

        return dataType;
    }

    internal static XLDataType GetNumberDataType(XLNumberFormatValue numberFormat)
    {
        var numberFormatId = (XLPredefinedFormat.DateTime)numberFormat.NumberFormatId;
        var isTimeOnlyFormat = numberFormatId is
            Hour12MinutesAmPm or
            Hour12MinutesSecondsAmPm or
            Hour24Minutes or
            Hour24MinutesSeconds or
            MinutesSeconds or
            Hour12MinutesSeconds or
            MinutesSecondsMillis1;

        if (isTimeOnlyFormat)
            return XLDataType.TimeSpan;

        var isDateTimeFormat = numberFormatId is
            DayMonthYear4WithSlashes or
            DayMonthAbbrYear2WithDashes or
            DayMonthAbbrWithDash or
            MonthDayYear4WithDashesHour24Minutes;

        if (isDateTimeFormat)
            return XLDataType.DateTime;

        if (string.IsNullOrWhiteSpace(numberFormat.Format)) return XLDataType.Number;

        var dataType = GetDataTypeFromFormat(numberFormat.Format);
        return dataType ?? XLDataType.Number;
    }

    internal static XLDataType? GetDataTypeFromFormat(string format)
    {
        var length = format.Length;
        var i = 0;
        while (i < length)
        {
            var c = char.ToLowerInvariant(format[i]);
            if (c == '[' && IsElapsedTime(format, i))
                return XLDataType.TimeSpan;

            if (c is '"' or '[')
            {
                i = IndexPastSection(format, i, c);
                if (i == -1)
                    return null;
                continue;
            }

            var result = ClassifyFormatChar(c, format, i, length);
            if (result.HasValue)
                return result.Value;
            i++;
        }

        return null;
    }

    /// <summary>
    /// The index just past the end of a quoted literal or a bracketed section that opens at
    /// <paramref name="openIndex"/>, or -1 when the section is never closed.
    /// </summary>
    private static int IndexPastSection(string format, int openIndex, char open)
    {
        // #1742 We need to skip locale prefixes in DateTime formats [...]
        var close = open == '[' ? ']' : '"';
        var closeIndex = format.IndexOf(close, openIndex + 1);
        return closeIndex == -1 ? -1 : closeIndex + 1;
    }

    /// <summary>
    /// Is the bracketed section that opens at <paramref name="openIndex"/> an elapsed time, such as
    /// <c>[h]</c>, <c>[mm]</c> or <c>[ss]</c>? It shows a duration with no date (#1266).
    /// </summary>
    private static bool IsElapsedTime(string format, int openIndex)
    {
        var closeIndex = format.IndexOf(']', openIndex + 1);
        if (closeIndex <= openIndex + 1)
            return false;

        var unit = char.ToLowerInvariant(format[openIndex + 1]);
        if (unit is not ('h' or 'm' or 's'))
            return false;

        for (var j = openIndex + 2; j < closeIndex; j++)
        {
            if (char.ToLowerInvariant(format[j]) != unit)
                return false;
        }

        return true;
    }

    private static XLDataType? ClassifyFormatChar(char c, string format, int i, int length)
    {
        return c switch
        {
            '0' or '#' or '?' => XLDataType.Number,
            'y' or 'd' => XLDataType.DateTime,
            'h' or 's' => XLDataType.TimeSpan,
            'm' => ResolveMonthOrMinute(format, i, length),
            _ => null
        };
    }

    private static Exception MissingRequiredAttr(string attributeName)
    {
        throw new InvalidOperationException($"XML doesn't contain required attribute '{attributeName}'.");
    }

    private static void ApplyRowCustomProps(in RowProperties props, in SheetDataReadContext context, int rowIndex)
    {
        var xlRow = GetOrAddRow(in context, rowIndex);

        if (props.Height is not null)
        {
            if (props.CustomHeight)
                xlRow.Height = props.Height.Value;
            else
                xlRow.SetAutoHeight(props.Height.Value);
        }
        else
        {
            xlRow.SetHeightNoFlag(context.Inherited.RowHeight);
        }

        if (props.DyDescent is not null)
            xlRow.DyDescent = props.DyDescent.Value;

        if (props.Hidden)
            xlRow.Hide();

        if (props.Collapsed)
            xlRow.Collapsed = true;

        if (props.OutlineLevel > 0)
            xlRow.OutlineLevel = props.OutlineLevel.Value;

        if (props.ShowPhonetic)
            xlRow.ShowPhonetic = true;

        if (props.CustomFormat)
            ApplyRowCustomFormat(xlRow, props.StyleIndex, in context);
    }

    /// <summary>
    /// The row a <c>&lt;row&gt;</c> states something of, made when the sheet has none there yet. A
    /// new row starts from <see cref="SheetDataReadContext.Inherited"/>, where
    /// <see cref="XLWorksheet.Row(int, bool)"/> would start it from the sheet as it is now.
    /// </summary>
    private static XLRow GetOrAddRow(in SheetDataReadContext context, int rowIndex)
    {
        var rows = context.Worksheet.Internals.RawRows;
        if (rows.TryGetValue(rowIndex, out var row))
            return row;

        XLWorksheet.ThrowIfNotRowNumber(rowIndex);
        row = new XLRow(context.Worksheet, rowIndex, context.Inherited.SheetStyle, context.Inherited.RowHeight);
        rows.Add(rowIndex, row);
        return row;
    }

    private static void ApplyRowCustomFormat(XLRow xlRow, int? styleIndex, in SheetDataReadContext context)
    {
        if (styleIndex is not null)
        {
            xlRow.InnerStyle = new XLStyle(xlRow, context.StyleCache.Resolve(styleIndex.Value));
        }
        else
        {
            PassSheetStyleToRow(xlRow, in context);
        }

        xlRow.MarkFormatted();
    }

    /// <summary>
    /// Gives a row that states <c>customFormat</c> without a style the sheet's style, and passes it
    /// on as <see cref="XLStylizedBase.Style"/> passes a row's style on: to each cell the row has,
    /// and to each cell where the row meets a column with a style of its own (#1030).
    /// </summary>
    /// <remarks>
    /// The columns are those of <see cref="SheetDataReadContext.Inherited"/>. Through
    /// <see cref="XLStylizedBase.Style"/> they would be the columns the sheet has now, which the
    /// caller may have restyled before the cells are read.
    /// </remarks>
    private static void PassSheetStyleToRow(XLRow xlRow, in SheetDataReadContext context)
    {
        var sheetStyle = context.Inherited.SheetStyle;
        xlRow.InnerStyle = new XLStyle(xlRow, sheetStyle);

        var row = xlRow.RowNumber();
        var rowArea = new Area(row, 1, row, XLHelper.MaxColumnNumber);
        ref readonly var slices = ref context.Worksheet.Internals.CellsCollection.RawSlices;
        var points = new List<Point>();
        var used = new XLCellsCollection.SlicesEnumerator(false, slices.ValueSlice.GetEnumerator(rowArea),
            slices.FormulaSlice.GetEnumerator(rowArea), slices.StyleSlice.GetEnumerator(rowArea),
            slices.MiscSlice.GetEnumerator(rowArea));
        while (used.MoveNext())
            points.Add(used.Current);

        points.AddRange(context.Inherited.StyledColumns.Select(column => new Point(row, column)));

        foreach (var point in points)
            slices.StyleSlice.Set(point, sheetStyle);
    }

    /// <summary>
    /// Makes the date a numeric cell (t="n" or no type attribute) was just given one that counts
    /// from 1904. An ISO 8601 date cell (t="d") names its day itself, and is left as it is.
    /// </summary>
    private static void Adjust1904DateSystem(in CellSlices slices, Point cellAddress)
    {
        ref readonly var loaded = ref slices.ValueSlice.GetEntry(cellAddress);
        if (loaded.Type != XLDataType.DateTime)
            return;

        // A file serial near the end of the date range is past it in the 1900 date system, the one
        // XLCellValue counts in. Like any number no date can be made from, it stays a number (D39).
        var fileSerial = loaded.Value;
        if (CellXmlWriter.FromFileSerialDateTime(fileSerial, use1904DateSystem: true).IsValidOADateNumber())
            slices.ValueSlice.CountDateFrom1904DuringLoad(cellAddress);
        else
            slices.ValueSlice.SetCellValue(cellAddress, fileSerial);
    }

    private static void EnsureStyleForBlankCell(in CellSlices slices, Point cellAddress,
        XLStyleValue cellStyleValue)
    {
        var hasOtherData = slices.ValueSlice.IsUsed(cellAddress)
                           || slices.FormulaSlice.IsUsed(cellAddress)
                           || slices.MiscSlice.IsUsed(cellAddress);

        if (!hasOtherData)
            slices.StyleSlice.SetNonDefault(cellAddress.Row, cellAddress.Column, cellStyleValue);
    }

    private static XLCellFormula LoadSharedFormula(string formulaText, Point cellAddress,
        uint sharedIndex, Dictionary<uint, SharedFormula> sharedFormulas, FormulaSlice formulaSlice)
    {
        XLCellFormula formula;
        if (!sharedFormulas.TryGetValue(sharedIndex, out var sharedFormula))
        {
            formula = XLCellFormula.NormalA1(formulaText);
            formulaSlice.SetDuringLoad(cellAddress, formula);

            // Loading a shared formula is a public edge: a refused formula reaches the caller as
            // ExpressionParseException.
            if (!FormulaText.TryConvert(formulaText, cellAddress, FormulaNotation.R1C1, out var formulaR1C1,
                    out var refusal))
                throw refusal.ToException();

            sharedFormula = new SharedFormula(formulaR1C1);
            sharedFormulas.Add(sharedIndex, sharedFormula);

            // Each cell keeps its group, so the dependency tree and evaluation parse the group once
            // instead of the A1 text of each cell (#513, #686).
            formula.SetShared(sharedFormula.Group, cellAddress);
        }
        else
        {
            formula = XLCellFormula.NormalA1(sharedFormula.ToA1(cellAddress));
            formula.SetShared(sharedFormula.Group, cellAddress);
            formulaSlice.SetDuringLoad(cellAddress, formula);
        }

        return formula;
    }

    /// <summary>
    /// One shared formula of a sheet while it loads: the group that each of its cells keeps (#513,
    /// #686), and the template that writes the A1 text of each cell after the first (#542). The
    /// template is needed only during the load, so the cells keep the group and not this.
    /// </summary>
    internal sealed class SharedFormula(string r1c1)
    {
        private A1Template? _template;
        private bool _parsed;

        /// <summary>The group that every cell of the formula keeps.</summary>
        internal SharedFormulaGroup Group { get; } = new(r1c1);

        /// <summary>The R1C1 text of the formula.</summary>
        internal string R1C1 => Group.R1C1;

        /// <summary>
        /// The A1 text of the formula in the cell at <paramref name="origin"/>: the text that
        /// <see cref="FormulaText.TryConvert"/> gives there.
        /// </summary>
        /// <remarks>
        /// The first call parses the R1C1 text into a template, and each call writes its cell's text
        /// from it. A formula of one cell never needs the call, so it never parses the text again.
        /// Loading a shared formula is a public edge: a refused formula reaches the caller as
        /// <see cref="ExpressionParseException"/>, from the second cell of the formula, as before.
        /// </remarks>
        internal string ToA1(Point origin)
        {
            if (!_parsed)
            {
                if (!FormulaText.TryCreateA1Template(R1C1, out _template, out var refusal))
                    throw refusal.ToException();

                _parsed = true;
            }

            if (_template is not null)
                return _template.ToA1(origin);

            // A cell called as a function, which the template does not take.
            if (!FormulaText.TryConvert(R1C1, origin, FormulaNotation.A1, out var a1, out var conversionRefusal))
                throw conversionRefusal.ToException();

            return a1;
        }
    }

    private static void SetNumberCellValue(ReadOnlySpan<char> cellValue, in CellSlices slices,
        Point cellAddress, XLStyleValue cellStyleValue, bool inline,
        Dictionary<XLNumberFormatValue, XLDataType>? numberDataTypeCache = null)
    {
        if (!TryParseOoxmlDouble(cellValue, out var number)) return;

        // A literal like 1e309 is well-formed and parses to infinity, which no cell can hold.
        // Reject it deliberately: letting it through means XLCellValue's own precondition escapes
        // the public constructor as an ArgumentException naming the internal parameter 'number',
        // which tells a caller nothing about the file being at fault (D29).
        if (!double.IsFinite(number))
            throw PartStructureException.CellValueOutOfRange(cellValue.ToString());

        var numberDataType = GetCachedNumberDataType(cellStyleValue.NumberFormat, numberDataTypeCache);

        // The number format says "this is a date", but the number may be one no date can be made
        // from — a cell holding 1e308 formatted as a date is well-formed OOXML, and Excel keeps it
        // as a number and renders ####. Typing it DateTime anyway loaded without complaint and
        // then threw ArgumentException("Not a legal OleAut date.") out of SaveAs, because
        // CellXmlWriter asked for GetDateTime() on the way out and DateTime.FromOADate refuses.
        // The writer now writes the serial itself, but GetDateTime() on such a cell would still
        // throw, so the range is checked here, with the same predicate XLCellValue.TryConvert
        // already uses (D39).
        if (numberDataType is XLDataType.DateTime or XLDataType.TimeSpan && !number.IsValidOADateNumber())
            numberDataType = XLDataType.Number;

        var cellNumber = numberDataType switch
        {
            XLDataType.DateTime => XLCellValue.FromSerialDateTime(number),
            XLDataType.TimeSpan => XLCellValue.FromSerialTimeSpan(number),
            _ => number
        };
        slices.ValueSlice.SetCellValueDuringLoad(cellAddress, cellNumber.ZeroIfSubnormal(), inline);
    }

#pragma warning disable S107 // One parameter per cell attribute needed to set the value
    private static void SetSharedStringCellValue(ReadOnlySpan<char> cellValue, in CellSlices slices,
        Point cellAddress, XLStyleValue cellStyleValue, XLWorksheet ws, SharedStringEntry[]? sharedStrings, bool inline)
#pragma warning restore S107
    {
        if (TryParseOoxmlNonNegativeInt(cellValue, out var sharedStringId)
            && sharedStrings is not null && sharedStringId < sharedStrings.Length)
        {
            // The file index is recorded so a save writes each text back where the file had it.
            var entry = sharedStrings[sharedStringId];
            if (entry.IsRichText)
            {
                SetRichSharedText(entry.RichText, slices, cellAddress, cellStyleValue, ws, inline);

                // Recorded after the fact: building the runs replaces the cell's text entry once
                // per property, and only the last one is the text the cell keeps.
                if (!inline)
                    slices.ValueSlice.RecordSharedTextFileIndex(cellAddress, sharedStringId);
                else
                    ws.Workbook.SharedStringTable.MarkFileIndicesIncomplete();
            }
            else if (!inline)
            {
                slices.ValueSlice.SetSharedTextDuringLoad(cellAddress, entry.PlainText, sharedStringId);
            }
            else
            {
                slices.ValueSlice.SetCellValueDuringLoad(cellAddress, entry.PlainText, inline);
                ws.Workbook.SharedStringTable.MarkFileIndicesIncomplete();
            }
        }
        else
        {
            slices.ValueSlice.SetCellValueDuringLoad(cellAddress, string.Empty, inline);
            ws.Workbook.SharedStringTable.MarkFileIndicesIncomplete();
        }
    }

    private static void SetBooleanCellValue(ReadOnlySpan<char> cellValue, in CellSlices slices,
        Point cellAddress, bool inline)
    {
        var isTrue = cellValue.SequenceEqual("1") ||
                     cellValue.Equals("TRUE", StringComparison.OrdinalIgnoreCase);
        slices.ValueSlice.SetCellValueDuringLoad(cellAddress, isTrue, inline);
    }

    private static void SetErrorCellValue(string cellValue, in CellSlices slices,
        Point cellAddress, bool inline)
    {
        if (XLErrorParser.TryParseError(cellValue, out var error))
            slices.ValueSlice.SetCellValueDuringLoad(cellAddress, error, inline);
    }

    private static void SetDateCellValue(string cellValue, in CellSlices slices,
        Point cellAddress, XLWorksheet ws, bool inline)
    {
        const DateTimeStyles styles = DateTimeStyles.AllowLeadingWhite | DateTimeStyles.AllowTrailingWhite;
        var text = TruncateFraction(cellValue);
        if (DateTime.TryParseExact(text, DateCellFormats, XLHelper.ParseCulture, styles, out var date)
            && date >= MinCellDate)
        {
            slices.ValueSlice.SetCellValueDuringLoad(cellAddress, date, inline);
            return;
        }

        if (DateTime.TryParseExact(text, TimeCellFormats, XLHelper.ParseCulture,
                styles | DateTimeStyles.NoCurrentDateDefault, out var time))
        {
            slices.ValueSlice.SetCellValueDuringLoad(cellAddress,
                XLCellValue.FromSerialDateTime(time.TimeOfDay.TotalDays), inline);
            return;
        }

        throw PartStructureException.InvalidCellDate(CellName(ws, cellAddress), cellValue);
    }

    /// <summary>
    /// Drops the fraction digits past the seventh, which .NET cannot parse. ECMA-376 says a fraction
    /// should have at most three, and the cell's serial holds about a millisecond anyway (#1154).
    /// </summary>
    private static string TruncateFraction(string value)
    {
        var dot = value.IndexOf('.');
        if (dot < 0)
            return value;

        var end = dot + 1;
        while (end < value.Length && char.IsAsciiDigit(value[end]))
            end++;

        return end - dot - 1 <= MaxFractionDigits
            ? value
            : string.Concat(value.AsSpan(0, dot + 1 + MaxFractionDigits), value.AsSpan(end));
    }

    /// <summary>
    /// Gives the cell the rich text of a shared string: the one built for an earlier cell in the
    /// same font, or one built for it now. See <see cref="RichSharedString"/>.
    /// </summary>
    /// <remarks>
    /// A cell kept inline does not take the built text: its text is not the table's to share, and
    /// it is rare.
    /// </remarks>
    private static void SetRichSharedText(RichSharedString richString, in CellSlices slices,
        Point cellAddress, XLStyleValue cellStyleValue, XLWorksheet ws, bool inline)
    {
        var font = cellStyleValue.Font.Key;
        if (!inline && richString.TryGetBuilt(font, out var built))
        {
            slices.ValueSlice.SetRichText(cellAddress, built);
            return;
        }

        SetCellText(new XLCell(ws, cellAddress), richString.Element);
        if (!inline && slices.ValueSlice.GetRichText(cellAddress) is { } richText)
            richString.AddBuilt(font, richText);
    }

    private static PartStructureException MalformedCellText(XLCell xlCell, string problem) =>
        PartStructureException.MalformedCellText(CellName(xlCell.Worksheet, xlCell.SheetPoint), problem);

    /// <summary>
    /// Reads the phonetic properties and runs of <paramref name="element"/>, whose text is
    /// <paramref name="textLength"/> characters long, into the cell.
    /// </summary>
    /// <remarks>
    /// A phonetic run outside the text, or one that overlaps the run before it, is checked here
    /// because the rich text refuses it with an <see cref="ArgumentException"/> (#1092).
    /// </remarks>
    private static void LoadPhonetics(XLCell xlCell, RstType element, int textLength)
    {
        var pp = element.Elements<PhoneticProperties>().FirstOrDefault();
        if (pp != null)
        {
            if (pp.Alignment != null)
                xlCell.GetRichText().Phonetics.Alignment = pp.Alignment.Value.ToXLibur();
            if (pp.Type != null)
                xlCell.GetRichText().Phonetics.Type = pp.Type.Value.ToXLibur();

            // No font decode here. Per the SDK, PhoneticProperties has no child elements at all -
            // FontId, Type and Alignment are attributes - so the untyped font decoder that used to
            // be called here found nothing to read and merely reset Bold, Italic, Shadow and
            // Strikethrough to false. It was a no-op with a side effect; see spec 28.
        }

        var previousEnd = 0L;
        foreach (var pr in element.Elements<PhoneticRun>())
        {
            if (pr.Text is null || pr.BaseTextStartIndex?.Value is not { } sb || pr.EndingBaseIndex?.Value is not { } eb)
                throw MalformedCellText(xlCell, "A phonetic run has no text, or no 'sb' or 'eb'.");

            var phoneticText = XmlEncoder.DecodeString(pr.Text.InnerText);
            if (phoneticText.Length == 0 || sb >= eb)
                continue;

            if (sb >= textLength || eb > textLength || sb < previousEnd)
                throw MalformedCellText(xlCell,
                    $"The phonetic run from {sb} to {eb} lies outside the text or overlaps the run before it.");

            xlCell.GetRichText().Phonetics.Add(phoneticText, (int)sb, (int)eb);
            previousEnd = eb;
        }
    }

    // Exact power-of-10 divisors for up to 18 fraction digits. Using these instead of
    // Math.Pow(10, -n) ensures bit-exact results matching double.TryParse for simple decimals.
    private static readonly double[] Pow10 =
    [
        1E0, 1E1, 1E2, 1E3, 1E4, 1E5, 1E6, 1E7, 1E8, 1E9,
        1E10, 1E11, 1E12, 1E13, 1E14, 1E15, 1E16, 1E17, 1E18
    ];

    /// <summary>
    /// The largest mantissa every integer up to which a double holds exactly (2^53). A mantissa no
    /// larger, divided by an exact power of ten, is rounded once, so the result is the double
    /// nearest the decimal, as <see cref="double.TryParse(string, out double)"/> gives.
    /// </summary>
    private const long MaxExactMantissa = 1L << 53;

    /// <summary>
    /// Fast-path double parser for OOXML numeric cell values. Handles the common forms
    /// produced by Excel: optional minus, digits with optional decimal point.
    /// Falls back to <see cref="double.TryParse(string, NumberStyles, IFormatProvider, out double)"/>
    /// for exponents, leading whitespace, leading '+', overflow, or any non-standard format.
    /// </summary>
    private static bool TryParseOoxmlDouble(ReadOnlySpan<char> s, out double result)
    {
        var len = s.Length;
        if (len == 0)
        {
            result = 0;
            return false;
        }

        var i = 0;
        var first = s[0];

        // Leading whitespace, '+', or exponent numbers → fall back (rare in OOXML).
        if (first == ' ' || first == '+')
            return double.TryParse(s, XLHelper.NumberStyle, XLHelper.ParseCulture, out result);

        // Optional leading minus.
        bool negative = false;
        if (first == '-')
        {
            negative = true;
            i++;
            if (i >= len) { result = 0; return false; }
        }

        // Integer part — accumulate in long for exact precision.
        long mantissa = 0;
        var integerDigits = ScanDigits(s, ref i, ref mantissa);
        var fractionDigits = ScanFractionDigits(s, ref i, ref mantissa);
        var totalDigits = integerDigits + fractionDigits;

        // Must have consumed at least one digit and ALL characters.
        // Any remaining chars (exponent, whitespace, etc.) → fall back.
        // A mantissa above 2^53 is rounded once on its way to a double and again by the division,
        // which can land one bit off the nearest double: Excel's 9420.1999999999989 loaded as
        // 9420.199999999999 (#741). Excel writes up to 17 significant digits, so those fall back.
        if (totalDigits == 0 || i != len || totalDigits > 18 || mantissa > MaxExactMantissa)
            return double.TryParse(s, XLHelper.NumberStyle, XLHelper.ParseCulture, out result);

        result = AssembleDouble(mantissa, fractionDigits, negative);
        return true;
    }

    /// <summary>
    /// Consume an optional fractional part - a '.' and the digits after it - starting at
    /// <paramref name="i"/>, folding the digits into <paramref name="mantissa"/>. Returns the number
    /// of fraction digits consumed, zero when there is no '.'.
    /// </summary>
    private static int ScanFractionDigits(ReadOnlySpan<char> s, ref int i, ref long mantissa)
    {
        if (i >= s.Length || s[i] != '.')
            return 0;

        i++;
        return ScanDigits(s, ref i, ref mantissa);
    }

    /// <summary>
    /// Assemble the double using exact division by a power of ten.
    /// </summary>
    private static double AssembleDouble(long mantissa, int fractionDigits, bool negative)
    {
        double d = fractionDigits == 0
            ? mantissa
            : mantissa / Pow10[fractionDigits];

        return negative ? -d : d;
    }

    /// <summary>
    /// Consume the run of ASCII digits starting at <paramref name="i"/>, folding them into
    /// <paramref name="mantissa"/>. Advances <paramref name="i"/> past the digits and returns the
    /// number of digits consumed.
    /// </summary>
    private static int ScanDigits(ReadOnlySpan<char> s, ref int i, ref long mantissa)
    {
        var start = i;
        var len = s.Length;
        while (i < len && (uint)(s[i] - '0') <= 9)
        {
            mantissa = mantissa * 10 + (s[i] - '0');
            i++;
        }

        return i - start;
    }

    /// <summary>
    /// Fast-path parser for non-negative integer strings as found in OOXML shared string
    /// indices and similar attributes. Only accepts pure ASCII digit sequences with no
    /// whitespace or signs.
    /// </summary>
    private static bool TryParseOoxmlNonNegativeInt(ReadOnlySpan<char> s, out int result)
    {
        result = 0;
        var len = s.Length;
        if (len == 0)
            return false;

        // Guard: strings with >9 digits cannot fit in a non-negative int (max 2,147,483,647 = 10 digits).
        // Fall back to the full parser which handles overflow correctly.
        if (len > 9)
            return int.TryParse(s, XLHelper.NumberStyle, XLHelper.ParseCulture, out result);

        for (var i = 0; i < len; i++)
        {
            var digit = (uint)(s[i] - '0');
            if (digit > 9)
            {
                // Not a pure digit string — fall back to full parser.
                return int.TryParse(s, XLHelper.NumberStyle, XLHelper.ParseCulture, out result);
            }

            result = result * 10 + (int)digit;
        }

        return true;
    }

    private static XLDataType ResolveMonthOrMinute(string format, int i, int length)
    {
        for (var j = i + 1; j < length; j++)
        {
            var cj = char.ToLowerInvariant(format[j]);
            switch (cj)
            {
                case 'm':
                    continue;
                case 's':
                    return XLDataType.TimeSpan;
                case >= 'a' and <= 'z' or >= '0' and <= '9':
                    return XLDataType.DateTime;
            }
        }

        return XLDataType.DateTime;
    }
}
