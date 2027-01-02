using System;
using System.Buffers;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Xml;
using DocumentFormat.OpenXml.Spreadsheet;
using XLibur.Excel.Coordinates;
using XLibur.Utils;

namespace XLibur.Excel.IO;

// Reads <sheetData> with Utf8XmlScanner, for every worksheet part a load reads. A part SheetDataLocator
// placed the element in is UTF-8, and its <sheetData> holds no comment, CDATA section or processing
// instruction. Any other part is read here too: the scanner transcodes it, and joins the text of a <v>,
// an <f> or a <t> that those cut into pieces.
//
// An inline string that is more than plain text is cut out of the part and read by LoadInlineStringXml.
// The scanner checks less than XmlReader, which read the cells before #1494: it does not check name
// characters, duplicate attributes or text it skips. A part it refuses as malformed is read again with
// XmlReader, to report the XmlException a load reported before.
internal static partial class WorksheetSheetDataReader
{
    /// <summary>
    /// A scanner on the <c>&lt;sheetData&gt;</c> of a worksheet part, with the buffers its values are
    /// read into.
    /// </summary>
    internal sealed class SheetDataScan : IDisposable
    {
        /// <summary>The stream the scanner reads, when the scan opened it, or null when the caller owns it.</summary>
        private readonly Stream? _ownedPart;

        private SheetDataScan(Stream part, bool ownsPart, Func<Stream> openPart, Utf8XmlScanner scanner)
        {
            OpenPart = openPart;
            _ownedPart = ownsPart ? part : null;
            Scanner = scanner;
        }

        /// <summary>A scan of a UTF-8 part it opens with <paramref name="openPart"/>, and disposes.</summary>
        internal SheetDataScan(Func<Stream> openPart, string partName)
            : this(openPart(), ownsPart: true, openPart, partName)
        {
        }

        private SheetDataScan(Stream part, bool ownsPart, Func<Stream> openPart, string partName)
            : this(part, ownsPart, openPart, new Utf8XmlScanner(part, partName))
        {
        }

        /// <summary>
        /// A scan of <paramref name="part"/>, which the caller owns and can read on from where the scan
        /// leaves it. <paramref name="reopenPart"/> opens the part again only to report malformed XML.
        /// </summary>
        internal SheetDataScan(Stream part, Func<Stream> reopenPart, string partName)
            : this(part, ownsPart: false, reopenPart, partName)
        {
        }

        /// <summary>
        /// A scan of a part in any encoding <see cref="Utf8XmlScanner.Create"/> reads, which it opens with
        /// <paramref name="openPart"/>, and disposes.
        /// </summary>
        internal static SheetDataScan OfAnyEncoding(Func<Stream> openPart, string partName)
        {
            var part = openPart();
            try
            {
                return new SheetDataScan(part, ownsPart: true, openPart, Utf8XmlScanner.Create(part, partName));
            }
            catch
            {
                part.Dispose();
                throw;
            }
        }

        internal Utf8XmlScanner Scanner { get; }

        /// <summary>Opens the part again from its start, to see what <see cref="XmlReader"/> makes of it.</summary>
        internal Func<Stream> OpenPart { get; }

        /// <summary>Whether the <c>&lt;sheetData&gt;</c> the scanner is on has no content.</summary>
        internal bool IsEmptyElement => Scanner.IsEmptyElement;

        /// <summary>
        /// The capacities <see cref="Text"/> and <see cref="Attribute"/> start with. Internal for the
        /// tests that cover a value longer than its buffer, which size it from these.
        /// </summary>
        internal const int TextBufferLength = 256, AttributeBufferLength = 64;

        // Fields, not properties: the scanner takes each by reference and grows it.
        internal char[] Text = new char[TextBufferLength];
        internal char[] Attribute = new char[AttributeBufferLength];

        /// <summary>The bytes of an inline string that is more than plain text. Most sheets have none.</summary>
        internal ArrayBufferWriter<byte>? InlineString;

        /// <summary>The number of namespace declarations in scope in <c>&lt;sheetData&gt;</c>, its own with them.</summary>
        internal int SheetDataDeclarationCount;

        /// <summary>The names the readers of those inline strings share.</summary>
        internal NameTable? InlineStringNames;

        /// <summary>
        /// The declarations in scope in <c>&lt;sheetData&gt;</c>, for an inline string whose row and cell
        /// declare no more. Most do not, and each of the others gets a manager of its own. A reader that
        /// has read its string leaves the manager as it found it.
        /// </summary>
        internal XmlNamespaceManager? SheetDataNamespaces;

        public void Dispose()
        {
            Scanner.Dispose();
            _ownedPart?.Dispose();
        }
    }

    /// <summary>
    /// Opens a scanner on a part and moves it to the <c>&lt;sheetData&gt;</c> that
    /// <see cref="SheetDataLocator"/> found at byte <paramref name="sheetDataStart"/>. Returns null when
    /// the first child of the root named <c>sheetData</c> is not that element, or is not in the main
    /// namespace.
    /// </summary>
    /// <param name="openPart">Opens the part, which is UTF-8, from its start.</param>
    /// <param name="partName">The name of the part, for an error.</param>
    /// <param name="sheetDataStart">The index of the <c>&lt;</c> of the start tag.</param>
    /// <exception cref="XmlException">The part is not well-formed XML.</exception>
    internal static SheetDataScan? TryScanToSheetData(Func<Stream> openPart, string partName, int sheetDataStart) =>
        TryScanToSheetData(new SheetDataScan(openPart, partName), sheetDataStart);

    /// <summary>
    /// As <see cref="TryScanToSheetData(Func{Stream}, string, int)"/>, on a stream the caller owns, read from
    /// the start of the part. The scanner reads ahead of what it returns, so the caller reads on from
    /// wherever the scan leaves the stream, not from the end of <c>&lt;sheetData&gt;</c>.
    /// </summary>
    /// <param name="part">The part, which is UTF-8, read from its start.</param>
    /// <param name="reopenPart">Opens the part again from its start, only to report malformed XML.</param>
    /// <param name="partName">The name of the part, for an error.</param>
    /// <param name="sheetDataStart">The index of the <c>&lt;</c> of the start tag.</param>
    /// <exception cref="XmlException">The part is not well-formed XML.</exception>
    internal static SheetDataScan? TryScanToSheetData(Stream part, Func<Stream> reopenPart, string partName,
        int sheetDataStart) =>
        TryScanToSheetData(new SheetDataScan(part, reopenPart, partName), sheetDataStart);

    /// <summary>
    /// Opens a scanner on a part <see cref="SheetDataLocator"/> did not place the element in, and moves it
    /// to the first <c>&lt;sheetData&gt;</c> in the main namespace, at any depth. Returns null when the
    /// part has none.
    /// </summary>
    /// <param name="openPart">Opens the part, in any encoding, from its start.</param>
    /// <param name="partName">The name of the part, for an error.</param>
    /// <exception cref="XmlException">The part is not well-formed XML.</exception>
    internal static SheetDataScan? TryScanToSheetData(Func<Stream> openPart, string partName) =>
        TryScanToSheetData(SheetDataScan.OfAnyEncoding(openPart, partName), sheetDataStart: null);

    private static SheetDataScan? TryScanToSheetData(SheetDataScan scan, int? sheetDataStart)
    {
        try
        {
            if (MoveToSheetData(scan.Scanner, sheetDataStart))
            {
                scan.SheetDataDeclarationCount = scan.Scanner.NamespaceDeclarationCount;
                return scan;
            }
        }
        catch (PartStructureException) when (scan.Scanner.FoundMalformedXml)
        {
            scan.Dispose();
            ThrowWhatXmlReaderRefuses(scan.OpenPart);
            throw;
        }
        catch
        {
            scan.Dispose();
            throw;
        }

        scan.Dispose();
        return null;
    }

    /// <summary>
    /// Reads all <c>&lt;row&gt;</c> children of the <c>&lt;sheetData&gt;</c> that <paramref name="scan"/>
    /// is on, which has content, and returns on <c>&lt;/sheetData&gt;</c>.
    /// </summary>
    /// <remarks>
    /// A child that is not a row is skipped, subtree and all, and the rows after it are read.
    /// </remarks>
    /// <exception cref="XmlException">The part is not well-formed XML.</exception>
    internal static void ScanSheetDataRows(SheetDataScan scan, LoadedCellContext cells, XLWorksheet worksheet,
        InheritedStyles inherited)
    {
        var context = new SheetDataReadContext(cells, worksheet, inherited);
        var state = new SheetDataReadState();
        var scanner = scan.Scanner;
        try
        {
            while (scanner.Read() == XmlToken.StartTag)
            {
                if (IsMainElement(scanner, "row"u8))
                    LoadRow(scan, in context, ref state);
                else
                    scanner.SkipElement();
            }
        }
        catch (PartStructureException) when (scanner.FoundMalformedXml)
        {
            ThrowWhatXmlReaderRefuses(scan.OpenPart);
            throw;
        }
    }

    /// <summary>
    /// Throws the <see cref="XmlException"/> that <see cref="XmlReader"/> refuses the part with, up to the
    /// end of its <c>&lt;sheetData&gt;</c>, and returns when it refuses nothing there.
    /// </summary>
    /// <remarks>
    /// A load reported XML that is not well formed as an <see cref="XmlException"/> when
    /// <see cref="XmlReader"/> read the cells. The scanner reports it as a <see cref="PartStructureException"/>,
    /// so a part the scanner refuses is read again to report what was reported before.
    /// </remarks>
    private static void ThrowWhatXmlReaderRefuses(Func<Stream> openPart)
    {
        using var part = openPart();
        using var reader = PartXmlReader.Create(part, ignoreWhitespace: false);
        while (reader.Read())
        {
            if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "sheetData")
                continue;

            if (reader.IsEmptyElement)
                return;

            // Not Skip, which reads the node after the end tag: a part kept for a later read ends there.
            var depth = reader.Depth;
            while (reader.Read())
            {
                if (reader.NodeType == XmlNodeType.EndElement && reader.Depth == depth)
                    return;
            }
        }
    }

    private static bool MoveToSheetData(Utf8XmlScanner scanner, int? sheetDataStart)
    {
        if (sheetDataStart is not { } start)
            return MoveToFirstSheetData(scanner);

        if (scanner.Read() != XmlToken.StartTag || scanner.IsEmptyElement)
            return false;

        while (scanner.Read() == XmlToken.StartTag)
        {
            // The locator found the first start tag of that name in the part. Inside an element skipped
            // here, it is not the one a later child of the root starts at.
            if (scanner.LocalName.SequenceEqual("sheetData"u8))
                return scanner.Namespace == XmlNs.Main && scanner.ByteOffset == start;

            scanner.SkipElement();
        }

        return false;
    }

    /// <summary>Moves to the first <c>&lt;sheetData&gt;</c> in the main namespace, at any depth, as XmlReader found it.</summary>
    private static bool MoveToFirstSheetData(Utf8XmlScanner scanner)
    {
        XmlToken token;
        while ((token = scanner.Read()) != XmlToken.End)
        {
            if (token == XmlToken.StartTag && IsMainElement(scanner, "sheetData"u8))
                return true;
        }

        return false;
    }

    private static bool IsMainElement(Utf8XmlScanner scanner, ReadOnlySpan<byte> localName) =>
        scanner.Namespace == XmlNs.Main && scanner.LocalName.SequenceEqual(localName);

    private static ReadOnlySpan<char> AttributeChars(SheetDataScan scan, ReadOnlySpan<byte> raw) =>
        CellAttributes.Chars(scan.Scanner, raw, ref scan.Attribute);

    private static void LoadRow(SheetDataScan scan, in SheetDataReadContext context, ref SheetDataReadState state)
    {
        var scanner = scan.Scanner;
        var isEmptyRow = scanner.IsEmptyElement;
        var rowProps = ScanRowAttributes(scan, out var rowIndex);
        rowIndex = StartRow(in rowProps, rowIndex, in context, ref state);

        if (isEmptyRow)
            return;

        // A row can also contain extLst, which is skipped, as is any other child that is not a cell.
        while (scanner.Read() == XmlToken.StartTag)
        {
            if (IsMainElement(scanner, "c"u8))
                LoadCell(scan, in context, rowIndex, ref state);
            else
                scanner.SkipElement();
        }
    }

    private static RowProperties ScanRowAttributes(SheetDataScan scan, out int rowIndex)
    {
        rowIndex = 0;
        double? height = null;
        double? dyDescent = null;
        bool customHeight = false, hidden = false, collapsed = false, showPhonetic = false, customFormat = false;
        int? outlineLevel = null;
        int? styleIndex = null;

        var scanner = scan.Scanner;
        var attributes = scanner.Attributes;
        while (attributes.MoveNext())
        {
            var name = attributes.LocalName;
            if (IsFontDescent(scanner, in attributes))
                dyDescent = double.Parse(AttributeChars(scan, attributes.RawValue), NumberStyles.Float, XLHelper.ParseCulture);

            if (attributes.Namespace != XmlNs.None)
                continue;

            // A malformed r leaves rowIndex at zero, which the caller reads as "no r" and resolves to
            // the next sequential row. Discarding the result is the behaviour.
            if (name.SequenceEqual("r"u8))
                _ = CellValueDecoder.TryParseOoxmlNonNegativeInt(AttributeChars(scan, attributes.RawValue), out rowIndex);
            else if (name.SequenceEqual("ht"u8))
                height = double.Parse(AttributeChars(scan, attributes.RawValue), NumberStyles.Float, XLHelper.ParseCulture);
            else if (name.SequenceEqual("customHeight"u8))
                customHeight = ParseXmlBool(AttributeChars(scan, attributes.RawValue));
            else if (name.SequenceEqual("hidden"u8))
                hidden = ParseXmlBool(AttributeChars(scan, attributes.RawValue));
            else if (name.SequenceEqual("collapsed"u8))
                collapsed = ParseXmlBool(AttributeChars(scan, attributes.RawValue));
            else if (name.SequenceEqual("outlineLevel"u8))
                outlineLevel = int.Parse(AttributeChars(scan, attributes.RawValue), CultureInfo.InvariantCulture);
            else if (name.SequenceEqual("ph"u8))
                showPhonetic = ParseXmlBool(AttributeChars(scan, attributes.RawValue));
            else if (name.SequenceEqual("customFormat"u8))
                customFormat = ParseXmlBool(AttributeChars(scan, attributes.RawValue));
            else if (name.SequenceEqual("s"u8))
                styleIndex = int.Parse(AttributeChars(scan, attributes.RawValue), CultureInfo.InvariantCulture);
        }

        return new RowProperties(height, customHeight, dyDescent, hidden, collapsed, outlineLevel, showPhonetic, customFormat, styleIndex);
    }

    private static bool IsFontDescent(Utf8XmlScanner scanner, in Utf8XmlScanner.AttributeEnumerator attribute) =>
        attribute.Namespace == XmlNs.Other && attribute.LocalName.SequenceEqual("dyDescent"u8)
        && scanner.NamespaceOf(attribute.Prefix) == OpenXmlConst.X14Ac2009SsNs;

    private static void LoadCell(SheetDataScan scan, in SheetDataReadContext context, int rowIndex,
        ref SheetDataReadState state)
    {
        var isEmptyCell = scan.Scanner.IsEmptyElement;
        var cellProps = ScanCellAttributes(scan, context.Worksheet.Name);
        ref readonly var slices = ref context.Worksheet.Internals.CellsCollection.RawSlices;
        var cell = StartCell(in cellProps, in context, slices, rowIndex, ref state);
        if (isEmptyCell)
        {
            LoadEmptyCell(slices, cellProps.DataType, in cell);
            return;
        }

        LoadCellContent(scan, in context, in cellProps, in cell, slices);

        if (cell.StyleMatchesInherited)
            EnsureStyleForBlankCell(slices, cell.Address, cell.Style);
    }

    private static CellProperties ScanCellAttributes(SheetDataScan scan, string sheetName)
    {
        var scanner = scan.Scanner;
        if (CellAttributes.TryReadCanonical(scanner.RawAttributes, out var cellRef, out var styleIndex, out var dataType,
                out var hasTwoLetterName) && !hasTwoLetterName)
        {
            return new CellProperties(styleIndex, cellRef, dataType, ShowPhonetic: false, CellMetaIndex: null,
                ValueMetaIndex: null, HasMisc: false);
        }

        styleIndex = 0;
        cellRef = null;
        dataType = CellKind.Number; // Matches an absent t attribute.
        bool showPhonetic = false;
        uint? cellMetaIndex = null;
        uint? valueMetaIndex = null;
        bool hasMisc = false;

        var attributes = scanner.Attributes;
        while (attributes.MoveNext())
        {
            if (attributes.Namespace != XmlNs.None)
                continue;

            var name = attributes.LocalName;
            if (name.SequenceEqual("r"u8))
            {
                var value = AttributeChars(scan, attributes.RawValue);
                cellRef = Point.TryParse(value, out var point)
                    ? point
                    : throw PartStructureException.InvalidCellReference(sheetName, value.ToString());
            }
            else if (name.SequenceEqual("s"u8))
            {
                // A malformed s leaves styleIndex at zero, the default style. Discarding the result is
                // the behaviour.
                _ = CellValueDecoder.TryParseOoxmlNonNegativeInt(AttributeChars(scan, attributes.RawValue), out styleIndex);
            }
            else if (name.SequenceEqual("t"u8))
            {
                dataType = CellValueDecoder.ParseKind(AttributeChars(scan, attributes.RawValue));
            }
            else if (name.SequenceEqual("ph"u8))
            {
                showPhonetic = ParseXmlBool(AttributeChars(scan, attributes.RawValue));
                hasMisc |= showPhonetic;
            }
            else if (name.SequenceEqual("cm"u8))
            {
                cellMetaIndex = uint.Parse(AttributeChars(scan, attributes.RawValue), CultureInfo.InvariantCulture);
                hasMisc = true;
            }
            else if (name.SequenceEqual("vm"u8))
            {
                valueMetaIndex = uint.Parse(AttributeChars(scan, attributes.RawValue), CultureInfo.InvariantCulture);
                hasMisc = true;
            }
        }

        return new CellProperties(styleIndex, cellRef, dataType, showPhonetic, cellMetaIndex, valueMetaIndex, hasMisc);
    }

    private static void LoadCellContent(SheetDataScan scan, in SheetDataReadContext context,
        in CellProperties cellProps, in StartedCell cell, in CellSlices slices)
    {
        // The children are looked for in schema order, each once.
        var scanner = scan.Scanner;
        var ws = context.Worksheet;
        var dataType = cellProps.DataType;
        var hasChild = scanner.Read() == XmlToken.StartTag;

        XLCellFormula? formula = null;
        if (hasChild && IsMainElement(scanner, "f"u8))
        {
            formula = LoadCellFormula(scan, in context, cell.Address, cellProps.CellMetaIndex);
            hasChild = scanner.Read() == XmlToken.StartTag;
        }

        // See LoadCellContentXml for why a formula's result and a t="str" cell are kept out of the
        // shared string table.
        var formulaInline = formula is not null || dataType == CellKind.String;

        var cellValueWasSet = true;
        if (hasChild && IsMainElement(scanner, "v"u8))
        {
            SetCellValue(dataType, ReadCellValue(scan, ws, cell.Address), slices, cell.Address, cell.Style, ws,
                context.SharedStrings, formulaInline, context.NumberDataTypeCache);
            hasChild = scanner.Read() == XmlToken.StartTag;
        }
        else if (dataType is CellKind.SharedString or CellKind.String)
        {
            slices.ValueSlice.SetCellValueDuringLoad(cell.Address, string.Empty, formulaInline);
        }
        else
        {
            cellValueWasSet = false;
        }

        // The calc engine learns that the load left formulas clean when the load ends (#504).
        if (cellValueWasSet)
            formula?.MarkClean();

        if (hasChild && IsMainElement(scanner, "is"u8))
        {
            LoadInlineString(scan, dataType, slices, cell.Address, ws);
            hasChild = scanner.Read() == XmlToken.StartTag;
        }

        if (context.Use1904DateSystem && dataType == CellKind.Number)
            Adjust1904DateSystem(slices, cell.Address);

        for (; hasChild; hasChild = scanner.Read() == XmlToken.StartTag)
            scanner.SkipElement();
    }

    private static ReadOnlySpan<char> ReadCellValue(SheetDataScan scan, XLWorksheet ws, Point cellAddress)
    {
        var length = scan.Scanner.ReadElementText(ref scan.Text, TextMode.CellValue);
        return length != Utf8XmlScanner.ChildElement
            ? scan.Text.AsSpan(0, length)
            : throw PartStructureException.ElementInCellValue(CellName(ws, cellAddress));
    }

    private static XLCellFormula? LoadCellFormula(SheetDataScan scan, in SheetDataReadContext context,
        Point cellAddress, uint? cellMetaIndex)
    {
        var attrs = ScanFormulaAttributes(scan);
        var length = scan.Scanner.ReadElementText(ref scan.Text, TextMode.FormulaText);
        var formulaText = XmlEncoder.DecodeString(scan.Text.AsSpan(0, length));
        return SetCellFormula(in attrs, formulaText, context.Worksheet, cellAddress, context.SharedFormulas,
            cellMetaIndex, context.DynamicArrayCmIndexes);
    }

    private static FormulaAttributes ScanFormulaAttributes(SheetDataScan scan)
    {
        var attrs = new FormulaAttributes { Type = CellFormulaValues.Normal }; // Matches an absent t attribute.
        var attributes = scan.Scanner.Attributes;
        while (attributes.MoveNext())
        {
            if (attributes.Namespace != XmlNs.None)
                continue;

            // bx attribute of cell formula is never used, per MS-OI29500 2.1.620.
            var name = attributes.LocalName;
            if (name.SequenceEqual("t"u8))
                attrs.Type = ParseFormulaType(AttributeChars(scan, attributes.RawValue));
            else if (name.SequenceEqual("si"u8))
                attrs.SharedIndex = uint.Parse(AttributeChars(scan, attributes.RawValue), CultureInfo.InvariantCulture);
            else if (name.SequenceEqual("ref"u8))
                attrs.Ref = AttributeChars(scan, attributes.RawValue).ToString();
            else if (name.SequenceEqual("r1"u8))
                attrs.R1 = AttributeChars(scan, attributes.RawValue).ToString();
            else if (name.SequenceEqual("r2"u8))
                attrs.R2 = AttributeChars(scan, attributes.RawValue).ToString();
            else if (name.SequenceEqual("aca"u8))
                attrs.Aca = ParseXmlBool(AttributeChars(scan, attributes.RawValue));
            else if (name.SequenceEqual("dt2D"u8))
                attrs.Dt2D = ParseXmlBool(AttributeChars(scan, attributes.RawValue));
            else if (name.SequenceEqual("del1"u8))
                attrs.Del1 = ParseXmlBool(AttributeChars(scan, attributes.RawValue));
            else if (name.SequenceEqual("del2"u8))
                attrs.Del2 = ParseXmlBool(AttributeChars(scan, attributes.RawValue));
            else if (name.SequenceEqual("dtr"u8))
                attrs.Dtr = ParseXmlBool(AttributeChars(scan, attributes.RawValue));
        }

        return attrs;
    }

    /// <summary>
    /// Reads the <c>&lt;is&gt;</c> the scanner is on and leaves it on <c>&lt;/is&gt;</c>. One that holds
    /// a <c>&lt;t&gt;</c> of plain text and nothing after it is read here. Any other is copied out of the
    /// part and read by <see cref="LoadInlineStringXml"/>, which builds a rich text with the SDK.
    /// </summary>
    private static void LoadInlineString(SheetDataScan scan, CellKind dataType, in CellSlices slices,
        Point cellAddress, XLWorksheet ws)
    {
        var scanner = scan.Scanner;
        if (dataType != CellKind.InlineString)
        {
            scanner.SkipElement();
            return;
        }

        if (scanner.IsEmptyElement)
        {
            scanner.SkipElement();
            slices.ValueSlice.SetShareString(cellAddress, false);
            slices.ValueSlice.SetCellValue(cellAddress, string.Empty);
            return;
        }

        var markup = scan.InlineString ??= new ArrayBufferWriter<byte>();
        markup.ResetWrittenCount();
        scanner.BeginCapture(markup);

        var depth = scanner.Depth;
        var token = scanner.Read();
        if (token == XmlToken.StartTag && IsMainElement(scanner, "t"u8))
        {
            var length = scanner.ReadElementText(ref scan.Text, TextMode.PlainInlineText);
            if (length != Utf8XmlScanner.ChildElement && (token = scanner.Read()) == XmlToken.EndTag)
            {
                scanner.CancelCapture();
                slices.ValueSlice.SetShareString(cellAddress, false);
                slices.ValueSlice.SetCellValue(cellAddress, XmlEncoder.DecodeString(scan.Text.AsSpan(0, length)));
                return;
            }
        }

        // The scanner refuses a part 4,096 elements deep, so the depth of the string is checked here,
        // ahead of LoadInlineStringXml, for the string to be refused as it was.
        while (token != XmlToken.EndTag || scanner.Depth != depth)
        {
            token = scanner.Read();
            if (token == XmlToken.StartTag && scanner.Depth > depth + MaxInlineStringDepth)
                throw PartStructureException.InlineStringTooDeep(CellName(ws, cellAddress), MaxInlineStringDepth);
        }

        scanner.EndCapture();

        // The scanner is past </is>, so what the <is> declares is no longer in scope here. It is in the copy.
        var namespaces = scanner.NamespaceDeclarationCount == scan.SheetDataDeclarationCount
            ? scan.SheetDataNamespaces ??= NamespacesInScope(scan)
            : NamespacesInScope(scan);

        var space = scanner.PreservesSpace ? XmlSpace.Preserve : XmlSpace.None;
        MemoryMarshal.TryGetArray(markup.WrittenMemory, out var bytes);
        using var element = new MemoryStream(bytes.Array!, bytes.Offset, bytes.Count, writable: false);
        using var reader = PartXmlReader.CreateForElement(element, new XmlParserContext(null, namespaces, null, space));
        reader.Read();
        LoadInlineStringXml(reader, dataType, slices, cellAddress, ws);
    }

    private static XmlNamespaceManager NamespacesInScope(SheetDataScan scan)
    {
        var scanner = scan.Scanner;
        var namespaces = new XmlNamespaceManager(scan.InlineStringNames ??= new NameTable());
        for (var i = 0; i < scanner.NamespaceDeclarationCount; i++)
        {
            var (prefix, uri) = scanner.NamespaceDeclaration(i);

            // Both are bound by XML itself, and the manager refuses to bind them again.
            if (prefix is not ("xml" or "xmlns"))
                namespaces.AddNamespace(prefix, uri);
        }

        return namespaces;
    }
}
