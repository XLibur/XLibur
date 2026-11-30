using System;
using System.Xml;
using XLibur.Extensions;
using XLibur.Utils;
using static XLibur.Excel.IO.OpenXmlConst;
using Element = XLibur.Excel.IO.Utf8SheetDataWriter.Element;

namespace XLibur.Excel.IO;

/// <summary>
/// Leaf-level <c>sheetData</c> XML primitives, shared by the two producers of that element:
/// <see cref="SheetDataWriter"/>, which walks a fully materialised <see cref="XLWorksheet"/>,
/// and the forward-only writer in <c>XLibur.Excel.Streaming</c>, whose enumeration is driven
/// by the caller and has no slice storage to read from.
/// </summary>
/// <remarks>
/// Only the leaves are shared. Neither producer's row/cell loop is expressed in terms of the
/// other, deliberately: the worksheet loop is a single pass over a struct slice enumerator with
/// no per-cell allocation, and routing it through a row/cell abstraction wide enough for the
/// streaming side (formula, misc metadata, rich text, table-totals membership) would cost an
/// interface dispatch per cell for no gain.
/// </remarks>
internal static class CellXmlWriter
{
    /// <summary>
    /// Day offset between the 1900 and 1904 date systems used by Excel.
    /// </summary>
    internal const int Date1904OffsetDays = 1462;

    /// <summary>
    /// The format of a number in a cell's <c>&lt;v&gt;</c>: the shortest text that reads back as the
    /// same <c>double</c>. Excel writes up to 17 significant digits there (<c>27.999999999999996</c>
    /// for <c>=2.8/0.1</c>); "G15" stopped at 15 and changed the value (#741).
    /// </summary>
    internal const string NumberFormat = XmlWriterExtensions.RoundTripNumberFormat;

    /// <summary>
    /// The format of a measure such as a row height, as <see cref="XmlWriterExtensions"/> writes one.
    /// </summary>
    internal const string MeasureFormat = "G15";

    /// <summary>
    /// The first serial date after the 1900 date system's phantom 29 February 1900 (serial 60), as
    /// <see cref="DoubleExtensions"/> takes it. From here on a serial is the OLE Automation date of
    /// the same day; before the phantom day it is one less.
    /// </summary>
    private const int FirstSerialAfterPhantomLeapDay = 61;

    /// <summary>
    /// Enough to hold the longest cell reference (<c>XFD1048576</c>) as chars.
    /// </summary>
    internal const int CellRefBufferLength = 10;

    /// <summary>
    /// An array to convert data type for a formula cell. Key is <see cref="XLDataType"/>.
    /// It saves some performance through direct indexation instead of switch.
    /// </summary>
    private static readonly string?[] FormulaDataType =
    [
        null, // blank
        "b", // boolean
        null, // number, default value, no need to save type
        "str", // text, formula can only save this type, no inline or shared string
        "e", // error
        null, // datetime, saved as serialized date-time
        null // timespan, saved as serialized date-time
    ];

    /// <summary>
    /// An array to convert a data type for a cell that only contains a value. Key is <see cref="XLDataType"/>.
    /// It saves some performance through direct indexation instead of switch.
    /// </summary>
    private static readonly string?[] ValueDataType =
    [
        null, // blank
        "b", // boolean
        null, // number, default value, no need to save type
        "s", // text, the default is a shared string, but there also can be inline string depending on ShareString property
        "e", // error
        null, // datetime, saved as serialized date-time
        null // timespan, saved as serialized date-time
    ];

    /// <summary>
    /// The <c>t</c> attribute value for a formula cell whose cached value has the passed type,
    /// or <c>null</c> when the default (number) applies and the attribute can be omitted.
    /// </summary>
    internal static string? GetFormulaCellType(XLDataType dataType) => FormulaDataType[(int)dataType];

    /// <summary>
    /// The <c>t</c> attribute value for a cell that only carries a value, or <c>null</c> when
    /// the default (number) applies and the attribute can be omitted.
    /// </summary>
    internal static string? GetValueCellType(XLDataType dataType, bool shareString)
    {
        if (dataType == XLDataType.Text && !shareString)
            return "inlineStr";
        return ValueDataType[(int)dataType];
    }

    /// <summary>
    /// Open a <c>&lt;row&gt;</c> element and write its <c>r</c> and (when known) <c>spans</c>
    /// attributes. The element is left open so the caller can add its own attributes.
    /// </summary>
    internal static void WriteRowStart(Utf8SheetDataWriter w, int rowNumber, int maxColumn)
    {
        w.StartElement(Element.Row);
        w.Attribute("r"u8, rowNumber);

        if (maxColumn > 0)
            w.SpansAttribute(maxColumn);
    }

    /// <summary>
    /// Open a <c>&lt;c&gt;</c> element with its reference, style (unless 0) and type attributes. The
    /// element is left open so the caller can add optional attributes and the value.
    /// <c>reference</c> holds the cell reference as written by <c>Point.Format</c>.
    /// </summary>
    internal static void WriteCellStart(Utf8SheetDataWriter w, ReadOnlySpan<char> reference, string? dataType,
        uint styleId)
    {
        w.StartElement(Element.C);
        w.AsciiAttribute("r"u8, reference);

        // Style 0 is what a missing s means, and Excel does not write it.
        if (styleId != 0)
            w.Attribute("s"u8, styleId);

        if (dataType is not null)
            w.Attribute("t"u8, dataType);
    }

    /// <summary>
    /// The optional cell attributes carried by the misc slice: phonetic flag and the cell and
    /// value metadata indexes. Written straight after <see cref="WriteCellStart"/>.
    /// </summary>
    internal static void WriteCellMetaAttributes(Utf8SheetDataWriter w, in CellMetaAttributes meta)
    {
        if (meta.HasPhonetic)
            w.Attribute("ph"u8, TrueValue);

        if (meta.CellMetaIndex is { } cellMetaIndex)
            w.Attribute("cm"u8, cellMetaIndex);

        if (meta.ValueMetaIndex is { } valueMetaIndex)
            w.Attribute("vm"u8, valueMetaIndex);
    }

    /// <summary>
    /// Write a <c>&lt;v&gt;</c> element holding a shared string index.
    /// </summary>
    internal static void WriteSharedStringValue(Utf8SheetDataWriter w, int sharedStringId)
    {
        w.StartElement(Element.V);
        w.Number(sharedStringId);
        w.EndElement(Element.V);
    }

    /// <summary>
    /// Write a <c>&lt;v&gt;</c> element holding the text of a formula's cached string result,
    /// encoded by the <c>_xHHHH_</c> text codec like every other cell text.
    /// </summary>
    internal static void WriteStringValue(Utf8SheetDataWriter w, string text)
        => WriteVerbatimValue(w, XmlEncoder.EncodeString(text));

    /// <summary>
    /// Write a <c>&lt;v&gt;</c> element holding fixed text that needs no escaping, such as the
    /// spelling of a boolean or an error, so those cells skip the codec's scan.
    /// </summary>
    private static void WriteVerbatimValue(Utf8SheetDataWriter w, string text)
    {
        w.StartElement(Element.V);
        w.Text(text);
        w.EndElement(Element.V);
    }

    /// <summary>
    /// Write a <c>&lt;v&gt;</c> element holding a number.
    /// </summary>
    private static void WriteNumberValue(Utf8SheetDataWriter w, double value)
    {
        w.StartElement(Element.V);
        w.Number(value, NumberFormat);
        w.EndElement(Element.V);
    }

    /// <summary>
    /// Write an <c>&lt;is&gt;&lt;t&gt;</c> inline string, preserving leading/trailing spaces
    /// when needed.
    /// </summary>
    internal static void WriteInlineString(Utf8SheetDataWriter w, string text)
    {
        w.StartElement(Element.Is);
        WriteTextElement(w, text);
        w.EndElement(Element.Is);
    }

    /// <summary>
    /// Write a <c>&lt;t&gt;</c> element, preserving leading/trailing spaces when needed. This is
    /// the seam of the <c>_xHHHH_</c> text codec: the caller passes the real text and it is
    /// encoded here, so no write path can skip it and none can encode twice. The matching decode
    /// is applied where cell text is read.
    /// </summary>
    private static void WriteTextElement(Utf8SheetDataWriter w, string text)
    {
        w.StartElement(Element.T);
        if (text.PreserveSpaces())
            w.XmlSpacePreserve();

        w.Text(XmlEncoder.EncodeString(text));
        w.EndElement(Element.T);
    }

    /// <inheritdoc cref="WriteTextElement(Utf8SheetDataWriter, string)"/>
    internal static void WriteTextElement(XmlWriter w, string text)
    {
        w.WriteStartElement("t", Main2006SsNs);
        if (text.PreserveSpaces())
            w.WritePreserveSpaceAttr();

        w.WriteString(XmlEncoder.EncodeString(text));
        w.WriteEndElement(); // t
    }

    /// <summary>
    /// Write the <c>&lt;v&gt;</c> element for every value type except
    /// <see cref="XLDataType.Blank"/> (which has no value element) and
    /// <see cref="XLDataType.Text"/>, whose representation differs per caller: a shared string
    /// index, an inline string, rich text, or - for a formula's cached value - verbatim text.
    /// </summary>
    internal static void WriteNonTextValue(Utf8SheetDataWriter w, XLCellValue cellValue, bool use1904DateSystem)
    {
        switch (cellValue.Type)
        {
            case XLDataType.TimeSpan:
                WriteNumberValue(w, cellValue.GetUnifiedNumber());
                break;
            case XLDataType.Number:
                WriteNumberValue(w, cellValue.GetNumber());
                break;
            case XLDataType.DateTime:
                WriteNumberValue(w, ToFileSerialDateTime(cellValue.GetUnifiedNumber(), use1904DateSystem));
                break;
            case XLDataType.Boolean:
                WriteVerbatimValue(w, cellValue.GetBoolean() ? TrueValue : FalseValue);
                break;
            case XLDataType.Error:
                WriteVerbatimValue(w, cellValue.GetError().ToFileString());
                break;
            default:
                throw new InvalidOperationException();
        }
    }

    /// <summary>
    /// The serial a file holds for a date whose serial in the model, which always counts in the
    /// 1900 date system, is <paramref name="serial"/>.
    /// </summary>
    /// <remarks>
    /// The serial is written as it is, not by way of a <see cref="DateTime"/>:
    /// <see cref="DateTime.FromOADate"/> rounds to the millisecond, so a loaded serial such as
    /// 42536.5128889537 was saved as 42536.5128889583 (#741).
    /// <para>
    /// The 1904 date system counts days from 1 January 1904, serial 0, and has no phantom
    /// 29 February 1900, so it is the OLE Automation date less 1462 days. For a 1904 serial from
    /// 32768 to 64073 (1993 to 2079) both serials are in the same binary exponent range, and the
    /// subtraction is exact; elsewhere it may move the last bit, at most about 7e-12 of a day (under
    /// a microsecond). Keeping that bit would take keeping the file's serial in the model.
    /// </para>
    /// </remarks>
    internal static double ToFileSerialDateTime(double serial, bool use1904DateSystem)
    {
        if (!use1904DateSystem)
            return serial;

        var oleDate = serial >= FirstSerialAfterPhantomLeapDay ? serial : serial + 1;
        return oleDate - Date1904OffsetDays;
    }

    /// <summary>
    /// The serial in the model, counted in the 1900 date system, of a date a file holds as
    /// <paramref name="fileSerial"/>. The inverse of <see cref="ToFileSerialDateTime"/> for every
    /// serial but those of the phantom 29 February 1900, which no 1904 serial can name.
    /// </summary>
    internal static double FromFileSerialDateTime(double fileSerial, bool use1904DateSystem)
    {
        if (!use1904DateSystem)
            return fileSerial;

        var oleDate = fileSerial + Date1904OffsetDays;
        return oleDate >= FirstSerialAfterPhantomLeapDay ? oleDate : oleDate - 1;
    }
}

/// <summary>
/// The <c>ph</c>, <c>cm</c> and <c>vm</c> attributes of a cell: whether it shows phonetic text, its cell
/// metadata index and its value metadata index, as the save writes them.
/// </summary>
internal readonly record struct CellMetaAttributes(bool HasPhonetic, uint? CellMetaIndex, uint? ValueMetaIndex);
