using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using XLibur.Excel.IO;
using XLibur.Utils;

namespace XLibur.Excel.Streaming;

internal readonly record struct WorkbookSheet(string Name, XLWorksheetVisibility Visibility, string? RelationshipId);

internal readonly record struct ReaderSharedString(string Text, string? Fault);

internal sealed class ReaderStyles
{
    private static readonly XLNumberFormatKey DefaultFormat = XLStyle.Default.Key.NumberFormat;
    private static readonly XLDataType DefaultKind = NumberFormatKind.Of(DefaultFormat.NumberFormatId, DefaultFormat.Format);

    private readonly XLNumberFormatKey[] _formats;
    private readonly XLDataType[] _kinds;

    internal ReaderStyles(XLNumberFormatKey[] formats)
    {
        _formats = formats;
        _kinds = new XLDataType[formats.Length];
        for (var i = 0; i < formats.Length; i++)
            _kinds[i] = NumberFormatKind.Of(formats[i].NumberFormatId, formats[i].Format);
    }

    internal XLDataType NumberKindOf(int styleIndex) =>
        (uint)styleIndex < (uint)_kinds.Length ? _kinds[styleIndex] : DefaultKind;

    internal XLStreamingNumberFormat NumberFormatOf(int styleIndex)
    {
        var key = (uint)styleIndex < (uint)_formats.Length ? _formats[styleIndex] : DefaultFormat;
        return new XLStreamingNumberFormat(key.NumberFormatId, key.Format);
    }

    internal static XLNumberFormatKey Default => DefaultFormat;
}

internal static class StreamingReaderParts
{
    internal static (List<WorkbookSheet> Sheets, bool Date1904, bool ShowsFirstWorksheet, bool RecalculationRequested) ReadWorkbook(Utf8XmlScanner scanner)
    {
        var sheets = new List<WorkbookSheet>();
        var date1904 = false;
        var showsFirstWorksheet = false;
        var recalculationRequested = false;
        if (!MoveToRoot(scanner))
            return (sheets, date1904, showsFirstWorksheet, recalculationRequested);

        var scratch = new char[64];
        bool sawProperties = false, sawSheets = false, sawViews = false, sawCalculation = false;
        while (ReadChild(scanner))
        {
            if (IsMain(scanner, "bookViews"u8) && !sawViews)
            {
                sawViews = true;
                showsFirstWorksheet = ReadShowsFirstWorksheet(scanner, ref scratch);
                continue;
            }

            if (IsMain(scanner, "workbookPr"u8) && !sawProperties)
            {
                sawProperties = true;
                date1904 = IsTrueAttribute(scanner, "date1904"u8, ref scratch);
            }
            else if (IsMain(scanner, "calcPr"u8) && !sawCalculation)
            {
                sawCalculation = true;
                recalculationRequested = IsTrueAttribute(scanner, "fullCalcOnLoad"u8, ref scratch);
            }
            else if (IsMain(scanner, "sheets"u8) && !sawSheets)
            {
                sawSheets = true;
                ReadSheets(scanner, sheets, ref scratch);
                continue;
            }

            scanner.SkipElement();
        }

        return (sheets, date1904, showsFirstWorksheet, recalculationRequested);
    }

    /// <summary>Reads <c>&lt;bookViews&gt;</c>: whether its first child is a <c>&lt;workbookView&gt;</c> with no <c>activeTab</c>.</summary>
    private static bool ReadShowsFirstWorksheet(Utf8XmlScanner scanner, ref char[] scratch)
    {
        if (scanner.IsEmptyElement)
        {
            scanner.SkipElement();
            return false;
        }

        if (!ReadChild(scanner))
            return false;

        var shows = IsMain(scanner, "workbookView"u8) && !HasActiveTab(scanner, ref scratch);
        scanner.SkipElement();
        while (ReadChild(scanner))
            scanner.SkipElement();

        return shows;
    }

    /// <summary>Whether the last unqualified attribute with this name is true. False when there is none.</summary>
    private static bool IsTrueAttribute(Utf8XmlScanner scanner, ReadOnlySpan<byte> name, ref char[] scratch)
    {
        var value = false;
        var attributes = scanner.Attributes;
        while (attributes.MoveNext())
        {
            if (attributes.Namespace == XmlNs.None && attributes.LocalName.SequenceEqual(name))
                value = IsTrue(Decode(scanner, attributes.RawValue, ref scratch));
        }

        return value;
    }

    /// <summary>Whether a <c>&lt;workbookView&gt;</c> has an <c>activeTab</c> the SDK reads as a number.</summary>
    private static bool HasActiveTab(Utf8XmlScanner scanner, ref char[] scratch)
    {
        var attributes = scanner.Attributes;
        while (attributes.MoveNext())
        {
            if (attributes.Namespace == XmlNs.None && attributes.LocalName.SequenceEqual("activeTab"u8))
                return ParseUInt(Decode(scanner, attributes.RawValue, ref scratch)) is not null;
        }

        return false;
    }

    internal static ReaderStyles ReadStyles(Utf8XmlScanner? scanner)
    {
        if (scanner is null || !MoveToRoot(scanner))
            return new ReaderStyles([]);

        var scratch = new char[64];
        var customFormats = new Dictionary<int, string>();
        List<uint?>? cellFormats = null;
        var sawNumberFormats = false;
        while (ReadChild(scanner))
        {
            if (IsMain(scanner, "numFmts"u8) && !sawNumberFormats)
            {
                sawNumberFormats = true;
                ReadNumberFormats(scanner, customFormats, ref scratch);
                continue;
            }

            if (IsMain(scanner, "cellXfs"u8) && cellFormats is null)
            {
                cellFormats = ReadCellFormats(scanner, ref scratch);
                continue;
            }

            scanner.SkipElement();
        }

        if (cellFormats is null)
            return new ReaderStyles([]);

        var formats = new XLNumberFormatKey[cellFormats.Count];
        for (var i = 0; i < formats.Length; i++)
        {
            formats[i] = cellFormats[i] is { } id
                ? StyleDecoder.NumberFormatKey(unchecked((int)id), customFormats, ReaderStyles.Default)
                : ReaderStyles.Default;
        }

        return new ReaderStyles(formats);
    }

    internal static List<ReaderSharedString> ReadSharedStrings(Utf8XmlScanner scanner)
    {
        var entries = new List<ReaderSharedString>();
        if (!MoveToRoot(scanner))
            return entries;

        var scratch = new char[256];
        var attributes = scanner.Attributes;
        while (attributes.MoveNext())
        {
            if (attributes.Namespace == XmlNs.None && attributes.LocalName.SequenceEqual("uniqueCount"u8)
                && int.TryParse(Decode(scanner, attributes.RawValue, ref scratch), out var uniqueCount) && uniqueCount > 0)
            {
                entries.Capacity = Math.Min(uniqueCount, 1 << 20);
            }
        }

        while (ReadChild(scanner))
        {
            if (IsMain(scanner, "si"u8))
                entries.Add(ReadSharedStringItem(scanner, ref scratch));
            else
                scanner.SkipElement();
        }

        return entries;
    }

    private static ReaderSharedString ReadSharedStringItem(Utf8XmlScanner scanner, ref char[] scratch)
    {
        if (scanner.IsEmptyElement)
        {
            scanner.SkipElement();
            return new ReaderSharedString(string.Empty, null);
        }

        if (!ReadChild(scanner))
            return new ReaderSharedString(string.Empty, null);

        if (IsMain(scanner, "t"u8))
        {
            var length = scanner.ReadElementText(ref scratch, TextMode.SharedText);
            if (!ReadChild(scanner))
                return new ReaderSharedString(XmlEncoder.DecodeString(scratch.AsSpan(0, length)), null);

            var rich = new RichText { FirstText = new string(scratch, 0, length) };
            rich.ReadChildren(scanner, TextMode.SharedText, int.MaxValue, ref scratch, onFirstChild: true);
            return rich.ToSharedString();
        }

        var item = new RichText();
        item.ReadChildren(scanner, TextMode.SharedText, int.MaxValue, ref scratch, onFirstChild: true);
        return item.ToSharedString();
    }

    private static void ReadSheets(Utf8XmlScanner scanner, List<WorkbookSheet> sheets, ref char[] scratch)
    {
        if (scanner.IsEmptyElement)
        {
            scanner.SkipElement();
            return;
        }

        while (ReadChild(scanner))
        {
            if (IsMain(scanner, "sheet"u8))
                sheets.Add(ReadSheet(scanner, sheets.Count + 1, ref scratch));

            scanner.SkipElement();
        }
    }

    private static WorkbookSheet ReadSheet(Utf8XmlScanner scanner, int sheetNumber, ref char[] scratch)
    {
        string? name = null, relationshipId = null;
        var visibility = XLWorksheetVisibility.Visible;
        var attributes = scanner.Attributes;
        while (attributes.MoveNext())
        {
            var localName = attributes.LocalName;
            if (attributes.Namespace == XmlNs.Relationships && localName.SequenceEqual("id"u8))
            {
                relationshipId = Decode(scanner, attributes.RawValue, ref scratch);
            }
            else if (attributes.Namespace == XmlNs.None)
            {
                if (localName.SequenceEqual("name"u8))
                    name = XmlEncoder.DecodeString(Decode(scanner, attributes.RawValue, ref scratch));
                else if (localName.SequenceEqual("state"u8))
                    visibility = Decode(scanner, attributes.RawValue, ref scratch) switch
                    {
                        "hidden" => XLWorksheetVisibility.Hidden,
                        "veryHidden" => XLWorksheetVisibility.VeryHidden,
                        _ => XLWorksheetVisibility.Visible,
                    };
            }
        }

        if (name is null)
            throw PartStructureException.MissingAttribute("<sheet>", "name", sheetNumber);

        return new WorkbookSheet(name, visibility, string.IsNullOrEmpty(relationshipId) ? null : relationshipId);
    }

    private static void ReadNumberFormats(Utf8XmlScanner scanner, Dictionary<int, string> customFormats, ref char[] scratch)
    {
        if (scanner.IsEmptyElement)
        {
            scanner.SkipElement();
            return;
        }

        while (ReadChild(scanner))
        {
            if (IsMain(scanner, "numFmt"u8))
                ReadNumberFormat(scanner, customFormats, ref scratch);

            scanner.SkipElement();
        }
    }

    private static void ReadNumberFormat(Utf8XmlScanner scanner, Dictionary<int, string> customFormats, ref char[] scratch)
    {
        uint? id = null;
        string? code = null;
        var attributes = scanner.Attributes;
        while (attributes.MoveNext())
        {
            if (attributes.Namespace != XmlNs.None)
                continue;

            if (attributes.LocalName.SequenceEqual("numFmtId"u8))
                id = ParseUInt(Decode(scanner, attributes.RawValue, ref scratch));
            else if (attributes.LocalName.SequenceEqual("formatCode"u8))
                code = XmlEncoder.DecodeString(Decode(scanner, attributes.RawValue, ref scratch));
        }

        StylesheetData.AddCustomNumberFormat(customFormats, checked((int?)id), code);
    }

    private static List<uint?> ReadCellFormats(Utf8XmlScanner scanner, ref char[] scratch)
    {
        var formats = new List<uint?>();
        if (scanner.IsEmptyElement)
        {
            scanner.SkipElement();
            return formats;
        }

        while (ReadChild(scanner))
        {
            uint? id = null;
            if (IsMain(scanner, "xf"u8))
            {
                var attributes = scanner.Attributes;
                while (attributes.MoveNext())
                {
                    if (attributes.Namespace == XmlNs.None && attributes.LocalName.SequenceEqual("numFmtId"u8))
                        id = ParseUInt(Decode(scanner, attributes.RawValue, ref scratch));
                }
            }

            formats.Add(id);
            scanner.SkipElement();
        }

        return formats;
    }

    internal static bool MoveToRoot(Utf8XmlScanner scanner)
    {
        if (scanner.Read() != XmlToken.StartTag)
            return false;

        if (!scanner.IsEmptyElement)
            return true;

        scanner.SkipElement();
        return false;
    }

    internal static bool ReadChild(Utf8XmlScanner scanner) => scanner.Read() == XmlToken.StartTag;

    internal static bool IsMain(Utf8XmlScanner scanner, ReadOnlySpan<byte> localName) =>
        scanner.Namespace == XmlNs.Main && scanner.LocalName.SequenceEqual(localName);

    internal static string Decode(Utf8XmlScanner scanner, ReadOnlySpan<byte> raw, ref char[] scratch)
    {
        var length = scanner.DecodeAttribute(raw, ref scratch);
        return new string(scratch, 0, length);
    }

    /// <summary>An xsd:boolean that is true, as the SDK's <c>BooleanValue</c> reads one. Anything else is false.</summary>
    private static bool IsTrue(string value) => value.Trim() is "1" or "true";

    private static uint? ParseUInt(string value) =>
        uint.TryParse(value, NumberStyles.AllowLeadingWhite | NumberStyles.AllowTrailingWhite, CultureInfo.InvariantCulture,
            out var parsed)
            ? parsed
            : null;
}

internal sealed class RichText
{
    private StringBuilder? _runs;
    private bool _hasRuns;
    private bool _runWithoutText;
    private List<(uint? Start, uint? End, string? Text)>? _phonetics;

    /// <summary>The text of the first <c>&lt;t&gt;</c> child, the one the SDK's <c>Text</c> property gives.</summary>
    internal string? FirstText { get; set; }

    internal bool HasPhonetics => _phonetics is not null;

    internal bool ReadChildren(Utf8XmlScanner scanner, TextMode mode, int maxDepth, ref char[] scratch, bool onFirstChild)
    {
        var hasChild = onFirstChild || StreamingReaderParts.ReadChild(scanner);
        for (; hasChild; hasChild = StreamingReaderParts.ReadChild(scanner))
        {
            if (scanner.Depth > maxDepth || !ReadElement(scanner, mode, maxDepth, ref scratch))
                return false;
        }

        return true;
    }

    private bool ReadElement(Utf8XmlScanner scanner, TextMode mode, int maxDepth, ref char[] scratch)
    {
        if (scanner.Namespace != XmlNs.Main)
            return Skip(scanner, maxDepth);

        var name = scanner.LocalName;
        if (name.SequenceEqual("t"u8))
        {
            var length = scanner.ReadElementText(ref scratch, mode);
            FirstText ??= new string(scratch, 0, length);
            return true;
        }

        if (name.SequenceEqual("r"u8))
            return ReadRun(scanner, mode, maxDepth, ref scratch);

        if (name.SequenceEqual("rPh"u8))
            return ReadPhoneticRun(scanner, mode, maxDepth, ref scratch);

        return Skip(scanner, maxDepth);
    }

    internal ReaderSharedString ToSharedString()
    {
        var text = CellText(out var fault);
        return new ReaderSharedString(text, fault);
    }

    internal string CellText(out string? fault)
    {
        fault = null;
        string text;
        if (_hasRuns)
        {
            if (_runWithoutText)
            {
                fault = "A run has no text.";
                return string.Empty;
            }

            text = _runs!.ToString();
        }
        else
        {
            text = XmlEncoder.DecodeString(FirstText);
        }

        if (_phonetics is null)
            return text;

        var previousEnd = 0L;
        foreach (var (start, end, phonetic) in _phonetics)
        {
            if (phonetic is null || start is not { } sb || end is not { } eb)
            {
                fault = "A phonetic run has no text, or no 'sb' or 'eb'.";
                return string.Empty;
            }

            if (XmlEncoder.DecodeString(phonetic).Length == 0 || sb >= eb)
                continue;

            if (sb >= text.Length || eb > text.Length || sb < previousEnd)
            {
                fault = $"The phonetic run from {sb} to {eb} lies outside the text or overlaps the run before it.";
                return string.Empty;
            }

            previousEnd = eb;
        }

        return text;
    }

    private bool ReadRun(Utf8XmlScanner scanner, TextMode mode, int maxDepth, ref char[] scratch)
    {
        _hasRuns = true;
        if (!ReadFirstText(scanner, mode, maxDepth, ref scratch, out var length))
            return false;

        if (length < 0)
            _runWithoutText = true;
        else
            (_runs ??= new StringBuilder()).Append(XmlEncoder.DecodeString(scratch.AsSpan(0, length)));

        return true;
    }

    private bool ReadPhoneticRun(Utf8XmlScanner scanner, TextMode mode, int maxDepth, ref char[] scratch)
    {
        uint? start = null, end = null;
        var attributes = scanner.Attributes;
        while (attributes.MoveNext())
        {
            if (attributes.Namespace != XmlNs.None)
                continue;

            if (attributes.LocalName.SequenceEqual("sb"u8))
                start = ParseIndex(scanner, attributes.RawValue, ref scratch);
            else if (attributes.LocalName.SequenceEqual("eb"u8))
                end = ParseIndex(scanner, attributes.RawValue, ref scratch);
        }

        if (!ReadFirstText(scanner, mode, maxDepth, ref scratch, out var length))
            return false;

        (_phonetics ??= []).Add((start, end, length < 0 ? null : new string(scratch, 0, length)));
        return true;
    }

    /// <summary>
    /// Reads the children of a run and leaves the text of its first <c>&lt;t&gt;</c> in <paramref name="scratch"/>,
    /// <paramref name="length"/> chars long, or -1 when it has none. False for an element deeper than
    /// <paramref name="maxDepth"/>.
    /// </summary>
    private static bool ReadFirstText(Utf8XmlScanner scanner, TextMode mode, int maxDepth, ref char[] scratch, out int length)
    {
        length = -1;
        if (scanner.IsEmptyElement)
        {
            scanner.SkipElement();
            return true;
        }

        while (StreamingReaderParts.ReadChild(scanner))
        {
            if (scanner.Depth > maxDepth)
                return false;

            if (length < 0 && StreamingReaderParts.IsMain(scanner, "t"u8))
                length = scanner.ReadElementText(ref scratch, mode);
            else if (!Skip(scanner, maxDepth))
                return false;
        }

        return true;
    }

    private static uint? ParseIndex(Utf8XmlScanner scanner, ReadOnlySpan<byte> raw, ref char[] scratch)
    {
        var length = scanner.DecodeAttribute(raw, ref scratch);
        return uint.TryParse(scratch.AsSpan(0, length), NumberStyles.AllowLeadingWhite | NumberStyles.AllowTrailingWhite,
            CultureInfo.InvariantCulture, out var value)
            ? value
            : null;
    }

    private static bool Skip(Utf8XmlScanner scanner, int maxDepth)
    {
        if (maxDepth == int.MaxValue || scanner.IsEmptyElement)
        {
            scanner.SkipElement();
            return true;
        }

        var depth = scanner.Depth;
        while (true)
        {
            var token = scanner.Read();
            if (token == XmlToken.EndTag && scanner.Depth == depth)
                return true;

            if (token == XmlToken.StartTag && scanner.Depth > maxDepth)
                return false;
        }
    }
}
