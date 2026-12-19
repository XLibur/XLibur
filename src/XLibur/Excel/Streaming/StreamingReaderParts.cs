using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using XLibur.Excel.IO;
using XLibur.Utils;

namespace XLibur.Excel.Streaming;

/// <summary>A <c>&lt;sheet&gt;</c> of workbook.xml. <c>RelationshipId</c> is its <c>r:id</c>, or null when it has none.</summary>
internal readonly record struct WorkbookSheet(string Name, XLWorksheetVisibility Visibility, string? RelationshipId);

/// <summary>
/// An entry of the shared strings: its text, or the problem <see cref="XLWorkbook"/> reports when a cell uses
/// it, because the entry is a rich text it cannot build.
/// </summary>
internal readonly record struct ReaderSharedString(string Text, string? Fault);

/// <summary>The number format and its kind for each cell format (<c>s</c>) of a workbook.</summary>
internal sealed class ReaderStyles
{
    private static readonly XLNumberFormatKey DefaultFormat = XLStyle.Default.Key.NumberFormat;
    private static readonly XLDataType DefaultKind = NumberFormatKind.Of(DefaultFormat.NumberFormatId, DefaultFormat.Format);

    private readonly XLNumberFormatKey[] _formats;
    private readonly XLDataType[] _kinds;

    /// <param name="formats">The number format of each child of <c>cellXfs</c>, in order.</param>
    internal ReaderStyles(XLNumberFormatKey[] formats)
    {
        _formats = formats;
        _kinds = new XLDataType[formats.Length];
        for (var i = 0; i < formats.Length; i++)
            _kinds[i] = NumberFormatKind.Of(formats[i].NumberFormatId, formats[i].Format);
    }

    /// <summary>The kind of a numeric cell in the format at <paramref name="styleIndex"/>. An index past the table takes the default format, as the model's does.</summary>
    internal XLDataType NumberKindOf(int styleIndex) =>
        (uint)styleIndex < (uint)_kinds.Length ? _kinds[styleIndex] : DefaultKind;

    internal XLStreamingNumberFormat NumberFormatOf(int styleIndex)
    {
        var key = (uint)styleIndex < (uint)_formats.Length ? _formats[styleIndex] : DefaultFormat;
        return new XLStreamingNumberFormat(key.NumberFormatId, key.Format);
    }

    /// <summary>The number formats of a cell format that states none: <see cref="XLStyle.Default"/>'s.</summary>
    internal static XLNumberFormatKey Default => DefaultFormat;
}

/// <summary>
/// Parsers over <see cref="Utf8XmlScanner"/> for the parts the reader needs besides a sheet: the workbook,
/// the styles and the shared strings. Each reads the elements the model load reads and passes over the rest.
/// </summary>
internal static class StreamingReaderParts
{
    /// <summary>
    /// The sheets in workbook order, whether the workbook counts dates from 1904, and whether the model shows its
    /// first worksheet: it does when the first book view names no active tab, so that the active tab is visible.
    /// </summary>
    /// <exception cref="PartStructureException">A <c>&lt;sheet&gt;</c> has no name.</exception>
    internal static (List<WorkbookSheet> Sheets, bool Date1904, bool ShowsFirstWorksheet) ReadWorkbook(Utf8XmlScanner scanner)
    {
        var sheets = new List<WorkbookSheet>();
        var date1904 = false;
        var showsFirstWorksheet = false;
        if (!MoveToRoot(scanner))
            return (sheets, date1904, showsFirstWorksheet);

        var scratch = new char[64];
        bool sawProperties = false, sawSheets = false, sawViews = false;
        while (ReadChild(scanner))
        {
            if (IsMain(scanner, "bookViews"u8) && !sawViews)
            {
                sawViews = true;
                if (scanner.IsEmptyElement)
                {
                    scanner.SkipElement();
                    continue;
                }

                for (var first = true; ReadChild(scanner); first = false)
                {
                    if (first)
                        showsFirstWorksheet = IsMain(scanner, "workbookView"u8) && !HasActiveTab(scanner, ref scratch);
                    scanner.SkipElement();
                }

                continue;
            }
            else if (IsMain(scanner, "workbookPr"u8) && !sawProperties)
            {
                sawProperties = true;
                var attributes = scanner.Attributes;
                while (attributes.MoveNext())
                {
                    if (attributes.Namespace == XmlNs.None && attributes.LocalName.SequenceEqual("date1904"u8))
                        date1904 = IsTrue(Decode(scanner, attributes.RawValue, ref scratch));
                }
            }
            else if (IsMain(scanner, "sheets"u8) && !sawSheets)
            {
                sawSheets = true;
                ReadSheets(scanner, sheets, ref scratch);
                continue;
            }

            scanner.SkipElement();
        }

        return (sheets, date1904, showsFirstWorksheet);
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

    /// <summary>The number format of each cell format of a styles part, or none when the workbook has no styles part.</summary>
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

    /// <summary>
    /// The entries of a shared strings part. A plain entry, a lone <c>&lt;t&gt;</c>, is its text. Any other entry
    /// is read as <see cref="WorksheetSheetDataReader.SetCellText"/> reads it (see <see cref="RichText.CellText"/>).
    /// </summary>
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

        // The common entry, <si><t>text</t></si>, is decoded straight from the scratch.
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
            if (!IsMain(scanner, "sheet"u8))
            {
                scanner.SkipElement();
                continue;
            }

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
                        name = Decode(scanner, attributes.RawValue, ref scratch);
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
                throw PartStructureException.MissingAttribute("<sheet>", "name", sheets.Count + 1);

            sheets.Add(new WorkbookSheet(name, visibility, string.IsNullOrEmpty(relationshipId) ? null : relationshipId));
            scanner.SkipElement();
        }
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
                        code = Decode(scanner, attributes.RawValue, ref scratch);
                }

                StylesheetData.AddCustomNumberFormat(customFormats, checked((int?)id), code);
            }

            scanner.SkipElement();
        }
    }

    /// <summary>
    /// The <c>numFmtId</c> of each child of <c>cellXfs</c>, or null for a child that states none. Every child
    /// counts, as an index into the model's list of them does.
    /// </summary>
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

    /// <summary>Moves to the root's start tag. False for a part with no root, or an empty one.</summary>
    internal static bool MoveToRoot(Utf8XmlScanner scanner)
    {
        if (scanner.Read() != XmlToken.StartTag)
            return false;

        if (!scanner.IsEmptyElement)
            return true;

        scanner.SkipElement();
        return false;
    }

    /// <summary>
    /// Moves to the next child of the element the scanner is in. False on that element's end tag. Each child
    /// must be read to its end (see <see cref="Utf8XmlScanner.SkipElement"/>) before the next call.
    /// </summary>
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

/// <summary>
/// A shared or inline string that is not a lone <c>&lt;t&gt;</c>: what <see cref="WorksheetSheetDataReader.SetCellText"/>
/// reads of it to make the cell's text, and nothing it reads only for formatting.
/// </summary>
internal sealed class RichText
{
    private StringBuilder? _runs;
    private bool _hasRuns;
    private bool _runWithoutText;
    private List<(uint? Start, uint? End, string? Text)>? _phonetics;

    /// <summary>The text of the first <c>&lt;t&gt;</c> child, the one the SDK's <c>Text</c> property gives.</summary>
    internal string? FirstText { get; set; }

    internal bool HasPhonetics => _phonetics is not null;

    /// <summary>
    /// Reads the children of a <c>&lt;si&gt;</c> or <c>&lt;is&gt;</c> up to its end tag, each <c>&lt;t&gt;</c> in
    /// <paramref name="mode"/>. With <paramref name="onFirstChild"/> the scanner is on a child already, which is
    /// read first. Returns false when an element sits deeper than <paramref name="maxDepth"/>, where the model
    /// refuses the string (<see cref="WorksheetSheetDataReader.MaxInlineStringDepth"/>).
    /// </summary>
    internal bool ReadChildren(Utf8XmlScanner scanner, TextMode mode, int maxDepth, ref char[] scratch, bool onFirstChild)
    {
        var hasChild = onFirstChild || StreamingReaderParts.ReadChild(scanner);
        for (; hasChild; hasChild = StreamingReaderParts.ReadChild(scanner))
        {
            if (scanner.Depth > maxDepth)
                return false;

            if (scanner.Namespace != XmlNs.Main)
            {
                if (!Skip(scanner, maxDepth))
                    return false;
                continue;
            }

            var name = scanner.LocalName;
            if (name.SequenceEqual("t"u8))
            {
                var length = scanner.ReadElementText(ref scratch, mode);
                FirstText ??= new string(scratch, 0, length);
            }
            else if (name.SequenceEqual("r"u8))
            {
                if (!ReadRun(scanner, mode, maxDepth, ref scratch))
                    return false;
            }
            else if (name.SequenceEqual("rPh"u8))
            {
                if (!ReadPhoneticRun(scanner, mode, maxDepth, ref scratch))
                    return false;
            }
            else if (!Skip(scanner, maxDepth))
            {
                return false;
            }
        }

        return true;
    }

    /// <summary>The entry as <see cref="SharedStringReader"/> and <see cref="WorksheetSheetDataReader.SetCellText"/> make it.</summary>
    internal ReaderSharedString ToSharedString()
    {
        var text = CellText(out var fault);
        return new ReaderSharedString(text, fault);
    }

    /// <summary>
    /// The text of the cell, as <see cref="WorksheetSheetDataReader.SetCellText"/> makes it: the runs joined, or
    /// the first <c>&lt;t&gt;</c> when there is no run. <paramref name="fault"/> is the problem the model reports
    /// for a run without text, or a phonetic run it cannot place, and the text is then empty.
    /// </summary>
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
        string? runText = null;
        if (!scanner.IsEmptyElement)
        {
            while (StreamingReaderParts.ReadChild(scanner))
            {
                if (scanner.Depth > maxDepth)
                    return false;

                if (runText is null && StreamingReaderParts.IsMain(scanner, "t"u8))
                {
                    var length = scanner.ReadElementText(ref scratch, mode);
                    runText = XmlEncoder.DecodeString(scratch.AsSpan(0, length));
                }
                else if (!Skip(scanner, maxDepth))
                {
                    return false;
                }
            }
        }
        else
        {
            scanner.SkipElement();
        }

        if (runText is null)
            _runWithoutText = true;
        else
            (_runs ??= new StringBuilder()).Append(runText);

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

        string? text = null;
        if (!scanner.IsEmptyElement)
        {
            while (StreamingReaderParts.ReadChild(scanner))
            {
                if (scanner.Depth > maxDepth)
                    return false;

                if (text is null && StreamingReaderParts.IsMain(scanner, "t"u8))
                {
                    var length = scanner.ReadElementText(ref scratch, mode);
                    text = new string(scratch, 0, length);
                }
                else if (!Skip(scanner, maxDepth))
                {
                    return false;
                }
            }
        }
        else
        {
            scanner.SkipElement();
        }

        (_phonetics ??= []).Add((start, end, text));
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

    /// <summary>Moves past the element the scanner is on. False when an element in it sits deeper than <paramref name="maxDepth"/>.</summary>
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
