using System;
using System.Collections.Generic;
using System.Globalization;
using XLibur.Excel.Coordinates;

namespace XLibur.Excel.IO.Binary;

/// <summary>
/// Writes a sheet part of an .xlsx from one of an .xlsb: a worksheet, a chart sheet, a dialog sheet or a
/// macro sheet. The records come in the order of the elements, so each is written as it is read.
/// </summary>
internal sealed class BinarySheetConverter(
    BinaryRecordReader reader, BinaryXmlWriter xml, BinaryPartRelationships relationships,
    BinaryFormulaReader formulas, BinaryMetadata metadata, BinaryStyles styles)
{
    private const double TwipsPerPoint = 20;
    private const double WidthsPerCharacter = 256;

    private static readonly string[] Views = ["normal", "pageBreakPreview", "pageLayout"];
    private static readonly string[] Panes = ["bottomRight", "topRight", "bottomLeft", "topLeft"];
    private static readonly string[] PageErrors = ["displayed", "blank", "dash", "NA"];

    private static readonly string[] IgnoredErrors =
    [
        "evalError", "emptyCellReference", "numberStoredAsText", "formulaRange", "formula", "twoDigitTextYear",
        "unlockedFormula", "listDataValidation", "calculatedColumn",
    ];

    /// <summary>The actions a protected sheet may allow, in the order of the record, after the sheet itself.</summary>
    private static readonly (string Name, bool IsLockedByDefault)[] ProtectedActions =
    [
        ("objects", false), ("scenarios", false), ("formatCells", true), ("formatColumns", true), ("formatRows", true),
        ("insertColumns", true), ("insertRows", true), ("insertHyperlinks", true), ("deleteColumns", true),
        ("deleteRows", true), ("selectLockedCells", false), ("sort", true), ("autoFilter", true), ("pivotTables", true),
        ("selectUnlockedCells", false),
    ];

    private readonly BinaryCellConverter _cells = new(xml, formulas, metadata, styles.Fonts);
    private readonly BinaryRuleConverter _rules = new(xml, formulas);

    /// <summary>The element that holds the records of a list the binary part does not mark as one.</summary>
    private string? _openList;

    /// <summary>The font descent of the rows that have none of their own.</summary>
    private double? _defaultDescent;

    private bool _hasIsoProtection;

    /// <summary>
    /// The range just read had the hash of a newer version. The record after repeats it without the hash,
    /// for a version of Excel that has none.
    /// </summary>
    private bool _repeatsProtectedRange;

    internal void Convert(string rootElement, string rootNamespace)
    {
        var extensions = new BinaryExtensionConverter(xml, formulas, _rules, styles);
        xml.StartRoot(rootElement, rootNamespace);
        xml.DeclareFontDescent();
        while (reader.Read())
        {
            if (_openList is not null && !BelongsTo(_openList))
                EndList();

            if (reader.Type is BinaryRecordType.BeginUserShViews or BinaryRecordType.BeginUserCsViews)
            {
                SkipCustomViews();
                continue;
            }

            if (_cells.TryConvert(reader) || BinaryFilterConverter.TryConvert(reader, xml) || _rules.TryConvert(reader)
                || extensions.TryConvert(reader))
            {
                continue;
            }

            var record = reader.Record;
            if (!TryConvertLayout(ref record))
                ConvertPart(ref record);
        }

        xml.EndDocument();
    }

    /// <summary>Skips the custom views, whose settings are records of the same types as those of the sheet.</summary>
    private void SkipCustomViews()
    {
        var isInViews = true;
        while (isInViews && reader.Read())
            isInViews = reader.Type is not (BinaryRecordType.EndUserShViews or BinaryRecordType.EndUserCsViews);
    }

    private bool BelongsTo(string list) => reader.Type switch
    {
        BinaryRecordType.HLink => list == "hyperlinks",
        BinaryRecordType.Uid => true,
        BinaryRecordType.RangeProtection or BinaryRecordType.RangeProtectionIso => list == "protectedRanges",
        _ => false,
    };

    private void StartList(string element)
    {
        if (_openList is not null)
            return;

        xml.Start(element);
        _openList = element;
    }

    private void EndList()
    {
        xml.End();
        _openList = null;
    }

    /// <summary>Converts the records before the cells, which say how the sheet is shown.</summary>
    private bool TryConvertLayout(ref BinaryRecord record)
    {
        switch (reader.Type)
        {
            case BinaryRecordType.WsProp:
                ConvertProperties(ref record);
                return true;
            case BinaryRecordType.CsProp:
                ConvertChartSheetProperties(ref record);
                return true;
            case BinaryRecordType.WsDim:
                xml.Start("dimension");
                xml.Attribute("ref", record.Range());
                xml.End();
                return true;
            case BinaryRecordType.BeginWsViews:
                xml.Open("sheetViews", BinaryRecordType.EndWsViews);
                return true;
            case BinaryRecordType.BeginCsViews:
                xml.Open("sheetViews", BinaryRecordType.EndCsViews);
                return true;
            case BinaryRecordType.BeginWsView:
                xml.Open("sheetView", BinaryRecordType.EndWsView);
                WriteView(ref record);
                return true;
            case BinaryRecordType.BeginCsView:
                var isSelected = (record.UInt16() & 1) != 0;
                xml.Start("sheetView");
                xml.Flag("tabSelected", isSelected);
                WriteZoom("zoomScale", record.UInt32(), defaultZoom: 100);
                xml.Attribute("workbookViewId", record.UInt32());
                xml.End();
                return true;
            case BinaryRecordType.Pane:
                ConvertPane(ref record);
                return true;
            case BinaryRecordType.Sel:
                ConvertSelection(ref record);
                return true;
            case BinaryRecordType.WsFmtInfoEx14:
                _defaultDescent = record.UInt16() / TwipsPerPoint;
                return true;
            case BinaryRecordType.WsFmtInfo:
                ConvertFormat(ref record);
                return true;
            case BinaryRecordType.BeginColInfos:
                xml.Open("cols", BinaryRecordType.EndColInfos);
                return true;
            case BinaryRecordType.ColInfo:
                ConvertColumns(ref record);
                return true;
            case BinaryRecordType.EndWsViews or BinaryRecordType.EndCsViews or BinaryRecordType.EndWsView
                or BinaryRecordType.EndColInfos or BinaryRecordType.EndMergeCells or BinaryRecordType.EndRwBrk
                or BinaryRecordType.EndColBrk or BinaryRecordType.EndCellIgnoreECs:
                xml.Close(reader.Type);
                return true;
            default:
                return false;
        }
    }

    /// <summary>Converts the records after the cells.</summary>
    private void ConvertPart(ref BinaryRecord record)
    {
        switch (reader.Type)
        {
            case BinaryRecordType.SheetProtectionIso:
                _hasIsoProtection = true;
                ConvertProtection(ref record, isIso: true);
                break;
            case BinaryRecordType.SheetProtection when !_hasIsoProtection:
                ConvertProtection(ref record, isIso: false);
                break;
            case BinaryRecordType.CsProtection:
                ConvertChartSheetProtection(ref record);
                break;
            case BinaryRecordType.RangeProtectionIso:
                ConvertProtectedRange(ref record, isIso: true);
                break;
            case BinaryRecordType.RangeProtection when _repeatsProtectedRange:
                _repeatsProtectedRange = false;
                break;
            case BinaryRecordType.RangeProtection:
                ConvertProtectedRange(ref record, isIso: false);
                break;
            case BinaryRecordType.BeginMergeCells:
                xml.Open("mergeCells", BinaryRecordType.EndMergeCells);
                xml.Attribute("count", record.UInt32());
                break;
            case BinaryRecordType.MergeCell:
                xml.Start("mergeCell");
                xml.Attribute("ref", record.Range());
                xml.End();
                break;
            case BinaryRecordType.PhoneticInfo:
                var font = record.UInt16();
                BinaryRichText.WritePhoneticProperties(xml, font, record.UInt32(), record.UInt32());
                break;
            case BinaryRecordType.HLink:
                ConvertHyperlink(ref record);
                break;
            case BinaryRecordType.PrintOptions when (record.UInt16() & 0xF) is var options and not 0:
                xml.Start("printOptions");
                xml.Flag("horizontalCentered", (options & 1) != 0);
                xml.Flag("verticalCentered", (options & 2) != 0);
                xml.Flag("headings", (options & 4) != 0);
                xml.Flag("gridLines", (options & 8) != 0);
                xml.End();
                break;
            case BinaryRecordType.Margins:
                ConvertMargins(ref record);
                break;
            case BinaryRecordType.PageSetup:
                ConvertPageSetup(ref record);
                break;
            case BinaryRecordType.BeginHeaderFooter:
                ConvertHeaderFooter(ref record);
                break;
            case BinaryRecordType.BeginRwBrk:
                OpenBreaks("rowBreaks", BinaryRecordType.EndRwBrk, ref record);
                break;
            case BinaryRecordType.BeginColBrk:
                OpenBreaks("colBreaks", BinaryRecordType.EndColBrk, ref record);
                break;
            case BinaryRecordType.Brk:
                ConvertBreak(ref record);
                break;
            case BinaryRecordType.BeginCellIgnoreECs:
                xml.Open("ignoredErrors", BinaryRecordType.EndCellIgnoreECs);
                break;
            case BinaryRecordType.CellIgnoreEC:
                ConvertIgnoredError(ref record);
                break;
            case BinaryRecordType.Drawing:
                ConvertRelationship("drawing", ref record);
                break;
            case BinaryRecordType.LegacyDrawing:
                ConvertRelationship("legacyDrawing", ref record);
                break;
            case BinaryRecordType.LegacyDrawingHF:
                ConvertRelationship("legacyDrawingHF", ref record);
                break;
            case BinaryRecordType.BkHim:
                ConvertRelationship("picture", ref record);
                break;
            case BinaryRecordType.ListPart:
                ConvertTableParts(ref record);
                break;
        }
    }

    private void ConvertProperties(ref BinaryRecord record)
    {
        var flags = record.Byte() | record.Byte() << 8 | record.Byte() << 16;
        var tabColor = BinaryColor.Read(ref record);
        var syncRow = record.UInt32();
        var syncColumn = record.UInt32();
        var codeName = record.NullableText();

        xml.Start("sheetPr");
        xml.Flag("syncHorizontal", (flags & 0x1000) != 0);
        xml.Flag("syncVertical", (flags & 0x2000) != 0);
        if (syncRow < XLHelper.MaxRowNumber && syncColumn < XLHelper.MaxColumnNumber)
            xml.Attribute("syncRef", new Point((int)syncRow + 1, (int)syncColumn + 1).ToString());

        xml.Flag("transitionEvaluation", (flags & 0x4000) != 0);
        xml.Flag("transitionEntry", (flags & 0x8000) != 0);
        xml.Flag("published", (flags & 8) != 0, defaultValue: true);
        if (!string.IsNullOrEmpty(codeName))
            xml.Attribute("codeName", codeName);

        xml.Flag("filterMode", (flags & 0x10000) != 0);
        xml.Flag("enableFormatConditionsCalculation", (flags & 0x20000) != 0, defaultValue: true);
        if (!tabColor.IsAutomatic)
            tabColor.Write(xml, "tabColor");

        var outline = (AppliesStyles: (flags & 0x20) != 0, Below: (flags & 0x40) != 0, Right: (flags & 0x80) != 0,
            Symbols: (flags & 0x400) != 0);
        if (outline != (false, true, true, true))
        {
            xml.Start("outlinePr");
            xml.Flag("applyStyles", outline.AppliesStyles);
            xml.Flag("summaryBelow", outline.Below, defaultValue: true);
            xml.Flag("summaryRight", outline.Right, defaultValue: true);
            xml.Flag("showOutlineSymbols", outline.Symbols, defaultValue: true);
            xml.End();
        }

        var hasAutomaticBreaks = (flags & 1) != 0;
        var fitsToPage = (flags & 0x100) != 0;
        if (!hasAutomaticBreaks || fitsToPage)
        {
            xml.Start("pageSetUpPr");
            xml.Flag("autoPageBreaks", hasAutomaticBreaks, defaultValue: true);
            xml.Flag("fitToPage", fitsToPage);
            xml.End();
        }

        xml.End();
    }

    private void ConvertChartSheetProperties(ref BinaryRecord record)
    {
        var flags = record.UInt16();
        var tabColor = BinaryColor.Read(ref record);
        var codeName = record.NullableText();
        xml.Start("sheetPr");
        xml.Flag("published", (flags & 1) != 0, defaultValue: true);
        if (!string.IsNullOrEmpty(codeName))
            xml.Attribute("codeName", codeName);
        if (!tabColor.IsAutomatic)
            tabColor.Write(xml, "tabColor");

        xml.End();
    }

    private void WriteView(ref BinaryRecord record)
    {
        const int automaticColor = 64;
        var flags = record.UInt16();
        var view = record.UInt32();
        var topLeft = record.Cell();
        var gridColor = record.Byte();
        _ = record.Bytes(3);
        xml.Flag("windowProtection", (flags & 1) != 0);
        xml.Flag("showFormulas", (flags & 2) != 0);
        xml.Flag("showGridLines", (flags & 4) != 0, defaultValue: true);
        xml.Flag("showRowColHeaders", (flags & 8) != 0, defaultValue: true);
        xml.Flag("showZeros", (flags & 0x10) != 0, defaultValue: true);
        xml.Flag("rightToLeft", (flags & 0x20) != 0);
        xml.Flag("tabSelected", (flags & 0x40) != 0);
        xml.Flag("showRuler", (flags & 0x80) != 0, defaultValue: true);
        xml.Flag("showOutlineSymbols", (flags & 0x100) != 0, defaultValue: true);
        xml.Flag("defaultGridColor", (flags & 0x200) != 0, defaultValue: true);
        xml.Flag("showWhiteSpace", (flags & 0x400) == 0, defaultValue: true);
        if (view != 0)
            xml.Attribute("view", BinaryXmlWriter.NameOf(Views, view));
        if (topLeft != new Point(1, 1))
            xml.Attribute("topLeftCell", topLeft.ToString());
        if (gridColor != automaticColor)
            xml.Attribute("colorId", gridColor);

        WriteZoom("zoomScale", record.UInt16(), defaultZoom: 100);
        WriteZoom("zoomScaleNormal", record.UInt16());
        WriteZoom("zoomScaleSheetLayoutView", record.UInt16());
        WriteZoom("zoomScalePageLayoutView", record.UInt16());
        xml.Attribute("workbookViewId", record.UInt32());
    }

    private void WriteZoom(string name, uint zoom, uint defaultZoom = 0)
    {
        if (zoom != 0 && zoom != defaultZoom)
            xml.Attribute(name, zoom);
    }

    private void ConvertPane(ref BinaryRecord record)
    {
        var horizontal = record.Double();
        var vertical = record.Double();
        var topLeft = record.Cell();
        var active = record.UInt32();
        var flags = record.Byte();
        xml.Start("pane");
        if (horizontal > 0)
            xml.Attribute("xSplit", horizontal);
        if (vertical > 0)
            xml.Attribute("ySplit", vertical);

        xml.Attribute("topLeftCell", topLeft.ToString());
        xml.Attribute("activePane", BinaryXmlWriter.NameOf(Panes, active));
        if ((flags & 1) != 0)
            xml.Attribute("state", (flags & 2) != 0 ? "frozen" : "frozenSplit");

        xml.End();
    }

    private void ConvertSelection(ref BinaryRecord record)
    {
        const int topLeftPane = 3;
        var pane = record.UInt32();
        var active = record.Cell();
        var activeRange = record.UInt32();
        var ranges = record.Ranges();
        xml.Start("selection");
        if (pane != topLeftPane)
            xml.Attribute("pane", BinaryXmlWriter.NameOf(Panes, pane));

        xml.Attribute("activeCell", active.ToString());
        if (activeRange != 0)
            xml.Attribute("activeCellId", activeRange);
        if (ranges.Length > 0)
            xml.Attribute("sqref", ranges);

        xml.End();
    }

    private void ConvertFormat(ref BinaryRecord record)
    {
        const uint noWidth = 0xFFFFFFFF;
        const int defaultCharacters = 8;
        var width = record.UInt32();
        var characters = record.UInt16();
        _cells.DefaultRowHeight = record.UInt16();
        var flags = record.UInt16();
        var rowLevel = record.Byte();
        var columnLevel = record.Byte();
        xml.Start("sheetFormatPr");
        if (characters != defaultCharacters)
            xml.Attribute("baseColWidth", characters);
        if (width != noWidth)
            xml.Attribute("defaultColWidth", width / WidthsPerCharacter);

        xml.Attribute("defaultRowHeight", _cells.DefaultRowHeight / TwipsPerPoint);
        xml.Flag("customHeight", (flags & 1) != 0);
        xml.Flag("zeroHeight", (flags & 2) != 0);
        xml.Flag("thickTop", (flags & 4) != 0);
        xml.Flag("thickBottom", (flags & 8) != 0);
        if (rowLevel != 0)
            xml.Attribute("outlineLevelRow", rowLevel);
        if (columnLevel != 0)
            xml.Attribute("outlineLevelCol", columnLevel);
        if (_defaultDescent is { } descent)
            xml.FontDescent(descent);

        xml.End();
    }

    private void ConvertColumns(ref BinaryRecord record)
    {
        var first = record.UInt32();
        var last = record.UInt32();
        if (first > last || last >= XLHelper.MaxColumnNumber)
            throw record.Malformed("it holds columns outside the sheet");

        var width = record.UInt32();
        var style = record.UInt32();
        var flags = record.UInt16();
        xml.Start("col");
        xml.Attribute("min", first + 1);
        xml.Attribute("max", last + 1);
        xml.Attribute("width", width / WidthsPerCharacter);
        if (style != 0)
            xml.Attribute("style", style);

        xml.Flag("hidden", (flags & 1) != 0);
        xml.Flag("bestFit", (flags & 4) != 0);
        xml.Flag("customWidth", (flags & 2) != 0);
        xml.Flag("phonetic", (flags & 8) != 0);
        var level = (flags >> 8) & 7;
        if (level != 0)
            xml.Attribute("outlineLevel", level);

        xml.Flag("collapsed", (flags & 0x1000) != 0);
        xml.End();
    }

    private void ConvertProtection(ref BinaryRecord record, bool isIso)
    {
        var spinCount = isIso ? record.UInt32() : 0;
        var password = isIso ? (ushort)0 : record.UInt16();
        var isLocked = record.Boolean32();
        Span<bool> isAllowed = stackalloc bool[ProtectedActions.Length];
        for (var i = 0; i < isAllowed.Length; i++)
            isAllowed[i] = record.Boolean32();

        // The record of a sheet that is not protected lists what it would allow. It says nothing then
        // unless objects or scenarios are locked.
        if (!isLocked && isAllowed[0] && isAllowed[1])
            return;

        xml.Start("sheetProtection");
        if (isIso)
            BinaryWorkbookPart.WritePasswordHash(ref record, xml, spinCount);
        else if (password != 0)
            xml.Attribute("password", password.ToString("X4", CultureInfo.InvariantCulture));

        xml.Flag("sheet", isLocked);
        for (var i = 0; i < isAllowed.Length; i++)
            xml.Flag(ProtectedActions[i].Name, !isAllowed[i], ProtectedActions[i].IsLockedByDefault);

        xml.End();
    }

    private void ConvertChartSheetProtection(ref BinaryRecord record)
    {
        var password = record.UInt16();
        xml.Start("sheetProtection");
        if (password != 0)
            xml.Attribute("password", password.ToString("X4", CultureInfo.InvariantCulture));

        xml.Flag("content", record.Boolean32());
        xml.Flag("objects", record.Boolean32());
        xml.End();
    }

    private void ConvertProtectedRange(ref BinaryRecord record, bool isIso)
    {
        StartList("protectedRanges");
        var spinCount = isIso ? record.UInt32() : 0;
        var password = isIso ? (ushort)0 : record.UInt16();
        var ranges = record.Ranges();
        var title = record.Text();
        _ = record.Bytes(record.UInt32());
        xml.Start("protectedRange");
        if (isIso)
            BinaryWorkbookPart.WritePasswordHash(ref record, xml, spinCount);
        else if (password != 0)
            xml.Attribute("password", password.ToString("X4", CultureInfo.InvariantCulture));

        xml.Attribute("sqref", ranges);
        xml.Attribute("name", title);
        xml.End();
        _repeatsProtectedRange = isIso;
    }

    private void ConvertHyperlink(ref BinaryRecord record)
    {
        StartList("hyperlinks");
        xml.Start("hyperlink");
        xml.Attribute("ref", record.Range());
        if (relationships.Find(record.NullableText()) is { } id)
            xml.RelationshipId(id);

        WriteText("location", record.NullableText());
        WriteText("tooltip", record.NullableText());
        WriteText("display", record.NullableText());
        xml.End();

        void WriteText(string name, string? text)
        {
            if (!string.IsNullOrEmpty(text))
                xml.Attribute(name, text);
        }
    }

    private void ConvertMargins(ref BinaryRecord record)
    {
        xml.Start("pageMargins");
        foreach (var side in new[] { "left", "right", "top", "bottom", "header", "footer" })
            xml.Attribute(side, record.Double());

        xml.End();
    }

    private void ConvertPageSetup(ref BinaryRecord record)
    {
        const int letter = 1;
        var paper = record.UInt32();
        var scale = record.UInt32();
        var horizontalDpi = record.UInt32();
        var verticalDpi = record.UInt32();
        var copies = record.UInt32();
        var firstPage = record.Int32();
        var fitToWidth = record.UInt32();
        var fitToHeight = record.UInt32();
        var flags = record.UInt16();
        xml.Start("pageSetup");
        WriteUnless(letter, "paperSize", paper);

        const int fullScale = 100;
        if (scale is not (0 or fullScale))
            xml.Attribute("scale", scale);

        WriteUnless(1, "firstPageNumber", firstPage);
        WriteUnless(1, "fitToWidth", fitToWidth);
        WriteUnless(1, "fitToHeight", fitToHeight);
        if ((flags & 1) != 0)
            xml.Attribute("pageOrder", "overThenDown");

        var hasOrientation = (flags & 0x40) == 0;
        if (hasOrientation)
            xml.Attribute("orientation", (flags & 2) != 0 ? "landscape" : "portrait");

        xml.Flag("blackAndWhite", (flags & 8) != 0);
        xml.Flag("draft", (flags & 0x10) != 0);
        if ((flags & 0x20) != 0)
            xml.Attribute("cellComments", (flags & 0x100) != 0 ? "atEnd" : "asDisplayed");

        xml.Flag("useFirstPageNumber", (flags & 0x80) != 0);
        var errors = (flags >> 9) & 3;
        if (errors != 0)
            xml.Attribute("errors", PageErrors[errors]);

        xml.Attribute("horizontalDpi", horizontalDpi);
        xml.Attribute("verticalDpi", verticalDpi);
        if (copies > 1)
            xml.Attribute("copies", copies);
        if (relationships.Find(record.NullableText()) is { } id)
            xml.RelationshipId(id);

        xml.End();

        void WriteUnless(long defaultValue, string name, long value)
        {
            if (value != defaultValue)
                xml.Attribute(name, value);
        }
    }

    private void ConvertHeaderFooter(ref BinaryRecord record)
    {
        var flags = record.UInt16();
        xml.Start("headerFooter");
        xml.Flag("differentOddEven", (flags & 1) != 0);
        xml.Flag("differentFirst", (flags & 2) != 0);
        xml.Flag("scaleWithDoc", (flags & 4) != 0, defaultValue: true);
        xml.Flag("alignWithMargins", (flags & 8) != 0, defaultValue: true);
        foreach (var element in new[] { "oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter" })
        {
            if (record.NullableText() is { Length: > 0 } text)
                xml.Element(element, text);
        }

        xml.End();
    }

    private void OpenBreaks(string element, int endRecord, ref BinaryRecord record)
    {
        xml.Open(element, endRecord);
        xml.Attribute("count", record.UInt32());
        xml.Attribute("manualBreakCount", record.UInt32());
    }

    private void ConvertBreak(ref BinaryRecord record)
    {
        xml.Start("brk");
        xml.Attribute("id", record.UInt32());
        var min = record.UInt32();
        if (min != 0)
            xml.Attribute("min", min);

        xml.Attribute("max", record.UInt32());
        xml.Flag("man", record.Boolean32());
        xml.Flag("pt", record.Boolean32());
        xml.End();
    }

    private void ConvertIgnoredError(ref BinaryRecord record)
    {
        var flags = record.UInt32();
        var ranges = record.Ranges();
        xml.Start("ignoredError");
        xml.Attribute("sqref", ranges);
        for (var i = 0; i < IgnoredErrors.Length; i++)
            xml.Flag(IgnoredErrors[i], (flags >> i & 1) != 0);

        xml.End();
    }

    private void ConvertRelationship(string element, ref BinaryRecord record)
    {
        if (relationships.Find(record.Text()) is not { } id)
            return;

        xml.Start(element);
        xml.RelationshipId(id);
        xml.End();
    }

    private void ConvertTableParts(ref BinaryRecord record)
    {
        var ids = new List<string>();
        do
        {
            record = reader.Record;
            if (reader.Type == BinaryRecordType.ListPart && relationships.Find(record.Text()) is { } id)
                ids.Add(id);
        } while (reader.Read() && reader.Type != BinaryRecordType.EndListParts);

        if (ids.Count == 0)
            return;

        xml.Start("tableParts");
        xml.Attribute("count", ids.Count);
        foreach (var id in ids)
        {
            xml.Start("tablePart");
            xml.RelationshipId(id);
            xml.End();
        }

        xml.End();
    }
}
