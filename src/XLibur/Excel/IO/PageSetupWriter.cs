using System;
using System.Collections.Generic;
using System.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using XLibur.Excel.ContentManagers;
using XLibur.Utils;
using static XLibur.Excel.XLWorkbook;
using Hyperlink = DocumentFormat.OpenXml.Spreadsheet.Hyperlink;
using Break = DocumentFormat.OpenXml.Spreadsheet.Break;

namespace XLibur.Excel.IO;

internal static class PageSetupWriter
{
    internal static void WriteHyperlinks(
        Worksheet worksheet,
        XLWorksheetContentManager cm,
        XLWorksheet xlWorksheet,
        WorksheetPart worksheetPart,
        SaveContext context)
    {
        var relToRemove = worksheetPart.HyperlinkRelationships.ToList();
        relToRemove.ForEach(worksheetPart.DeleteReferenceRelationship);
        if (!xlWorksheet.Hyperlinks.Any())
        {
            worksheet.RemoveAllChildren<Hyperlinks>();
            cm.SetElement(XLWorksheetContents.Hyperlinks, null);
            return;
        }

        if (!worksheet.Elements<Hyperlinks>().Any())
        {
            var previousElement = cm.GetPreviousElementFor(XLWorksheetContents.Hyperlinks);
            worksheet.InsertAfter(new Hyperlinks(), previousElement);
        }

        var hyperlinks = worksheet.Elements<Hyperlinks>().First();
        cm.SetElement(XLWorksheetContents.Hyperlinks, hyperlinks);
        hyperlinks.RemoveAllChildren<Hyperlink>();

        // IDs of the relationships the part still holds. A kept hyperlink ID is only reused when it
        // is free here: another hyperlink may already have claimed it (two cells loaded from one
        // range), or the hyperlink may have moved from another sheet whose part numbered its own.
        var usedRelIds = new HashSet<string>(StringComparer.Ordinal);
        usedRelIds.UnionWith(worksheetPart.Parts.Select(p => p.RelationshipId));
        usedRelIds.UnionWith(worksheetPart.ExternalRelationships.Select(r => r.Id));
        usedRelIds.UnionWith(worksheetPart.DataPartReferenceRelationships.Select(r => r.Id));
        foreach (var hl in xlWorksheet.Hyperlinks)
            hyperlinks.AppendChild(CreateHyperlink(hl, worksheetPart, context, usedRelIds));
    }

    private static Hyperlink CreateHyperlink(XLHyperlink hl, WorksheetPart worksheetPart, SaveContext context,
        HashSet<string> usedRelIds)
    {
        Hyperlink hyperlink;
        if (hl.IsExternal)
        {
            var rId = hl.RelId;
            if (rId is not null && usedRelIds.Add(rId))
                context.RelIdGenerator.Reserve(RelType.Workbook, rId);
            else
            {
                rId = context.RelIdGenerator.GetNext(RelType.Workbook);
                usedRelIds.Add(rId);
            }

            hyperlink = new Hyperlink { Reference = hl.Cell!.Address.ToString(), Id = rId };
            if (hl.Display is not null)
                hyperlink.Display = XmlEncoder.EncodeString(hl.Display);
            var address = hl.ExternalAddress!;
            if (address.GetType() != typeof(Uri))
                context.WroteStandIn = true;

            worksheetPart.AddHyperlinkRelationship(XmlEncoder.PercentEncodeInvalidCharacters(address), true, rId);
            hl.RelId = rId;
        }
        else
        {
            hyperlink = new Hyperlink
            {
                Reference = hl.Cell!.Address.ToString(),
                Location = XmlEncoder.EncodeString(hl.InternalAddress),
                Display = XmlEncoder.EncodeString(hl.Cell.GetFormattedString())
            };
        }

        if (!string.IsNullOrWhiteSpace(hl.Tooltip))
            hyperlink.Tooltip = XmlEncoder.EncodeString(hl.Tooltip);
        return hyperlink;
    }

    internal static void WritePrintOptions(
        Worksheet worksheet,
        XLWorksheetContentManager cm,
        XLWorksheet xlWorksheet)
    {
        var printOptions = worksheet.Elements<PrintOptions>().FirstOrDefault();
        var loadedEmpty = printOptions is not null && SchemaDefault.IsEmpty(printOptions);
        printOptions ??= new PrintOptions();

        var pageSetup = xlWorksheet.PageSetup;
        printOptions.HorizontalCentered = SchemaDefault.Bool(printOptions.HorizontalCentered, pageSetup.CenterHorizontally, false);
        printOptions.VerticalCentered = SchemaDefault.Bool(printOptions.VerticalCentered, pageSetup.CenterVertically, false);
        printOptions.Headings = SchemaDefault.Bool(printOptions.Headings, pageSetup.ShowRowAndColumnHeadings, false);
        printOptions.GridLines = SchemaDefault.Bool(printOptions.GridLines, pageSetup.ShowGridlines, false);

        SchemaDefault.Place(worksheet, cm, XLWorksheetContents.PrintOptions, printOptions, loadedEmpty);
    }

    internal static void WritePageMargins(
        Worksheet worksheet,
        XLWorksheetContentManager cm,
        XLWorksheet xlWorksheet)
    {
        if (!worksheet.Elements<PageMargins>().Any())
        {
            var previousElement = cm.GetPreviousElementFor(XLWorksheetContents.PageMargins);
            worksheet.InsertAfter(new PageMargins(), previousElement);
        }

        var pageMargins = worksheet.Elements<PageMargins>().First();
        cm.SetElement(XLWorksheetContents.PageMargins, pageMargins);
        var margins = xlWorksheet.PageSetup.Margins;
        pageMargins.Left = SchemaDefault.Double(pageMargins.Left, margins.Left);
        pageMargins.Right = SchemaDefault.Double(pageMargins.Right, margins.Right);
        pageMargins.Top = SchemaDefault.Double(pageMargins.Top, margins.Top);
        pageMargins.Bottom = SchemaDefault.Double(pageMargins.Bottom, margins.Bottom);
        pageMargins.Header = SchemaDefault.Double(pageMargins.Header, margins.Header);
        pageMargins.Footer = SchemaDefault.Double(pageMargins.Footer, margins.Footer);
    }

    internal static void WritePageSetup(
        Worksheet worksheet,
        XLWorksheetContentManager cm,
        XLWorksheet xlWorksheet)
    {
        var pageSetup = worksheet.Elements<PageSetup>().FirstOrDefault();
        var loadedEmpty = pageSetup is not null && SchemaDefault.IsEmpty(pageSetup);
        pageSetup ??= new PageSetup();

        SetPageSetupBasicProperties(pageSetup, xlWorksheet);
        SetPageSetupDpiAndScale(pageSetup, xlWorksheet);

        // For some reason some Excel files already contains pageSetup.Copies = 0
        // The validation fails for this
        // Let's remove the attribute of that's the case.
        if ((pageSetup.Copies ?? 0) <= 0)
            pageSetup.Copies = null;

        SchemaDefault.Place(worksheet, cm, XLWorksheetContents.PageSetup, pageSetup, loadedEmpty);
    }

    private static void SetPageSetupBasicProperties(PageSetup pageSetup, XLWorksheet xlWorksheet)
    {
        var model = xlWorksheet.PageSetup;
        pageSetup.Orientation = SchemaDefault.Enum(pageSetup.Orientation, model.PageOrientation.ToOpenXml(), OrientationValues.Default);
        pageSetup.PaperSize = SchemaDefault.UInt(pageSetup.PaperSize, (uint)model.PaperSize, 1);
        pageSetup.BlackAndWhite = SchemaDefault.Bool(pageSetup.BlackAndWhite, model.BlackAndWhite, false);
        pageSetup.Draft = SchemaDefault.Bool(pageSetup.Draft, model.DraftQuality, false);
        pageSetup.PageOrder = SchemaDefault.Enum(pageSetup.PageOrder, model.PageOrder.ToOpenXml(), PageOrderValues.DownThenOver);
        pageSetup.CellComments = SchemaDefault.Enum(pageSetup.CellComments, model.ShowComments.ToOpenXml(), CellCommentsValues.None);
        pageSetup.Errors = SchemaDefault.Enum(pageSetup.Errors, model.PrintErrorValue.ToOpenXml(), PrintErrorValues.Displayed);

        if (model.FirstPageNumber.HasValue)
        {
            // Negative first page numbers are written as uint, e.g. -1 is 4294967295.
            pageSetup.FirstPageNumber = UInt32Value.FromUInt32((uint)model.FirstPageNumber.Value);
            pageSetup.UseFirstPageNumber = true;
        }
        else if (pageSetup.UseFirstPageNumber is { HasValue: true, Value: true })
        {
            pageSetup.FirstPageNumber = null;
            pageSetup.UseFirstPageNumber = null;
        }

        // Otherwise the number is not used, and whatever the file had stays as it was.
    }

    /// <summary>
    /// A resolution is written when it is positive. The load reads one past <see cref="int.MaxValue"/>,
    /// such as the <c>4294967294</c> some files have, as a negative number, and the file's value
    /// stays while the model holds what it was read as (#722). A 0 is still left out: the schema
    /// does not allow it.
    /// </summary>
    private static UInt32Value? Dpi(UInt32Value? loaded, int dpi)
    {
        if (loaded is { HasValue: true, Value: > 0 } && unchecked((int)loaded.Value) == dpi)
            return loaded;

        return dpi > 0 ? (uint)dpi : null;
    }

    private static void SetPageSetupDpiAndScale(PageSetup pageSetup, XLWorksheet xlWorksheet)
    {
        pageSetup.HorizontalDpi = Dpi(pageSetup.HorizontalDpi, xlWorksheet.PageSetup.HorizontalDpi);
        pageSetup.VerticalDpi = Dpi(pageSetup.VerticalDpi, xlWorksheet.PageSetup.VerticalDpi);

        if (xlWorksheet.PageSetup.Scale > 0)
        {
            pageSetup.Scale = SchemaDefault.UInt(pageSetup.Scale, (uint)xlWorksheet.PageSetup.Scale, 100);
            pageSetup.FitToWidth = null;
            pageSetup.FitToHeight = null;
        }
        else
        {
            // A sheet fitted to pages keeps the scale the file had, as Excel keeps it for when the
            // fit is turned off. The load reads it and lets the fit win, as it did before (#722).
            var fitsToPages = xlWorksheet.PageSetup.PagesWide > 0 || xlWorksheet.PageSetup.PagesTall > 0;
            pageSetup.Scale = fitsToPages ? pageSetup.Scale : null;

            if (xlWorksheet.PageSetup.PagesWide >= 0 && xlWorksheet.PageSetup.PagesWide != 1)
                pageSetup.FitToWidth = (uint)xlWorksheet.PageSetup.PagesWide;

            if (xlWorksheet.PageSetup.PagesTall >= 0 && xlWorksheet.PageSetup.PagesTall != 1)
                pageSetup.FitToHeight = (uint)xlWorksheet.PageSetup.PagesTall;
        }
    }

    internal static void WriteHeaderFooter(
        Worksheet worksheet,
        XLWorksheetContentManager cm,
        XLWorksheet xlWorksheet)
    {
        var headerFooter = worksheet.Elements<HeaderFooter>().FirstOrDefault();
        var loadedEmpty = headerFooter is not null && SchemaDefault.IsEmpty(headerFooter);
        if (headerFooter == null)
            headerFooter = new HeaderFooter();
        else
            worksheet.RemoveAllChildren<HeaderFooter>();

        var pageSetup = xlWorksheet.PageSetup;
        if (((XLHeaderFooter)pageSetup.Header).Changed || ((XLHeaderFooter)pageSetup.Footer).Changed)
        {
            headerFooter.RemoveAllChildren();

            headerFooter.ScaleWithDoc = SchemaDefault.Bool(headerFooter.ScaleWithDoc, pageSetup.ScaleHFWithDocument, true);
            headerFooter.AlignWithMargins = SchemaDefault.Bool(headerFooter.AlignWithMargins, pageSetup.AlignHFWithMargins, true);
            headerFooter.DifferentFirst = SchemaDefault.Bool(headerFooter.DifferentFirst, pageSetup.DifferentFirstPageOnHF, false);
            headerFooter.DifferentOddEven = SchemaDefault.Bool(headerFooter.DifferentOddEven, pageSetup.DifferentOddEvenPagesOnHF, false);

            // Excel writes a header or footer only when it has text.
            AppendText(headerFooter, pageSetup.Header.GetText(XLHFOccurrence.OddPages), t => new OddHeader(t));
            AppendText(headerFooter, pageSetup.Footer.GetText(XLHFOccurrence.OddPages), t => new OddFooter(t));
            AppendText(headerFooter, pageSetup.Header.GetText(XLHFOccurrence.EvenPages), t => new EvenHeader(t));
            AppendText(headerFooter, pageSetup.Footer.GetText(XLHFOccurrence.EvenPages), t => new EvenFooter(t));
            AppendText(headerFooter, pageSetup.Header.GetText(XLHFOccurrence.FirstPage), t => new FirstHeader(t));
            AppendText(headerFooter, pageSetup.Footer.GetText(XLHFOccurrence.FirstPage), t => new FirstFooter(t));
        }

        SchemaDefault.Place(worksheet, cm, XLWorksheetContents.HeaderFooter, headerFooter, loadedEmpty);
        return;

        static void AppendText(HeaderFooter headerFooter, string text, Func<string, OpenXmlElement> create)
        {
            if (!string.IsNullOrEmpty(text))
                headerFooter.AppendChild(create(XmlEncoder.EncodeString(text)));
        }
    }

    internal static void WriteRowBreaks(
        Worksheet worksheet,
        XLWorksheetContentManager cm,
        XLWorksheet xlWorksheet)
    {
        var rowBreakCount = xlWorksheet.PageSetup.RowBreaks.Count;
        if (rowBreakCount > 0)
        {
            if (!worksheet.Elements<RowBreaks>().Any())
            {
                var previousElement = cm.GetPreviousElementFor(XLWorksheetContents.RowBreaks);
                worksheet.InsertAfter(new RowBreaks(), previousElement);
            }

            var rowBreaks = worksheet.Elements<RowBreaks>().First();

            var existingBreaks = rowBreaks.ChildElements.OfType<Break>().ToArray();
            var rowBreaksToDelete = existingBreaks
                .Where(rb => rb.Id?.Value is null ||
                             !xlWorksheet.PageSetup.RowBreaks.Contains((int)rb.Id.Value))
                .ToList();

            foreach (var rb in rowBreaksToDelete)
            {
                rowBreaks.RemoveChild(rb);
            }

            var rowBreaksToAdd = xlWorksheet.PageSetup.RowBreaks
                .Where(xlRb => !existingBreaks.Any(rb => rb.Id?.HasValue == true && rb.Id.Value == xlRb));

            rowBreaks.Count = (uint)rowBreakCount;
            rowBreaks.ManualBreakCount = (uint)rowBreakCount;
            // brk@max on a row (horizontal) break is a COLUMN extent — how far the
            // break spans across columns — not a row index. Excel writes the full
            // sheet width (0-based XFD = 16383). Writing a row count here (e.g. the
            // 1048576-row sheet extent) makes Excel render a bogus scrollbar.
            // See ClosedXML issue #2842.
            const uint lastColumn = XLHelper.MaxColumnNumber - 1;
            foreach (var break1 in rowBreaksToAdd.Select(rb => new Break
            {
                Id = (uint)rb,
                Max = lastColumn,
                ManualPageBreak = true
            }))
                rowBreaks.AppendChild(break1);
            cm.SetElement(XLWorksheetContents.RowBreaks, rowBreaks);
        }
        else
        {
            worksheet.RemoveAllChildren<RowBreaks>();
            cm.SetElement(XLWorksheetContents.RowBreaks, null);
        }
    }

    internal static void WriteColumnBreaks(
        Worksheet worksheet,
        XLWorksheetContentManager cm,
        XLWorksheet xlWorksheet)
    {
        var columnBreakCount = xlWorksheet.PageSetup.ColumnBreaks.Count;
        if (columnBreakCount > 0)
        {
            if (!worksheet.Elements<ColumnBreaks>().Any())
            {
                var previousElement = cm.GetPreviousElementFor(XLWorksheetContents.ColumnBreaks);
                worksheet.InsertAfter(new ColumnBreaks(), previousElement);
            }

            var columnBreaks = worksheet.Elements<ColumnBreaks>().First();

            var existingBreaks = columnBreaks.ChildElements.OfType<Break>().ToArray();
            var columnBreaksToDelete = existingBreaks
                .Where(cb => cb.Id?.Value is null ||
                             !xlWorksheet.PageSetup.ColumnBreaks.Contains((int)cb.Id.Value))
                .ToList();

            foreach (var rb in columnBreaksToDelete)
            {
                columnBreaks.RemoveChild(rb);
            }

            var columnBreaksToAdd = xlWorksheet.PageSetup.ColumnBreaks
                .Where(xlCb => !existingBreaks.Any(cb => cb.Id?.HasValue == true && cb.Id.Value == xlCb));

            columnBreaks.Count = (uint)columnBreakCount;
            columnBreaks.ManualBreakCount = (uint)columnBreakCount;
            // brk@max on a column (vertical) break is a ROW extent — how far the
            // break spans down rows — not a column index. Excel writes the full
            // sheet height (0-based row 1048575). See ClosedXML issue #2842.
            const uint lastRow = XLHelper.MaxRowNumber - 1;
            foreach (var break1 in columnBreaksToAdd.Select(cb => new Break
            {
                Id = (uint)cb,
                Max = lastRow,
                ManualPageBreak = true
            }))
                columnBreaks.AppendChild(break1);
            cm.SetElement(XLWorksheetContents.ColumnBreaks, columnBreaks);
        }
        else
        {
            worksheet.RemoveAllChildren<ColumnBreaks>();
            cm.SetElement(XLWorksheetContents.ColumnBreaks, null);
        }
    }
}
