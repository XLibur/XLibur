using System;
using System.IO;
using System.Linq;
using System.Text;
using System.Xml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Vml.Office;
using DocumentFormat.OpenXml.Vml.Spreadsheet;
using XLibur.Extensions;
using XLibur.Graphics;
using XLibur.Utils;
using Anchor = DocumentFormat.OpenXml.Vml.Spreadsheet.Anchor;
using Locked = DocumentFormat.OpenXml.Vml.Spreadsheet.Locked;
using Vml = DocumentFormat.OpenXml.Vml;

namespace XLibur.Excel.IO;

internal static class VmlDrawingPartWriter
{
    // VML spells its booleans with a leading capital.
    private const string VmlFalse = "False";

    // Generates content of vmlDrawingPart1.
    internal static bool GenerateContent(VmlDrawingPart vmlDrawingPart, XLWorksheet xlWorksheet)
    {
        using var ms = new MemoryStream();
        using var stream = vmlDrawingPart.GetStream(FileMode.OpenOrCreate);
        XLWorkbook.CopyStream(stream, ms);
        stream.SetLength(0);
        stream.Position = 0;
        var writer = VmlXmlWriter(stream);

        writer.WriteStartElement("xml");

        // https://docs.microsoft.com/en-us/dotnet/api/documentformat.openxml.vml.shapetype?view=openxml-2.8.1#remarks
        // This element defines a shape template that can be used to create other shapes.
        // Shapetype is identical to the shape element(§14.1.2.19) except it cannot reference another shapetype element.
        // The type attribute shall not be used with shapetype.
        // Attributes defined in the shape override any that appear in the shapetype positioning attributes
        // (such as top, width, z-index, rotation, flip) are not passed to a shape from a shapetype.
        // To use this element, create a shapetype with a specific id attribute.
        // Then create a shape and reference the shapetype's id using the type attribute.
        new Vml.Shapetype(
                new Vml.Stroke { JoinStyle = Vml.StrokeJoinStyleValues.Miter },
                new Vml.Path { AllowGradientShape = true, ConnectionPointType = ConnectValues.Rectangle }
            )
        {
            Id = XLConstants.Comment.ShapeTypeId,
            CoordinateSize = "21600,21600",
            OptionalNumber = 202,
            EdgePath = "m,l,21600r21600,l21600,xe",
        }
            .WriteTo(writer);

        var hasAnyVmlElements = false;

        // Threads get a shape too: Excel draws the fallback note, and a note without VML is invisible.
        foreach (var entry in CommentWriteSource.Collect(xlWorksheet))
        {
            GenerateCommentShape(entry.Cell, entry.Comment).WriteTo(writer);
            hasAnyVmlElements = true;
        }

        if (ms.Length > 0)
        {
            ms.Position = 0;
            var xdoc = XDocumentExtensions.Load(ms)!;
            xdoc.Root!.Elements().ForEach(e => writer.WriteRaw(e.ToString()));
            hasAnyVmlElements |= xdoc.Root.HasElements;
        }

        writer.WriteEndElement();
        writer.Flush();
        writer.Close();

        return hasAnyVmlElements;
    }

    /// <summary>
    /// A writer for a VML drawing part: UTF-8 without a byte order mark and without an XML
    /// declaration, which is what Excel writes. It stays an <see cref="XmlTextWriter"/> rather than
    /// a <see cref="PartXmlWriter"/> so that, apart from the BOM, the output is unchanged.
    /// </summary>
    internal static XmlTextWriter VmlXmlWriter(Stream stream) => new(stream, XLHelper.NoBomUTF8);

    // VML Shape for Comment
    private static Vml.Shape GenerateCommentShape(XLCell c, XLComment comment)
    {
        var rowNumber = c.Address.RowNumber;
        var columnNumber = c.Address.ColumnNumber;

        // Unique per cell (workbook?), e.g.: "_x0000_s1026"
        var shapeId = string.Concat("_x0000_s", comment.ShapeId);

        var (effectiveWidth, effectiveHeight) = EffectiveSize(c, comment);
        var computed = GetAnchor(c, comment, effectiveWidth, effectiveHeight);
        var anchor = new Anchor
        {
            Text = comment.LoadedAnchor is { } loaded && loaded.Computed == computed ? loaded.FromFile : computed
        };
        var textBox = GetTextBox(comment.Style);
        var fill = new Vml.Fill { Color2 = string.Concat("#", comment.Style.ColorsAndLines.FillColor.Color.ToHex().AsSpan(2)) };
        if (comment.Style.ColorsAndLines.FillTransparency < 1)
            fill.Opacity =
                Math.Round(Convert.ToDouble(comment.Style.ColorsAndLines.FillTransparency), 2).ToInvariantString();
        var stroke = GetStroke(comment);
        var shape = new Vml.Shape(
            fill,
            stroke,
            new Vml.Shadow { On = true, Color = "black", Obscured = true },
            new Vml.Path { ConnectionPointType = ConnectValues.None },
            textBox,
            new ClientData(
                    new MoveWithCells(comment.Anchor == XLDrawingAnchor.Absolute
                        ? "True"
                        : VmlFalse), // Counterintuitive
                    new ResizeWithCells(comment.Anchor == XLDrawingAnchor.MoveAndSizeWithCells
                        ? VmlFalse
                        : "True"), // Counterintuitive
                    anchor,
                    new HorizontalTextAlignment(comment.Style.Alignment.Horizontal.ToString().ToCamel()),
                    new VerticalTextAlignment(comment.Style.Alignment.Vertical.ToString().ToCamel()),
                    new AutoFill(VmlFalse),
                    new CommentRowTarget { Text = (rowNumber - 1).ToInvariantString() },
                    new CommentColumnTarget { Text = (columnNumber - 1).ToInvariantString() },
                    new Locked(comment.Style.Protection.Locked ? "True" : VmlFalse),
                    new LockText(comment.Style.Protection.LockText ? "True" : VmlFalse),
                    new Visible(comment.Visible ? "True" : VmlFalse)
                )
            { ObjectType = ObjectValues.Note }
        )
        {
            Id = shapeId,
            Type = "#" + XLConstants.Comment.ShapeTypeId,
            Style = GetCommentStyle(comment, effectiveWidth, effectiveHeight),
            FillColor = string.Concat("#", comment.Style.ColorsAndLines.FillColor.Color.ToHex().AsSpan(2)),
            StrokeColor = string.Concat("#", comment.Style.ColorsAndLines.LineColor.Color.ToHex().AsSpan(2)),
            StrokeWeight = string.Concat(comment.Style.ColorsAndLines.LineWeight.ToInvariantString(), "pt"),
            InsetMode = comment.Style.Margins.Automatic ? InsetMarginValues.Auto : InsetMarginValues.Custom
        };
        if (!string.IsNullOrWhiteSpace(comment.Style.Web.AlternateText))
            shape.Alternate = XmlEncoder.RemoveInvalidCharacters(comment.Style.Web.AlternateText);

        return shape;
    }

    private static Vml.Stroke GetStroke(XLComment comment)
    {
        var lineDash = comment.Style.ColorsAndLines.LineDash;
        var stroke = new Vml.Stroke
        {
            LineStyle = comment.Style.ColorsAndLines.LineStyle.ToOpenXml(),
            DashStyle =
                lineDash == XLDashStyle.RoundDot || lineDash == XLDashStyle.SquareDot
                    ? "shortDot"
                    : lineDash.ToString().ToCamel()
        };
        if (lineDash == XLDashStyle.RoundDot)
            stroke.EndCap = Vml.StrokeEndCapValues.Round;
        if (comment.Style.ColorsAndLines.LineTransparency < 1)
            stroke.Opacity =
                Math.Round(Convert.ToDouble(comment.Style.ColorsAndLines.LineTransparency), 2).ToInvariantString();
        if (comment.StartArrow is { } arrow)
        {
            stroke.SetAttribute(new OpenXmlAttribute(string.Empty, "startarrow", string.Empty, arrow.Arrow));
            if (arrow.Length is not null)
                stroke.SetAttribute(new OpenXmlAttribute(string.Empty, "startarrowlength", string.Empty, arrow.Length));
            if (arrow.Width is not null)
                stroke.SetAttribute(new OpenXmlAttribute(string.Empty, "startarrowwidth", string.Empty, arrow.Width));
        }

        return stroke;
    }

    private static Vml.TextBox GetTextBox(IXLDrawingStyle ds)
    {
        var sb = new StringBuilder();
        var a = ds.Alignment;

        if (a.Direction == XLDrawingTextDirection.Context)
            sb.Append("mso-direction-alt:auto;");
        else if (a.Direction == XLDrawingTextDirection.RightToLeft)
            sb.Append("direction:RTL;");

        if (a.Orientation != XLDrawingTextOrientation.LeftToRight)
        {
            sb.Append("layout-flow:vertical;");
            if (a.Orientation == XLDrawingTextOrientation.BottomToTop)
                sb.Append("mso-layout-flow-alt:bottom-to-top;");
            else if (a.Orientation == XLDrawingTextOrientation.Vertical)
                sb.Append("mso-layout-flow-alt:top-to-bottom;");
        }
        if (a.AutomaticSize)
            sb.Append("mso-fit-shape-to-text:t;");

        var tb = new Vml.TextBox(TextBoxDiv(a.Horizontal));

        if (sb.Length > 0)
            tb.Style = sb.ToString();

        var dm = ds.Margins;
        if (!dm.Automatic)
            tb.Inset = string.Concat(
                dm.Left.ToInvariantString(), "in,",
                dm.Top.ToInvariantString(), "in,",
                dm.Right.ToInvariantString(), "in,",
                dm.Bottom.ToInvariantString(), "in");

        return tb;
    }

    /// <summary>
    /// The empty <c>&lt;div style='text-align:...'&gt;</c> Excel writes in every note's text box,
    /// aligned as the note's <c>x:TextHAlign</c> says (#1027). CSS has no distributed alignment,
    /// so a distributed note says justify.
    /// </summary>
    private static OpenXmlUnknownElement TextBoxDiv(XLDrawingHorizontalAlignment horizontal)
    {
        var align = horizontal switch
        {
            XLDrawingHorizontalAlignment.Center => "center",
            XLDrawingHorizontalAlignment.Right => "right",
            XLDrawingHorizontalAlignment.Justify or XLDrawingHorizontalAlignment.Distributed => "justify",
            _ => "left",
        };
        var div = new OpenXmlUnknownElement(string.Empty, "div", string.Empty);
        div.SetAttribute(new OpenXmlAttribute(string.Empty, "style", string.Empty, "text-align:" + align));
        return div;
    }

    private static double ColumnWidth(XLWorksheet worksheet, int column) =>
        worksheet.Internals.ColumnsCollection.TryGetValue(column, out var xlColumn)
            ? xlColumn.Width
            : worksheet.ColumnWidth;

    private static double RowHeight(XLWorksheet worksheet, int row) =>
        worksheet.Internals.RowsCollection.TryGetValue(row, out var xlRow)
            ? xlRow.Height
            : worksheet.RowHeight;

    /// <remarks>
    /// Widths and heights are read without materialising a column or a row. Materialising one gives
    /// the cells it crosses a style of their own, so a save would change the sheet it is writing,
    /// and a sheet saved with comments could not keep its loaded cells (#702). A line that is not
    /// materialised has the sheet's default size, which is what materialising it would give it.
    /// </remarks>
    private static string GetAnchor(XLCell cell, XLComment c, double cWidth, double cHeight)
    {
        var worksheet = cell.Worksheet;

        var fcNumber = c.Position.Column - 1;
        var fcOffset = Convert.ToInt32(c.Position.ColumnOffset * 7.5);
        var lastColumn = c.Position.Column;
        var widthFromColumns = ColumnWidth(worksheet, lastColumn) - c.Position.ColumnOffset;
        // Bounded by the sheet's edge: columns or rows of zero size never cover the note.
        while (widthFromColumns <= cWidth && lastColumn < XLHelper.MaxColumnNumber)
        {
            lastColumn++;
            widthFromColumns += ColumnWidth(worksheet, lastColumn);
        }

        var lcNumber = lastColumn - 1;
        var lcOffset = Convert.ToInt32((ColumnWidth(worksheet, lastColumn) - (widthFromColumns - cWidth)) * 7.5);

        var frNumber = c.Position.Row - 1;
        var frOffset = Convert.ToInt32(c.Position.RowOffset);
        var lastRow = c.Position.Row;
        var heightFromRows = RowHeight(worksheet, lastRow) - c.Position.RowOffset;
        while (heightFromRows <= cHeight && lastRow < XLHelper.MaxRowNumber)
        {
            lastRow++;
            heightFromRows += RowHeight(worksheet, lastRow);
        }

        var lrNumber = lastRow - 1;
        var lrOffset = Convert.ToInt32(RowHeight(worksheet, lastRow) - (heightFromRows - cHeight));
        return string.Concat(
            fcNumber, ", ", fcOffset, ", ",
            frNumber, ", ", frOffset, ", ",
            lcNumber, ", ", lcOffset, ", ",
            lrNumber, ", ", lrOffset
        );
    }

    /// <summary>
    /// The anchor a save would write for the note from the model alone, for the loader to record
    /// next to the file's anchor (see <see cref="LoadedNoteAnchor"/>).
    /// </summary>
    internal static string ComputeAnchor(XLCell cell, XLComment comment)
    {
        var (width, height) = EffectiveSize(cell, comment);
        return GetAnchor(cell, comment, width, height);
    }

    /// <summary>
    /// The note's size, grown to fit its text when it sizes automatically. Width stays in
    /// column-width units, height in points.
    /// </summary>
    private static (double Width, double Height) EffectiveSize(XLCell cell, XLComment comment)
    {
        var width = comment.Style.Size.Width;
        var height = comment.Style.Size.Height;
        if (comment.Style.Alignment.AutomaticSize)
            height = Math.Max(height, EstimateAutoSizeHeight(cell, width * 7.5, comment));

        return (width, height);
    }

    private static StringValue GetCommentStyle(XLComment c, double widthInColumns, double heightPt)
    {
        var sb = new StringBuilder("position:absolute; ");

        sb.Append("visibility:");
        sb.Append(c.Visible ? "visible" : "hidden");
        sb.Append(';');

        sb.Append("width:");
        sb.Append(Math.Round(widthInColumns * 7.5, 2).ToInvariantString());
        sb.Append("pt;");
        sb.Append("height:");
        sb.Append(Math.Round(heightPt, 2).ToInvariantString());
        sb.Append("pt;");

        sb.Append("z-index:");
        sb.Append(c.ZOrder.ToInvariantString());

        return sb.ToString();
    }

    /// <summary>
    /// Estimate the height needed to fit the comment text at the given width.
    /// Uses the graphic engine to measure text, simulating word wrap.
    /// </summary>
    private static double EstimateAutoSizeHeight(XLCell cell, double widthPt, XLComment comment)
    {
        var engine = cell.Worksheet.Workbook.FontEngine;
        var margins = comment.Style.Margins;

        var (marginLeftPt, marginRightPt, marginTopPt, marginBottomPt) = GetMarginsPt(margins);

        var availableWidth = widthPt - marginLeftPt - marginRightPt;
        if (availableWidth <= 0)
            return comment.Style.Size.Height;

        var font = XLFont.DefaultCommentFont;
        var firstRun = comment.FirstOrDefault();
        if (firstRun is not null)
            font = firstRun;

        var lineHeight = engine.GetTextHeight(font, 72.0);
        var spaceWidth = engine.GetTextWidth(" ", font, 72.0);

        var text = comment.Text;
        var lines = text.Split(["\r\n", "\n"], StringSplitOptions.None);

        var totalLines = 0;
        foreach (var line in lines)
        {
            totalLines += CountWrappedLines(line, engine, font, spaceWidth, availableWidth);
        }

        return totalLines * lineHeight + marginTopPt + marginBottomPt;
    }

    private static (double left, double right, double top, double bottom) GetMarginsPt(IXLDrawingMargins margins)
    {
        if (margins.Automatic)
            return (0.1 * 72.0, 0.1 * 72.0, 0.05 * 72.0, 0.05 * 72.0);

        return (margins.Left * 72.0, margins.Right * 72.0, margins.Top * 72.0, margins.Bottom * 72.0);
    }

    private static int CountWrappedLines(string line, IXLFontEngine engine, IXLFontBase font,
        double spaceWidth, double availableWidth)
    {
        if (line.Length == 0)
            return 1;

        var words = line.Split(' ');
        var currentLineWidth = 0.0;
        var lineCount = 1;

        foreach (var word in words)
        {
            var wordWidth = engine.GetTextWidth(word, font, 72.0);

            if (currentLineWidth > 0 && currentLineWidth + spaceWidth + wordWidth > availableWidth)
            {
                lineCount++;
                currentLineWidth = wordWidth;
            }
            else
            {
                currentLineWidth += (currentLineWidth > 0 ? spaceWidth : 0) + wordWidth;
            }
        }

        return lineCount;
    }

}
