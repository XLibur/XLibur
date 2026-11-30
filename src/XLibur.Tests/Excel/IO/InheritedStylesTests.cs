using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.IO;

/// <summary>
/// A loaded cell keeps a style of its own only where the file's style for it differs from what it
/// inherits from its row, its column or its sheet, as those were in the file. Each test restyles
/// the sheet as the first thing done to a loaded workbook, then reads the cells: a cell without a
/// style of its own follows what it inherits, and a cell with one keeps it.
/// </summary>
public class InheritedStylesTests
{
    [Test]
    public async Task Restyling_a_column_without_passing_the_style_on_moves_only_the_cells_that_inherit_it()
    {
        using var wb = LoadSource();
        var ws = wb.Worksheet("Data");

        ((XLColumn)ws.Column(2)).InnerStyle = Italic20();

        await Assert.That(Describe(ws, "B1")).IsEqualTo("italic 20");
        await Assert.That(Describe(ws, "B2")).IsEqualTo("underline 11");
        await Assert.That(Describe(ws, "B9")).IsEqualTo("italic 20");
        await Assert.That(Describe(ws, "A1")).IsEqualTo("11");
    }

    [Test]
    public async Task Restyling_the_sheet_without_passing_the_style_on_moves_only_the_cells_that_inherit_it()
    {
        using var wb = LoadSource();
        var ws = wb.Worksheet("Data");

        ((XLWorksheet)ws).InnerStyle = Italic20();

        await Assert.That(Describe(ws, "D1")).IsEqualTo("italic 20");
        await Assert.That(Describe(ws, "D7")).IsEqualTo("italic 20");
        await Assert.That(Describe(ws, "C1")).IsEqualTo("strikethrough 11");
        await Assert.That(Describe(ws, "B1")).IsEqualTo("bold 11");
        await Assert.That(Describe(ws, "A4")).IsEqualTo("11 filled");

        // Column A and row 6 were loaded in the sheet's style of then, which is now their own.
        await Assert.That(Describe(ws, "A1")).IsEqualTo("11");
        await Assert.That(Describe(ws, "D6")).IsEqualTo("11");
    }

    [Test]
    public async Task Changing_the_default_row_height_leaves_a_loaded_row_at_the_height_it_was_loaded_with()
    {
        using var wb = LoadSource();
        var ws = wb.Worksheet("Data");
        var loadedDefault = ws.RowHeight;

        ws.RowHeight = loadedDefault + 25;

        await Assert.That(ws.Row(6).Height).IsEqualTo(loadedDefault);
        await Assert.That(ws.Row(7).Height).IsEqualTo(loadedDefault + 25);
    }

    [Test]
    public async Task Changing_a_column_style_changes_each_cell_of_the_column_from_its_own_style()
    {
        using var wb = LoadSource();
        var ws = wb.Worksheet("Data");

        ws.Column(2).Style.Font.Italic = true;

        await Assert.That(Describe(ws, "B1")).IsEqualTo("bold italic 11");
        await Assert.That(Describe(ws, "B2")).IsEqualTo("italic underline 11");
        await Assert.That(Describe(ws, "B9")).IsEqualTo("bold italic 11");
        await Assert.That(Describe(ws, "A1")).IsEqualTo("11");
    }

    [Test]
    public async Task Replacing_a_column_style_replaces_the_style_of_each_used_cell_of_the_column()
    {
        using var wb = LoadSource();
        var ws = wb.Worksheet("Data");

        ws.Column(2).Style = Italic20();

        await Assert.That(Describe(ws, "B1")).IsEqualTo("italic 20");
        await Assert.That(Describe(ws, "B2")).IsEqualTo("italic 20");
        await Assert.That(Describe(ws, "B9")).IsEqualTo("italic 20");
        await Assert.That(Describe(ws, "C1")).IsEqualTo("strikethrough 11");
    }

    [Test]
    public async Task Changing_the_sheet_style_changes_each_cell_from_its_own_style()
    {
        using var wb = LoadSource();
        var ws = wb.Worksheet("Data");

        ws.Style.Font.FontSize = 20;

        await Assert.That(Describe(ws, "A1")).IsEqualTo("20");
        await Assert.That(Describe(ws, "B1")).IsEqualTo("bold 20");
        await Assert.That(Describe(ws, "B2")).IsEqualTo("underline 20");
        await Assert.That(Describe(ws, "C1")).IsEqualTo("strikethrough 20");
        await Assert.That(Describe(ws, "A4")).IsEqualTo("20 filled");
        await Assert.That(Describe(ws, "A6")).IsEqualTo("20");
    }

    /// <summary>
    /// Column B is bold and row 4 is filled. B1 and A4 have the style they inherit, B2 and C1 one of
    /// their own, and A1 and D1 the sheet's. The file states a width for column A and that row 6 is
    /// hidden, so the sheet has a column A and a row 6, and no column D.
    /// </summary>
    private static XLWorkbook LoadSource()
    {
        using var source = new XLWorkbook();
        var ws = source.AddWorksheet("Data");

        ws.Column(2).Style.Font.Bold = true;
        ws.Cell("A1").Value = "the sheet's";
        ws.Cell("D1").Value = "the sheet's";
        ws.Cell("B1").Value = "the column's";
        ws.Cell("B2").Value = "own";
        ws.Cell("B2").Style.Font.Bold = false;
        ws.Cell("B2").Style.Font.Underline = XLFontUnderlineValues.Single;
        ws.Cell("C1").Value = "own";
        ws.Cell("C1").Style.Font.Strikethrough = true;
        ws.Row(4).Style.Fill.BackgroundColor = XLColor.Yellow;
        ws.Cell("A4").Value = "the row's";
        ws.Row(6).Hide();

        var stream = new MemoryStream();
        source.SaveAs(stream);
        stream.Position = 0;
        return new XLWorkbook(stream);
    }

    /// <summary>
    /// A style made without reading a cell of the workbook under test. It is a cell's of a workbook
    /// of its own, which is not disposed: the style reads that cell.
    /// </summary>
    private static IXLStyle Italic20()
    {
        var style = new XLWorkbook().AddWorksheet("Palette").Cell("A1").Style;
        style.Font.Italic = true;
        style.Font.FontSize = 20;
        return style;
    }

    private static string Describe(IXLWorksheet ws, string address)
    {
        var style = ws.Cell(address).Style;
        var font = style.Font;
        return string.Join(' ', new[]
        {
            font.Bold ? "bold" : null,
            font.Italic ? "italic" : null,
            font.Underline != XLFontUnderlineValues.None ? "underline" : null,
            font.Strikethrough ? "strikethrough" : null,
            font.FontSize.ToString(CultureInfo.InvariantCulture),
            style.Fill.BackgroundColor == XLColor.Yellow ? "filled" : null,
        }.Where(part => part is not null));
    }
}
