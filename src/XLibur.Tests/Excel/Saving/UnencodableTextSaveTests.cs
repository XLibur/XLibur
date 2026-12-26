using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using XLibur.Excel;
using XLibur.Excel.Drawings;
using XLibur.Excel.Streaming;
using XLibur.Tests.Utils;

namespace XLibur.Tests.Excel.Saving;

/// <summary>
/// A text with a character XML cannot carry saves wherever a caller can put it, and loads back as it
/// was. Each expected escape is the one Excel 16 writes for the same text (checked over COM).
/// </summary>
public class UnencodableTextSaveTests
{
    private const string Picture =
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";

    private sealed record Place(string Name, Action<XLWorkbook, IXLWorksheet, string> Set,
        Func<XLWorkbook, IXLWorksheet, string?> Get);

    private static IXLDataValidation Validation(IXLWorksheet ws)
    {
        var validation = ws.Cell("A1").CreateDataValidation();
        validation.WholeNumber.Between(1, 2);
        return validation;
    }

    private static IXLTable Table(IXLWorksheet ws, string header = "h")
    {
        ws.Cell("A1").Value = header;
        ws.Cell("A2").Value = 1;
        return ws.Range("A1:A2").CreateTable();
    }

    private static IXLPivotTable Pivot(XLWorkbook wb, IXLWorksheet ws, string field = "f", string item = "i")
    {
        ws.Cell("A1").Value = field;
        ws.Cell("B1").Value = "v";
        ws.Cell("A2").Value = item;
        ws.Cell("B2").Value = 1;
        var pivot = wb.AddWorksheet("Pivot").PivotTables.Add("pt", wb.Worksheet("Pivot").Cell("A5"), ws.Range("A1:B2"));
        pivot.RowLabels.Add(field);
        pivot.Values.Add("v");
        return pivot;
    }

    private static IXLPivotTable Pivot(XLWorkbook wb) => wb.Worksheet("Pivot").PivotTables.First();

    private static IXLTimeline Timeline(XLWorkbook wb, IXLWorksheet ws)
    {
        ws.Cell("A3").Value = new DateTime(2026, 1, 2);
        var pivot = Pivot(wb, ws, item: "x");
        ws.Cell("A2").Value = new DateTime(2026, 1, 1);
        pivot.PivotCache.Refresh();
        return wb.Worksheet("Pivot").Timelines.Add(pivot, "f");
    }

    private static IXLChart Chart(IXLWorksheet ws)
    {
        ws.Cell("A1").Value = 1;
        ws.Cell("A2").Value = 2;
        var chart = ws.Charts.Add(XLChartType.ColumnClustered);
        chart.Series.Add("s", "Sheet1!$A$1:$A$2");
        return chart;
    }

    private static readonly Place[] Escaped =
    [
        new("cell text", (_, ws, t) => ws.Cell("A1").Value = t, (_, ws) => ws.Cell("A1").GetText()),
        new("formula", (_, ws, t) => ws.Cell("A1").FormulaA1 = $"\"{t}\"", (_, ws) => ws.Cell("A1").FormulaA1.Trim('"')),
        new("array formula", (_, ws, t) => ws.Range("A1:A2").FormulaArrayA1 = $"\"{t}\"", (_, ws) => ws.Cell("A1").FormulaA1.Trim('"')),
        new("comment author", (_, ws, t) => ws.Cell("A1").CreateComment().SetAuthor(t).AddText("x"), (_, ws) => ws.Cell("A1").GetComment().Author),
        new("threaded comment", (wb, ws, t) => ws.Cell("A1").CreateThreadedComment(wb.Persons.Add("p"), t), (_, ws) => ws.Cell("A1").GetThreadedComment()!.Text),
        new("person", (wb, ws, t) => ws.Cell("A1").CreateThreadedComment(wb.Persons.Add(t), "x"), (_, ws) => ws.Cell("A1").GetThreadedComment()!.Author.DisplayName),
        new("validation input title", (_, ws, t) => Validation(ws).InputTitle = t, (_, ws) => ws.Cell("A1").GetDataValidation().InputTitle),
        new("validation input message", (_, ws, t) => Validation(ws).InputMessage = t, (_, ws) => ws.Cell("A1").GetDataValidation().InputMessage),
        new("validation error title", (_, ws, t) => Validation(ws).ErrorTitle = t, (_, ws) => ws.Cell("A1").GetDataValidation().ErrorTitle),
        new("validation error message", (_, ws, t) => Validation(ws).ErrorMessage = t, (_, ws) => ws.Cell("A1").GetDataValidation().ErrorMessage),
        new("validation list", (_, ws, t) => ws.Cell("A1").CreateDataValidation().List($"\"{t}\""), (_, ws) => ws.Cell("A1").GetDataValidation().Value.Trim('"')),
        new("validation in the extension", (wb, ws, t) => { wb.AddWorksheet("o" + t); ws.Cell("A1").CreateDataValidation().List($"='o{t}'!$A$1:$A$2"); }, (_, ws) => ws.Cell("A1").GetDataValidation().Value.Split('\'')[1][1..]),
        new("hyperlink tooltip", (_, ws, t) => ws.Cell("A1").SetHyperlink(new XLHyperlink("http://example.com/", t)), (_, ws) => ws.Cell("A1").GetHyperlink().Tooltip),
        new("hyperlink location", (wb, ws, t) => { wb.AddWorksheet("o" + t); ws.Cell("A1").SetHyperlink(new XLHyperlink($"'o{t}'!A1")); }, (_, ws) => ws.Cell("A1").GetHyperlink().InternalAddress!.Split('\'')[1][1..]),
        new("table column", (_, ws, t) => Table(ws, t), (_, ws) => ws.Tables.First().Field(0).Name),
        new("totals row label", (_, ws, t) => { var table = Table(ws); table.ShowTotalsRow = true; table.Field(0).TotalsRowLabel = t; }, (_, ws) => ws.Tables.First().Field(0).TotalsRowLabel),
        new("header", (_, ws, t) => ws.PageSetup.Header.Left.AddText(t), (_, ws) => ws.PageSetup.Header.Left.GetText(XLHFOccurrence.OddPages)),
        new("footer", (_, ws, t) => ws.PageSetup.Footer.Left.AddText(t), (_, ws) => ws.PageSetup.Footer.Left.GetText(XLHFOccurrence.OddPages)),
        new("defined name comment", (wb, _, t) => wb.DefinedNames.Add("n", "Sheet1!$A$1", t), (wb, _) => wb.DefinedNames.First().Comment),
        new("number format", (_, ws, t) => { ws.Cell("A1").Value = 1; ws.Cell("A1").Style.NumberFormat.Format = $"0\"{t}\""; }, (_, ws) => ws.Cell("A1").Style.NumberFormat.Format[2..^1]),
        new("font name", (_, ws, t) => { ws.Cell("A1").Value = 1; ws.Cell("A1").Style.Font.FontName = t; }, (_, ws) => ws.Cell("A1").Style.Font.FontName),
        new("rich text font name", (_, ws, t) => ws.Cell("A1").CreateRichText().AddText("x").SetFontName(t), (_, ws) => ws.Cell("A1").GetRichText().First().FontName),
        new("conditional format value", (_, ws, t) => ws.Range("A1:A2").AddConditionalFormat().WhenEquals(t).Fill.SetBackgroundColor(XLColor.Red), (_, ws) => ws.ConditionalFormats.First().Values[1].Value.Trim('"')),
        new("conditional format formula", (_, ws, t) => ws.Range("A1:A2").AddConditionalFormat().WhenIsTrue($"A1=\"{t}\"").Fill.SetBackgroundColor(XLColor.Red), (_, ws) => ws.ConditionalFormats.First().Values[1].Value.Split('"')[1]),
        new("sheet name", (_, ws, t) => ws.Name = t, (_, ws) => ws.Name),
        new("print area of a sheet name", (_, ws, t) => { ws.Name = t; ws.PageSetup.PrintAreas.Add("A1:B2"); }, (_, ws) => ws.PageSetup.PrintAreas.Single().RangeAddress.Worksheet!.Name),
        new("sparkline of a sheet name", (_, ws, t) => { ws.Name = t; ws.SparklineGroups.Add("C1", "A1:B1"); }, (_, ws) => ws.SparklineGroups.Single().Single().SourceData.Worksheet.Name),
        new("title", (wb, _, t) => wb.Properties.Title = t, (wb, _) => wb.Properties.Title),
        new("author", (wb, _, t) => wb.Properties.Author = t, (wb, _) => wb.Properties.Author),
        new("subject", (wb, _, t) => wb.Properties.Subject = t, (wb, _) => wb.Properties.Subject),
        new("category", (wb, _, t) => wb.Properties.Category = t, (wb, _) => wb.Properties.Category),
        new("keywords", (wb, _, t) => wb.Properties.Keywords = t, (wb, _) => wb.Properties.Keywords),
        new("comments", (wb, _, t) => wb.Properties.Comments = t, (wb, _) => wb.Properties.Comments),
        new("status", (wb, _, t) => wb.Properties.Status = t, (wb, _) => wb.Properties.Status),
        new("last modified by", (wb, _, t) => wb.Properties.LastModifiedBy = t, (wb, _) => wb.Properties.LastModifiedBy),
        new("company", (wb, _, t) => wb.Properties.Company = t, (wb, _) => wb.Properties.Company),
        new("manager", (wb, _, t) => wb.Properties.Manager = t, (wb, _) => wb.Properties.Manager),
        new("custom property", (wb, _, t) => wb.CustomProperties.Add("p", t), (wb, _) => wb.CustomProperty("p").GetValue<string>()),
        new("file sharing user", (wb, _, t) => wb.FileSharing.UserName = t, (wb, _) => wb.FileSharing.UserName),
        new("filter value", (_, ws, t) => { ws.Cell("A1").Value = "h"; ws.Cell("A2").Value = t; ws.Cell("A3").Value = "z"; ws.Range("A1:A3").SetAutoFilter().Column(1).AddFilter(t); }, (_, ws) => { ws.AutoFilter.Reapply(); return ws.Row(2).IsHidden || !ws.Row(3).IsHidden ? "not matched" : ws.Cell("A2").GetText(); }),
        new("custom filter", (_, ws, t) => { ws.Cell("A1").Value = "h"; ws.Cell("A2").Value = t; ws.Cell("A3").Value = "z"; ws.Range("A1:A3").SetAutoFilter().Column(1).EqualTo(t); }, (_, ws) => { ws.AutoFilter.Reapply(); return ws.Row(2).IsHidden || !ws.Row(3).IsHidden ? "not matched" : ws.Cell("A2").GetText(); }),
        new("pivot field", (wb, ws, t) => Pivot(wb, ws, field: t), (wb, _) => Pivot(wb).PivotCache.FieldNames[0]),
        new("pivot label", (wb, ws, t) => Pivot(wb, ws).RowLabels.First().CustomName = t, (wb, _) => Pivot(wb).RowLabels.First().CustomName),
        new("pivot value name", (wb, ws, t) => Pivot(wb, ws).Values.First().CustomName = t, (wb, _) => Pivot(wb).Values.First().CustomName),
        new("pivot name", (wb, ws, t) => Pivot(wb, ws).Name = "p" + t, (wb, _) => Pivot(wb).Name[1..]),
        new("pivot title", (wb, ws, t) => Pivot(wb, ws).Title = t, (wb, _) => Pivot(wb).Title),
        new("pivot description", (wb, ws, t) => Pivot(wb, ws).Description = t, (wb, _) => Pivot(wb).Description),
        new("pivot row caption", (wb, ws, t) => Pivot(wb, ws).RowHeaderCaption = t, (wb, _) => Pivot(wb).RowHeaderCaption),
        new("pivot empty value", (wb, ws, t) => Pivot(wb, ws).EmptyCellReplacement = t, (wb, _) => Pivot(wb).EmptyCellReplacement),
        new("pivot source sheet name", (wb, ws, t) => { ws.Name = t; Pivot(wb, ws); }, (wb, ws) => { Pivot(wb).PivotCache.Refresh(); return ws.Name; }),
        new("chart series name", (_, ws, t) => Chart(ws).Series.Add(t, "Sheet1!$A$1:$A$2"), (_, ws) => ws.Charts.Single().Series.Last().Name),
        new("slicer style", (wb, ws, t) => { Pivot(wb, ws); wb.Worksheet("Pivot").Slicers.Add(Pivot(wb), "f").Style = t; }, (wb, _) => wb.Worksheet("Pivot").Slicers.Single().Style),
        new("timeline caption", (wb, ws, t) => Timeline(wb, ws).Caption = t, (wb, _) => wb.Worksheet("Pivot").Timelines.Single().Caption),
        new("timeline style", (wb, ws, t) => Timeline(wb, ws).Style = t, (wb, _) => wb.Worksheet("Pivot").Timelines.Single().Style),
        new("sparkline date range", (_, ws, t) => { ws.Name = t; ws.SparklineGroups.Add("A1", "B1:D1").SetDateRange(ws.Range("B2:D2")); }, (_, ws) => ws.SparklineGroups.Single().DateRange is null ? "no range" : ws.Name),
        new("cell image alternate text", (_, ws, t) => ws.Cell("A1").SetCellImage(new MemoryStream(Convert.FromBase64String(Picture)), XLPictureFormat.Png, t), (_, ws) => ((XLCell)ws.Cell("A1")).CellImage?.AltText),
        new("slicer caption", (wb, ws, t) => { Pivot(wb, ws); wb.Worksheet("Pivot").Slicers.Add(Pivot(wb), "f").Caption = t; }, (wb, _) => wb.Worksheet("Pivot").Slicers.Single().Caption),
        new("slicer of a pivot field", (wb, ws, t) => { Pivot(wb, ws, field: t); wb.Worksheet("Pivot").Slicers.Add(Pivot(wb), t); }, (wb, _) => wb.Worksheet("Pivot").Slicers.Count() == 1 ? Pivot(wb).PivotCache.FieldNames[0] : "no slicer"),
    ];

    /// <summary>The places the file format has no escape for. Excel leaves the character out of them.</summary>
    private static readonly Place[] Unescaped =
    [
        new("conditional format text", (_, ws, t) => ws.Range("A1:A2").AddConditionalFormat().WhenContains(t).Fill.SetBackgroundColor(XLColor.Red), (_, ws) => ws.ConditionalFormats.First().Values[1].Value),
        new("picture name", (_, ws, t) => ws.AddPicture(new MemoryStream(Convert.FromBase64String(Picture))).Name = t, (_, ws) => ws.Pictures.Single().Name),
        new("shape name", (_, ws, t) => ws.Shapes.AddTextBox("x", ws.Cell("A1")).Name = t, (_, ws) => ws.Shapes.Single().Name),
        new("chart title", (_, ws, t) => Chart(ws).Title = t, (_, ws) => ws.Charts.Single().Title),
        new("custom property name", (wb, _, t) => wb.CustomProperties.Add(t, "x"), (wb, _) => wb.CustomProperties.Single().Name),
        new("comment alternate text", (_, ws, t) => { ws.Cell("A1").CreateComment().AddText("x"); ws.Cell("A1").GetComment().Style.Web.AlternateText = t; }, (_, ws) => ws.Cell("A1").GetComment().Style.Web.AlternateText),
    ];

    private static readonly Dictionary<string, Place> Places = Escaped.Concat(Unescaped).ToDictionary(p => p.Name);

    private static readonly string[] Invalid = ["a\u0001b", "a" + (char)0xD800 + "b", "a\uFFFEb", "\u0001_x0041_"];

    public static IEnumerable<(string Place, string Text)> EscapedCases() =>
        from place in Escaped
        from text in Invalid.Append("_x0041_").Append("a_xD800_b\U0001F600")
        select (place.Name, Printable(text));

    public static IEnumerable<(string Place, string Text)> UnescapedCases() =>
        from place in Unescaped
        from text in Invalid
        select (place.Name, Printable(text));

    /// <summary>A test's arguments go to its report, which is XML itself, so the text goes in as hex.</summary>
    private static string Printable(string text) => Convert.ToHexString(MemoryMarshal.AsBytes(text.AsSpan()));

    private static string Text(string printable) =>
        new(MemoryMarshal.Cast<byte, char>(Convert.FromHexString(printable)));

    [Test]
    [MethodDataSource(nameof(EscapedCases))]
    public async Task Text_loads_back_as_it_was(string place, string text)
        => await AssertLoadsAs(Places[place], Text(text), Text(text));

    [Test]
    [MethodDataSource(nameof(UnescapedCases))]
    public async Task Text_with_no_escape_loses_only_the_character(string place, string text)
        => await AssertLoadsAs(Places[place], Text(text),
            new string(Text(text).Where(c => c is not ('\u0001' or '\uD800' or '\uFFFE')).ToArray()));

    private static async Task AssertLoadsAs(Place place, string text, string expected)
    {
        using var first = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            place.Set(wb, wb.AddWorksheet("Sheet1"), text);
            wb.SaveAs(first);
        }

        AssertValid(first);
        using var second = new MemoryStream();
        using (var wb = new XLWorkbook(first))
        {
            await Assert.That(place.Get(wb, wb.Worksheet(1))).IsEqualTo(expected);
            wb.Worksheet(1).Cell("H9").Value = 1;
            wb.SaveAs(second);
        }

        using var reloaded = new XLWorkbook(second);
        await Assert.That(place.Get(reloaded, reloaded.Worksheet(1))).IsEqualTo(expected);
    }

    /// <summary>
    /// A round trip cannot see an escape that both the save and the load lack, so these read the part.
    /// </summary>
    [Test]
    public async Task Text_is_escaped_as_excel_escapes_it()
    {
        const string text = "a\u0001b_x0041_";
        const string escaped = "a_x0001_b_x005F_x0041_";
        using var saved = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet(text);
            ws.Cell("A1").FormulaA1 = $"\"{text}\"";
            Validation(ws).InputTitle = text;
            ws.PageSetup.Header.Left.AddText(text);
            ws.PageSetup.PrintAreas.Add("A1:B2");
            ws.Cell("C1").Value = 1;
            ws.Cell("C1").Style.NumberFormat.Format = $"0\"{text}\"";
            wb.Properties.Title = text;
            wb.SaveAs(saved);
        }

        var sheet = saved.ReadPart("xl/worksheets/sheet1.xml");
        await Assert.That(sheet).Contains($"f>\"{escaped}\"</");
        await Assert.That(sheet).Contains($"promptTitle=\"{escaped}\"");
        await Assert.That(sheet).Contains($"{escaped}</x:oddHeader>").Or.Contains($"{escaped}</oddHeader>");
        await Assert.That(saved.ReadPart("xl/workbook.xml")).Contains($"name=\"{escaped}\"").And.Contains($"'{escaped}'!$A$1:$B$2");
        await Assert.That(saved.ReadPart("xl/styles.xml")).Contains(escaped);
        await Assert.That(saved.ReadPart("docProps/app.xml")).Contains(escaped);
        await Assert.That(saved.ReadPart(CorePropertiesPart(saved))).Contains(escaped);
    }

    private static string CorePropertiesPart(MemoryStream saved)
    {
        saved.Position = 0;
        using var archive = new ZipArchive(saved, ZipArchiveMode.Read, leaveOpen: true);
        return archive.Entries.Single(e => e.FullName.EndsWith(".psmdcp", StringComparison.Ordinal)).FullName;
    }

    [Test]
    public async Task The_streaming_writer_and_reader_escape_a_formula_and_a_sheet_name()
    {
        const string text = "a\u0001b_x0041_";
        using var saved = new MemoryStream();
        using (var wb = XLStreamingWorkbook.Create(saved))
        {
            var ws = wb.AddWorksheet(text);
            using (var row = ws.AddRow())
                row.Formula($"\"{text}\"");

            wb.Finish();
        }

        saved.Position = 0;
        using (var wb = new XLWorkbook(saved))
        {
            await Assert.That(wb.Worksheet(1).Name).IsEqualTo(text);
            await Assert.That(wb.Worksheet(1).Cell("A1").FormulaA1).IsEqualTo($"\"{text}\"");
        }

        saved.Position = 0;
        using var reader = XLStreamingReader.Open(saved, new XLStreamingReaderOptions { ReadFormulas = true });
        await Assert.That(reader.Worksheets[0].Name).IsEqualTo(text);
        using var sheet = reader.OpenWorksheet(1);
        await Assert.That(sheet.ReadRow()).IsTrue();
        await Assert.That(sheet.Cells[0].FormulaA1).IsEqualTo($"\"{text}\"");
    }

    [Test]
    [Arguments("a\u0001b")]
    [Arguments("\u0001\uF8FF")]
    [Arguments("a\uFFFEb")]
    public async Task A_formula_with_the_character_works_as_any_other(string name)
    {
        using var saved = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var data = wb.AddWorksheet(name);
            data.Cell("B1").Value = 2;
            data.Cell("B2").Value = 3;
            var ws = wb.AddWorksheet("S");
            ws.Cell("A1").FormulaA1 = $"\"{name}\"&SUM('{name}'!B1:B2)";
            wb.DefinedNames.Add("nam", data.Range("B1:B2"));
            ws.Cell("A2").FormulaA1 = "SUM(nam)";
            wb.SaveAs(saved);
        }

        saved.Position = 0;
        using (var wb = new XLWorkbook(saved))
        {
            var ws = wb.Worksheet("S");
            await Assert.That(ws.Cell("A1").Value).IsEqualTo((XLCellValue)$"{name}5");
            await Assert.That(ws.Cell("A2").Value).IsEqualTo((XLCellValue)5);
            await Assert.That(ws.Cell("A1").FormulaR1C1).IsEqualTo($"\"{name}\"&SUM('{name}'!RC[1]:R[1]C[1])");

            wb.Worksheet(name).Row(1).InsertRowsAbove(1);
            await Assert.That(ws.Cell("A1").FormulaA1).IsEqualTo($"\"{name}\"&SUM('{name}'!B2:B3)");
            await Assert.That(ws.Cell("A2").Value).IsEqualTo((XLCellValue)5);

            wb.Worksheet(name).Name = "New";
            await Assert.That(ws.Cell("A1").FormulaA1).IsEqualTo($"\"{name}\"&SUM(New!B2:B3)");

            wb.Worksheet("New").Name = name + "2";
            await Assert.That(ws.Cell("A1").FormulaA1).IsEqualTo($"\"{name}\"&SUM('{name}2'!B2:B3)");
            await Assert.That(ws.Cell("A1").Value).IsEqualTo((XLCellValue)$"{name}5");
        }
    }

    [Test]
    public async Task A_shared_formula_with_the_character_loads()
    {
        using var saved = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("S");
            ws.Cell("B1").Value = 1;
            ws.Cell("B2").Value = 2;
            ws.Cell("A1").FormulaA1 = "B1";
            ws.Cell("A2").FormulaA1 = "B2";
            wb.SaveAs(saved);
        }

        using var shared = saved.RewritePart("xl/worksheets/sheet1.xml", xml => Regex.Replace(
            Regex.Replace(xml, "<(x:)?f>B1</", "<$1f t=\"shared\" ref=\"A1:A2\" si=\"0\">\"_x0001_\"&amp;B1</"),
            "<(x:)?f>B2</", "<$1f t=\"shared\" si=\"0\"></"));

        using (var wb = new XLWorkbook(shared))
        {
            await Assert.That(wb.Worksheet(1).Cell("A2").FormulaA1).IsEqualTo("\"\u0001\"&B2");
        }
    }

    [Test]
    [Arguments("1+\u0001")]
    [Arguments("a\u0001b")]
    [Arguments("a\u0001b!A1")]
    public async Task A_formula_with_the_character_outside_quotes_is_still_refused(string formula)
    {
        await Assert.That(XLHelper.TryParseFormula(formula, out _)).IsFalse();
    }

    [Test]
    [Arguments("a\u0001b")]
    [Arguments("_x0041_")]
    public async Task The_style_of_a_loaded_slicer_and_timeline_loads_back(string style)
    {
        using var first = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            Timeline(wb, wb.AddWorksheet("Sheet1")).Style = "t";
            wb.Worksheet("Pivot").Slicers.Add(Pivot(wb), "f").Style = "s";
            wb.SaveAs(first);
        }

        using var second = new MemoryStream();
        using (var wb = new XLWorkbook(first))
        {
            wb.Worksheet("Pivot").Timelines.Single().Style = style;
            wb.Worksheet("Pivot").Slicers.Single().Style = style;
            wb.SaveAs(second);
        }

        using var loaded = new XLWorkbook(second);
        await Assert.That(loaded.Worksheet("Pivot").Timelines.Single().Style).IsEqualTo(style);
        await Assert.That(loaded.Worksheet("Pivot").Slicers.Single().Style).IsEqualTo(style);
    }

    [Test]
    [Arguments("http://e.com/a\u0001b", "http://e.com/a%01b")]
    [Arguments("mailto:x@y.z?subject=a\u0001b", "mailto:x@y.z?subject=a%01b")]
    [Arguments("http://e.com/a\uFFFEb", "http://e.com/a%EF%BF%BEb")]
    [Arguments("docs/a\u0001b.xlsx", "docs/a%01b.xlsx")]
    public async Task The_address_of_a_link_is_percent_encoded(string address, string expected)
    {
        using var saved = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            wb.AddWorksheet("S").Cell("A1").SetHyperlink(new XLHyperlink(new Uri(address, UriKind.RelativeOrAbsolute)));
            wb.SaveAs(saved);
        }

        AssertValid(saved);
        using var loaded = new XLWorkbook(saved);
        await Assert.That(loaded.Worksheet(1).Cell("A1").GetHyperlink().ExternalAddress!.OriginalString).IsEqualTo(expected);
    }

    [Test]
    public async Task A_chart_does_not_show_the_data_of_another_sheet()
    {
        using var saved = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("a\u0001b");
            wb.AddWorksheet("ab");
            var chart = ws.Charts.Add(XLChartType.ColumnClustered);
            chart.Series.Add("s", "'a\u0001b'!$A$1:$A$2");
            wb.SaveAs(saved);
        }

        AssertValid(saved);
        using var loaded = new XLWorkbook(saved);
        await Assert.That(loaded.Worksheet(1).Charts.Single().Series.Single().ValueReferences).IsEqualTo("'a\uFFFDb'!$A$1:$A$2");
    }

    [Test]
    public async Task Deleting_a_sheet_narrows_to_a_neighbour_with_the_character()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("S");
        wb.AddWorksheet("First");
        wb.AddWorksheet("a\u0001b");
        wb.AddWorksheet("Last");
        ws.Cell("A1").FormulaA1 = "SUM(First:Last!A1)";

        wb.Worksheet("First").Delete();

        await Assert.That(ws.Cell("A1").FormulaA1).IsEqualTo("SUM('a\u0001b:Last'!A1)");
    }

    private static void AssertValid(MemoryStream saved)
    {
        saved.Position = 0;
        using var package = SpreadsheetDocument.Open(saved, false);
        foreach (var part in package.GetAllParts().Where(p => p.ContentType.EndsWith("xml", StringComparison.Ordinal)))
        {
            using var stream = part.GetStream();
            _ = XDocument.Load(stream);
        }
    }
}
