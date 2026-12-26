using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;
using XLibur.Extensions;
using XLibur.Utils;

namespace XLibur.Excel.IO;

/// <summary>
/// Reads defined names (named ranges, print areas, print titles) from the workbook.
/// </summary>
internal static class DefinedNameReader
{
    private static readonly Regex DefinedNameRegex = new(@"\A('?).*\1!.*\z", RegexOptions.Compiled, TimeSpan.FromSeconds(5));

    internal static void LoadDefinedNames(Workbook workbook, XLWorkbook xlWorkbook)
    {
        if (workbook.DefinedNames == null) return;

        var sheetsByPosition = SheetsByPosition(workbook, xlWorkbook);
        foreach (var definedName in workbook.DefinedNames.OfType<DefinedName>())
        {
            var name = XmlEncoder.DecodeOrNull(definedName.Name?.Value);
            var text = XmlEncoder.DecodeString(definedName.Text);
            var visible = true;
            if (definedName.Hidden != null) visible = !BooleanValue.ToBoolean(definedName.Hidden);

            var localSheetId = -1;
            if (definedName.LocalSheetId?.HasValue ?? false)
                localSheetId = Convert.ToInt32(definedName.LocalSheetId.Value);

            if (name == "_xlnm.Print_Area")
            {
                LoadPrintAreaSafe(text, xlWorkbook, SheetAt(sheetsByPosition, localSheetId));
            }
            else if (name == "_xlnm.Print_Titles")
            {
                LoadPrintTitles(text, xlWorkbook);
            }
            else
            {
                LoadNamedRange(definedName, text, xlWorkbook, name!, visible, localSheetId, sheetsByPosition);
            }
        }
    }

    /// <summary>
    /// The worksheet at each position of the file's <c>&lt;sheets&gt;</c> list, or null where the
    /// position holds a sheet XLibur does not model, such as a chartsheet.
    /// </summary>
    /// <remarks>
    /// A <c>localSheetId</c> is a position in that list, which counts every sheet (ECMA-376), and not
    /// a <c>sheetId</c>. The two differ once a sheet has been inserted before others, since it keeps a
    /// higher sheetId than theirs. Reading one as the other put a print area on the wrong sheet (D75).
    /// </remarks>
    private static List<XLWorksheet?> SheetsByPosition(Workbook workbook, XLWorkbook xlWorkbook)
        => (workbook.Sheets?.Elements<Sheet>() ?? [])
            .Select(s => xlWorkbook.WorksheetsInternal.FirstOrDefault<XLWorksheet>(w => w.SheetId == s.SheetId?.Value))
            .ToList();

    private static XLWorksheet? SheetAt(List<XLWorksheet?> sheetsByPosition, int localSheetId)
        => localSheetId >= 0 && localSheetId < sheetsByPosition.Count ? sheetsByPosition[localSheetId] : null;

    internal static IEnumerable<string> ValidateDefinedNames(IEnumerable<string> definedNames)
    {
        var sb = new StringBuilder();
        foreach (var testName in definedNames)
        {
            if (sb.Length > 0)
                sb.Append(',');

            sb.Append(testName);

            var matchedValidPattern = DefinedNameRegex.Match(sb.ToString());
            if (matchedValidPattern.Success)
            {
                yield return sb.ToString();
                sb = new StringBuilder();
            }
        }

        if (sb.Length > 0)
            yield return sb.ToString();
    }

    private static void LoadPrintAreaSafe(string text, XLWorkbook xlWorkbook, XLWorksheet? sheet)
    {
        try
        {
            LoadPrintAreas(text, xlWorkbook, sheet);
        }
        catch
        {
            // The print area text is a formula (e.g. OFFSET) that can't be
            // resolved to simple range references. Store the raw text so it
            // can be round-tripped on save.
            if (sheet != null)
                ((XLPrintAreas)sheet.PageSetup.PrintAreas).FormulaReference = text;
        }
    }

    private static void LoadNamedRange(DefinedName definedName, string text, XLWorkbook xlWorkbook, string name,
        bool visible, int localSheetId, List<XLWorksheet?> sheetsByPosition)
    {
        var comment = XmlEncoder.DecodeOrNull(definedName.Comment?.Value);
        XLDefinedNames names;
        if (localSheetId == -1)
        {
            names = xlWorkbook.DefinedNamesInternal;
        }
        else
        {
            // A name scoped to a sheet XLibur does not model, such as a chartsheet, or to a position past
            // the last sheet, is dropped. XLibur has nowhere to hold it, so a save loses it, but failing
            // the whole load over one name was worse. Its empty slot stays in sheetsByPosition, so the
            // names after it still resolve at their own positions.
            if (SheetAt(sheetsByPosition, localSheetId) is not { } sheet)
                return;

            names = sheet.DefinedNames;
        }

        if (names.Any<XLDefinedName>(nr => nr.Name == name))
            return;

        var xlDefinedName = (XLDefinedName)names.Add(name, text, comment, validateName: false, validateRangeAddress: false);
        xlDefinedName.Visible = visible;
        xlDefinedName.UnmodelledAttributes = UnmodelledAttributes(definedName);
    }

    private static readonly HashSet<string> ModelledAttributes = ["name", "comment", "localSheetId", "hidden"];

    private static KeyValuePair<string, string>[] UnmodelledAttributes(DefinedName definedName) =>
        definedName.GetAttributes()
            .Where(a => string.IsNullOrEmpty(a.NamespaceUri) && !ModelledAttributes.Contains(a.LocalName))
            .Select(a => KeyValuePair.Create(a.LocalName, a.Value ?? string.Empty))
            .ToArray();

    private static void LoadPrintAreas(string text, XLWorkbook xlWorkbook, XLWorksheet? sheet)
    {
        var fixedNames = ValidateDefinedNames(text.Split(','));
        foreach (var area in fixedNames)
        {
            if (area.Contains('['))
            {
                sheet?.PageSetup.PrintAreas.Add(area);
            }
            else
            {
                ParseReference(area, out var sheetName, out var sheetArea);
                if (!(sheetArea.Equals("#REF") || sheetArea.EndsWith("#REF!") || sheetArea.Length == 0 ||
                      sheetName.Length == 0))
                    xlWorkbook.WorksheetsInternal.Worksheet(sheetName).PageSetup.PrintAreas.Add(sheetArea);
            }
        }
    }

    private static void LoadPrintTitles(string text, XLWorkbook xlWorkbook)
    {
        var areas = ValidateDefinedNames(text.Split(','));
        foreach (var item in areas)
        {
            if (xlWorkbook.Range(item) != null)
                SetColumnsOrRowsToRepeat(item, xlWorkbook);
        }
    }

    private static void SetColumnsOrRowsToRepeat(string area, XLWorkbook xlWorkbook)
    {
        ParseReference(area, out var sheetName, out var sheetArea);
        sheetArea = sheetArea.Replace("$", "");

        if (sheetArea.Equals("#REF")) return;
        if (IsColReference(sheetArea))
            xlWorkbook.WorksheetsInternal.Worksheet(sheetName).PageSetup.SetColumnsToRepeatAtLeft(sheetArea);
        if (IsRowReference(sheetArea))
            xlWorkbook.WorksheetsInternal.Worksheet(sheetName).PageSetup.SetRowsToRepeatAtTop(sheetArea);
    }

    // either $A:$X => true or $1:$99 => false
    private static bool IsColReference(string sheetArea)
    {
        return sheetArea.All(c => c == ':' || char.IsLetter(c));
    }

    private static bool IsRowReference(string sheetArea)
    {
        return sheetArea.All(c => c == ':' || char.IsNumber(c));
    }

    internal static void ParseReference(string item, out string sheetName, out string sheetArea)
    {
        var sections = item.Trim().Split('!');
        if (sections.Length == 1)
        {
            sheetName = string.Empty;
            sheetArea = item;
        }
        else
        {
            sheetName = string.Join("!", sections.Take(sections.Length - 1)).UnescapeSheetName();
            sheetArea = sections[^1];
        }
    }
}
