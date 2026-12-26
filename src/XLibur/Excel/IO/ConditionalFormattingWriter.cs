using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;
using XLibur.Excel.ConditionalFormats;
using XLibur.Excel.ContentManagers;
using XLibur.Excel.Coordinates;
using XLibur.Extensions;
using XLibur.Utils;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using OfficeExcel = DocumentFormat.OpenXml.Office.Excel;
using static XLibur.Excel.IO.OpenXmlConst;
using static XLibur.Excel.XLWorkbook;

namespace XLibur.Excel.IO;

internal static class ConditionalFormattingWriter
{
    /// <summary>The uri of the worksheet extension that holds <c>x14:conditionalFormattings</c>.</summary>
    private const string ConditionalFormattingsExtensionUri = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}";

    internal static void WriteConditionalFormatting(
        Worksheet worksheet,
        XLWorksheetContentManager cm,
        XLWorksheet xlWorksheet,
        SaveContext context)
    {
        // Before the fast path: a sheet whose only rules are unmodelled x14 ones has no model rules.
        AddKeptRulesMissingFromPart(worksheet, cm, xlWorksheet);
        WriteExtensionRuleFormulas(worksheet, xlWorksheet);
        WriteExtensionRuleRanges(worksheet, cm, xlWorksheet);

        // Fast path for the overwhelmingly common worksheet that carries no conditional
        // formatting at all. The general path below allocates a hash set, a cast iterator, a
        // concat iterator, an ordered sequence and a list before it can discover there is
        // nothing to write, and that is per worksheet on every save. Nothing is skipped: with no
        // conditional formats from either source the general path reaches the same
        // RemoveAllChildren/SetElement pair below, via a zero-length list.
        // A pivot table only contributes here if it carries conditional formats, so testing for
        // the formats rather than for the table keeps the fast path open to the common sheet that
        // has pivots but no pivot CF.
        if (!HasAnyConditionalFormats(xlWorksheet))
        {
            // A sheet may still keep rules in x14, which a pivot table names by the priority this gives.
            NumberRules(worksheet, xlWorksheet, []);
            RemoveConditionalFormatting(worksheet, cm);
            return;
        }

        var xlSheetPivotCfs = xlWorksheet.PivotTables
            .SelectMany<XLPivotTable, XLConditionalFormat>(pt => pt.ConditionalFormats.Select(cf => cf.Format))
            .ToHashSet();

        // Elements in sheet.ConditionalFormats were sorted according to priority during load,
        // but new ones have priority 0. CFs are also interleaved with sheet CF. To deal with
        // these situations, set correct unique priority (also required for pivot CF), counting
        // the rules kept only in x14 too.
        var xlConditionalFormats = xlWorksheet.ConditionalFormats.Cast<XLConditionalFormat>()
            .Concat(xlSheetPivotCfs)
            .OrderBy(x => x.Priority)
            .ToList();
        NumberRules(worksheet, xlWorksheet, xlConditionalFormats);

        if (xlConditionalFormats.Count == 0)
            RemoveConditionalFormatting(worksheet, cm);
        else
            WriteConditionalFormattingBlocks(worksheet, cm, xlConditionalFormats, xlSheetPivotCfs, context);

        WriteExtensionDataBars(worksheet, cm, xlWorksheet, context);
    }

    /// <summary>
    /// Does the sheet or one of its pivot tables carry any conditional format?
    /// </summary>
    private static bool HasAnyConditionalFormats(XLWorksheet xlWorksheet)
    {
        // The explicit type argument disambiguates XLPivotTables' two IEnumerable<T> implementations.
        return xlWorksheet.ConditionalFormats.Any() ||
               xlWorksheet.PivotTables.Any<XLPivotTable>(pt => pt.ConditionalFormats.Count > 0);
    }

    private static void RemoveConditionalFormatting(Worksheet worksheet, XLWorksheetContentManager cm)
    {
        worksheet.RemoveAllChildren<ConditionalFormatting>();
        cm.SetElement(XLWorksheetContents.ConditionalFormatting, null);
    }

    /// <summary>
    /// Replaces the sheet's <c>conditionalFormatting</c> elements with one per group of rules that share
    /// a range and pivot flag.
    /// </summary>
    private static void WriteConditionalFormattingBlocks(
        Worksheet worksheet,
        XLWorksheetContentManager cm,
        List<XLConditionalFormat> xlConditionalFormats,
        HashSet<XLConditionalFormat> xlSheetPivotCfs,
        SaveContext context)
    {
        var loadedSqrefs = new SqrefSpellings(worksheet.Elements<ConditionalFormatting>()
            .Select(c => c.SequenceOfReferences?.InnerText));
        worksheet.RemoveAllChildren<ConditionalFormatting>();
        var previousElement = cm.GetPreviousElementFor(XLWorksheetContents.ConditionalFormatting);

        foreach (var cfGroup in xlConditionalFormats
                     .GroupBy(
                         c => new
                         {
                             SeqRefs = string.Join(" ",
                                 c.Ranges.Select(r => r.RangeAddress.ToStringRelative(false))),
                             IsPivot = xlSheetPivotCfs.Contains(c),
                         },
                         c => c,
                         (key, g) => new { key.SeqRefs, key.IsPivot, CfList = g.ToList() }
                     )
                )
        {
            var conditionalFormatting = new ConditionalFormatting
            {
                SequenceOfReferences =
                    new ListValue<StringValue> { InnerText = loadedSqrefs.Spell(cfGroup.SeqRefs) },
                Pivot = cfGroup.IsPivot ? true : null,
            };
            foreach (var cf in cfGroup.CfList)
            {
                var xlCf = XLCFConverters.Convert(cf, cf.Priority, context);
                conditionalFormatting.Append(xlCf);
            }

            worksheet.InsertAfter(conditionalFormatting, previousElement);
            previousElement = conditionalFormatting;
            cm.SetElement(XLWorksheetContents.ConditionalFormatting, conditionalFormatting);
        }
    }

    /// <summary>
    /// Gives every conditional format rule on the sheet its own priority, from 1 up with no gap (#552):
    /// each rule of <paramref name="modelled"/>, which a save writes from the model, and each rule the
    /// part holds only in its <c>x14</c> extension, which a save writes back as it was loaded. The rules
    /// keep the order of the priorities they have, so a loaded sheet keeps the order Excel gave it.
    /// </summary>
    /// <remarks>
    /// <para>
    /// The two sets were numbered apart: the modelled rules from 1, and each kept rule with the priority it
    /// was loaded with. So <c>B4</c> and <c>B5</c> of <c>cf-copy-before.xlsx</c>, modelled at 4 and 5, were
    /// written at 2 and 3, which the kept <c>B2</c> and <c>B3</c> have.
    /// </para>
    /// <para>
    /// Numbering both sets together, rather than fitting the modelled rules around the kept rules'
    /// priorities, is what holds up when the rules change: a rule added in code has priority 0, the pieces
    /// of a rule an edit cut apart share its priority, and a removed rule leaves a gap. A kept rule is
    /// ordered by the priority the last save gave it (<see cref="XLConditionalFormats.TryGetExtensionRulePriority"/>),
    /// in the terms the modelled rules were renumbered in, and the loaded priority before any save. On a
    /// tie the kept rule goes first. Ties come only from a file that already had a clash, and the save
    /// that wrote one numbered only the modelled rules, and only ever down, so the modelled rule came
    /// after the kept rule.
    /// </para>
    /// <para>
    /// Excel, opening the file this bug wrote and saving it, repairs the clash the other way: it leaves
    /// the modelled rules at 1, 2 and 3 and renumbers the two kept rules to 4 and 5 (driven over COM for
    /// #552). Such a file has lost the order it was written in, so neither numbering recovers it, and
    /// either way each rule ends with a priority of its own. Excel leaves a file this writes exactly as
    /// it is, kept rules interleaved with modelled ones, which is what the fixtures pin.
    /// </para>
    /// <para>
    /// The <c>x14</c> half of a rule written in both schemas is not numbered, because it is not a rule of
    /// its own: the rule in the standard element names it by id in <c>extLst/x14:id</c>, and the two halves
    /// are one rule on one priority. A data bar's half carries no priority at all, and a custom icon set's
    /// repeats the rule's, so numbering the half would split the pair. Such a half keeps the priority it
    /// was loaded with, as it did before this numbering. KNOWN GAP: it therefore does not follow its own
    /// half when that one is renumbered, because only a data bar's id reaches the model
    /// (<c>ConditionalFormatReader.LoadDataBarFormat</c>); the halves part company on a sheet whose rules
    /// changed, as they did before #552.
    /// </para>
    /// <para>
    /// A pivot table names each rule by the priority given here: a modelled rule by its
    /// <see cref="XLConditionalFormat.Priority"/>, a kept rule through its id
    /// (<c>PivotTableDefinitionPartWriter2</c>). Both are written after the sheet.
    /// </para>
    /// </remarks>
    private static void NumberRules(Worksheet worksheet, XLWorksheet xlWorksheet,
        List<XLConditionalFormat> modelled)
    {
        var extensionList = worksheet.Elements<WorksheetExtensionList>().FirstOrDefault();
        if (extensionList is null && modelled.Count == 0)
            return;

        // The ids the standard element names, read before it is rewritten from the model further down, so
        // these are the links the file was loaded with.
        var twinIds = worksheet.Elements<ConditionalFormatting>()
            .SelectMany(block => block.Elements<ConditionalFormattingRule>())
            .SelectMany(rule => rule.Descendants<X14.Id>())
            .Select(id => id.Text)
            .OfType<string>()
            .ToHashSet(StringComparer.OrdinalIgnoreCase);

        var kept = extensionList?.Descendants<X14.ConditionalFormattingRule>()
            .Where(rule => !IsHalfOfModelledRule(rule, twinIds))
            .ToList() ?? [];

        // By priority, then kept before modelled, then the order each set is in.
        var order = new List<(int Priority, bool Modelled, int Index)>(kept.Count + modelled.Count);
        for (var i = 0; i < kept.Count; i++)
            order.Add((KeptPriority(kept[i], xlWorksheet.ConditionalFormats), false, i));
        for (var i = 0; i < modelled.Count; i++)
            order.Add((modelled[i].Priority, true, i));
        order.Sort();

        for (var n = 0; n < order.Count; n++)
        {
            var priority = n + 1;
            var (_, isModelled, index) = order[n];
            if (isModelled)
            {
                modelled[index].Priority = priority;
                continue;
            }

            SetKeptPriority(kept[index], priority, xlWorksheet.ConditionalFormats);
        }
    }

    /// <summary>
    /// Gives a kept <c>x14</c> rule its new priority, in the part and in the model's record of it.
    /// </summary>
    private static void SetKeptPriority(X14.ConditionalFormattingRule rule, int priority,
        XLConditionalFormats conditionalFormats)
    {
        if (rule.Priority?.Value != priority)
            rule.Priority = priority;
        if (rule.Id?.Value is { Length: > 0 } id)
            conditionalFormats.SetExtensionRulePriority(id, priority);
    }

    /// <summary>
    /// Is this <c>x14</c> rule the other half of a rule the model holds, rather than a rule of its own? A
    /// data bar is one by its type, written in both schemas whether or not the standard element still names
    /// it; any other rule by its id being named in <paramref name="twinIds"/>, as a custom icon set's is.
    /// </summary>
    private static bool IsHalfOfModelledRule(X14.ConditionalFormattingRule rule, HashSet<string> twinIds)
        => (rule.Type is { HasValue: true } && rule.Type.Value == ConditionalFormatValues.DataBar)
           || (rule.Id?.Value is { Length: > 0 } id && twinIds.Contains(id));

    /// <summary>
    /// The priority a kept <c>x14</c> rule is ordered by: the one the last save gave it, else the one in
    /// the part. A rule with neither goes last, as a modelled rule loaded without one does.
    /// </summary>
    private static int KeptPriority(X14.ConditionalFormattingRule rule, XLConditionalFormats conditionalFormats)
        => rule.Id?.Value is { Length: > 0 } id && conditionalFormats.TryGetExtensionRulePriority(id, out var priority)
            ? priority
            : rule.Priority?.Value ?? int.MaxValue;

    /// <summary>
    /// Puts into the sheet's <c>x14</c> extension each kept rule that the part does not hold: the rules
    /// of a sheet copied from a loaded one, whose part is new (#515). A loaded sheet's part holds its
    /// kept rules, which are rewritten there in place, so for it this adds nothing. A rule goes in as it
    /// was loaded; the two steps after this write its formula text and range over it.
    /// </summary>
    private static void AddKeptRulesMissingFromPart(Worksheet worksheet, XLWorksheetContentManager cm,
        XLWorksheet xlWorksheet)
    {
        var keptXml = xlWorksheet.ConditionalFormats.ExtensionRuleXml;
        if (keptXml.Count == 0)
            return;

        var idsInPart = worksheet.Elements<WorksheetExtensionList>()
            .SelectMany(list => list.Descendants<X14.ConditionalFormattingRule>())
            .Select(rule => rule.Id?.Value)
            .OfType<string>()
            .ToHashSet(StringComparer.OrdinalIgnoreCase);

        X14.ConditionalFormattings? conditionalFormattings = null;
        foreach (var xml in keptXml)
        {
            var conditionalFormatting = new X14.ConditionalFormatting(xml);
            if (conditionalFormatting.Elements<X14.ConditionalFormattingRule>()
                .Any(rule => rule.Id?.Value is { } id && idsInPart.Contains(id)))
                continue;

            conditionalFormattings ??= GetOrAddConditionalFormattings(worksheet, cm);
            conditionalFormattings.Append(conditionalFormatting);
        }
    }

    /// <summary>
    /// The sheet's <c>x14:conditionalFormattings</c>, added with its extension, and the extension list,
    /// if the sheet has none.
    /// </summary>
    private static X14.ConditionalFormattings GetOrAddConditionalFormattings(Worksheet worksheet,
        XLWorksheetContentManager cm)
    {
        if (!worksheet.Elements<WorksheetExtensionList>().Any())
        {
            var previousElement = cm.GetPreviousElementFor(XLWorksheetContents.WorksheetExtensionList);
            worksheet.InsertAfter(new WorksheetExtensionList(), previousElement);
        }

        var extensionList = worksheet.Elements<WorksheetExtensionList>().First();
        cm.SetElement(XLWorksheetContents.WorksheetExtensionList, extensionList);

        var existing = extensionList.Descendants<X14.ConditionalFormattings>().FirstOrDefault();
        if (existing is not null)
            return existing;

        var extension = new WorksheetExtension { Uri = ConditionalFormattingsExtensionUri };
        extension.AddNamespaceDeclaration("x14", X14Main2009SsNs);
        extensionList.Append(extension);

        var conditionalFormattings = new X14.ConditionalFormattings();
        extension.Append(conditionalFormattings);
        return conditionalFormattings;
    }

    /// <summary>
    /// Writes back the formula text of each <c>x14</c> rule this library keeps but does not model,
    /// where a sheet rename or delete has rewritten it (see
    /// <see cref="XLConditionalFormats.SeedExtensionRuleFormulas"/>). The rest of such a rule is
    /// written as it was loaded.
    /// </summary>
    private static void WriteExtensionRuleFormulas(Worksheet worksheet, XLWorksheet xlWorksheet)
    {
        var extensionList = worksheet.Elements<WorksheetExtensionList>().FirstOrDefault();
        if (extensionList is null)
            return;

        foreach (var rule in extensionList.Descendants<X14.ConditionalFormattingRule>())
            WriteExtensionRuleFormulas(rule, xlWorksheet.ConditionalFormats);
    }

    private static void WriteExtensionRuleFormulas(X14.ConditionalFormattingRule rule,
        XLConditionalFormats conditionalFormats)
    {
        var id = rule.Id?.Value;
        if (id is null || !conditionalFormats.TryGetExtensionRuleFormulas(id, out var formulas))
            return;

        // A rule with another count of formulas is not the rule that was loaded under this id.
        var elements = rule.Descendants<OfficeExcel.Formula>().ToList();
        if (elements.Count != formulas.Length)
            return;

        for (var i = 0; i < formulas.Length; i++)
        {
            if (XmlEncoder.DecodeString(elements[i].Text) != formulas[i])
                elements[i].Text = XmlEncoder.EncodeString(formulas[i]);
        }
    }

    /// <summary>
    /// Writes back the range of each <c>x14</c> rule this library keeps but does not model, where a
    /// row or column insert or delete has moved it (see
    /// <see cref="XLConditionalFormats.SeedExtensionRuleAreas"/>), and removes a rule whose range the
    /// edit removed, as it removes a modelled one. A range that did not move is left as it was
    /// loaded, spelling included.
    /// </summary>
    private static void WriteExtensionRuleRanges(Worksheet worksheet, XLWorksheetContentManager cm,
        XLWorksheet xlWorksheet)
    {
        var extensionList = worksheet.Elements<WorksheetExtensionList>().FirstOrDefault();
        if (extensionList is null)
            return;

        foreach (var conditionalFormatting in extensionList.Descendants<X14.ConditionalFormatting>().ToList())
            WriteExtensionRuleRange(conditionalFormatting, xlWorksheet);

        if (!extensionList.HasChildren)
        {
            extensionList.Remove();
            cm.SetElement(XLWorksheetContents.WorksheetExtensionList, null);
        }
    }

    private static void WriteExtensionRuleRange(X14.ConditionalFormatting conditionalFormatting,
        XLWorksheet xlWorksheet)
    {
        var referenceSequence = conditionalFormatting.GetFirstChild<OfficeExcel.ReferenceSequence>();
        if (referenceSequence is null || !TryGetKeptAreas(conditionalFormatting, xlWorksheet, out var areas))
            return;

        if (areas.Count > 0)
        {
            if (!ReadsAs(referenceSequence.Text, areas))
                referenceSequence.Text = string.Join(" ", areas);
            return;
        }

        // The rules of the element share its range, so none of them applies to anything now.
        var conditionalFormattings = conditionalFormatting.Parent;
        conditionalFormatting.Remove();
        RemoveIfEmpty(conditionalFormattings);
    }

    /// <summary>
    /// The range of a kept rule of <paramref name="conditionalFormatting"/>. Its rules share the
    /// element's range, and an edit moves each of them the same way, so any one of them holds it.
    /// </summary>
    private static bool TryGetKeptAreas(X14.ConditionalFormatting conditionalFormatting, XLWorksheet xlWorksheet,
        [NotNullWhen(true)] out XLAreaList? areas)
    {
        foreach (var rule in conditionalFormatting.Elements<X14.ConditionalFormattingRule>())
        {
            if (rule.Id?.Value is { } id && xlWorksheet.ConditionalFormats.TryGetExtensionRuleAreas(id, out areas))
                return true;
        }

        areas = null;
        return false;
    }

    /// <summary>
    /// Does <paramref name="sqref"/> name exactly <paramref name="areas"/>, in order? <c>C1:C1</c>
    /// reads as <c>C1</c>, so a range that did not move keeps the spelling it was loaded with.
    /// </summary>
    private static bool ReadsAs(string? sqref, XLAreaList areas)
    {
        var tokens = sqref?.Split(' ', StringSplitOptions.RemoveEmptyEntries) ?? [];
        if (tokens.Length != areas.Count)
            return false;

        for (var i = 0; i < tokens.Length; i++)
        {
            if (!Area.TryParse(tokens[i], out var area) || !area.Equals(areas[i]))
                return false;
        }

        return true;
    }

    /// <summary>
    /// Removes <paramref name="element"/> once its last child is gone, and then its parent the same
    /// way, up to but not including the extension list.
    /// </summary>
    private static void RemoveIfEmpty(OpenXmlElement? element)
    {
        while (element is not null and not WorksheetExtensionList && !element.HasChildren)
        {
            var parent = element.Parent;
            element.Remove();
            element = parent;
        }
    }

    private static void WriteExtensionDataBars(
        Worksheet worksheet,
        XLWorksheetContentManager cm,
        XLWorksheet xlWorksheet,
        SaveContext context)
    {
        var exlst = xlWorksheet.ConditionalFormats
            .Where(c => c.ConditionalFormatType == XLConditionalFormatType.DataBar).ToArray();
        if (exlst.Length == 0)
            return;

        var conditionalFormattings = GetOrAddDataBarConditionalFormattings(worksheet, cm);

        foreach (var cfGroup in exlst
                     .GroupBy(
                         c => string.Join(" ", c.Ranges.Select(r => r.RangeAddress.ToStringRelative(false))),
                         c => c,
                         (key, g) => new { RangeId = key, CfList = g.ToList() }
                     )
                )
        {
            foreach (var xlConditionalFormat in cfGroup.CfList.Cast<XLConditionalFormat>())
                WriteExtensionDataBar(conditionalFormattings, xlConditionalFormat, cfGroup.RangeId, context);
        }
    }

    /// <summary>
    /// The sheet's <c>x14:conditionalFormattings</c> for data bars, added in a new extension, and the
    /// extension list, when the sheet has none or only an empty one.
    /// </summary>
    private static X14.ConditionalFormattings GetOrAddDataBarConditionalFormattings(Worksheet worksheet,
        XLWorksheetContentManager cm)
    {
        if (!worksheet.Elements<WorksheetExtensionList>().Any())
        {
            var previousElement = cm.GetPreviousElementFor(XLWorksheetContents.WorksheetExtensionList);
            worksheet.InsertAfter(new WorksheetExtensionList(), previousElement);
        }

        var worksheetExtensionList = worksheet.Elements<WorksheetExtensionList>().First();
        cm.SetElement(XLWorksheetContents.WorksheetExtensionList, worksheetExtensionList);

        var conditionalFormattings = worksheetExtensionList
            .Descendants<X14.ConditionalFormattings>().SingleOrDefault();
        if (conditionalFormattings == null || !conditionalFormattings.Any())
        {
            var worksheetExtension1 = new WorksheetExtension { Uri = ConditionalFormattingsExtensionUri };
            worksheetExtension1.AddNamespaceDeclaration("x14", X14Main2009SsNs);
            worksheetExtensionList.Append(worksheetExtension1);

            conditionalFormattings = new X14.ConditionalFormattings();
            worksheetExtension1.Append(conditionalFormattings);
        }

        return conditionalFormattings;
    }

    /// <summary>
    /// Writes the <c>x14</c> half of a data bar, replacing the element that held the one loaded under its id.
    /// </summary>
    private static void WriteExtensionDataBar(X14.ConditionalFormattings conditionalFormattings,
        XLConditionalFormat xlConditionalFormat, string rangeId, SaveContext context)
    {
        var conditionalFormattingRule = conditionalFormattings
            .Descendants<X14.ConditionalFormattingRule>()
            .SingleOrDefault(r => r.Id == xlConditionalFormat.Id.WrapInBraces());
        if (conditionalFormattingRule != null)
        {
            var conditionalFormat = conditionalFormattingRule
                .Ancestors<X14.ConditionalFormatting>()
                .SingleOrDefault();
            conditionalFormattings.RemoveChild(conditionalFormat);
        }

        var conditionalFormatting = new X14.ConditionalFormatting();
        conditionalFormatting.AddNamespaceDeclaration("xm", XmMain2006);
        conditionalFormatting.Append(XLCFConvertersExtension.Convert(xlConditionalFormat, context));
        var referenceSequence = new OfficeExcel.ReferenceSequence
        { Text = rangeId };
        conditionalFormatting.Append(referenceSequence);

        conditionalFormattings.Append(conditionalFormatting);
    }

    internal static void WriteSparklines(
        Worksheet worksheet,
        XLWorksheetContentManager cm,
        XLWorksheet xlWorksheet)
    {
        const string sparklineGroupsExtensionUri = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}";

        if (!xlWorksheet.SparklineGroups.Any())
        {
            RemoveSparklineExtension(worksheet, cm, sparklineGroupsExtensionUri);
        }
        else
        {
            WriteSparklineGroups(worksheet, cm, xlWorksheet, sparklineGroupsExtensionUri);
        }
    }

    private static void RemoveSparklineExtension(Worksheet worksheet, XLWorksheetContentManager cm,
        string sparklineGroupsExtensionUri)
    {
        var worksheetExtensionList = worksheet.Elements<WorksheetExtensionList>().FirstOrDefault();
        var worksheetExtension = worksheetExtensionList?.Elements<WorksheetExtension>()
            .FirstOrDefault(ext =>
                string.Equals(ext.Uri, sparklineGroupsExtensionUri, StringComparison.InvariantCultureIgnoreCase));

        worksheetExtension?.RemoveAllChildren<X14.SparklineGroups>();

        if (worksheetExtensionList == null)
            return;

        if (worksheetExtension is { HasChildren: false })
            worksheetExtensionList.RemoveChild(worksheetExtension);

        if (!worksheetExtensionList.HasChildren)
        {
            worksheet.RemoveChild(worksheetExtensionList);
            cm.SetElement(XLWorksheetContents.WorksheetExtensionList, null);
        }
    }

    private static void WriteSparklineGroups(Worksheet worksheet, XLWorksheetContentManager cm,
        XLWorksheet xlWorksheet, string sparklineGroupsExtensionUri)
    {
        if (!worksheet.Elements<WorksheetExtensionList>().Any())
        {
            var previousElement = cm.GetPreviousElementFor(XLWorksheetContents.WorksheetExtensionList);
            worksheet.InsertAfter(new WorksheetExtensionList(), previousElement);
        }

        var worksheetExtensionList = worksheet.Elements<WorksheetExtensionList>().First();
        cm.SetElement(XLWorksheetContents.WorksheetExtensionList, worksheetExtensionList);

        var sparklineGroups = worksheetExtensionList.Descendants<X14.SparklineGroups>().SingleOrDefault();

        if (sparklineGroups == null || !sparklineGroups.Any())
        {
            var worksheetExtension1 = new WorksheetExtension { Uri = sparklineGroupsExtensionUri };
            worksheetExtension1.AddNamespaceDeclaration("x14", X14Main2009SsNs);
            worksheetExtensionList.Append(worksheetExtension1);

            sparklineGroups = new X14.SparklineGroups();
            sparklineGroups.AddNamespaceDeclaration("xm", XmMain2006);
            worksheetExtension1.Append(sparklineGroups);
        }
        else
        {
            sparklineGroups.RemoveAllChildren();
        }

        foreach (var xlSparklineGroup in xlWorksheet.SparklineGroups)
        {
            if (!xlSparklineGroup.Any())
                continue;

            var sparklineGroup = CreateSparklineGroup(xlSparklineGroup);
            sparklineGroups.Append(sparklineGroup);
        }

        if (sparklineGroups.ChildElements.Count == 0)
            sparklineGroups.Remove();
    }

    private static X14.SparklineGroup CreateSparklineGroup(IXLSparklineGroup xlSparklineGroup)
    {
        var sparklineGroup = new X14.SparklineGroup();
        sparklineGroup.SetAttribute(new OpenXmlAttribute("xr2", "uid",
            "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2",
            "{A98FF5F8-AE60-43B5-8001-AD89004F45D3}"));

        SetSparklineColors(sparklineGroup, xlSparklineGroup);
        SetSparklineMarkers(sparklineGroup, xlSparklineGroup);
        SetSparklineDisplayOptions(sparklineGroup, xlSparklineGroup);
        SetSparklineAxes(sparklineGroup, xlSparklineGroup);

        var sparklines = new X14.Sparklines(xlSparklineGroup
            .Select(xlSparkline => new X14.Sparkline
            {
                // A sparkline loaded with a data reference that named no range has no source data.
                Formula = new OfficeExcel.Formula(XmlEncoder.EncodeString(
                    xlSparkline.SourceData?.RangeAddress.ToString(XLReferenceStyle.A1, true) ?? "#REF!")),
                ReferenceSequence =
                    new OfficeExcel.ReferenceSequence(xlSparkline.Location.Address.ToString())
            })
        );

        sparklineGroup.Append(sparklines);
        return sparklineGroup;
    }

    private static void SetSparklineColors(X14.SparklineGroup sparklineGroup, IXLSparklineGroup xlSparklineGroup)
    {
        sparklineGroup.FirstMarkerColor =
            new X14.FirstMarkerColor().FromXLiburColor<X14.FirstMarkerColor>(xlSparklineGroup.Style.FirstMarkerColor);
        sparklineGroup.LastMarkerColor =
            new X14.LastMarkerColor().FromXLiburColor<X14.LastMarkerColor>(xlSparklineGroup.Style.LastMarkerColor);
        sparklineGroup.HighMarkerColor =
            new X14.HighMarkerColor().FromXLiburColor<X14.HighMarkerColor>(xlSparklineGroup.Style.HighMarkerColor);
        sparklineGroup.LowMarkerColor =
            new X14.LowMarkerColor().FromXLiburColor<X14.LowMarkerColor>(xlSparklineGroup.Style.LowMarkerColor);
        sparklineGroup.SeriesColor =
            new X14.SeriesColor().FromXLiburColor<X14.SeriesColor>(xlSparklineGroup.Style.SeriesColor);
        sparklineGroup.NegativeColor =
            new X14.NegativeColor().FromXLiburColor<X14.NegativeColor>(xlSparklineGroup.Style.NegativeColor);
        sparklineGroup.MarkersColor =
            new X14.MarkersColor().FromXLiburColor<X14.MarkersColor>(xlSparklineGroup.Style.MarkersColor);
    }

    // A sparkline group is built from the model, so there is nothing loaded to keep: an attribute
    // that holds its schema default is left out, as Excel leaves it out.
    private static void SetSparklineMarkers(X14.SparklineGroup sparklineGroup, IXLSparklineGroup xlSparklineGroup)
    {
        var markers = xlSparklineGroup.ShowMarkers;
        sparklineGroup.High = SchemaDefault.Bool(null, markers.HasFlag(XLSparklineMarkers.HighPoint), false);
        sparklineGroup.Low = SchemaDefault.Bool(null, markers.HasFlag(XLSparklineMarkers.LowPoint), false);
        sparklineGroup.First = SchemaDefault.Bool(null, markers.HasFlag(XLSparklineMarkers.FirstPoint), false);
        sparklineGroup.Last = SchemaDefault.Bool(null, markers.HasFlag(XLSparklineMarkers.LastPoint), false);
        sparklineGroup.Negative = SchemaDefault.Bool(null, markers.HasFlag(XLSparklineMarkers.NegativePoints), false);
        sparklineGroup.Markers = SchemaDefault.Bool(null, markers.HasFlag(XLSparklineMarkers.Markers), false);
    }

    private static void SetSparklineDisplayOptions(X14.SparklineGroup sparklineGroup, IXLSparklineGroup xlSparklineGroup)
    {
        sparklineGroup.DisplayHidden = SchemaDefault.Bool(null, xlSparklineGroup.DisplayHidden, false);
        sparklineGroup.LineWeight = Math.Abs(xlSparklineGroup.LineWeight - DefaultSparklineLineWeight) < XLHelper.Epsilon
            ? null
            : xlSparklineGroup.LineWeight;
        sparklineGroup.Type = SchemaDefault.Enum(null, xlSparklineGroup.Type.ToOpenXml(), X14.SparklineTypeValues.Line);

        // Always written: the model's default is not the schema's, so a missing attribute would read
        // back as another value. Excel writes it on every group too.
        sparklineGroup.DisplayEmptyCellsAs = xlSparklineGroup.DisplayEmptyCellsAs.ToOpenXml();
    }

    /// <summary>The schema default of <c>lineWeight</c>, in points.</summary>
    private const double DefaultSparklineLineWeight = 0.75;

    private static void SetSparklineAxes(X14.SparklineGroup sparklineGroup, IXLSparklineGroup xlSparklineGroup)
    {
        sparklineGroup.AxisColor =
            new X14.AxisColor().FromXLiburColor<X14.AxisColor>(xlSparklineGroup.HorizontalAxis.Color);
        sparklineGroup.DisplayXAxis = SchemaDefault.Bool(null, xlSparklineGroup.HorizontalAxis.IsVisible, false);
        sparklineGroup.RightToLeft = SchemaDefault.Bool(null, xlSparklineGroup.HorizontalAxis.RightToLeft, false);
        sparklineGroup.DateAxis = SchemaDefault.Bool(null, xlSparklineGroup.HorizontalAxis.DateAxis, false);
        if (xlSparklineGroup.HorizontalAxis.DateAxis)
            sparklineGroup.Formula = new OfficeExcel.Formula(XmlEncoder.EncodeString(
                xlSparklineGroup.DateRange!.RangeAddress.ToString(XLReferenceStyle.A1, true)));

        sparklineGroup.MinAxisType = SchemaDefault.Enum(null, xlSparklineGroup.VerticalAxis.MinAxisType.ToOpenXml(),
            X14.SparklineAxisMinMaxValues.Individual);
        if (xlSparklineGroup.VerticalAxis.MinAxisType == XLSparklineAxisMinMax.Custom)
            sparklineGroup.ManualMin = xlSparklineGroup.VerticalAxis.ManualMin;

        sparklineGroup.MaxAxisType = SchemaDefault.Enum(null, xlSparklineGroup.VerticalAxis.MaxAxisType.ToOpenXml(),
            X14.SparklineAxisMinMaxValues.Individual);
        if (xlSparklineGroup.VerticalAxis.MaxAxisType == XLSparklineAxisMinMax.Custom)
            sparklineGroup.ManualMax = xlSparklineGroup.VerticalAxis.ManualMax;
    }
}
