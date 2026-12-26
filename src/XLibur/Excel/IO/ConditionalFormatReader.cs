using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;
using XLibur.Excel.ConditionalFormats;
using XLibur.Excel.Coordinates;
using XLibur.Extensions;
using XLibur.Utils;
using OfficeExcel = DocumentFormat.OpenXml.Office.Excel;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;

namespace XLibur.Excel.IO;

/// <summary>
/// Reads conditional formatting rules and worksheet extensions (sparklines, data bars). Data validations in the extension are read by <see cref="DataValidationReader"/>.
/// </summary>
internal static class ConditionalFormatReader
{
    /// <summary>
    /// Loads the conditional formatting.
    /// </summary>
    // https://msdn.microsoft.com/en-us/library/documentformat.openxml.spreadsheet.conditionalformattingrule%28v=office.15%29.aspx?f=255&MSPPError=-2147217396
    internal static void LoadConditionalFormatting(ConditionalFormatting conditionalFormatting, XLWorksheet ws,
        Dictionary<int, DifferentialFormat> differentialFormats, LoadContext context)
    {
        if (conditionalFormatting == null) return;

        // The range (sqref) is required by the schema; with none there is nothing to apply the
        // rules to, so skip them rather than fail the load.
        if (conditionalFormatting.SequenceOfReferences?.Items is not { Count: > 0 } references)
            return;

        foreach (var fr in conditionalFormatting.Elements<ConditionalFormattingRule>())
        {
            var ranges = references
                .Select(sor => ws.Range(sor.Value!)!);
            var conditionalFormat = new XLConditionalFormat(ranges);

            conditionalFormat.StopIfTrue = OpenXmlHelper.GetBooleanValueAsBool(fr.StopIfTrue, false);

            if (fr.FormatId != null)
                LoadConditionalFormatStyle(fr, conditionalFormat, differentialFormats);

            // The conditional formatting type is compulsory. If it doesn't exist, skip the entire rule.
            if (fr.Type == null) continue;
            conditionalFormat.ConditionalFormatType = fr.Type.Value.ToXLibur();
            conditionalFormat.Priority = fr.Priority?.Value ?? int.MaxValue;

            LoadConditionalFormatFormulas(fr, conditionalFormat);

            if (!string.IsNullOrWhiteSpace(fr.Text))
                conditionalFormat.Values.Add(new XLFormula { _value = fr.Text.Value!, IsFormula = false });

            LoadTypeAttributes(fr, conditionalFormat);
            LoadScaleBarOrIconSet(fr, conditionalFormat);

            AddLoadedConditionalFormat(conditionalFormatting, ws, context, conditionalFormat);
        }
    }

    /// <summary>
    /// A pivot table's conditional format is kept aside for the pivot table; any other goes to the sheet.
    /// </summary>
    private static void AddLoadedConditionalFormat(ConditionalFormatting conditionalFormatting, XLWorksheet ws,
        LoadContext context, XLConditionalFormat conditionalFormat)
    {
        var isPivotTableFormatting = conditionalFormatting.Pivot?.Value ?? false;
        if (isPivotTableFormatting)
            context.AddPivotTableCf(ws.Name, conditionalFormat);
        else
            ws.ConditionalFormats.Add(conditionalFormat);
    }

    private static void LoadConditionalFormatStyle(ConditionalFormattingRule fr,
        XLConditionalFormat conditionalFormat, Dictionary<int, DifferentialFormat> differentialFormats)
    {
        // A rule naming a differential format the styles part does not have formats nothing.
        if (!differentialFormats.TryGetValue((int)fr.FormatId!.Value, out var dxf))
            return;

        // One decode of the whole dxf, then apply the key - rather than four per-aspect decodes
        // through a second implementation. This is what makes a conditional format's font name,
        // family, charset and alignment survive a load; see spec 28.
        var key = StyleDecoder.Decode(dxf, conditionalFormat.StyleValue.Key);
        conditionalFormat.InnerStyle = new XLStyle(conditionalFormat, key);

        // A conditional format cannot apply alignment, and XLibur does not write it for one.
        var loadedDxf = (DifferentialFormat)dxf.CloneNode(true);
        loadedDxf.Alignment = null;
        conditionalFormat.LoadedDxf = (conditionalFormat.StyleValue, loadedDxf.OuterXml);
    }

    private static void LoadConditionalFormatFormulas(ConditionalFormattingRule fr,
        XLConditionalFormat conditionalFormat)
    {
        if (conditionalFormat.ConditionalFormatType == XLConditionalFormatType.CellIs)
            LoadCellIsFormulas(fr, conditionalFormat);
        else if (conditionalFormat.ConditionalFormatType == XLConditionalFormatType.Expression)
            LoadExpressionFormula(fr, conditionalFormat);
    }

    private static void LoadCellIsFormulas(ConditionalFormattingRule fr, XLConditionalFormat conditionalFormat)
    {
        // The operator is optional; the schema default is lessThan.
        conditionalFormat.Operator = fr.Operator is { HasValue: true } op
            ? op.Value.ToXLibur()
            : XLCFOperator.LessThan;

        var nonEmptyFormulas = fr.Elements<Formula>()
            .Where(static f => !string.IsNullOrEmpty(f.Text))
            .Select(f => GetFormula(XmlEncoder.DecodeString(f.Text)))
            .ToList();
        if (conditionalFormat.Operator is XLCFOperator.Between or XLCFOperator.NotBetween)
        {
            var formulas = nonEmptyFormulas.Take(2).ToList();
            if (formulas.Count != 2)
                throw PartStructureException.IncorrectElementsCount();

            conditionalFormat.Values.Add(formulas[0]);
            conditionalFormat.Values.Add(formulas[1]);
        }
        else
        {
            var operatorArg = nonEmptyFormulas.FirstOrDefault();
            if (operatorArg is null)
                throw PartStructureException.IncorrectElementsCount();

            conditionalFormat.Values.Add(operatorArg);
        }
    }

    private static void LoadExpressionFormula(ConditionalFormattingRule fr, XLConditionalFormat conditionalFormat)
    {
        var formula = fr.Elements<Formula>()
            .FirstOrDefault(static f => !string.IsNullOrEmpty(f.Text));

        if (formula is null)
            throw PartStructureException.IncorrectElementsCount();

        conditionalFormat.Values.Add(GetFormula(XmlEncoder.DecodeString(formula.Text)));
    }

    /// <summary>
    /// The attributes that only a top-10, time-period or above-average rule has.
    /// </summary>
    private static void LoadTypeAttributes(ConditionalFormattingRule fr, XLConditionalFormat conditionalFormat)
    {
        switch (conditionalFormat.ConditionalFormatType)
        {
            case XLConditionalFormatType.Top10:
                LoadTop10(fr, conditionalFormat);
                break;
            case XLConditionalFormatType.TimePeriod:
                conditionalFormat.TimePeriod = fr.TimePeriod != null
                    ? fr.TimePeriod.Value.ToXLibur()
                    : XLTimePeriod.Yesterday;
                break;
            case XLConditionalFormatType.AboveAverage:
                LoadAboveAverage(fr, conditionalFormat);
                break;
            default:
                // No other type has any of these attributes.
                break;
        }
    }

    private static void LoadTop10(ConditionalFormattingRule fr, XLConditionalFormat conditionalFormat)
    {
        if (fr.Percent != null)
            conditionalFormat.Percent = fr.Percent.Value;
        if (fr.Bottom != null)
            conditionalFormat.Bottom = fr.Bottom.Value;
        if (fr.Rank != null)
            conditionalFormat.Values.Add(GetFormula(fr.Rank.Value.ToString()));
    }

    /// <summary>
    /// The attributes that say which values an above- or below-average rule formats. A missing attribute
    /// takes its schema default: above the average, not equal to it, and no standard deviation (#743).
    /// </summary>
    private static void LoadAboveAverage(ConditionalFormattingRule fr, XLConditionalFormat conditionalFormat)
    {
        conditionalFormat.AboveAverage = OpenXmlHelper.GetBooleanValueAsBool(fr.AboveAverage, true);
        conditionalFormat.EqualAverage = OpenXmlHelper.GetBooleanValueAsBool(fr.EqualAverage, false);
        conditionalFormat.StdDev = fr.StdDev is { HasValue: true } stdDev ? stdDev.Value : null;
    }

    private static void LoadScaleBarOrIconSet(ConditionalFormattingRule fr, XLConditionalFormat conditionalFormat)
    {
        if (fr.Elements<ColorScale>().FirstOrDefault() is { } colorScale)
        {
            ExtractConditionalFormatValueObjects(conditionalFormat, colorScale);
        }
        else if (fr.Elements<DataBar>().FirstOrDefault() is { } dataBar)
        {
            LoadDataBarFormat(fr, conditionalFormat, dataBar);
        }
        else if (fr.Elements<IconSet>().FirstOrDefault() is { } iconSet)
        {
            LoadIconSetFormat(conditionalFormat, iconSet);
        }
    }

    private static void LoadDataBarFormat(ConditionalFormattingRule fr, XLConditionalFormat conditionalFormat,
        DataBar dataBar)
    {
        if (dataBar.ShowValue != null)
            conditionalFormat.ShowBarOnly = !dataBar.ShowValue.Value;

        // A bar with no x14 twin (Excel 2007) is drawn from the lengths of this element, whose
        // schema defaults are 10 and 90; Excel resaves such a bar as it was (checked over COM). The
        // twin, when there is one, replaces these (see LoadX14DataBarAttributes).
        conditionalFormat.BarMinLength = dataBar.MinLength?.Value ?? 10;
        conditionalFormat.BarMaxLength = dataBar.MaxLength?.Value ?? 90;

        var id = fr.Descendants<X14.Id>().FirstOrDefault();
        if (id is { Text: not null } && TryParseRuleId(id.Text, out var ruleId))
            conditionalFormat.Id = ruleId;

        ExtractConditionalFormatValueObjects(conditionalFormat, dataBar);
    }

    /// <summary>
    /// The id that pairs a rule with its x14 twin. Excel writes it in braces; the braces carry no
    /// meaning, so a bare GUID pairs as well.
    /// </summary>
    private static bool TryParseRuleId(string text, out Guid id) => Guid.TryParse(text.Trim(), out id);

    private static void LoadIconSetFormat(XLConditionalFormat conditionalFormat, IconSet iconSet)
    {
        if (iconSet.ShowValue != null)
            conditionalFormat.ShowIconOnly = !iconSet.ShowValue.Value;
        if (iconSet.Reverse != null)
            conditionalFormat.ReverseIconOrder = iconSet.Reverse.Value;

        conditionalFormat.IconSetStyle = iconSet.IconSetValue != null
            ? iconSet.IconSetValue.Value.ToXLibur()
            : XLIconSetStyle.ThreeTrafficLights1;

        ExtractConditionalFormatValueObjects(conditionalFormat, iconSet);
    }

    internal static void LoadExtensions(WorksheetExtensionList extensions, XLWorksheet ws, XLWorkbook workbook)
    {
        if (extensions == null)
        {
            return;
        }

        DataValidationReader.LoadExtensionDataValidations(extensions, ws);
        LoadX14DataBarExtensions(extensions, ws);
        LoadX14ExtensionRuleFormulas(extensions, ws);
        KeepX14ExtensionRuleXml(extensions, ws);
        LoadSparklineGroups(extensions, ws, workbook);
    }

    /// <summary>
    /// Is <paramref name="rule"/> an <c>x14</c> rule this library keeps without modelling it? A data bar
    /// rule is modelled, with its twin in the main part (see <see cref="LoadX14DataBarExtensions"/>),
    /// and a rule with no id cannot be found again to be written back.
    /// </summary>
    private static bool IsKept(X14.ConditionalFormattingRule rule)
        => !(rule.Type is { HasValue: true } && rule.Type.Value == ConditionalFormatValues.DataBar)
           && !string.IsNullOrEmpty(rule.Id?.Value);

    /// <summary>
    /// Keeps the XML of each <c>x14:conditionalFormatting</c> element that holds a kept rule, with the
    /// element's other rules taken out, so that a copy of the sheet can write the kept rules into its
    /// own part (#515). A data bar rule is one of those taken out: a copy writes it from the model.
    /// </summary>
    private static void KeepX14ExtensionRuleXml(WorksheetExtensionList extensions, XLWorksheet ws)
    {
        foreach (var conditionalFormatting in extensions.Descendants<X14.ConditionalFormatting>())
        {
            if (!conditionalFormatting.Elements<X14.ConditionalFormattingRule>().Any(IsKept))
                continue;

            var kept = (X14.ConditionalFormatting)conditionalFormatting.CloneNode(true);
            foreach (var rule in kept.Elements<X14.ConditionalFormattingRule>().Where(r => !IsKept(r)).ToList())
                rule.Remove();

            ws.ConditionalFormats.SeedExtensionRuleXml(kept.OuterXml);
        }
    }

    /// <summary>
    /// Keeps the formula text and the range of each <c>x14</c> conditional format rule this library
    /// does not model, so that a sheet rename or delete can rewrite the text and a row or column
    /// insert or delete can move the range. Excel writes a rule that refers to another sheet only in
    /// the extension, and XLibur writes such a rule back as it was loaded, so these are all of it
    /// XLibur holds. A data bar rule is modelled, with its twin in the main part (see
    /// <see cref="LoadX14DataBarExtensions"/>), so it is not kept here.
    /// </summary>
    private static void LoadX14ExtensionRuleFormulas(WorksheetExtensionList extensions, XLWorksheet ws)
    {
        foreach (var rule in extensions.Descendants<X14.ConditionalFormattingRule>())
        {
            if (!IsKept(rule))
                continue;

            var id = rule.Id?.Value;
            if (string.IsNullOrEmpty(id))
                continue;

            SeedExtensionRule(rule, id, ws);
        }
    }

    /// <summary>
    /// Keeps the formula text, range and priority of one kept <c>x14</c> rule under its <paramref name="id"/>.
    /// </summary>
    private static void SeedExtensionRule(X14.ConditionalFormattingRule rule, string id, XLWorksheet ws)
    {
        var formulas = rule.Descendants<OfficeExcel.Formula>().Select(f => XmlEncoder.DecodeString(f.Text)).ToArray();
        if (formulas.Length > 0)
            ws.ConditionalFormats.SeedExtensionRuleFormulas(id, formulas);

        if (TryReadRuleAreas(rule.Parent as X14.ConditionalFormatting, out var areas))
            ws.ConditionalFormats.SeedExtensionRuleAreas(id, areas);

        if (rule.Priority?.Value is { } priority)
            ws.ConditionalFormats.SetExtensionRulePriority(id, priority);
    }

    /// <summary>
    /// The range an <c>x14</c> rule applies to, its element's <c>xm:sqref</c>, as areas.
    /// </summary>
    /// <returns>
    /// <c>false</c> for a range this cannot read as areas, such as a whole column (<c>C:C</c>), and for
    /// a pivot table's rule, whose range the pivot table owns. Such a range is kept as it was loaded.
    /// </returns>
    private static bool TryReadRuleAreas(X14.ConditionalFormatting? conditionalFormatting,
        [NotNullWhen(true)] out XLAreaList? areas)
    {
        areas = null;
        if (conditionalFormatting is null || (conditionalFormatting.Pivot?.Value ?? false))
            return false;

        var text = conditionalFormatting.GetFirstChild<OfficeExcel.ReferenceSequence>()?.Text;
        if (string.IsNullOrWhiteSpace(text))
            return false;

        var list = new List<Area>();
        foreach (var token in text.Split(' ', StringSplitOptions.RemoveEmptyEntries))
        {
            if (!Area.TryParse(token, out var area))
                return false;

            list.Add(area);
        }

        areas = new XLAreaList(list);
        return true;
    }

    private static void LoadX14DataBarExtensions(WorksheetExtensionList extensions, XLWorksheet ws)
    {
        foreach (var conditionalFormattingRule in extensions
                     .Descendants<X14.ConditionalFormattingRule>()
                     .Where(cf =>
                         cf.Type is { HasValue: true }
                         && cf.Type.Value == ConditionalFormatValues.DataBar))
        {
            if (conditionalFormattingRule.Id?.Value is not { } twinId || !TryParseRuleId(twinId, out var ruleId))
                continue;

            var xlConditionalFormat = ws.ConditionalFormats
                .Cast<XLConditionalFormat>()
                .SingleOrDefault(cf => cf.Id == ruleId);
            if (xlConditionalFormat == null) continue;

            // Every child of the x14 data bar is optional. Excel leaves out the negative fill when
            // the negative bar is the colour of the positive one (negativeBarColorSameAsPositive), and
            // the border colours when the bar has no border.
            var negativeFillColor = conditionalFormattingRule
                .Descendants<X14.NegativeFillColor>().SingleOrDefault();
            if (negativeFillColor != null)
                xlConditionalFormat.Colors.Add(negativeFillColor.ToXLiburColor());

            var x14DataBar = conditionalFormattingRule
                .Descendants<X14.DataBar>().SingleOrDefault();
            if (x14DataBar != null)
                LoadX14DataBarAttributes(x14DataBar, xlConditionalFormat);

            LoadX14DataBarColors(conditionalFormattingRule, xlConditionalFormat);
        }
    }

    private static void LoadX14DataBarColors(X14.ConditionalFormattingRule rule, XLConditionalFormat conditionalFormat)
    {
        if (rule.Descendants<X14.BarAxisColor>().SingleOrDefault() is { } barAxisColor)
            conditionalFormat.BarAxisColor = barAxisColor.ToXLiburColor();

        if (rule.Descendants<X14.BorderColor>().SingleOrDefault() is { } borderColor)
            conditionalFormat.BarBorderColor = borderColor.ToXLiburColor();

        if (rule.Descendants<X14.NegativeBorderColor>().SingleOrDefault() is { } negativeBorderColor)
            conditionalFormat.NegativeBarBorderColor = negativeBorderColor.ToXLiburColor();
    }

    /// <summary>
    /// The attributes of an <c>x14:dataBar</c>. A missing attribute takes its schema default: the bar
    /// runs from 10 to 90 percent of the cell, has no border, and its negative bar has the positive
    /// bar's border colour but not its fill colour.
    /// </summary>
    private static void LoadX14DataBarAttributes(X14.DataBar x14DataBar, XLConditionalFormat conditionalFormat)
    {
        if (x14DataBar.Gradient != null)
            conditionalFormat.Gradient = x14DataBar.Gradient.Value;
        if (x14DataBar.AxisPosition != null)
            conditionalFormat.BarAxisPosition = x14DataBar.AxisPosition.Value.ToXLibur();

        conditionalFormat.BarBorder = OpenXmlHelper.GetBooleanValueAsBool(x14DataBar.Border, false);
        conditionalFormat.NegativeBarColorSameAsPositive =
            OpenXmlHelper.GetBooleanValueAsBool(x14DataBar.NegativeBarColorSameAsPositive, false);
        conditionalFormat.NegativeBarBorderColorSameAsPositive =
            OpenXmlHelper.GetBooleanValueAsBool(x14DataBar.NegativeBarBorderColorSameAsPositive, true);
        conditionalFormat.BarMinLength = x14DataBar.MinLength?.Value ?? 10;
        conditionalFormat.BarMaxLength = x14DataBar.MaxLength?.Value ?? 90;
    }

    private static void LoadSparklineGroups(WorksheetExtensionList extensions, XLWorksheet ws, XLWorkbook workbook)
    {
        foreach (var slg in extensions
                     .Descendants<X14.SparklineGroups>()
                     .SelectMany(sparklineGroups => sparklineGroups.Descendants<X14.SparklineGroup>()))
        {
            var xlSparklineGroup = (XLSparklineGroup)((XLSparklineGroups)ws.SparklineGroups).Add();

            // The date range is optional, and only a row or a column of cells can be one.
            if (slg.Formula is not null &&
                TryResolveSparklineRange(workbook, ws, XmlEncoder.DecodeString(slg.Formula.Text)) is { } dateRange &&
                IsSingleLine(dateRange))
            {
                xlSparklineGroup.DateRange = dateRange;
            }

            LoadSparklineStyle(slg, xlSparklineGroup);
            LoadSparklineProperties(slg, xlSparklineGroup);
            LoadSparklineMarkers(slg, xlSparklineGroup);
            LoadSparklineAxes(slg, xlSparklineGroup);

            foreach (var sl in slg.Descendants<X14.Sparklines>().SelectMany(sls => sls.Descendants<X14.Sparkline>()))
                LoadSparkline(sl, xlSparklineGroup, workbook, ws);

            // A group with no sparkline has nothing to draw, and the writer leaves it out anyway.
            if (!xlSparklineGroup.Any())
                ws.SparklineGroups.Remove(xlSparklineGroup);
        }
    }

    /// <summary>
    /// Adds one sparkline to the group. A sparkline needs both its cell (<c>xm:sqref</c>) and its data
    /// range (<c>xm:f</c>). One that lacks either, or whose cell is not a single cell, or whose data
    /// is not a row or a column, has nothing to draw and is skipped without failing the load. A data
    /// reference that names no range, such as one to a deleted sheet, keeps the sparkline as an
    /// invalid one (no source data), as it always has.
    /// </summary>
    private static void LoadSparkline(X14.Sparkline sl, XLSparklineGroup xlSparklineGroup, XLWorkbook workbook,
        XLWorksheet ws)
    {
        if (sl.ReferenceSequence is null || sl.Formula is null || string.IsNullOrWhiteSpace(sl.Formula.Text))
            return;

        if (TryResolveSparklineRange(workbook, ws, sl.ReferenceSequence.Text) is not { } location ||
            location.Worksheet != ws || location.RowCount() != 1 || location.ColumnCount() != 1)
            return;

        var sourceData = TryResolveSparklineRange(workbook, ws, XmlEncoder.DecodeString(sl.Formula.Text));
        if (sourceData is not null && !IsSingleLine(sourceData))
            return;

        _ = new XLSparkline(xlSparklineGroup, location.FirstCell(), sourceData);
    }

    private static bool IsSingleLine(IXLRange range) => range.RowCount() == 1 || range.ColumnCount() == 1;

    /// <summary>
    /// The range a sparkline reference points at, or null if it is empty or does not name a range.
    /// </summary>
    private static IXLRange? TryResolveSparklineRange(XLWorkbook workbook, XLWorksheet ws, string? reference)
    {
        // A sparkline never refers to a table, and a '[' would send the lookup to one that may not exist.
        if (string.IsNullOrWhiteSpace(reference) || reference.Contains('['))
            return null;

        // Only an address without a sheet name belongs to this sheet. One naming a sheet that is gone
        // would otherwise be read as the same cells on this sheet, which ws.Range does with the name.
        try
        {
            return workbook.Range(reference) ?? (reference.Contains('!') ? null : ws.Range(reference));
        }
        catch (Exception ex) when (ex is ArgumentException or OverflowException)
        {
            // An address that passes the syntax check can still lie outside the sheet, such as row 1048577.
            return null;
        }
    }

    private static void LoadSparklineStyle(X14.SparklineGroup slg, XLSparklineGroup xlSparklineGroup)
    {
        var xlSparklineStyle = xlSparklineGroup.Style;
        if (slg.FirstMarkerColor != null)
            xlSparklineStyle.FirstMarkerColor = slg.FirstMarkerColor.ToXLiburColor();
        if (slg.LastMarkerColor != null) xlSparklineStyle.LastMarkerColor = slg.LastMarkerColor.ToXLiburColor();
        if (slg.HighMarkerColor != null) xlSparklineStyle.HighMarkerColor = slg.HighMarkerColor.ToXLiburColor();
        if (slg.LowMarkerColor != null) xlSparklineStyle.LowMarkerColor = slg.LowMarkerColor.ToXLiburColor();
        if (slg.SeriesColor != null) xlSparklineStyle.SeriesColor = slg.SeriesColor.ToXLiburColor();
        if (slg.NegativeColor != null) xlSparklineStyle.NegativeColor = slg.NegativeColor.ToXLiburColor();
        if (slg.MarkersColor != null) xlSparklineStyle.MarkersColor = slg.MarkersColor.ToXLiburColor();
        xlSparklineGroup.Style = xlSparklineStyle;
    }

    private static void LoadSparklineProperties(X14.SparklineGroup slg, XLSparklineGroup xlSparklineGroup)
    {
        if (slg.DisplayHidden != null) xlSparklineGroup.DisplayHidden = slg.DisplayHidden;
        if (slg.LineWeight != null) xlSparklineGroup.LineWeight = slg.LineWeight;
        if (slg.Type != null) xlSparklineGroup.Type = slg.Type.Value.ToXLibur();
        if (slg.DisplayEmptyCellsAs != null)
            xlSparklineGroup.DisplayEmptyCellsAs = slg.DisplayEmptyCellsAs.Value.ToXLibur();
    }

    private static void LoadSparklineMarkers(X14.SparklineGroup slg, XLSparklineGroup xlSparklineGroup)
    {
        xlSparklineGroup.ShowMarkers = XLSparklineMarkers.None;
        if (OpenXmlHelper.GetBooleanValueAsBool(slg.Markers, false))
            xlSparklineGroup.ShowMarkers |= XLSparklineMarkers.Markers;
        if (OpenXmlHelper.GetBooleanValueAsBool(slg.High, false))
            xlSparklineGroup.ShowMarkers |= XLSparklineMarkers.HighPoint;
        if (OpenXmlHelper.GetBooleanValueAsBool(slg.Low, false))
            xlSparklineGroup.ShowMarkers |= XLSparklineMarkers.LowPoint;
        if (OpenXmlHelper.GetBooleanValueAsBool(slg.First, false))
            xlSparklineGroup.ShowMarkers |= XLSparklineMarkers.FirstPoint;
        if (OpenXmlHelper.GetBooleanValueAsBool(slg.Last, false))
            xlSparklineGroup.ShowMarkers |= XLSparklineMarkers.LastPoint;
        if (OpenXmlHelper.GetBooleanValueAsBool(slg.Negative, false))
            xlSparklineGroup.ShowMarkers |= XLSparklineMarkers.NegativePoints;
    }

    private static void LoadSparklineAxes(X14.SparklineGroup slg, XLSparklineGroup xlSparklineGroup)
    {
        if (slg.AxisColor != null)
            xlSparklineGroup.HorizontalAxis.Color = slg.AxisColor.ToXLiburColor();
        if (slg.DisplayXAxis != null) xlSparklineGroup.HorizontalAxis.IsVisible = slg.DisplayXAxis;
        if (slg.RightToLeft != null) xlSparklineGroup.HorizontalAxis.RightToLeft = slg.RightToLeft;

        if (slg.ManualMax != null) xlSparklineGroup.VerticalAxis.ManualMax = slg.ManualMax;
        if (slg.ManualMin != null) xlSparklineGroup.VerticalAxis.ManualMin = slg.ManualMin;
        if (slg.MinAxisType != null)
            xlSparklineGroup.VerticalAxis.MinAxisType = slg.MinAxisType.Value.ToXLibur();
        if (slg.MaxAxisType != null)
            xlSparklineGroup.VerticalAxis.MaxAxisType = slg.MaxAxisType.Value.ToXLibur();
    }

    internal static XLFormula GetFormula(string value)
    {
        var formula = new XLFormula();
        formula._value = value;
        formula.IsFormula = !(value[0] == '"' && value.EndsWith('"'));
        return formula;
    }

    internal static void ExtractConditionalFormatValueObjects(XLConditionalFormat conditionalFormat,
        OpenXmlElement element)
    {
        foreach (var c in element.Elements<ConditionalFormatValueObject>())
            AddValueObject(conditionalFormat, c);

        foreach (var c in element.Elements<Color>())
        {
            conditionalFormat.Colors.Add(c.ToXLiburColor());
        }
    }

    private static void AddValueObject(XLConditionalFormat conditionalFormat, ConditionalFormatValueObject c)
    {
        if (c.Type != null)
            conditionalFormat.ContentTypes.Add(c.Type.Value.ToXLibur());
        conditionalFormat.Values.Add(c.Val != null ? new XLFormula { Value = XmlEncoder.DecodeString(c.Val.Value) } : null!);
        conditionalFormat.IconSetOperators.Add(GetIconSetOperator(c));
    }

    /// <summary>
    /// The icon set operator of a value object; <c>gte</c> defaults to <c>true</c> when absent.
    /// </summary>
    private static XLCFIconSetOperator GetIconSetOperator(ConditionalFormatValueObject c)
    {
        if (c.GreaterThanOrEqual == null || c.GreaterThanOrEqual.Value)
            return XLCFIconSetOperator.EqualOrGreaterThan;

        return XLCFIconSetOperator.GreaterThan;
    }
}
