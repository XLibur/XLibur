using System;
using System.Collections.Generic;
using XLibur.Excel.CalcEngine;
using XLibur.Excel.Coordinates;

namespace XLibur.Excel.IO;

/// <summary>
/// H1 spike, not for merge: finds normal formulas filled down a column (the same formula in relative
/// R1C1 terms) while a sheet loads, and gives each cell of a run one shared group, with its A1 text
/// written on demand.
/// </summary>
internal static class FormulaRuns
{
    internal static bool Enabled = Environment.GetEnvironmentVariable("XLIBUR_H1_DETECT") == "1";

    [ThreadStatic] private static XLWorksheet? _sheet;
    [ThreadStatic] private static Dictionary<int, Run>? _runs;

    internal static int Detected;
    internal static int Conversions;

    private sealed class Run
    {
        public SharedFormulaGroup? Group;
        public int LastRow;
        public XLCellFormula? Prev;
        public string? PrevText;
        public Point PrevPoint;
        public int SkipUntilRow;
        public int Failures;
    }

    internal static void Reset()
    {
        _sheet = null;
        _runs = null;
    }

    internal static XLCellFormula LoadNormal(XLWorksheet ws, ReadOnlySpan<char> text, Point p)
    {
        if (!ReferenceEquals(_sheet, ws))
        {
            _sheet = ws;
            _runs = new Dictionary<int, Run>();
        }

        var runs = _runs!;
        if (!runs.TryGetValue(p.Column, out var run))
            runs[p.Column] = run = new Run();

        if (run.Group is { } g && run.LastRow == p.Row - 1 && g.Template!.Matches(text, p))
        {
            run.LastRow = p.Row;
            Detected++;
            return XLCellFormula.NormalDetected(g, p);
        }

        run.Group = null;
        var s = text.ToString();
        var formula = XLCellFormula.NormalA1(s);
        var adjacent = run.Prev is not null && run.PrevPoint.Row == p.Row - 1 && p.Row >= run.SkipUntilRow;
        if (adjacent)
        {
            Conversions++;
            if (FormulaText.TryConvert(run.PrevText!, run.PrevPoint, FormulaNotation.R1C1, out var r1c1, out _)
                && FormulaText.TryCreateA1Template(r1c1, out var template, out _)
                && template is not null
                && template.Matches(text, p))
            {
                var group = new SharedFormulaGroup(r1c1) { Detected = true, Template = template };
                run.Prev!.SetShared(group, run.PrevPoint);
                run.Group = group;
                run.LastRow = p.Row;
                run.Prev = null;
                run.PrevText = null;
                run.Failures = 0;
                Detected += 2;
                return XLCellFormula.NormalDetected(group, p);
            }

            run.Failures++;
            run.SkipUntilRow = p.Row + (1 << Math.Min(run.Failures, 10));
        }

        run.Prev = formula;
        run.PrevText = s;
        run.PrevPoint = p;
        return formula;
    }
}
