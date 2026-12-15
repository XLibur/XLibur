using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using XLibur.Excel;
using XLibur.Excel.CalcEngine;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>
/// Where the normal formula of a cell implicitly intersects a range, against what Excel 16 does
/// (#1232). <c>tools/excel-conformance/Record-ImplicitIntersection.ps1</c> records the files.
/// </summary>
public class ArgumentContextTests
{
    private const string SetupPrefix = "# setup: ";

    /// <summary>
    /// A formula of <c>grid.tsv</c>, the cell it is in, and what Excel made of it: the formula with
    /// the <c>@</c> Excel added, and its value.
    /// </summary>
    public sealed record GridRow(string Setup, string Address, string Formula, string ExcelFormula, FormulaConformance.Answer Excel)
    {
        public override string ToString() => $"{Address} {Formula}";
    }

    [Test]
    [MethodDataSource(nameof(Grid))]
    public async Task NormalFormula_IntersectsARangeWhereExcelDoes(GridRow row)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        foreach (var pair in row.Setup.Split(';'))
        {
            var parts = pair.Split('=', 2);
            ws.Cell(parts[0]).FormulaA1 = parts[1];
        }

        var cell = ws.Cell(row.Address);
        cell.FormulaA1 = row.Formula;
        var actual = FormulaConformance.Encode(cell.Value);

        await Assert.That(FormulaConformance.Matches(row.Excel, actual)).IsTrue()
            .Because($"{row}: Excel {row.Excel}, which it stores as {row.ExcelFormula}; XLibur {actual}.");
    }

    /// <summary>
    /// <c>argument-contexts.tsv</c> has, for each argument of a function, whether Excel intersects an
    /// operator over a range there: at the top of a formula, then inside <c>SUMPRODUCT</c>.
    /// </summary>
    [Test]
    public async Task EachParameter_HasTheContextExcelRecorded()
    {
        using var wb = new XLWorkbook();
        var differences = new List<string>();
        var compared = 0;
        foreach (var line in ReadLines("argument-contexts.tsv").Where(x => x[0] != '#'))
        {
            var f = line.Split('\t');
            var (name, top, nested) = (f[0], f[3], f[4]);
            if (!wb.CalcEngine.Functions.TryGetFunc(name, out FunctionDefinition? function))
                continue;

            for (var i = 0; i < Math.Min(top.Length, nested.Length); ++i)
            {
                // Any other pair is an argument Excel takes no operator in: it needs a reference.
                ArgumentContext? recorded = (top[i], nested[i]) switch
                {
                    ('@', '-') => ArgumentContext.Inherit,
                    ('-', '-') => ArgumentContext.Array,
                    ('@', '@') => ArgumentContext.Value,
                    _ => null,
                };
                if (recorded is null)
                    continue;

                compared++;
                var actual = function!.ArgumentContextOf(i);
                if (actual != recorded)
                    differences.Add($"{name} argument {i + 1}: Excel {recorded}, XLibur {actual}");
            }
        }

        await Assert.That(differences).IsEmpty();
        await Assert.That(compared).IsGreaterThan(1000);
    }

    public static IEnumerable<Func<GridRow>> Grid()
    {
        var lines = ReadLines("grid.tsv");
        var setup = lines.Single(x => x.StartsWith(SetupPrefix, StringComparison.Ordinal))[SetupPrefix.Length..];
        foreach (var line in lines.Where(x => x[0] != '#'))
        {
            var f = line.Split('\t');
            yield return () => new GridRow(setup, f[0], f[1], f[2], new FormulaConformance.Answer(f[4], f[3]));
        }
    }

    private static List<string> ReadLines(string fileName)
    {
        var assembly = typeof(ArgumentContextTests).Assembly;
        var name = assembly.GetManifestResourceNames()
            .Single(x => x.EndsWith(".ImplicitIntersection." + fileName, StringComparison.Ordinal));
        using var reader = new StreamReader(assembly.GetManifestResourceStream(name)!);
        var lines = new List<string>();
        while (reader.ReadLine() is { Length: > 0 } line)
            lines.Add(line);

        return lines;
    }
}
