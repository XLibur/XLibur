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
    /// <c>argument-contexts.tsv</c> has, for each argument of a function, whether Excel writes an
    /// <c>@</c> there, at the top of a formula and then inside <c>SUMPRODUCT</c>: before a range
    /// under an operator, before an array constant, which it also has inside <c>SUM</c>, before
    /// a call that returns an array, and before a range given bare to a parameter XLibur registers
    /// as taking a range.
    /// </summary>
    [Test]
    public async Task EachParameter_HasTheContextsExcelRecorded()
    {
        using var wb = new XLWorkbook();
        var differences = new List<string>();
        var compared = 0;
        foreach (var line in ReadLines("argument-contexts.tsv").Where(x => x[0] != '#'))
        {
            var f = line.Split('\t');
            var name = f[0];
            if (!wb.CalcEngine.Functions.TryGetFunc(name, out FunctionDefinition? function))
                continue;

            for (var i = 0; i < f[3].Length; ++i)
            {
                var actual = function!.ArgumentContextOf(i);
                Compare("ranges", RecordedContext(i, f[3], f[4]), actual.Ranges);
                Compare("constants", RecordedContext(i, f[5], f[6], f[7]), actual.Constants);
                Compare("calls", RecordedContext(i, f[8], f[9]), actual.Ranges);
                if (!function.IsParameterSingleValue(i))
                    Compare("ranges given bare", RecordedContext(i, f[10], f[11]), actual.TakesValue ? actual.Ranges : ArgumentContext.Array);

                void Compare(string kind, ArgumentContext? recorded, ArgumentContext xlibur)
                {
                    if (recorded is null)
                        return;

                    compared++;
                    if (xlibur != recorded)
                        differences.Add($"{name} argument {i + 1}, {kind}: Excel {recorded}, XLibur {xlibur}");
                }
            }
        }

        await Assert.That(differences).IsEmpty();
        await Assert.That(compared).IsGreaterThan(3000);
    }

    /// <summary>
    /// The last column of <c>argument-contexts.tsv</c> has where Excel writes an <c>@</c> before a
    /// call of the function: as an argument of <c>SUM</c>, as the index of <c>CHOOSE</c> and as the
    /// row of <c>INDEX</c>, the last two inside <c>SUMPRODUCT</c>.
    /// </summary>
    [Test]
    public async Task EachFunction_HasTheCallResultExcelRecorded()
    {
        using var wb = new XLWorkbook();
        var differences = new List<string>();
        var compared = 0;
        foreach (var line in ReadLines("argument-contexts.tsv").Where(x => x[0] != '#'))
        {
            var f = line.Split('\t');
            if (!wb.CalcEngine.Functions.TryGetFunc(f[0], out FunctionDefinition? function))
                continue;

            // 'R' is a function Excel refuses with a range for each argument.
            CallResult? recorded = f[12] switch
            {
                "@@@" => CallResult.Operand,
                "-@@" => CallResult.Reference,
                "--@" or "---" => CallResult.Constant,
                _ => null,
            };
            if (recorded is null)
                continue;

            compared++;
            if (function!.ResultContext != recorded)
                differences.Add($"{f[0]}: Excel {recorded}, XLibur {function.ResultContext}");
        }

        await Assert.That(differences).IsEmpty();
        await Assert.That(compared).IsGreaterThan(300);
    }

    [Test]
    public async Task EachRecordedFunction_HasWellFormedContexts()
    {
        foreach (var name in ArgumentContexts.RecordedFunctions)
            await Assert.That(ArgumentContexts.Of(name)).IsNotEmpty().Because(name);
    }

    [Test]
    [Arguments("IAI")]
    [Arguments("IX")]
    [Arguments("ia")]
    public async Task Parse_RejectsLettersThatAreNotPairsOfContexts(string letters)
    {
        await Assert.That(() => ArgumentContexts.Parse(letters)).Throws<ArgumentException>();
    }

    // The patterns of an argument at the top of a formula, for a constant inside SUM, and inside
    // SUMPRODUCT. Any other is an argument Excel refuses that way: it needs a reference.
    private static ArgumentContext? RecordedContext(int index, params string[] patterns)
    {
        if (patterns.Any(x => index >= x.Length))
            return null;

        return string.Concat(patterns.Select(x => x[index])) switch
        {
            "@-" or "@--" => ArgumentContext.Inherit,
            "--" or "---" => ArgumentContext.Array,
            "@@" or "@@@" => ArgumentContext.Value,
            "@@-" => ArgumentContext.AsRange,
            _ => null,
        };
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
