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
    /// Functions whose array of references Excel keeps inside <c>SUM</c>, writing no <c>@</c> before the
    /// constant, and reduces after the function ran over it (<c>@</c> before the call). XLibur reduces
    /// the constant, and both give the first element: <c>=SUM(--ISFORMULA(INDIRECT({"A1";"B2"})))</c> is
    /// the same in Excel and XLibur, as <c>information.tsv</c> records (#1407).
    /// </summary>
    private static readonly HashSet<string> ReducedAtTheCall = new(StringComparer.OrdinalIgnoreCase) { "ISFORMULA" };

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
                "--@" => CallResult.Constant,
                "---" => CallResult.Value,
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

    /// <summary>
    /// The last three columns of <c>argument-contexts.tsv</c> have, for each argument written
    /// <c>INDIRECT({"A1";"B1"})</c>, whether Excel writes an <c>@</c> before its array constant
    /// (<c>@</c>), before the call (<c>C</c>) or nowhere: at the top of a formula, inside <c>SUM</c>
    /// and inside <c>SUMPRODUCT</c>. Either <c>@</c> reduces the array of references to one. A
    /// parameter for one value is left out: one that takes a reference is lifted over the array
    /// instead, which <see cref="EachParameterForOneValue_TakesAReferenceWhereExcelWritesNoAtBeforeARange"/>
    /// checks (#1376).
    /// </summary>
    [Test]
    public async Task EachParameter_ReducesTheArrayOfIndirectWhereExcelDoes()
    {
        using var wb = new XLWorkbook();
        var differences = new List<string>();
        var compared = 0;
        foreach (var line in ReadLines("argument-contexts.tsv").Where(x => x[0] != '#'))
        {
            var f = line.Split('\t');
            if (!wb.CalcEngine.Functions.TryGetFunc(f[0], out FunctionDefinition? function) || ReducedAtTheCall.Contains(f[0]))
                continue;

            for (var i = 0; i < f[13].Length; ++i)
            {
                var recorded = string.Concat(f[13..16].Select(x => i < x.Length ? x[i] : '?'));
                if (recorded.Any(x => x is not ('@' or 'C' or '-')) || function!.IsParameterSingleValue(i))
                    continue;

                compared++;
                var excel = recorded.Replace('C', '@');
                var xlibur = string.Concat(Places.Select(x => ReducesIndirect(function, i, x) ? '@' : '-'));
                if (xlibur != excel)
                    differences.Add($"{f[0]} argument {i + 1}: Excel {recorded}, XLibur {xlibur}");
            }
        }

        await Assert.That(differences).IsEmpty();
        await Assert.That(compared).IsGreaterThan(400);
    }

    /// <summary>
    /// An array formula in one cell has no <c>@</c> before a call. Where the normal formula writes
    /// one before the <c>INDIRECT</c> (<c>C</c>), in a place where the parameter keeps a constant, the
    /// array formula lifts the function over the array of references. Where the normal formula
    /// writes the <c>@</c> before the constant of the <c>INDIRECT</c>, the array formula reduces
    /// that constant too (#1222).
    /// </summary>
    [Test]
    public async Task EachParameter_LiftsOverTheArrayOfIndirectWhereExcelWritesTheAtBeforeTheCall()
    {
        using var wb = new XLWorkbook();
        var differences = new List<string>();
        var compared = 0;
        foreach (var line in ReadLines("argument-contexts.tsv").Where(x => x[0] != '#'))
        {
            var f = line.Split('\t');
            if (!wb.CalcEngine.Functions.TryGetFunc(f[0], out FunctionDefinition? function))
                continue;

            for (var i = 0; i < f[13].Length; ++i)
            {
                for (var place = 0; place < Places.Length; ++place)
                {
                    var constant = f[5 + place];
                    var indirect = f[13 + place];
                    if (i >= constant.Length || i >= indirect.Length || constant[i] != '-' || indirect[i] is not ('@' or 'C'))
                        continue;

                    compared++;
                    var lifts = CalculationVisitor.LiftsOverReferences(function!, i, function!.ArgumentContextOf(i));
                    if (lifts != (indirect[i] == 'C'))
                        differences.Add($"{f[0]} argument {i + 1}, place {place}: Excel {indirect[i]}, XLibur lifts {lifts}");
                }
            }
        }

        await Assert.That(differences).IsEmpty();
        await Assert.That(compared).IsGreaterThan(1000);
    }

    /// <summary>
    /// A parameter for one value where Excel writes no <c>@</c> before a range given bare takes a
    /// reference, and is lifted over each reference of an array of references (#1376).
    /// </summary>
    [Test]
    public async Task EachParameterForOneValue_TakesAReferenceWhereExcelWritesNoAtBeforeARange()
    {
        using var wb = new XLWorkbook();
        var differences = new List<string>();
        var compared = 0;
        foreach (var line in ReadLines("argument-contexts.tsv").Where(x => x[0] != '#'))
        {
            var f = line.Split('\t');
            if (!wb.CalcEngine.Functions.TryGetFunc(f[0], out FunctionDefinition? function))
                continue;

            for (var i = 0; i < f[10].Length; ++i)
            {
                if (!function!.IsParameterSingleValue(i) || f[10][i] is not ('@' or '-'))
                    continue;

                compared++;
                if (function.TakesReference(i) != (f[10][i] == '-'))
                    differences.Add($"{f[0]} argument {i + 1}: Excel {f[10][i]}, XLibur takes a reference {function.TakesReference(i)}");
            }
        }

        await Assert.That(differences).IsEmpty();
        await Assert.That(compared).IsGreaterThan(500);
    }

    /// <summary>
    /// What <c>CalculationVisitor</c> has, where a function is called, for a range, a constant and
    /// the constant of a call that returns references: at the top of a formula, inside <c>SUM</c>
    /// and inside <c>SUMPRODUCT</c>.
    /// </summary>
    private static readonly (bool Ranges, bool Constants, bool References)[] Places =
        [(true, true, true), (true, false, true), (false, false, false)];

    /// <summary>
    /// Whether <c>CalculationVisitor</c> reduces the array of an <c>INDIRECT</c> given as the argument:
    /// its constant, by <see cref="ParameterContext.References"/>, or the call, where Excel reads one
    /// value (<see cref="ParameterContext.TakesValue"/>) and a range is intersected.
    /// </summary>
    private static bool ReducesIndirect(FunctionDefinition function, int index, (bool Ranges, bool Constants, bool References) outer)
    {
        var parameter = function.ArgumentContextOf(index);
        if (parameter.TakesValue && Intersects(parameter.Ranges, outer.Ranges))
            return true;

        if (parameter.References == ArgumentContext.AsRange)
            return function.ResultContext == CallResult.Reference ? outer.References : outer.Ranges;

        return Intersects(parameter.References, function.ResultContext == CallResult.Operand ? outer.Ranges : outer.Constants);

        static bool Intersects(ArgumentContext context, bool where) => context switch
        {
            ArgumentContext.Array => false,
            ArgumentContext.Value => true,
            _ => where,
        };
    }

    /// <summary>
    /// The functions whose call makes Excel evaluate an array formula over several cells for each
    /// cell, as the <c>K1:L3{=...}</c> rows of the conformance corpus record (#1222).
    /// </summary>
    [Test]
    public async Task TheFunctionsThatKeepAReferenceForEachCell_AreTheOnesExcelRecorded()
    {
        using var wb = new XLWorkbook();
        var names = ReadLines("argument-contexts.tsv").Where(x => x[0] != '#')
            .Select(x => x.Split('\t')[0])
            .Where(x => wb.CalcEngine.Functions.TryGetFunc(x, out FunctionDefinition? function) && function!.KeepsReferencePerCell)
            .Order(StringComparer.Ordinal);

        await Assert.That(names).IsEquivalentTo(["DROP", "INDEX", "INDIRECT", "OFFSET", "TAKE", "XLOOKUP"]);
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
