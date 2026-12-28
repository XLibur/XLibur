using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using XLibur.Excel;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>
/// A formula that uses a defined name is calculated again when the name is added, deleted, renamed or
/// gets a new formula, and from then on it follows the cells the name refers to now (#1561).
/// </summary>
public class DefinedNameChangeTests
{
    /// <summary>
    /// Each way to change what <c>Factor</c> is, from <c>Rates!$B$1</c> (10) to <c>Rates!$B$2</c> (20).
    /// </summary>
    private static readonly Dictionary<string, Action<XLWorkbook>> Changes = new()
    {
        ["RefersTo"] = wb => wb.DefinedName("Factor")!.RefersTo = "Rates!$B$2",
        ["SetRefersTo text"] = wb => wb.DefinedName("Factor")!.SetRefersTo("Rates!$B$2"),
        ["SetRefersTo range"] = wb => wb.DefinedName("Factor")!.SetRefersTo(wb.Worksheet("Rates").Range("B2")!),
        ["Delete and Add"] = wb =>
        {
            wb.DefinedNames.Delete("Factor");
            wb.DefinedNames.Add("Factor", "Rates!$B$2");
        },
        ["DeleteAll and Add range"] = wb =>
        {
            wb.DefinedNames.DeleteAll();
            wb.DefinedNames.Add("Factor", wb.Worksheet("Rates").Range("B2")!);
        },
        ["Delete and AddToNamed"] = wb =>
        {
            wb.DefinedNames.Delete(0);
            wb.Worksheet("Rates").Range("B2")!.AddToNamed("Factor");
        },
        ["Another name takes the name"] = wb =>
        {
            wb.DefinedName("Factor")!.Delete();
            wb.DefinedNames.Add("Other", "Rates!$B$2").Name = "Factor";
        },
        ["A sheet name hides it"] = wb => wb.Worksheet("Sheet").DefinedNames.Add("Factor", "Rates!$B$2"),
    };

    public static IEnumerable<string> ChangeNames() => Changes.Keys;

    [Test]
    [MethodDataSource(nameof(ChangeNames))]
    public async Task Formulas_follow_a_changed_name(string change)
    {
        using var wb = CreateWorkbook();
        var sheet = wb.Worksheet("Sheet");
        wb.DefinedNames.Add("Factor", "Rates!$B$1");
        sheet.Cell("B1").FormulaA1 = "A1*Factor";
        sheet.Cell("C1").FormulaA1 = "B1+1";
        await Assert.That(sheet.Cell("C1").Value).IsEqualTo(11);

        Changes[change](wb);
        await Assert.That(sheet.Cell("C1").NeedsRecalculation).IsTrue();
        await Assert.That(sheet.Cell("C1").Value).IsEqualTo(21);

        wb.Worksheet("Rates").Cell("B1").Value = 1;
        await Assert.That(sheet.Cell("C1").NeedsRecalculation).IsFalse()
            .Because("the name no longer refers to B1");

        wb.Worksheet("Rates").Cell("B2").Value = 100;
        await Assert.That(sheet.Cell("C1").Value).IsEqualTo(101);
    }

    /// <summary>The steps of the issue: a dependency tree exists when the name changes.</summary>
    [Test]
    public async Task Formulas_follow_a_name_changed_after_an_edit()
    {
        using var wb = CreateWorkbook();
        var sheet = wb.Worksheet("Sheet");
        wb.DefinedNames.Add("Factor", "Rates!$B$1");
        sheet.Cell("B1").FormulaA1 = "A1*Factor";
        wb.RecalculateAllFormulas();
        sheet.Cell("D1").Value = 1;
        await Assert.That(wb.CalcEngine.HasDependencyTree).IsTrue();

        wb.DefinedName("Factor")!.RefersTo = "Rates!$B$2";
        await Assert.That(sheet.Cell("B1").Value).IsEqualTo(20);

        wb.RecalculateAllFormulas();
        wb.Worksheet("Rates").Cell("B2").Value = 100;
        await Assert.That(sheet.Cell("B1").Value).IsEqualTo(100);
    }

    /// <summary>
    /// The first change builds a dependency tree that tracks names, and the next ones update it. The
    /// formulas share the cell the name refers to with a formula that does not use the name.
    /// </summary>
    [Test]
    public async Task Formulas_follow_a_name_changed_more_than_once()
    {
        using var wb = CreateWorkbook();
        var sheet = wb.Worksheet("Sheet");
        var rates = wb.Worksheet("Rates");
        wb.DefinedNames.Add("Factor", "Rates!$B$1");
        sheet.Cell("C1").FormulaA1 = "Rates!B2+1";
        for (var row = 1; row <= 5; row++)
        {
            sheet.Cell(row, 1).Value = row;
            sheet.Cell(row, 2).FormulaA1 = $"A{row}*Factor";
        }

        wb.RecalculateAllFormulas();
        foreach (var (address, value) in new[] { ("$B$2", 20), ("$B$3", 30), ("$B$2:$B$2", 20), ("$B$3", 30) })
        {
            wb.DefinedName("Factor")!.RefersTo = "Rates!" + address;
            for (var row = 1; row <= 5; row++)
                await Assert.That(sheet.Cell(row, 2).Value).IsEqualTo(row * value);
        }

        rates.Cell("B2").Value = 200;
        await Assert.That(sheet.Range("B1:B5")!.Cells().Any(cell => cell.NeedsRecalculation)).IsFalse();
        await Assert.That(sheet.Cell("C1").Value).IsEqualTo(201);

        rates.Cell("B3").Value = 300;
        for (var row = 1; row <= 5; row++)
            await Assert.That(sheet.Cell(row, 2).Value).IsEqualTo(row * 300);
    }

    /// <summary>
    /// The name is not in the formula: it is behind another name, in a name that is called, in the text
    /// <c>INDIRECT</c> reads, or hidden from the reader of precedents by a <c>LET</c>.
    /// </summary>
    [Test]
    [Arguments("A1*Twice")]
    [Arguments("ScaleTwice(A1)")]
    [Arguments("INDIRECT(\"Factor\")*2")]
    [Arguments("LET(q,Factor,q*2)")]
    [Arguments("[0]!Factor*2")]
    public async Task Formulas_follow_a_name_they_reach_another_way(string formula)
    {
        using var wb = CreateWorkbook();
        var sheet = wb.Worksheet("Sheet");
        wb.DefinedNames.Add("Factor", "Rates!$B$1");
        wb.DefinedNames.Add("Twice", "Factor*2");
        wb.DefinedNames.Add("ScaleTwice", "LAMBDA(x,x*Factor*2)");
        sheet.Cell("B1").FormulaA1 = formula;
        await Assert.That(sheet.Cell("B1").Value).IsEqualTo(20);

        wb.DefinedName("Factor")!.RefersTo = "Rates!$B$2";
        await Assert.That(sheet.Cell("B1").Value).IsEqualTo(40);

        wb.Worksheet("Rates").Cell("B2").Value = 100;
        await Assert.That(sheet.Cell("B1").Value).IsEqualTo(200);
    }

    [Test]
    public async Task Formulas_follow_a_name_of_another_sheet()
    {
        using var wb = CreateWorkbook();
        var sheet = wb.Worksheet("Sheet");
        var names = wb.Worksheet("Rates").DefinedNames;
        names.Add("Local", "Rates!$B$1");
        sheet.Cell("B1").FormulaA1 = "A1*Rates!Local";
        await Assert.That(sheet.Cell("B1").Value).IsEqualTo(10);

        names.DefinedName("Local").RefersTo = "Rates!$B$2";
        await Assert.That(sheet.Cell("B1").Value).IsEqualTo(20);
    }

    [Test]
    [Arguments("A1*Factor")]
    [Arguments("A1*Twice/2")]
    public async Task A_formula_gets_its_value_when_a_missing_name_is_added(string formula)
    {
        using var wb = CreateWorkbook();
        var sheet = wb.Worksheet("Sheet");
        wb.DefinedNames.Add("Twice", "Factor*2");
        sheet.Cell("B1").FormulaA1 = formula;
        await Assert.That(sheet.Cell("B1").Value).IsEqualTo(XLError.NameNotRecognized);

        wb.DefinedNames.Add("Factor", "Rates!$B$2");
        await Assert.That(sheet.Cell("B1").Value).IsEqualTo(20);

        wb.DefinedNames.Delete("Factor");
        await Assert.That(sheet.Cell("B1").Value).IsEqualTo(XLError.NameNotRecognized);
    }

    /// <summary>The formulas of a loaded file are clean, with the values Excel saved.</summary>
    [Test]
    public async Task Formulas_of_a_loaded_workbook_follow_a_changed_name()
    {
        using var stream = new MemoryStream();
        using (var saved = CreateWorkbook())
        {
            saved.DefinedNames.Add("Factor", "Rates!$B$1");
            saved.Worksheet("Sheet").Cell("B1").FormulaA1 = "A1*Factor";
            saved.Worksheet("Sheet").Cell("C1").FormulaA1 = "A1+1";
            saved.SaveAs(stream, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        }

        stream.Position = 0;
        using var wb = new XLWorkbook(stream);
        var sheet = wb.Worksheet("Sheet");
        await Assert.That(sheet.Cell("B1").NeedsRecalculation).IsFalse();

        wb.DefinedName("Factor")!.RefersTo = "Rates!$B$2";
        await Assert.That(sheet.Cell("C1").NeedsRecalculation).IsFalse();
        await Assert.That(sheet.Cell("B1").Value).IsEqualTo(20);
    }

    /// <summary>The name changes what an array formula and a spilled formula read.</summary>
    [Test]
    public async Task Array_formulas_follow_a_changed_name()
    {
        using var wb = CreateWorkbook();
        var sheet = wb.Worksheet("Sheet");
        wb.DefinedNames.Add("Factor", "Rates!$B$1");
        sheet.Range("B1:B2")!.FormulaArrayA1 = "Factor*{1;2}";
        sheet.Cell("C1").FormulaA1 = "SUM(B1:B2)";
        sheet.Cell("E1").SetDynamicFormulaA1("Factor*{1;2;3}");
        sheet.Cell("F1").FormulaA1 = "E3+0";
        wb.RecalculateAllFormulas();
        await Assert.That(sheet.Cell("C1").Value).IsEqualTo(30);
        await Assert.That(sheet.Cell("F1").Value).IsEqualTo(30);

        wb.DefinedName("Factor")!.RefersTo = "Rates!$B$2";
        await Assert.That(sheet.Cell("C1").Value).IsEqualTo(60);
        await Assert.That(sheet.Cell("F1").Value).IsEqualTo(60);
    }

    /// <summary>
    /// A save keeps the cells of a sheet whose formulas are clean (#720), so a name that no formula uses,
    /// and text a name already has, leave every formula clean.
    /// </summary>
    [Test]
    public async Task Formulas_that_do_not_use_the_name_stay_clean()
    {
        using var wb = CreateWorkbook();
        var sheet = wb.Worksheet("Sheet");
        wb.DefinedNames.Add("Factor", "Rates!$B$1");
        sheet.Cell("B1").FormulaA1 = "A1*Factor";
        sheet.Cell("C1").FormulaA1 = "A1+1";
        wb.RecalculateAllFormulas();

        wb.DefinedNames.Add("Unused", "Rates!$B$2");
        wb.DefinedNames.Delete("Unused");
        wb.DefinedNames.Delete("No such name");
        wb.DefinedName("Factor")!.RefersTo = "Rates!$B$1";
        await Assert.That(sheet.Cell("B1").NeedsRecalculation).IsFalse();

        wb.DefinedName("Factor")!.RefersTo = "Rates!$B$2";
        await Assert.That(sheet.Cell("B1").NeedsRecalculation).IsTrue();
        await Assert.That(sheet.Cell("C1").NeedsRecalculation).IsFalse();
    }

    /// <summary>
    /// A sheet rename rewrites the formula of the name, which still refers to the same cells. It leaves
    /// a formula that uses the name clean (#720).
    /// </summary>
    [Test]
    public async Task A_name_that_a_sheet_rename_rewrites_leaves_its_formulas_clean()
    {
        using var wb = CreateWorkbook();
        var sheet = wb.Worksheet("Sheet");
        wb.DefinedNames.Add("Factor", "Rates!$B$1");
        sheet.Cell("B1").FormulaA1 = "A1*Factor";
        wb.RecalculateAllFormulas();
        sheet.Cell("D1").Value = 1;

        wb.Worksheet("Rates").Name = "New";
        await Assert.That(wb.DefinedName("Factor")!.RefersTo).IsEqualTo("New!$B$1");
        await Assert.That(sheet.Cell("B1").NeedsRecalculation).IsFalse();
    }

    /// <summary>
    /// Names, cells and formulas change at random, with reads and recalculations between. Each formula
    /// must read as it does in a workbook built from the same cells and names and calculated once.
    /// </summary>
    [Test]
    [Arguments(1)]
    [Arguments(2)]
    [Arguments(3)]
    [Arguments(4)]
    public async Task Values_agree_with_a_new_workbook_after_random_changes(int seed)
    {
        string[] names = ["NameA", "NameB", "NameC", "NameD"];
        string[] texts =
        [
            "Rates!$B$1", "Rates!$B$2", "Rates!$B$1:$B$3", "7", "Sheet!$E$2", "SUM(Rates!$B$1:$B$3)", "NameA+1", "NameB*2",
            "OFFSET(Rates!$B$1,1,0)",
        ];
        string[] formulas =
        [
            "NameA+1", "SUM(NameB)", "SUM(NameA,NameC)", "E1+1", "SUM(E1:E4)", "Rates!B1*2", "INDIRECT(\"NameC\")+1",
            "Rates!NameD+NameA", "LET(q,NameB,SUM(q)+E3)",
        ];
        var random = new Random(seed);
        using var wb = CreateWorkbook();
        var sheet = wb.Worksheet("Sheet");
        var rates = wb.Worksheet("Rates");

        for (var step = 0; step < 400; step++)
        {
            var name = names[random.Next(names.Length)];
            var scope = random.Next(4) switch { 0 => sheet.DefinedNames, 1 => rates.DefinedNames, _ => wb.DefinedNames };
            var text = texts[random.Next(texts.Length)];
            var isDefined = scope.Any(n => n.Name == name);
            switch (random.Next(8))
            {
                case 0 when !isDefined:
                    scope.Add(name, text);
                    break;
                case 1 when isDefined:
                    scope.Delete(name);
                    break;
                case 2 or 3 when isDefined:
                    scope.DefinedName(name).RefersTo = text;
                    break;
                case 4:
                    rates.Cell(random.Next(1, 4), 2).Value = random.Next(100);
                    break;
                case 5:
                    // Column F reads column E, and a formula in E reads only the cells above it, or a name.
                    var row = random.Next(1, 5);
                    var formula = formulas[random.Next(formulas.Length)];
                    var column = formula.Contains('E', StringComparison.Ordinal) ? 6 : 5;
                    sheet.Cell(row, column).FormulaA1 = formula;
                    break;
                case 6:
                    _ = Read(sheet.Cell(random.Next(1, 5), random.Next(5, 7)));
                    break;
                case 7:
                    wb.RecalculateAllFormulas();
                    break;
            }

            if (step % 10 != 0)
                continue;

            using var expected = Rebuild(wb);
            foreach (var cell in sheet.Range("E1:F4")!.Cells())
            {
                await Assert.That(Read(cell)).IsEqualTo(Read(expected.Worksheet("Sheet").Cell(cell.Address)))
                    .Because($"{cell.Address} holds {cell.FormulaA1} at step {step}");
            }
        }
    }

    /// <summary>A name can refer to a cell that reads the name, so a cell can be part of a cycle.</summary>
    private static string Read(IXLCell cell)
    {
        try
        {
            return cell.Value.ToString();
        }
        catch (InvalidOperationException e)
        {
            return e.GetType().Name;
        }
    }

    private static XLWorkbook Rebuild(XLWorkbook source)
    {
        var copy = new XLWorkbook();
        foreach (var sheet in source.Worksheets)
            copy.AddWorksheet(sheet.Name);

        foreach (var name in source.DefinedNames)
            copy.DefinedNames.Add(name.Name, name.RefersTo);

        foreach (var sheet in source.Worksheets)
        {
            var target = copy.Worksheet(sheet.Name);
            foreach (var name in sheet.DefinedNames)
                target.DefinedNames.Add(name.Name, name.RefersTo);

            foreach (var cell in sheet.CellsUsed(XLCellsUsedOptions.Contents))
            {
                if (cell.HasFormula)
                    target.Cell(cell.Address).FormulaA1 = cell.FormulaA1;
                else
                    target.Cell(cell.Address).Value = cell.Value;
            }
        }

        return copy;
    }

    private static XLWorkbook CreateWorkbook()
    {
        var wb = new XLWorkbook();
        wb.AddWorksheet("Sheet").Cell("A1").Value = 1;
        var rates = wb.AddWorksheet("Rates");
        rates.Cell("B1").Value = 10;
        rates.Cell("B2").Value = 20;
        rates.Cell("B3").Value = 30;
        return wb;
    }
}
