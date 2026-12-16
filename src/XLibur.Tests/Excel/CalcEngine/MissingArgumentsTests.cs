using System.Collections.Generic;
using System.Threading.Tasks;
using XLibur.Excel;
using XLibur.Excel.CalcEngine;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>How an Analysis ToolPak function reads a missing argument (#1214, #1246).</summary>
public class MissingArgumentsTests
{
    [Test]
    public async Task A_blank_value_is_not_missing()
    {
        AnyValue[] args = [AnyValue.Blank, 1];

        var passed = new MissingArguments(2).Pass(args).ToArray();

        await Assert.That(passed.Length).IsEqualTo(2);
        await Assert.That(passed[0].IsBlank).IsTrue();
    }

    [Test]
    public async Task A_positional_function_keeps_a_missing_argument_in_its_place()
    {
        AnyValue[] args = [AnyValue.Missing, AnyValue.Missing, AnyValue.Missing, 7, AnyValue.Missing, AnyValue.Missing];
        var missing = new MissingArguments(1, new Dictionary<int, double> { [2] = 1000 });

        var passed = missing.Pass(args).ToArray();

        await Assert.That(passed.Length).IsEqualTo(4);
        await Assert.That(passed[0].TryPickError(out var error) && error == XLError.NoValueAvailable).IsTrue();
        await Assert.That(passed[1].IsMissing).IsTrue();
        await Assert.That(passed[2].TryPickScalar(out var par, out _) && par.GetNumber() == 1000).IsTrue();
        await Assert.That(passed[3].TryPickScalar(out var seven, out _) && seven.GetNumber() == 7).IsTrue();
    }

    [Test]
    public async Task A_variadic_function_leaves_out_a_missing_argument_wherever_it_is()
    {
        AnyValue[] args = [AnyValue.Missing, AnyValue.Missing, AnyValue.Missing, 7, AnyValue.Missing, AnyValue.Missing];
        var missing = new MissingArguments(1, new Dictionary<int, double> { [2] = 1000 }, Variadic: true);

        var passed = missing.Pass(args).ToArray();

        await Assert.That(passed.Length).IsEqualTo(3);
        await Assert.That(passed[0].TryPickError(out var error) && error == XLError.NoValueAvailable).IsTrue();
        await Assert.That(passed[1].TryPickScalar(out var par, out _) && par.GetNumber() == 1000).IsTrue();
        await Assert.That(passed[2].TryPickScalar(out var seven, out _) && seven.GetNumber() == 7).IsTrue();
    }

    [Test]
    public async Task A_missing_value_reads_as_a_blank_value()
    {
        var missing = AnyValue.Missing;

        await Assert.That(missing.IsMissing).IsTrue();
        await Assert.That(missing.IsBlank).IsTrue();
        await Assert.That(AnyValue.Blank.IsMissing).IsFalse();
        await Assert.That(missing.TryPickScalar(out var scalar, out _) && scalar.IsBlank).IsTrue();
        await Assert.That(missing.ToString()).IsEqualTo("Missing");
    }
}
