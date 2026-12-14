using System.Collections.Generic;
using System.Threading.Tasks;
using XLibur.Excel;
using XLibur.Excel.CalcEngine;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>How an Analysis ToolPak function reads an argument written empty (#1214).</summary>
public class MissingArgumentsTests
{
    [Test]
    public async Task A_blank_value_is_not_missing()
    {
        AnyValue[] args = [AnyValue.Blank, 1];

        var passed = new MissingArguments(2).Pass(args, writtenEmpty: 0).ToArray();

        await Assert.That(passed.Length).IsEqualTo(2);
        await Assert.That(passed[0].IsBlank).IsTrue();
    }

    [Test]
    public async Task Each_kind_of_argument_written_empty_is_passed_as_Excel_passes_it()
    {
        AnyValue[] args = [AnyValue.Blank, AnyValue.Blank, AnyValue.Blank, 7, AnyValue.Blank, AnyValue.Blank];
        var missing = new MissingArguments(1, new Dictionary<int, double> { [2] = 1000 });
        var writtenEmpty = 0u;
        foreach (var index in new[] { 0, 1, 2, 4, 5 })
            writtenEmpty = MissingArguments.With(writtenEmpty, index);

        var passed = missing.Pass(args, writtenEmpty).ToArray();

        await Assert.That(passed.Length).IsEqualTo(4);
        await Assert.That(passed[0].TryPickError(out var error) && error == XLError.NoValueAvailable).IsTrue();
        await Assert.That(passed[1].IsBlank).IsTrue();
        await Assert.That(passed[2].TryPickScalar(out var par, out _) && par.GetNumber() == 1000).IsTrue();
    }

    [Test]
    public async Task An_argument_past_the_mask_is_never_written_empty()
    {
        var args = new AnyValue[40];
        System.Array.Fill(args, AnyValue.Blank);

        var writtenEmpty = MissingArguments.With(0, 39);
        var passed = new MissingArguments(0).Pass(args, writtenEmpty).ToArray();

        await Assert.That(writtenEmpty).IsEqualTo(0u);
        await Assert.That(passed.Length).IsEqualTo(40);
    }
}
