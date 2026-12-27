using System;
using System.Collections.Generic;
using System.Linq;
using XLibur.Excel.CalcEngine.Functions;
using static XLibur.Excel.CalcEngine.Functions.SignatureAdapter;

namespace XLibur.Excel.CalcEngine;

internal static class Logical
{
    public static void Register(FunctionRegistry ce)
    {
        ce.RegisterFunction("AND", 1, int.MaxValue, And, FunctionFlags.Range, AllowRange.All);
        ce.RegisterFunction("FALSE", 0, 0, Adapt(False), FunctionFlags.Scalar);
        ce.RegisterFunction("IF", 2, 3, If, FunctionFlags.Range | FunctionFlags.ReturnsArray | FunctionFlags.ReturnsMissing, AllowRange.All);
        ce.RegisterFunction("IFERROR", 2, 2, IfError, FunctionFlags.Range | FunctionFlags.ReturnsArray | FunctionFlags.TakesFunctionValue | FunctionFlags.ReturnsMissing, AllowRange.All);
        ce.RegisterFunction("IFNA", 2, 2, IfNa, FunctionFlags.Range | FunctionFlags.ReturnsArray | FunctionFlags.TakesFunctionValue | FunctionFlags.ReturnsMissing, AllowRange.All); // Returns the value you specify if the expression resolves to #N/A
        ce.RegisterFunction("IFS", 2, 254, Ifs, FunctionFlags.Range | FunctionFlags.ReturnsArray, AllowRange.All); // Returns the value for the first TRUE condition
        ce.RegisterFunction("NOT", 1, 1, AdaptCoerced(Not), FunctionFlags.Scalar);
        ce.RegisterFunction("OR", 1, int.MaxValue, Or, FunctionFlags.Range, AllowRange.All);
        ce.RegisterFunction("SWITCH", 3, 254, Switch, FunctionFlags.Range | FunctionFlags.ReturnsArray, AllowRange.All); // Matches an expression against a list of values
        ce.RegisterFunction("TRUE", 0, 0, Adapt(True), FunctionFlags.Scalar);
        ce.RegisterFunction("XOR", 1, int.MaxValue, Xor, FunctionFlags.Range | FunctionFlags.Future, AllowRange.All);
    }

    private static AnyValue And(CalcContext ctx, Span<AnyValue> args)
    {
        if (ReadReferences(ctx, args, decidingValue: false) is { } decided)
            return decided;

        var aggResult = args.Aggregate<bool?>(
            ctx,
            null,
            XLError.IncompatibleValue,
            static (acc, val) => val is null ? acc : (acc ?? true) && val.Value,
            ToLogicalOrSkip,
            IsLogicalNumberOrError);

        return ToLogicalResult(aggResult);
    }

    // Collection filter for AND, OR and XOR. Elements of an array or reference are not converted from
    // text (text is skipped) and blanks in references are ignored. Errors must pass the filter so
    // the convert step returns them: in Excel an error element wins over any logical result.
    private static bool IsLogicalNumberOrError(ScalarValue v) => v.IsLogical || v.IsNumber || v.IsError;

    /// <summary>
    /// A value of AND, OR and XOR, or null for a text argument other than <c>TRUE</c> and <c>FALSE</c>,
    /// which is skipped as text in a range is: <c>AND("x",TRUE)</c> is TRUE, and <c>OR("5")</c>,
    /// with no value left, is <c>#VALUE!</c>.
    /// </summary>
    private static OneOf<bool?, XLError> ToLogicalOrSkip(ScalarValue v, CalcContext _)
    {
        if (v.IsError)
            return v.GetError();

        return v.TryCoerceLogicalOrBlankOrNumberOrText(out var logical, out var _) ? logical : null;
    }

    /// <summary>
    /// The result of AND, OR and XOR when an array of references holds a reference, or null when
    /// none does. Excel reads such a reference as <c>#N/A</c>, unless an element of an array before
    /// it has already decided the result, <paramref name="decidingValue"/>, FALSE for AND and TRUE
    /// for OR: <c>AND(VSTACK(0,INDIRECT({"A1"})))</c> is FALSE, and
    /// <c>AND(FALSE,INDIRECT({"A1"}))</c> is <c>#N/A</c>. An error argument still wins, wherever
    /// it is, and an error element where it is met.
    /// </summary>
    private static AnyValue? ReadReferences(CalcContext ctx, Span<AnyValue> args, bool? decidingValue)
    {
        if (!HoldsReference(args))
            return null;

        foreach (var arg in args)
        {
            if (arg.TryPickScalar(out var scalar, out _) && scalar.IsError)
                return scalar.GetError();
        }

        var decided = false;
        foreach (var arg in args)
        {
            if (arg.TryPickScalar(out _, out var collection))
                continue;

            var met = collection.TryPickT0(out var array, out var reference)
                ? ReadElements(array, decidingValue, ref decided)
                : ReadCells(ctx.GetNonBlankValues(reference), decidingValue, ref decided);
            if (met is { } error)
                return error;
        }

        return decidingValue!.Value;
    }

    /// <summary>
    /// The error that ends the walk over an array, which is <c>#N/A</c> for a reference met before
    /// the result is <paramref name="decided"/>, or null.
    /// </summary>
    private static XLError? ReadElements(Array array, bool? decidingValue, ref bool decided)
    {
        for (var y = 0; y < array.Height; ++y)
        {
            for (var x = 0; x < array.Width; ++x)
            {
                if (!ArrayOfReferences.IsReferenceAt(array, y, x))
                {
                    if (Read(array[y, x], decidingValue, ref decided) is { } error)
                        return error;
                }
                else if (!decided)
                {
                    return XLError.NoValueAvailable;
                }
            }
        }

        return null;
    }

    private static XLError? ReadCells(IEnumerable<ScalarValue> values, bool? decidingValue, ref bool decided)
    {
        foreach (var value in values)
        {
            if (Read(value, decidingValue, ref decided) is { } error)
                return error;
        }

        return null;
    }

    /// <summary>The error of an element, or null, noting whether the element decides the result.</summary>
    private static XLError? Read(ScalarValue value, bool? decidingValue, ref bool decided)
    {
        if (value.TryPickError(out var error))
            return error;

        if (value.IsLogical)
            decided |= value.GetLogical() == decidingValue;
        else if (value.IsNumber)
            decided |= (value.GetNumber() != 0) == decidingValue;

        return null;
    }

    private static bool HoldsReference(Span<AnyValue> args)
    {
        foreach (var arg in args)
        {
            if (ArrayOfReferences.HoldsReference(arg))
                return true;
        }

        return false;
    }

    private static AnyValue ToLogicalResult(OneOf<bool?, XLError> aggResult)
    {
        if (!aggResult.TryPickT0(out var value, out var error))
            return error;

        return value is { } logical ? logical : XLError.IncompatibleValue;
    }

    // FALSE() and TRUE() are zero-argument Excel functions. They are registered through Adapt as
    // method groups, so they have to stay methods; a constant cannot be converted to the delegate.
#pragma warning disable S3400
    private static ScalarValue False()
    {
        return false;
    }
#pragma warning restore S3400

    /// <summary>
    /// <c>IF(logical_test, value_if_true, [value_if_false])</c>. The picked branch is returned as it
    /// came, so a reference stays a reference. In an array formula a condition with many values, or
    /// an array of one, picks for each element, so <c>{=IF(A1:A2,B1:B2)}</c> takes B1 or B2 as A1 or
    /// A2 decides, as <c>CHOOSE</c> does with an array index. A legacy formula does it for an array,
    /// and intersects a range: <c>=SUM(IF({0,1},5,7))</c> is 12.
    /// </summary>
    private static AnyValue If(CalcContext ctx, Span<AnyValue> args)
    {
        var valueIfFalse = args.Length > 2 ? args[2] : AnyValue.From(false);
        ScalarValue condition;
        if (!ctx.IsArrayCalculation && !args[0].IsArray)
            condition = args[0].ReduceToScalar(ctx);
        else if (!args[0].TryPickSingleOrMultiValue(out condition, out var conditions, ctx))
            return ChosenArray.Of(ctx, conditions!, [args[1], valueIfFalse], PickBranch);

        if (!PickBranch(condition).TryPickT0(out var branch, out var error))
            return error;

        return branch == 0 ? args[1] : valueIfFalse;
    }

    private static OneOf<int, XLError> PickBranch(ScalarValue condition)
    {
        if (!condition.TryCoerceLogicalOrBlankOrNumberOrText(out var value, out var error))
            return error;

        return value ? 0 : 1;
    }

    private static AnyValue IfError(CalcContext ctx, Span<AnyValue> args)
        => IfErrorMatching(ctx, args, static _ => true);

    private static AnyValue IfNa(CalcContext ctx, Span<AnyValue> args)
        => IfErrorMatching(ctx, args, static error => error == XLError.NoValueAvailable);

    /// <summary>
    /// <c>IFERROR(value, value_if_error)</c>, and <c>IFNA</c>, for the errors <paramref name="isCaught"/>
    /// is true for. A function value, a <c>LAMBDA</c>, is no error and is the result as it is, so
    /// <c>LET(f,IFERROR(LAMBDA(x,x*2),1),f(4))</c> is 8 in Excel (#868), and a missing value stays
    /// missing: <c>EDATE(IFERROR(1/0,),1)</c> is <c>#N/A</c>. A value with many values picks for each
    /// of them, as <c>IF</c> does: <c>IFERROR({1,#N/A},{5,6})</c> is <c>{1,6}</c>. Excel takes
    /// value_if_error whole (#1387): <c>ROWS(IFERROR(1/0,A1:A3))</c> is 3.
    /// </summary>
    private static AnyValue IfErrorMatching(CalcContext ctx, Span<AnyValue> args, Func<XLError, bool> isCaught)
    {
        var value = args[0];
        if (value.IsLambda || value.IsMissing)
            return value;

        ScalarValue scalar;
        if (!ctx.IsArrayCalculation && !value.IsArray)
            scalar = value.ReduceToScalar(ctx);
        else if (!value.TryPickSingleOrMultiValue(out scalar, out var values, ctx))
        {
            // A copy, so that a value which is not an array does not pay for the closure.
            var caught = isCaught;
            return ChosenArray.Of(ctx, values!, [value, args[1]], x => IsCaught(x, caught) ? 1 : 0);
        }

        return IsCaught(scalar, isCaught) ? Alternative(ctx, args[1]) : scalar.ToAnyValue();
    }

    private static bool IsCaught(ScalarValue value, Func<XLError, bool> isCaught)
        => value.TryPickError(out var error) && isCaught(error);

    /// <summary>
    /// value_if_error as the result. A range of more than one cell stays a reference, which a normal
    /// formula then intersects, as Excel's <c>=IFERROR(1/0,A1:A3)</c> is 2 in K2, but a cell is its
    /// value: <c>ISREF(IFERROR(1/0,A1))</c> is FALSE. An array formula has the values of the range, so
    /// <c>{=ISREF(IFERROR(1/0,A5:A6))}</c> is FALSE too (#1432).
    /// </summary>
    private static AnyValue Alternative(CalcContext ctx, in AnyValue alternative)
    {
        if (!alternative.TryPickReference(out var reference, out _))
            return alternative;

        if (reference!.AreaCount > 1)
            return XLError.IncompatibleValue;

        if (reference.TryGetSingleCellValue(out var cell, ctx))
            return cell.ToAnyValue();

        // Of an area too large for an array, such as A:XFD, the reference reads only the used cells.
        var area = reference[0];
        return ctx.IsArrayCalculation && !Array.IsTooLarge(area.RowSpan, area.ColumnSpan)
            ? new ReferenceArray(area, ctx)
            : alternative;
    }

    /// <summary>
    /// <c>IFS(condition1, value1, [condition2, value2], ...)</c>: the value paired with the first TRUE
    /// condition, as it came, so a range stays a reference: <c>ROWS(IFS(TRUE,A1:A3))</c> is 3. A
    /// dangling last argument pairs with nothing, and no TRUE condition is <c>#N/A</c>. A condition
    /// with many values picks for each of them, as <c>IF</c> does: <c>IFS({TRUE;FALSE},A1:A2,TRUE,B1:B2)</c>
    /// is A1 and B2.
    /// </summary>
    private static AnyValue Ifs(CalcContext ctx, Span<AnyValue> args)
    {
        var tests = new List<Array>();
        var first = 0;
        for (var i = 0; i + 1 < args.Length; i += 2)
        {
            if (ReadTest(ctx, args[i], out var condition) is { } conditions)
            {
                tests.Add(conditions);
                continue;
            }

            if (tests.Count > 0)
            {
                tests.Add(new ScalarArray(condition, 1, 1));
                if (IsMet(IsTrue(condition)))
                    break;

                continue;
            }

            if (!IsTrue(condition).TryPickT0(out var isTrue, out var error))
                return error;

            if (isTrue)
                return args[i + 1];

            first = i + 2;
        }

        if (tests.Count == 0)
            return XLError.NoValueAvailable;

        var values = new AnyValue[tests.Count];
        for (var k = 0; k < values.Length; ++k)
            values[k] = args[first + 2 * k + 1];

        return ChooseEach(ctx, null, tests, values, static (_, condition) => IsTrue(condition));
    }

    private static bool IsMet(OneOf<bool, XLError> test) => test.TryPickT0(out var met, out _) && met;

    private static OneOf<bool, XLError> IsTrue(ScalarValue condition)
        => condition.TryCoerceLogicalOrBlankOrNumberOrText(out var isTrue, out var error) ? isTrue : error;

    /// <summary>
    /// <c>SWITCH(expression, value1, result1, [value2, result2], ..., [default])</c>: the result paired
    /// with the first value equal to the expression, or else the default, as it came, so a range stays
    /// a reference. An expression or a value with many values picks for each of them:
    /// <c>SWITCH({1;2},1,A1:A2,2,B1:B2)</c> is A1 and B2.
    /// </summary>
    private static AnyValue Switch(CalcContext ctx, Span<AnyValue> args)
    {
        if (ReadTest(ctx, args[0], out var expression) is { } expressions)
            return SwitchEach(ctx, args, expressions);

        if (expression.TryPickError(out var expressionError))
            return expressionError;

        var tests = new List<Array>();
        var first = 1;
        var matched = false;
        int i;
        for (i = 1; i + 1 < args.Length && !matched; i += 2)
        {
            var values = ReadTest(ctx, args[i], out var value);
            if (values is not null)
            {
                tests.Add(values.Apply(v => ToScalar(Matches(ctx, expression, v))));
                continue;
            }

            var match = Matches(ctx, expression, value);
            if (tests.Count > 0)
            {
                tests.Add(new ScalarArray(ToScalar(match), 1, 1));
                matched = IsMet(match);
                continue;
            }

            if (!match.TryPickT0(out var isMatch, out var error))
                return error;

            if (isMatch)
                return args[i + 1];

            first = i + 2;
        }

        AnyValue? fallback = !matched && i < args.Length ? args[i] : default(AnyValue?);
        if (tests.Count == 0)
            return fallback ?? XLError.NoValueAvailable;

        return ChooseEach(ctx, null, tests, Results(args, first, tests.Count, fallback),
            static (_, isMatch) => IsTrue(isMatch));
    }

    /// <summary>
    /// <c>SWITCH</c> with an expression of many values, which compares each element with the value
    /// of each case in the same place.
    /// </summary>
    private static AnyValue SwitchEach(CalcContext ctx, Span<AnyValue> args, Array expressions)
    {
        var tests = new List<Array>();
        int i;
        for (i = 1; i + 1 < args.Length; i += 2)
            tests.Add(ReadTest(ctx, args[i], out var value) ?? new ScalarArray(value, 1, 1));

        AnyValue? fallback = i < args.Length ? args[i] : default(AnyValue?);
        return ChooseEach(ctx, expressions, tests, Results(args, 1, tests.Count, fallback),
            (subject, test) => Matches(ctx, subject, test));
    }

    private static ScalarValue ToScalar(OneOf<bool, XLError> value)
        => value.TryPickT0(out var logical, out var error) ? logical : error;

    private static AnyValue[] Results(Span<AnyValue> args, int first, int count, AnyValue? fallback)
    {
        var results = new AnyValue[fallback is null ? count : count + 1];
        for (var k = 0; k < count; ++k)
            results[k] = args[first + 2 * k + 1];

        if (fallback is { } value)
            results[count] = value;

        return results;
    }

    private static OneOf<bool, XLError> Matches(CalcContext ctx, ScalarValue left, ScalarValue right)
    {
        if (left.TryPickError(out var leftError))
            return leftError;

        var comparison = AnyValue.IsEqual(left.ToAnyValue(), right.ToAnyValue(), ctx);
        if (comparison.TryPickError(out var error))
            return error;

        return comparison.TryPickScalar(out var scalar, out _) && scalar.TryPickLogical(out var isMatch) && isMatch;
    }

    /// <summary>
    /// The values of an argument IFS or SWITCH tests, when it has many: an array, and in an array
    /// formula a range. Null for one value, which is then <paramref name="value"/>, a range
    /// intersected in a legacy formula.
    /// </summary>
    private static Array? ReadTest(CalcContext ctx, in AnyValue arg, out ScalarValue value)
    {
        if (ctx.IsArrayCalculation || arg.IsArray)
            return arg.TryPickSingleOrMultiValue(out value, out var values, ctx) ? null : values;

        value = arg.ReduceToScalar(ctx);
        return null;
    }

    /// <summary>
    /// The array IFS or SWITCH gives when a test has many values. At each position it is the value
    /// of the first test that <paramref name="matches"/> the element of <paramref name="subjects"/>
    /// there, or else the value after the last test when there is one, or else <c>#N/A</c>.
    /// </summary>
    private static AnyValue ChooseEach(CalcContext ctx, Array? subjects, List<Array> tests, AnyValue[] values,
        Func<ScalarValue, ScalarValue, OneOf<bool, XLError>> matches)
    {
        var sized = subjects is null ? tests : [subjects, .. tests];
        var height = sized.Max(static a => a.Height);
        var width = sized.Max(static a => a.Width);
        var choices = new ScalarValue[height, width];
        for (var y = 0; y < height; ++y)
        {
            for (var x = 0; x < width; ++x)
                choices[y, x] = Choose(subjects, tests, values.Length, matches, y, x);
        }

        return ChosenArray.Of(ctx, new ConstArray(choices), values,
            static choice => choice.TryPickError(out var error) ? error : (int)choice.GetNumber());
    }

    private static ScalarValue Choose(Array? subjects, List<Array> tests, int valueCount,
        Func<ScalarValue, ScalarValue, OneOf<bool, XLError>> matches, int y, int x)
    {
        ScalarValue subject = default;
        if (subjects is not null && !ChosenArray.TryGet(subjects, y, x, out subject))
            return XLError.NoValueAvailable;

        for (var k = 0; k < tests.Count; ++k)
        {
            if (!ChosenArray.TryGet(tests[k], y, x, out var test))
                return XLError.NoValueAvailable;

            if (!matches(subject, test).TryPickT0(out var isMatch, out var error))
                return error;

            if (isMatch)
                return k;
        }

        return valueCount > tests.Count ? tests.Count : XLError.NoValueAvailable;
    }

    private static AnyValue Not(bool value)
    {
        return !value;
    }

    private static AnyValue Or(CalcContext ctx, Span<AnyValue> args)
    {
        if (ReadReferences(ctx, args, decidingValue: true) is { } decided)
            return decided;

        var aggResult = args.Aggregate<bool?>(
            ctx,
            null,
            XLError.IncompatibleValue,
            static (acc, val) => val is null ? acc : (acc ?? false) || val.Value,
            ToLogicalOrSkip,
            IsLogicalNumberOrError);

        return ToLogicalResult(aggResult);
    }

    // See the note on False(): registered as a method group, so it cannot become a constant.
#pragma warning disable S3400
    private static ScalarValue True()
    {
        return true;
    }
#pragma warning restore S3400

    private static AnyValue Xor(CalcContext ctx, Span<AnyValue> args)
    {
        if (ReadReferences(ctx, args, decidingValue: null) is { } decided)
            return decided;

        var aggResult = args.Aggregate<bool?>(
            ctx,
            null,
            XLError.IncompatibleValue,
            static (acc, val) => val is null ? acc : (acc ?? false) ^ val.Value,
            ToLogicalOrSkip,
            IsLogicalNumberOrError);

        return ToLogicalResult(aggResult);
    }
}
