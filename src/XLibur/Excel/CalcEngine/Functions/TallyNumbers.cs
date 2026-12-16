using System;
using System.Collections.Generic;

namespace XLibur.Excel.CalcEngine.Functions;

internal sealed class TallyNumbers : ITally
{
    private readonly bool _ignoreScalarBlank;
    private readonly bool _ignoreErrors;
    private readonly bool _skipMissing;
    // Null reads a reference through the context's struct enumerator, which allocates nothing.
    private readonly Func<CalcContext, Reference, IEnumerable<ScalarValue>>? _getNonBlankValues;

    /// <summary>
    /// Tally numbers.
    /// </summary>
    internal static readonly TallyNumbers Default = new();

    /// <summary>
    /// Ignore blank from scalar values. Basically used for <c>PRODUCT</c> function, so it doesn't end up with 0.
    /// </summary>
    internal static readonly TallyNumbers WithoutScalarBlank = new(ignoreScalarBlank: true);

    /// <summary>A nested SUBTOTAL is not counted again by the SUBTOTAL that contains it.</summary>
    internal static readonly string[] SubtotalOnly = ["SUBTOTAL"];

    /// <summary>AGGREGATE skips nested SUBTOTAL and nested AGGREGATE alike.</summary>
    internal static readonly string[] SubtotalAndAggregate = ["SUBTOTAL", "AGGREGATE"];

    /// <summary>
    /// Tally algorithm for <c>SUBTOTAL</c> functions 1..11.
    /// </summary>
    internal static readonly TallyNumbers Subtotal10 = new(static (ctx, reference) => ctx.GetFilteredNonBlankValues(reference, SubtotalOnly));

    /// <summary>
    /// Tally algorithm for <c>SUBTOTAL</c> functions 101..111.
    /// </summary>
    internal static readonly TallyNumbers Subtotal100 = new(static (ctx, reference) => ctx.GetFilteredNonBlankValues(reference, SubtotalOnly, skipHiddenRows: true));

    /// <summary>No function names: the nesting check finds nothing, so nested subtotals count.</summary>
    internal static readonly string[] NoFunctions = [];

    /// <summary>
    /// The eight tally algorithms <c>AGGREGATE</c> needs, indexed by whether its options ask for
    /// nested SUBTOTAL/AGGREGATE to be skipped, hidden rows to be skipped and errors to be ignored.
    /// </summary>
    private static readonly TallyNumbers[] AggregateVariants =
    [
        new(static (ctx, reference) => ctx.GetFilteredNonBlankValues(reference, NoFunctions)),
        new(static (ctx, reference) => ctx.GetFilteredNonBlankValues(reference, NoFunctions), ignoreErrors: true),
        new(static (ctx, reference) => ctx.GetFilteredNonBlankValues(reference, NoFunctions, skipHiddenRows: true)),
        new(static (ctx, reference) => ctx.GetFilteredNonBlankValues(reference, NoFunctions, skipHiddenRows: true), ignoreErrors: true),
        new(static (ctx, reference) => ctx.GetFilteredNonBlankValues(reference, SubtotalAndAggregate)),
        new(static (ctx, reference) => ctx.GetFilteredNonBlankValues(reference, SubtotalAndAggregate), ignoreErrors: true),
        new(static (ctx, reference) => ctx.GetFilteredNonBlankValues(reference, SubtotalAndAggregate, skipHiddenRows: true)),
        new(static (ctx, reference) => ctx.GetFilteredNonBlankValues(reference, SubtotalAndAggregate, skipHiddenRows: true), ignoreErrors: true),
    ];

    internal static TallyNumbers Aggregate(bool skipNested, bool skipHiddenRows, bool ignoreErrors)
        => AggregateVariants[(skipNested ? 4 : 0) + (skipHiddenRows ? 2 : 0) + (ignoreErrors ? 1 : 0)];

    /// <summary>
    /// Tally numbers, for <c>COUNT</c>. Any error (including conversion), logical, text and missing
    /// element is ignored and not tallied.
    /// </summary>
    internal static readonly TallyNumbers Count = new(ignoreErrors: true, skipMissing: true);

    private TallyNumbers(Func<CalcContext, Reference, IEnumerable<ScalarValue>>? getNonBlankValues = null, bool ignoreScalarBlank = false, bool ignoreErrors = false, bool skipMissing = false)
    {
        _ignoreScalarBlank = ignoreScalarBlank;
        _ignoreErrors = ignoreErrors;
        _skipMissing = skipMissing;
        _getNonBlankValues = getNonBlankValues;
    }

    /// <summary>
    /// The method tries to convert scalar arguments to numbers, but ignores non-numbers in
    /// reference/array. Any error found is propagated to the result.
    /// </summary>
    public OneOf<T, XLError> Tally<T>(CalcContext ctx, Span<AnyValue> args, T initialState)
        where T : ITallyState<T>
    {
        var tally = initialState;
        foreach (var arg in args)
        {
            if (arg.TryPickScalar(out var scalar, out var collection))
            {
                if (!TallyScalar(ctx, scalar, ref tally, out var error))
                    return error;
            }
            else
            {
                if (!TallyCollection(ctx, collection, ref tally, out var error))
                    return error;
            }
        }

        return tally;
    }

    private bool TallyScalar<T>(CalcContext ctx, ScalarValue scalar, ref T tally, out XLError error)
        where T : ITallyState<T>
    {
        error = default;

        if (_ignoreScalarBlank && scalar.IsBlank)
            return true;

        // Scalars are converted to number.
        if (!scalar.ToNumber(ctx).TryPickT0(out var number, out error))
            return _ignoreErrors;

        tally = tally.Tally(number);
        return true;
    }

    private bool TallyCollection<T>(CalcContext ctx, OneOf<Array, Reference> collection, ref T tally, out XLError error)
        where T : ITallyState<T>
    {
        if (collection.TryPickT0(out var array, out var reference))
            return TallyValues(array.GetEnumerator(), ref tally, out error);

        if (_getNonBlankValues is not null)
            return TallyValues(_getNonBlankValues(ctx, reference).GetEnumerator(), ref tally, out error);

        return TallyValues(ctx.EnumerateNonBlankValues(reference), ref tally, out error);
    }

    /// <summary>
    /// Tallies the values of an array or a reference. Generic over the enumerator, so the context's
    /// struct enumerator is neither boxed nor copied into an iterator.
    /// </summary>
    private bool TallyValues<T, TValues>(TValues values, ref T tally, out XLError error)
        where T : ITallyState<T>
        where TValues : IEnumerator<ScalarValue>
    {
        error = default;
        try
        {
            while (values.MoveNext())
            {
                var value = values.Current;

                // A missing element is #N/A that ignoring errors does not skip: Excel gives #N/A
                // for AGGREGATE(14,6,MAP({1,3},LAMBDA(x,IF(x=1,,x))),1).
                if (value.IsMissing && !_skipMissing)
                {
                    error = XLError.NoValueAvailable;
                    return false;
                }

                if (value.TryPickError(out error))
                {
                    if (_ignoreErrors)
                        continue;

                    return false;
                }

                // For arrays and references, only the number type is used. Other types are ignored.
                if (value.TryPickNumber(out var number))
                    tally = tally.Tally(number);
            }

            return true;
        }
        finally
        {
            values.Dispose();
        }
    }
}
