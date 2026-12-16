using System;
using System.Collections.Generic;
using System.Linq;

namespace XLibur.Excel.CalcEngine;

/// <summary>
/// Function definition class (keeps function name, parameter counts, and delegate).
/// </summary>
internal sealed class FunctionDefinition
{
    private readonly CalcEngineFunction _function;

    private readonly FunctionFlags _flags;

    private readonly AllowRange _allowRanges;

    /// <summary>
    /// Which parameters of the function are marked. The values are indexes of the function parameters, starting from 0.
    /// Used to determine which arguments allow ranges and which don't.
    /// </summary>
    private readonly IReadOnlyCollection<int> _markedParams;

    /// <summary>
    /// Parameters for which a reference of more than one cell gives <c>#VALUE!</c>, before implicit
    /// intersection or array lifting would touch it. Excel does this for the Analysis ToolPak style
    /// functions (EDATE, ERF, DEC2BIN and the like) in a cell and in an array formula alike, where
    /// SIN(A1:A3) intersects or lifts.
    /// </summary>
    private readonly IReadOnlyCollection<int> _rejectRangeParams;

    /// <summary>
    /// How the function reads an argument written empty. Null when it reads it as a blank value.
    /// </summary>
    private readonly MissingArguments? _missingArguments;

#pragma warning disable S107 // The registration data of a function, which the registry passes whole
    public FunctionDefinition(int minParams, int maxParams, CalcEngineFunction function, FunctionFlags flags, AllowRange allowRanges, IReadOnlyCollection<int> markedParams,
        IReadOnlyCollection<int>? rejectRangeParams = null, MissingArguments? missingArguments = null)
#pragma warning restore S107
    {
        if (allowRanges == AllowRange.None && markedParams.Count > 0)
            throw new ArgumentException("Marked params must be empty when AllowRange is None.", nameof(markedParams));

        MinParams = minParams;
        MaxParams = maxParams;
        _allowRanges = allowRanges;
        _markedParams = markedParams;
        _rejectRangeParams = rejectRangeParams ?? [];
        _missingArguments = missingArguments;
        _function = function;
        _flags = flags;
    }

    public int MinParams { get; }

    public int MaxParams { get; }

    /// <summary>
    /// The context of each parameter, the last one standing for every later parameter. Empty when
    /// they all inherit. See <see cref="ArgumentContexts"/>.
    /// </summary>
    internal ParameterContext[] ParameterContexts { get; set; } = [];

    /// <summary>
    /// Which context decides whether the array a call returns is reduced to its top-left element.
    /// See <see cref="ArgumentContexts"/>.
    /// </summary>
    internal CallResult Result { get; set; }

    internal ParameterContext ArgumentContextOf(int paramIndex)
    {
        var contexts = ParameterContexts;
        return contexts.Length == 0
            ? default
            : contexts[Math.Min(paramIndex, contexts.Length - 1)];
    }

    /// <param name="ctx">The context of the call.</param>
    /// <param name="args">The value of each argument.</param>
    /// <param name="writtenEmpty">
    /// The arguments the formula writes empty, as in <c>EDATE(,1)</c>, a bit by index. A blank value
    /// is not one.
    /// </param>
    public AnyValue CallFunction(CalcContext ctx, Span<AnyValue> args, uint writtenEmpty = 0)
    {
        args = PassMissing(args, writtenEmpty);
        RejectRanges(args);
        if (CalcContext.UseImplicitIntersection)
            IntersectArguments(ctx, args);

        return _function(ctx, args);
    }

    /// <summary>
    /// Evaluate the function with array formula semantic.
    /// </summary>
    public AnyValue CallAsArray(CalcContext ctx, Span<AnyValue> args, uint writtenEmpty = 0)
    {
        args = PassMissing(args, writtenEmpty);
        RejectRanges(args);
        if (_flags.HasFlag(FunctionFlags.ReturnsArray) && _allowRanges == AllowRange.All)
            return _function(ctx, args);

        if (_flags.HasFlag(FunctionFlags.TakesFunctionValue) && HasFunctionValue(args))
            return CallFunction(ctx, args);

        var (totalRows, totalColumns) = GetScalarArgsMaxSize(args);
        var liftsOverArrayOfOne = ctx.IsDynamicArrayCalculation && HasArrayForSingleValue(args);
        NormalizeArguments(ctx, args, totalRows, totalColumns);

        // With nothing to lift the function is called once, and Excel keeps its whole result:
        // the range INDEX, INDIRECT or OFFSET returns, the array FILTERXML returns. An array of
        // one element is nothing to lift in an array formula. A dynamic array formula lifts over
        // it, so INDEX(A1:B3,0,{1}) is the value of A1 there, and the column A1:A3 in an array
        // formula.
        if (totalRows == 1 && totalColumns == 1 && !liftsOverArrayOfOne)
            return CallElement(ctx, args, new AnyValue[args.Length], 0, 0);

        return EvaluateArrayElements(ctx, args, totalRows, totalColumns);
    }

    private Span<AnyValue> PassMissing(Span<AnyValue> args, uint writtenEmpty)
        => _missingArguments is null || writtenEmpty == 0 ? args : _missingArguments.Pass(args, writtenEmpty);

    /// <summary>
    /// Replace each rejected range with <c>#VALUE!</c> in its own place, so the function meets it
    /// in its reading order and an error in an argument read before it still wins, as in Excel.
    /// </summary>
    private void RejectRanges(Span<AnyValue> args)
    {
        foreach (var index in _rejectRangeParams)
        {
            if (index < args.Length
                && args[index].TryPickReference(out var reference, out _)
                && (reference!.AreaCount > 1 || reference[0].NumberOfCells > 1))
                args[index] = XLError.IncompatibleValue;
        }
    }

    /// <summary>
    /// Whether an argument is a function value, which a <see cref="FunctionFlags.TakesFunctionValue"/>
    /// function sees whole, as it is no element of an array.
    /// </summary>
    private static bool HasFunctionValue(Span<AnyValue> args)
    {
        foreach (var arg in args)
        {
            if (arg.IsLambda)
                return true;
        }

        return false;
    }

    /// <summary>
    /// Normalize arguments. Single params are broadcast to the total array size,
    /// multi params are converted from scalars other than an error to 1x1 arrays and references are kept.
    /// </summary>
    private void NormalizeArguments(CalcContext ctx, Span<AnyValue> args, int totalRows, int totalColumns)
    {
        for (var i = 0; i < args.Length; ++i)
        {
            ref var arg = ref args[i];
            var isSingleParam = IsParameterSingleValue(i);

            // A reference stays one, so that INDEX(A1:B2,0,1) returns the range A1:A2. An array of
            // references stays one too, for CallElement to pick its elements.
            if (!isSingleParam && (arg.IsReference || TakenReferences(arg) is not null))
                continue;

            var argIsSingle = arg.TryPickSingleOrMultiValue(out var single, out var multi, ctx);
            if (isSingleParam)
            {
                arg = argIsSingle
                    ? new ScalarArray(single, totalColumns, totalRows)
                    : multi!.Broadcast(totalRows, totalColumns);
            }
            else if (argIsSingle && !single.IsError && !single.IsBlank)
            {
                // 18.17.2.4 When a function expects a multi-valued argument but a single-valued
                // expression is passed, that single-valued argument is treated as a 1x1 array.
                // Excel passes an error on as it is, as in a legacy formula: {=INDEX(NA(),2)}
                // and {=ROWS(NA())} are #N/A, while {=INDEX({#N/A},2)} is #REF!. An argument
                // written empty stays empty, so TEXTSPLIT("a",,) still sees no delimiter.
                arg = new ScalarArray(single, 1, 1);
            }
        }
    }

    /// <summary>
    /// For each element in the total array, call the function and collect results.
    /// </summary>
    private AnyValue EvaluateArrayElements(CalcContext ctx, Span<AnyValue> args, int totalRows, int totalColumns)
    {
        if (_flags.HasFlag(FunctionFlags.ReturnsReference))
            return EvaluateReferenceElements(ctx, args, totalRows, totalColumns);

        var result = new ScalarValue[totalRows, totalColumns];
        var itemArgs = new AnyValue[args.Length];
        for (var row = 0; row < totalRows; ++row)
        {
            for (var column = 0; column < totalColumns; ++column)
            {
                result[row, column] = EvaluateSingleElement(ctx, args, itemArgs, row, column);
            }
        }

        return new ConstArray(result);
    }

    private ArrayOfReferences EvaluateReferenceElements(CalcContext ctx, Span<AnyValue> args, int totalRows, int totalColumns)
    {
        var values = new ScalarValue[totalRows, totalColumns];
        var elements = new AnyValue[totalRows, totalColumns];
        var itemArgs = new AnyValue[args.Length];
        for (var row = 0; row < totalRows; ++row)
        {
            for (var column = 0; column < totalColumns; ++column)
            {
                var element = CallElement(ctx, args, itemArgs, row, column);
                elements[row, column] = element;
                values[row, column] = element.TryPickSingleOrMultiValue(out var scalar, out var array, ctx)
                    ? scalar
                    : array![0, 0];
            }
        }

        return new ArrayOfReferences(values, elements);
    }

    /// <summary>
    /// Call the function for one element of the result. Each single-value argument is replaced
    /// by its element at <paramref name="row"/>, <paramref name="column"/>, and so is an array of
    /// references the function takes; other multi-value arguments are passed whole.
    /// </summary>
    private AnyValue CallElement(CalcContext ctx, Span<AnyValue> args, AnyValue[] itemArgs, int row, int column)
    {
        for (var i = 0; i < itemArgs.Length; ++i)
        {
            ref var arg = ref args[i];
            if (IsParameterSingleValue(i))
                itemArgs[i] = arg.GetArray()[row, column].ToAnyValue();
            else if (TakenReferences(arg) is { } references)
                itemArgs[i] = references.GetBroadcastElement(row, column);
            else
                itemArgs[i] = arg;
        }

        return _function(ctx, itemArgs);
    }

    private ScalarValue EvaluateSingleElement(CalcContext ctx, Span<AnyValue> args, AnyValue[] itemArgs, int row, int column)
    {
        var itemResult = CallElement(ctx, args, itemArgs, row, column);

        // Excel keeps only the top-left value of each element's result: FILTERXML lifted over two
        // documents gives the first node of each, and INDEX lifted over two rows the first cell
        // of each. An array formula in Excel does more, which XLibur does not: unless the array
        // is written N(IF(1,...)), each cell of the formula gets the result for one element,
        // through every function around the call (#1222).
        return itemResult.TryPickSingleOrMultiValue(out var scalarResult, out var arrayResult, ctx)
            ? scalarResult
            : arrayResult![0, 0];
    }

    private void IntersectArguments(CalcContext ctx, Span<AnyValue> args)
    {
        for (var i = 0; i < args.Length; ++i)
        {
            var intersectArgument = _allowRanges switch
            {
                AllowRange.None => true,
                AllowRange.Except => _markedParams.Contains(i),
                AllowRange.Only => !_markedParams.Contains(i),
                AllowRange.All => false,
                _ => throw new InvalidOperationException($"Unexpected value {_allowRanges}")
            };
            if (intersectArgument)
                args[i] = args[i].ImplicitIntersection(ctx);
        }
    }

    private (int Rows, int Columns) GetScalarArgsMaxSize(Span<AnyValue> args)
    {
        var maxRows = 1;
        var maxColumns = 1;
        for (var i = 0; i < args.Length; ++i)
        {
            ref var arg = ref args[i];
            if (IsParameterSingleValue(i) || TakenReferences(arg) is not null)
            {
                var (argRows, argColumns) = arg.GetArraySize();
                maxRows = Math.Max(maxRows, argRows);
                maxColumns = Math.Max(maxColumns, argColumns);
            }
        }

        return (maxRows, maxColumns);
    }

    /// <summary>
    /// Whether a reference of more than one cell for the parameter is <c>#VALUE!</c>, which no
    /// implicit intersection may come before.
    /// </summary>
    internal bool RejectsRange(int paramIndex) => _rejectRangeParams.Contains(paramIndex);

    /// <summary>
    /// Whether a call can be lifted over an argument: an array for one value, or with
    /// <paramref name="rangesToo"/> a reference of more than one cell for one value, or an array of
    /// references the function runs once for each element of.
    /// </summary>
    internal bool HasManyToLiftOver(Span<AnyValue> args, bool rangesToo)
    {
        for (var i = 0; i < args.Length; ++i)
        {
            if (TakenReferences(args[i]) is not null)
                return true;

            if (!IsParameterSingleValue(i))
                continue;

            if (args[i].IsArray)
                return true;

            if (rangesToo && args[i].TryPickReference(out var reference, out _)
                          && (reference!.AreaCount > 1 || reference[0].NumberOfCells > 1))
                return true;
        }

        return false;
    }

    private bool HasArrayForSingleValue(Span<AnyValue> args)
    {
        for (var i = 0; i < args.Length; ++i)
        {
            if (args[i].IsArray && IsParameterSingleValue(i))
                return true;
        }

        return false;
    }

    /// <summary>
    /// The argument as an array of references the function runs once for each element of, or null.
    /// </summary>
    private ArrayOfReferences? TakenReferences(in AnyValue arg) =>
        _flags.HasFlag(FunctionFlags.TakesReferences) && arg.TryPickArray(out var array) && array is ArrayOfReferences references
            ? references
            : null;

    internal bool IsParameterSingleValue(int paramIndex)
    {
        var paramAllowsMultiValues = _allowRanges switch
        {
            AllowRange.None => false,
            AllowRange.Except => !_markedParams.Contains(paramIndex),
            AllowRange.Only => _markedParams.Contains(paramIndex),
            AllowRange.All => true,
            _ => throw new NotSupportedException($"Unexpected value {_allowRanges}")
        };
        return !paramAllowsMultiValues;
    }
}
