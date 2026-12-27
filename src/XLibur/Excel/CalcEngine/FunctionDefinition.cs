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
    /// Parameters for one value that take a reference and read one cell of it themselves, as the
    /// match_type of <c>MATCH</c> does. Excel writes no <c>@</c> before a range given there, and
    /// lifts the function over each reference of an array of references.
    /// </summary>
    private readonly IReadOnlyCollection<int> _referenceParams;

    /// <summary>
    /// How the function reads a missing argument. Null when it reads it as a blank value.
    /// </summary>
    private readonly MissingArguments? _missingArguments;

#pragma warning disable S107 // The registration data of a function, which the registry passes whole
    public FunctionDefinition(int minParams, int maxParams, CalcEngineFunction function, FunctionFlags flags, AllowRange allowRanges, IReadOnlyCollection<int> markedParams,
        IReadOnlyCollection<int>? rejectRangeParams = null, MissingArguments? missingArguments = null,
        IReadOnlyCollection<int>? referenceParams = null)
#pragma warning restore S107
    {
        if (allowRanges == AllowRange.None && markedParams.Count > 0)
            throw new ArgumentException("Marked params must be empty when AllowRange is None.", nameof(markedParams));

        MinParams = minParams;
        MaxParams = maxParams;
        _allowRanges = allowRanges;
        _markedParams = markedParams;
        _rejectRangeParams = rejectRangeParams ?? [];
        _referenceParams = referenceParams ?? [];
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
    internal CallResult ResultContext { get; set; }

    /// <summary>See <see cref="ArgumentContexts.KeepsReferencePerCell"/>.</summary>
    internal bool KeepsReferencePerCell { get; set; }

    /// <summary>See <see cref="ArgumentContexts.ValueTakesReference"/>.</summary>
    internal bool ValueTakesReference { get; set; }

    /// <summary>
    /// Whether the function takes a reference only to read the value of its cell, as <c>N</c>, <c>T</c> and the
    /// IS functions do (<see cref="CalcContext.TakesCellValue"/>).
    /// </summary>
    internal bool ReadsCellValue => ValueTakesReference || (_flags & FunctionFlags.ReadsTopLeftCell) != 0;

    /// <summary>Whether the function tells what kind of value it is given (<see cref="CalcContext.IsInValueTest"/>).</summary>
    internal bool TestsValue { get; set; }

    /// <summary>See <see cref="ArgumentContexts.TakesOneReference"/>.</summary>
    internal bool TakesOneReference { get; set; }

    /// <summary>See <see cref="ArgumentContexts.CatchesError"/>.</summary>
    internal bool CatchesError { get; set; }

    /// <summary>See <see cref="ArgumentContexts.GivesArrayOfOne"/>.</summary>
    internal bool GivesArrayOfOne { get; set; }

    /// <summary>See <see cref="ArgumentContexts.PicksArgument"/>.</summary>
    internal bool PicksArgument { get; set; }

    internal ParameterContext ArgumentContextOf(int paramIndex)
    {
        var contexts = ParameterContexts;
        return contexts.Length == 0
            ? default
            : contexts[Math.Min(paramIndex, contexts.Length - 1)];
    }

    public AnyValue CallFunction(CalcContext ctx, Span<AnyValue> args)
    {
        args = PassMissing(TakeMissingElements(args));
        ReadReferencedCells(ctx, args);
        RejectRanges(args);
        if (CalcContext.UseImplicitIntersection)
            IntersectArguments(ctx, args);

        return Result(_function(ctx, args));
    }

    /// <summary>
    /// Evaluate the function with array formula semantic.
    /// </summary>
    public AnyValue CallAsArray(CalcContext ctx, Span<AnyValue> args)
        => Result(LiftOverArrays(ctx, args));

    private AnyValue LiftOverArrays(CalcContext ctx, Span<AnyValue> args)
    {
        args = PassMissing(args);
        ReadReferencedCells(ctx, args);
        RejectRanges(args);
        if (_flags.HasFlag(FunctionFlags.ReturnsArray) && _allowRanges == AllowRange.All
            && !HasManyToLiftOver(args, rangesToo: false) && !HasArrayForReferences(args))
            return _function(ctx, args);

        if (_flags.HasFlag(FunctionFlags.TakesFunctionValue) && HasFunctionValue(args))
            return CallFunction(ctx, args);

        if (LiftsItself(args))
            return _function(ctx, args);

        var (totalRows, totalColumns) = GetScalarArgsMaxSize(args);
        if (Array.IsTooLarge(totalRows, totalColumns))
            return XLError.NumberInvalid;

        var liftsOverArray = LiftsOverArray(ctx, args);
        var liftsReferenceOverArray = LiftsReferenceOverArray(args);
        NormalizeArguments(ctx, args, totalRows, totalColumns);

        // With nothing to lift the function is called once, and Excel keeps its whole result:
        // the range INDEX, INDIRECT or OFFSET returns, the array FILTERXML returns. That holds for
        // an array of one element too, so INDEX(A1:B3,0,{1}) is the column A1:A3 in an array
        // formula in one cell, unless a dynamic array formula or GivesReferencesWhenLifted lifts over it, which
        // makes INDEX give the value of A1. A value is still an array of one element, which SUM
        // reads as an array: {=SUM(LEFT({"ab"},1))} is 0 (#1405).
        // INDIRECT and OFFSET over an array of one give an array of one reference: where A3 is #N/A,
        // {=IFERROR(INDIRECT({"A3"}),5)} is #N/A, as IFERROR catches no error behind a reference (#1432).
        if (totalRows == 1 && totalColumns == 1 && !LiftsOverArrayOfOne(ctx, args, liftsOverArray, liftsReferenceOverArray))
        {
            var result = CallElement(ctx, args, new AnyValue[args.Length], 0, 0);
            return liftsOverArray && result.TryPickScalar(out var value, out _) ? new ScalarArray(value, 1, 1) : result;
        }

        return EvaluateArrayElements(ctx, args, totalRows, totalColumns);
    }

    /// <summary>
    /// Whether a call whose arrays have one element still gives an array. An array formula over several
    /// cells lifts INDEX, SEQUENCE and the like over an array of one, and each cell shows the first value:
    /// over K1:K3, <c>{=INDEX(A1:B3,0,{1})}</c> is A1 in all of them, where <c>{=INDEX(A1:B3,0,1)}</c> is
    /// A1:A3 (#1432).
    /// </summary>
    private bool LiftsOverArrayOfOne(CalcContext ctx, Span<AnyValue> args, bool liftsOverArray, bool liftsReferenceOverArray)
        => liftsOverArray
            && (ctx.IsDynamicArrayCalculation || GivesReferencesWhenLifted(ctx, args) || liftsReferenceOverArray
                || ((ctx.IsEvaluatedWhole || ctx.IsEvaluatedForEachCell) && _flags.HasFlag(FunctionFlags.ReturnsArray)))
            || LiftsOverReferences(args);

    /// <summary>
    /// Whether a function that returns a reference is given an array for one value. Asked before
    /// <see cref="NormalizeArguments"/> makes an array of a cell too: <c>{=SUM(INDIRECT(B1))}</c>, where
    /// B1 is the text <c>A1:A3</c>, sums the whole range.
    /// </summary>
    private bool LiftsReferenceOverArray(Span<AnyValue> args)
    {
        if (!_flags.HasFlag(FunctionFlags.ReturnsReference))
            return false;

        for (var i = 0; i < args.Length; ++i)
        {
            if (IsParameterSingleValue(i) && args[i].IsArray)
                return true;
        }

        return false;
    }

    /// <summary>
    /// Whether the function runs once for each element of an array of references. An array of one lifts it too:
    /// <c>{=SUM(ROW(INDIRECT({"A1:A2"})))}</c> is 1, and <c>{=ROWS(OFFSET(INDIRECT({"A1:A2"}),0,0))}</c> is 1 (#1507).
    /// </summary>
    private bool LiftsOverReferences(Span<AnyValue> args)
    {
        for (var i = 0; i < args.Length; ++i)
        {
            if (LiftedArray(args[i], i) is ArrayOfReferences)
                return true;
        }

        return false;
    }

    private Span<AnyValue> PassMissing(Span<AnyValue> args)
        => _missingArguments is null ? args : _missingArguments.Pass(args);

    /// <summary>
    /// The arguments, with each array given for one value replaced by a missing value when its first
    /// element is missing, because that element is the value the function reads: Excel gives
    /// <c>#N/A</c> for <c>EDATE(MAP(1,LAMBDA(x,IF(TRUE,,1))),1)</c> (#1295).
    /// </summary>
    private Span<AnyValue> TakeMissingElements(Span<AnyValue> args)
    {
        if (_missingArguments is null)
            return args;

        for (var i = 0; i < args.Length; ++i)
        {
            if (IsParameterSingleValue(i) && args[i].TryPickArray(out var array) && array![0, 0].IsMissing)
                args[i] = AnyValue.Missing;
        }

        return args;
    }

    /// <summary>
    /// Replace each array of references with the values of its cells, for a function with
    /// <see cref="FunctionFlags.ReadsReferencedCells"/>.
    /// </summary>
    private void ReadReferencedCells(CalcContext ctx, Span<AnyValue> args)
    {
        if ((_flags & FunctionFlags.ReadsReferencedCells) == 0)
            return;

        for (var i = 0; i < args.Length; ++i)
        {
            if (args[i].TryPickArray(out var array) && array is ArrayOfReferences references)
                args[i] = _flags.HasFlag(FunctionFlags.ReadsTopLeftCell) ? references.TopLeftCells() : references.CellValuesIn(ctx);
        }
    }

    /// <summary>
    /// The result of the function, in which only a function with
    /// <see cref="FunctionFlags.ReturnsMissing"/> keeps a missing value. Any other gives it as 0:
    /// <c>IFS(TRUE,)</c> and <c>SWITCH(1,1,)</c> are the number 0 in Excel, not a blank.
    /// </summary>
    private AnyValue Result(AnyValue result)
        => result.IsMissing && !_flags.HasFlag(FunctionFlags.ReturnsMissing) ? 0 : result;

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
    /// Normalize arguments. Single params are broadcast to the total array size, multi params are kept.
    /// </summary>
    private void NormalizeArguments(CalcContext ctx, Span<AnyValue> args, int totalRows, int totalColumns)
    {
        for (var i = 0; i < args.Length; ++i)
        {
            // A multi param keeps a reference, so that INDEX(A1:B2,0,1) returns the range A1:A2, and
            // an array of references, for CallElement to pick its elements. It keeps a single value
            // too, as in a legacy formula, instead of making it the 1x1 array of 18.17.2.4:
            // {=MATCH(5,5,0)} is #N/A while {=MATCH(5,{5},0)} is 1, and {=INDEX(NA(),2)} is #N/A
            // while {=INDEX({#N/A},2)} is #REF!. A missing argument stays missing, which no element of
            // an array is.
            if (!LiftsOverValues(i, args[i]) || args[i].IsMissing || LiftedArray(args[i], i) is not null)
                continue;

            ref var arg = ref args[i];
            arg = arg.TryPickSingleOrMultiValue(out var single, out var multi, ctx)
                ? new ScalarArray(single, totalColumns, totalRows)
                : multi!.Broadcast(totalRows, totalColumns);
        }
    }

    /// <summary>
    /// For each element in the total array, call the function and collect results.
    /// </summary>
    private AnyValue EvaluateArrayElements(CalcContext ctx, Span<AnyValue> args, int totalRows, int totalColumns)
    {
        if (_flags.HasFlag(FunctionFlags.ReturnsReference) || PassesReferencesOn(args) || GivesReferencesWhenLifted(ctx, args))
            return EvaluateReferenceElements(ctx, args, totalRows, totalColumns);

        var result = new ScalarValue[totalRows, totalColumns];
        var itemArgs = new AnyValue[args.Length];
        var arraysAreRead = false;
        for (var row = 0; row < totalRows; ++row)
        {
            for (var column = 0; column < totalColumns; ++column)
            {
                result[row, column] = EvaluateSingleElement(ctx, args, itemArgs, row, column, ref arraysAreRead);
            }
        }

        return new ConstArray(result);
    }

    /// <summary>
    /// Call the function for each element, as an array of references. <c>UNIQUE</c> and the like pass on
    /// the references they are given: <c>=SUM(UNIQUE(INDIRECT({"A2";"A1"}),N(IF(1,{0;0}))))</c> is A2 (#1222).
    /// </summary>
    private ArrayOfReferences EvaluateReferenceElements(CalcContext ctx, Span<AnyValue> args, int totalRows, int totalColumns)
    {
        var values = new ScalarValue[totalRows, totalColumns];
        var elements = new AnyValue[totalRows, totalColumns];
        var itemArgs = new AnyValue[args.Length];
        var arraysAreRead = false;
        for (var row = 0; row < totalRows; ++row)
        {
            for (var column = 0; column < totalColumns; ++column)
            {
                var element = CallElement(ctx, args, itemArgs, row, column, arraysAreRead);
                arraysAreRead |= ReadsArrays(itemArgs, element);
                if (element.TryPickArray(out var given) && given is ArrayOfReferences references)
                {
                    values[row, column] = references.CellValueAt(0, 0);
                    elements[row, column] = references.ElementAt(0, 0);
                    continue;
                }

                values[row, column] = element.TryPickSingleOrMultiValue(out var scalar, out var array, ctx)
                    ? scalar
                    : array![0, 0];
                elements[row, column] = element.IsReference ? element : values[row, column].ToAnyValue();
            }
        }

        return new ArrayOfReferences(values, elements);
    }

    /// <summary>
    /// Whether an array of references is passed whole to the function, which picks its elements:
    /// lifted over its indexes, <c>INDEX(INDIRECT({"A1";"B2"}),{1;2},1)</c> gives the references.
    /// </summary>
    private bool PassesReferencesOn(Span<AnyValue> args)
    {
        for (var i = 0; i < args.Length; ++i)
        {
            if (!IsParameterSingleValue(i) && LiftedArray(args[i], i) is null
                && args[i].TryPickArray(out var array) && array is ArrayOfReferences)
                return true;
        }

        return false;
    }

    /// <summary>
    /// Call the function for one element of the result. Each single-value argument is replaced
    /// by its element at <paramref name="row"/>, <paramref name="column"/>, and so is an array the
    /// function is lifted over (<see cref="LiftedArray"/>); other multi-value arguments are passed whole.
    /// </summary>
    private AnyValue CallElement(CalcContext ctx, Span<AnyValue> args, AnyValue[] itemArgs, int row, int column, bool arraysAreRead = false)
    {
        for (var i = 0; i < itemArgs.Length; ++i)
        {
            ref var arg = ref args[i];
            if (LiftedArray(arg, i) is { } lifted)
                itemArgs[i] = LiftedElement(i, ArrayOfReferences.GetBroadcastElement(lifted, row, column));
            else if (LiftsOverValues(i, arg) && !arg.IsMissing)
                itemArgs[i] = arg.GetArray()[row, column].ToAnyValue();
            else
                itemArgs[i] = arg;
        }

        return arraysAreRead ? ElementWithoutArrays(ctx, itemArgs) : _function(ctx, PassMissing(itemArgs));
    }

    /// <summary>
    /// Whether a function that <see cref="FunctionFlags.ReadsArraysOnce"/> read its arrays for an element,
    /// which it does not where another argument is an error. The <c>#CALC!</c> of an empty result comes after it
    /// read them: <c>{=UNIQUE({1;1},FALSE,{TRUE;TRUE})}</c> over K1:K2 is <c>#CALC!</c> and 0. That of an
    /// argument does not: <c>{=UNIQUE(FILTER({1;2},{0;0}),{FALSE;FALSE})}</c> is <c>#CALC!</c> in both.
    /// </summary>
    private bool ReadsArrays(AnyValue[] itemArgs, in AnyValue result)
    {
        if (!_flags.HasFlag(FunctionFlags.ReadsArraysOnce))
            return false;

        return !result.TryPickError(out var error)
               || (error == XLError.Calc && !System.Array.Exists(itemArgs, static arg => arg.IsError));
    }

    /// <summary>
    /// What a function that <see cref="FunctionFlags.ReadsArraysOnce"/> gives for an element after the one it
    /// read its arrays for. The arrays are missing, so <c>UNIQUE</c> and <c>SORTBY</c> give a blank value. With
    /// more than two arrays, as <c>SORT</c> has before <c>by_col</c> and <c>SORTBY</c> has with a second key,
    /// it is <c>#VALUE!</c>. An error in the element itself comes first (#1222).
    /// </summary>
    private AnyValue ElementWithoutArrays(CalcContext ctx, AnyValue[] itemArgs)
    {
        var arrays = 0;
        for (var i = 0; i < itemArgs.Length; ++i)
        {
            if (IsParameterSingleValue(i))
                continue;

            itemArgs[i] = AnyValue.Missing;
            ++arrays;
        }

        var result = _function(ctx, itemArgs);
        return arrays > 2 && !result.IsError ? XLError.IncompatibleValue : result;
    }

    private ScalarValue EvaluateSingleElement(CalcContext ctx, Span<AnyValue> args, AnyValue[] itemArgs, int row, int column, ref bool arraysAreRead)
    {
        var itemResult = CallElement(ctx, args, itemArgs, row, column, arraysAreRead);
        arraysAreRead |= ReadsArrays(itemArgs, itemResult);

        if (_flags.HasFlag(FunctionFlags.NoReferenceWhenLifted) && ctx.IsDynamicArrayCalculation
            && TakesReferenceWhole(args) && !itemResult.TryPickError(out _))
            return XLError.IncompatibleValue;

        // ROW gives the rows of each reference, which the formula reduces as it does the range (#1507).
        if (GivesArrayOfOne && !ctx.ReadsTopLeftCells && ctx.Reduction == ArrayReduction.Element
            && itemResult.TryPickArray(out var lines) && lines!.Width * lines.Height > 1)
        {
            if (!ctx.IsEvaluatedWhole)
                return ctx.IntersectionOf(itemResult, XLError.NoValueAvailable).TryPickScalar(out var line, out _) ? line : XLError.IncompatibleValue;

            ctx.KeepsReferencePerCell = true;
        }

        itemResult = ReduceLiftedElement(ctx, itemResult);

        // Excel keeps only the top-left value of each element's result: FILTERXML lifted over two
        // documents gives the first node of each, and INDEX lifted over two rows the first cell
        // of each.
        if (itemResult.TryPickSingleOrMultiValue(out var scalarResult, out var arrayResult, ctx))
            return scalarResult;

        return arrayResult![0, 0];
    }

    /// <summary>
    /// The result for one element of a function with <see cref="FunctionFlags.ReducesLiftedElement"/>, reduced
    /// where the formula reduces a range. Any other result is given back as it is.
    /// </summary>
    private AnyValue ReduceLiftedElement(CalcContext ctx, AnyValue itemResult)
    {
        if (!_flags.HasFlag(FunctionFlags.ReducesLiftedElement) || ctx.ReadsTopLeftCells || ctx.Reduction == ArrayReduction.None
            || !HasManyCells(itemResult))
            return itemResult;

        if (!ctx.IsEvaluatedWhole)
            return ReducedElement(ctx, itemResult);

        ctx.KeepsReferencePerCell |= ctx.IsArgument && ctx.TakesReference;
        return itemResult;
    }

    /// <summary>
    /// Whether a function with <see cref="FunctionFlags.NoReferenceWhenLifted"/>, given a reference,
    /// gives the range of each element, as an array of references, as <c>OFFSET</c> does in a formula
    /// that reduces an array. Excel holds the same array for <c>TAKE(A1:B3,N(IF(1,{1;2})))</c> and
    /// <c>OFFSET(A1,0,0,N(IF(1,{1;2})),2)</c>: <c>{=SUM(INDEX(TAKE(A1:B3,N(IF(1,{1;2}))),2,1))}</c> adds
    /// A1:B2, and <c>{=SUM(TAKE(A1:B3,N(IF(1,{1;2}))))}</c> reads the cell of each range, A1 twice
    /// (<see cref="ArrayOfReferences.CellValuesIn"/>) (#1406, #1409).
    /// </summary>
    internal bool GivesReferencesWhenLifted(CalcContext ctx, Span<AnyValue> args)
        => _flags.HasFlag(FunctionFlags.NoReferenceWhenLifted) && ctx.Reduction != ArrayReduction.None && TakesReferenceWhole(args);

    private static AnyValue ReducedElement(CalcContext ctx, AnyValue value)
    {
        if (ctx.Reduction != ArrayReduction.Element)
            return value.ReduceReference(ctx);

        return value.TryPickArray(out var array) ? ctx.ElementOf(array!) : ctx.IntersectionOf(value, XLError.NoValueAvailable);
    }

    private static bool HasManyCells(in AnyValue value)
        => value.TryPickArray(out var array)
            ? array is IndexSlice || array!.Width * array.Height > 1
            : value.TryPickReference(out var reference, out _) && !reference!.IsSingleCell();

    private bool TakesReferenceWhole(Span<AnyValue> args)
    {
        for (var i = 0; i < args.Length; ++i)
        {
            if (!IsParameterSingleValue(i) && args[i].IsReference)
                return true;
        }

        return false;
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
            if (intersectArgument && !_referenceParams.Contains(i))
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
            if (LiftsOverValues(i, arg) || LiftedArray(arg, i) is not null)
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
            if (LiftedArray(args[i], i) is ArrayOfReferences)
                return true;

            if (!IsParameterSingleValue(i))
                continue;

            if (args[i].IsArray)
                return true;

            if (rangesToo && !_referenceParams.Contains(i) && args[i].TryPickReference(out var reference, out _)
                          && (reference!.AreaCount > 1 || reference[0].NumberOfCells > 1))
                return true;
        }

        return false;
    }

    /// <summary>
    /// Whether an argument is an array for a parameter that lifts the function over any array
    /// (<see cref="LiftsOverAnyArray"/>), as one that takes only references does. A normal formula
    /// lifts a call over it where a constant keeps its array: <c>=SUBTOTAL(9,LET(r,{#N/A},r))</c> is
    /// <c>#VALUE!</c>, where <c>=SUM(SUBTOTAL(9,LET(r,{#N/A},r)))</c> is <c>#N/A</c>.
    /// </summary>
    internal bool HasArrayForReferences(Span<AnyValue> args)
    {
        for (var i = 0; i < args.Length; ++i)
        {
            if (args[i].IsArray && LiftsOverAnyArray(i))
                return true;
        }

        return false;
    }

    /// <summary>
    /// Whether the call is lifted over an array for one value. In an array formula that is not
    /// dynamic, a reference given for a parameter that reads a constant as a range is one too, as
    /// it is lifted over the cells of that range: <c>{=SUM(HLOOKUP(2,A1:C2,I1,FALSE))}</c> is 0 for
    /// text in row 2, and <c>{=SUM(LEFT("ab",I1))}</c> is <c>#VALUE!</c> (#1405).
    /// </summary>
    private bool LiftsOverArray(CalcContext ctx, Span<AnyValue> args)
    {
        var rangesToo = ctx.IsArrayCalculation && !ctx.IsDynamicArrayCalculation;
        for (var i = 0; i < args.Length; ++i)
        {
            if (!IsParameterSingleValue(i))
                continue;

            if (args[i].IsArray || rangesToo && args[i].IsReference && ArgumentContextOf(i).Constants == ArgumentContext.AsRange)
                return true;
        }

        return false;
    }

    /// <summary>
    /// Whether a parameter for one value takes a reference: one that rejects a range, which takes a
    /// reference of one cell, or one that reads a cell of the reference itself.
    /// </summary>
    internal bool TakesReference(int paramIndex) => RejectsRange(paramIndex) || _referenceParams.Contains(paramIndex);

    /// <summary>
    /// The argument as an array the function runs once for each element of, where a single-value
    /// parameter would not make it one, or null. A function with <see cref="FunctionFlags.TakesReferences"/>
    /// takes an array of references, and so does a parameter that takes a reference:
    /// <c>SUM(EDATE(INDIRECT({"A1";"B2"}),0))</c> adds the dates of A1 and B2 (#1376). A parameter
    /// that takes only references takes any array (#1390).
    /// </summary>
    private Array? LiftedArray(in AnyValue arg, int paramIndex)
    {
        if (!arg.TryPickArray(out var array))
            return null;

        if (LiftsOverAnyArray(paramIndex))
            return array;

        return (_flags.HasFlag(FunctionFlags.TakesReferences) || TakesReference(paramIndex)) && array is ArrayOfReferences
            ? array
            : null;
    }

    /// <summary>
    /// Whether the parameter is one of <see cref="FunctionFlags.TakesReferences"/> that takes a
    /// range, which takes nothing but references: Excel refuses an array constant there at entry.
    /// </summary>
    private bool TakesOnlyReferences(int paramIndex)
        => _flags.HasFlag(FunctionFlags.TakesReferences) && !IsParameterSingleValue(paramIndex);

    /// <summary>
    /// Whether a parameter that takes a range is one the function runs once for each element of any array of:
    /// one that takes only references, or a parameter of <c>AGGREGATE</c> after its first range, where
    /// <c>=SUM(AGGREGATE(14,6,A1:A4,LET(x,1,{1;2})))</c> adds the largest and the second largest (#1432).
    /// </summary>
    private bool LiftsOverAnyArray(int paramIndex)
        => TakesOnlyReferences(paramIndex) || IsLaterRange(paramIndex);

    private bool IsLaterRange(int paramIndex)
        => !IsParameterSingleValue(paramIndex) && _referenceParams.Contains(paramIndex);

    /// <summary>
    /// Whether only later ranges lift a call of <c>AGGREGATE</c>. The function lifts itself over them, as it
    /// reads the data set once for every k: <c>{=AGGREGATE(14,6,A1:A5000,ROW(1:200))}</c>.
    /// </summary>
    private bool LiftsItself(Span<AnyValue> args)
    {
        var hasLaterArray = false;
        for (var i = 0; i < args.Length; ++i)
        {
            if (IsParameterSingleValue(i) && HasManyValues(args[i]))
                return false;

            hasLaterArray |= IsLaterRange(i) && args[i].IsArray;
        }

        return hasLaterArray;
    }

    private static bool HasManyValues(in AnyValue arg)
        => arg.IsArray || arg.TryPickReference(out var reference, out _) && !reference!.IsSingleCell();

    /// <summary>
    /// The element of a lifted array the function is called with. A parameter that takes only
    /// references reads an element that is no reference as <c>#VALUE!</c>, and an error as itself:
    /// <c>SUBTOTAL(9,LET(r,{1},r),LET(r,{#N/A},r))</c> is <c>#VALUE!</c>. A parameter that rejects
    /// a range reads a reference of more than one cell as <c>#VALUE!</c>:
    /// <c>EDATE(INDIRECT({"A1:A2";"B2"}),0)</c> is <c>#VALUE!</c> for A1:A2.
    /// </summary>
    private AnyValue LiftedElement(int paramIndex, AnyValue element)
    {
        if (TakesOnlyReferences(paramIndex))
            return element.IsReference || element.IsError ? element : XLError.IncompatibleValue;

        return RejectsRange(paramIndex) && element.TryPickReference(out var reference, out _)
            && (reference!.AreaCount > 1 || reference[0].NumberOfCells > 1)
            ? XLError.IncompatibleValue
            : element;
    }

    /// <summary>
    /// Whether the call is lifted over the values of an argument for one value. A parameter that
    /// reads a cell of a reference itself takes the reference whole: <c>{=MATCH(2,A1:A3,C3)}</c> is
    /// <c>#REF!</c> for text in C3, where the text given as a value is <c>#VALUE!</c> (#1399).
    /// </summary>
    private bool LiftsOverValues(int paramIndex, in AnyValue arg)
        => IsParameterSingleValue(paramIndex) && !(arg.IsReference && _referenceParams.Contains(paramIndex));

    internal bool IsParameterSingleValue(int paramIndex) => IsSingleValue(_allowRanges, _markedParams, paramIndex);

    internal static bool IsSingleValue(AllowRange allowRanges, IReadOnlyCollection<int> markedParams, int paramIndex)
    {
        var paramAllowsMultiValues = allowRanges switch
        {
            AllowRange.None => false,
            AllowRange.Except => !markedParams.Contains(paramIndex),
            AllowRange.Only => markedParams.Contains(paramIndex),
            AllowRange.All => true,
            _ => throw new NotSupportedException($"Unexpected value {allowRanges}")
        };
        return !paramAllowsMultiValues;
    }
}
