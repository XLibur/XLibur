using System;
using System.Collections.Generic;
using System.Threading;

namespace XLibur.Excel.CalcEngine;

/// <summary>Which parameters of a function allow ranges? That is important for implicit intersection.</summary>
internal enum AllowRange
{
    /// <summary>None of the parameters allow ranges.</summary>
    None,

    /// <summary>All parameters allow ranges.</summary>
    All,

    /// <summary>All parameters except marked ones allow ranges.</summary>
    Except,

    /// <summary>Only marked parameters allow ranges.</summary>
    Only,
}

internal sealed class FunctionRegistry
{
    private readonly Dictionary<string, FunctionDefinition> _func = new(StringComparer.OrdinalIgnoreCase);

#pragma warning disable S9422 // System.Threading.Lock needs .NET 9; this library also targets net8.0
    private readonly object _gate = new();
#pragma warning restore S9422

    /// <summary>
    /// The registrations still to run, or <c>null</c> once they have run. Only the built-in table has
    /// any: opening a workbook builds a calc engine, and a read that calculates nothing should not pay
    /// for registering every function in the first workbook a process opens.
    /// </summary>
    private Action<FunctionRegistry>? _pendingRegistrations;

    public FunctionRegistry()
    {
    }

    /// <summary>
    /// A registry that runs <paramref name="register"/> at its first lookup, not now.
    /// </summary>
    internal FunctionRegistry(Action<FunctionRegistry> register)
    {
        _pendingRegistrations = register;
    }

    private Dictionary<string, FunctionDefinition> Functions
    {
        get
        {
            if (Volatile.Read(ref _pendingRegistrations) is not null)
                RunPendingRegistrations();

            return _func;
        }
    }

    private void RunPendingRegistrations()
    {
        lock (_gate)
        {
            var register = _pendingRegistrations;
            if (register is null)
                return;

            // The registrations write to _func directly, so they never come back here.
            register(this);
            Volatile.Write(ref _pendingRegistrations, null);
        }
    }

    /// <summary>
    /// Names of every registered function. Used by XLibur.Report to surface the function library
    /// inside template expressions without maintaining its own list of what exists.
    /// </summary>
    public IEnumerable<string> Names => Functions.Keys;

    /// <summary>
    /// The name of a function as its node keeps it. For a registered function that is the
    /// registry's own string, so a parse does not copy the name out of the formula text (#686). The
    /// case can differ from the text; every reader of the name ignores case.
    /// </summary>
    /// <remarks>
    /// Finding a string key by a span needs <c>GetAlternateLookup</c>, which .NET 9 added. On
    /// .NET 8 the name is always copied.
    /// </remarks>
    public string GetName(ReadOnlySpan<char> name)
    {
#if NET9_0_OR_GREATER
        if (Functions.GetAlternateLookup<ReadOnlySpan<char>>().TryGetValue(name, out var registeredName, out _))
            return registeredName;
#endif
        return name.ToString();
    }

    public bool TryGetFunc(string name, out FunctionDefinition? func)
    {
        return Functions.TryGetValue(name, out func);
    }

    public bool TryGetFunc(string name, out int paramMin, out int paramMax)
    {
        if (Functions.TryGetValue(name, out var func))
        {
            paramMin = func.MinParams;
            paramMax = func.MaxParams;
            return true;
        }

        paramMin = -1;
        paramMax = -1;
        return false;
    }

    /// <summary>
    /// Add a function to the registry.
    /// </summary>
    /// <param name="functionName">Name of function in formulas.</param>
    /// <param name="minParams">Minimum number of parameters.</param>
    /// <param name="maxParams">Maximum number of parameters.</param>
    /// <param name="fn">A delegate of a function that will be called when the function is supposed to be evaluated.</param>
    /// <param name="flags">Flags that indicate some additional info about a function.</param>
    /// <param name="allowRanges">Which parameters allow ranges to be argument? Useful for array formulas.</param>
    /// <param name="markedParams">Index of parameter that is marked, start from 0</param>
    public void RegisterFunction(string functionName, int minParams, int maxParams, CalcEngineFunction fn,
        FunctionFlags flags, AllowRange allowRanges = AllowRange.None, params int[] markedParams)
    {
        Add(functionName, new FunctionDefinition(minParams, maxParams, fn, flags, allowRanges, markedParams));
    }

    /// <summary>
    /// Add a function whose listed numeric parameters give <c>#VALUE!</c> for a logical value and for a
    /// reference of more than one cell, as Excel does in EDATE, ERF, DEC2BIN and the like. Ordinary math
    /// functions read TRUE as 1 and intersect or lift a range, so they are registered with
    /// <see cref="RegisterFunction"/>. An array is accepted: Excel uses its first element, or lifts
    /// the function over it in an array formula, so a logical first element is <c>#VALUE!</c> too.
    /// List <paramref name="reads"/> in the order Excel reads the arguments, which puts a last
    /// optional argument such as basis first. Excel checks each argument as it reads it, so the
    /// first one that is an error, a logical value, a text that does not convert or a value its
    /// <see cref="ArgumentKind"/> rejects decides the result: <c>DISC(-1,NA(),p,r)</c> is
    /// <c>#NUM!</c> and <c>DISC(NA(),m,p,r,"x")</c> is <c>#VALUE!</c>. A multi-cell range counts
    /// as the error <c>#VALUE!</c>, and a required argument written empty as <c>#N/A</c>, as for
    /// <see cref="RegisterAddIn"/>. <paramref name="fn"/> is called when every argument passes.
    /// </summary>
#pragma warning disable S107 // The RegisterFunction parameters plus the list of arguments read
    public void RegisterStrictNumeric(string functionName, int minParams, int maxParams, CalcEngineFunction fn,
        ArgumentRead[] reads, FunctionFlags flags, AllowRange allowRanges = AllowRange.None, params int[] markedParams)
#pragma warning restore S107
    {
        Add(functionName, new FunctionDefinition(minParams, maxParams, ReadInOrder(fn, reads), flags,
            allowRanges, markedParams, IndexesOf(reads), new MissingArguments(minParams)));
    }

    /// <summary>
    /// Add a function as <see cref="RegisterStrictNumeric(string,int,int,CalcEngineFunction,ArgumentRead[],FunctionFlags,AllowRange,int[])"/>
    /// does, for one whose arguments written empty <paramref name="missing"/> describes rather than
    /// its fewest arguments. ACCRINTM's par must be written but takes 1000 when written empty, and
    /// ERF's upper limit can be left out but is <c>#N/A</c> when written empty, as it has no default.
    /// </summary>
    public void RegisterStrictNumeric(string functionName, int minParams, int maxParams, CalcEngineFunction fn,
        ArgumentRead[] reads, FunctionFlags flags, MissingArguments missing)
    {
        Add(functionName, new FunctionDefinition(minParams, maxParams, ReadInOrder(fn, reads), flags,
            AllowRange.None, [], IndexesOf(reads), missing));
    }

    /// <summary>
    /// Add a function whose listed parameters for one value take a reference and read a cell of it
    /// themselves, as the match_type of <c>MATCH</c> does. Excel writes no <c>@</c> before a range
    /// given there and does not lift the function over it, and it lifts the function over each
    /// reference of an array of references: <c>SUM(MATCH(2,A1:A3,INDIRECT({"A1";"B2"})))</c> is 4.
    /// </summary>
#pragma warning disable S107 // The RegisterFunction parameters plus the parameters that take a reference
    public void RegisterTakingReferences(string functionName, int minParams, int maxParams, CalcEngineFunction fn,
        int[] referenceParams, FunctionFlags flags, AllowRange allowRanges, params int[] markedParams)
#pragma warning restore S107
    {
        Add(functionName, new FunctionDefinition(minParams, maxParams, fn, flags, allowRanges, markedParams,
            referenceParams: referenceParams));
    }

    /// <summary>
    /// Add a function that came from the Analysis ToolPak, such as PRICE, BESSELJ or XNPV, and that
    /// reads its own arguments. Excel passes such a function an argument written empty as missing,
    /// so <c>PRICE(,m,r,y,p,2)</c> is <c>#N/A</c>. A missing optional argument keeps its place.
    /// See <see cref="MissingArguments"/>. Each parameter for one value takes a reference of one
    /// cell, as for <see cref="RegisterRejectingRanges"/>: <c>SQRTPI(A1:A3)</c> is <c>#VALUE!</c>, and
    /// <c>SUM(SQRTPI(INDIRECT({"A1";"B2"})))</c> adds the two (#1376).
    /// </summary>
    /// <param name="functionName">Name of function in formulas.</param>
    /// <param name="minParams">Minimum number of parameters. A missing one among them is <c>#N/A</c>.</param>
    /// <param name="maxParams">Maximum number of parameters.</param>
    /// <param name="fn">A delegate of a function that will be called when the function is supposed to be evaluated.</param>
    /// <param name="flags">Flags that indicate some additional info about a function.</param>
    /// <param name="allowRanges">Which parameters allow ranges to be argument? Useful for array formulas.</param>
    /// <param name="markedParams">Index of parameter that is marked, start from 0</param>
    public void RegisterAddIn(string functionName, int minParams, int maxParams, CalcEngineFunction fn, FunctionFlags flags,
        AllowRange allowRanges = AllowRange.None, params int[] markedParams)
    {
        Add(functionName, new FunctionDefinition(minParams, maxParams, fn, flags, allowRanges, markedParams,
            SingleValueParams(maxParams, allowRanges, markedParams), new MissingArguments(minParams)));
    }

    /// <summary>
    /// Add a function that came from the Analysis ToolPak and takes a list of values, such as GCD
    /// or IMSUM, as <see cref="RegisterAddIn"/> does. A missing argument after the first
    /// <paramref name="minParams"/> is left out of the list wherever it is, so <c>LCM(4,,6)</c> is
    /// <c>LCM(4,6)</c>.
    /// </summary>
    /// <param name="functionName">Name of function in formulas.</param>
    /// <param name="minParams">Minimum number of parameters. A missing one among them is <c>#N/A</c>.</param>
    /// <param name="maxParams">Maximum number of parameters.</param>
    /// <param name="fn">A delegate of a function that will be called when the function is supposed to be evaluated.</param>
    /// <param name="flags">Flags that indicate some additional info about a function.</param>
    /// <param name="allowRanges">Which parameters allow ranges to be argument? Useful for array formulas.</param>
    public void RegisterVariadicAddIn(string functionName, int minParams, int maxParams, CalcEngineFunction fn,
        FunctionFlags flags, AllowRange allowRanges = AllowRange.None)
    {
        Add(functionName, new FunctionDefinition(minParams, maxParams, fn, flags, allowRanges, [],
            missingArguments: new MissingArguments(minParams, Variadic: true)));
    }

    /// <summary>
    /// Add a function whose listed parameters give <c>#VALUE!</c> for a reference of more than one
    /// cell, as <see cref="RegisterStrictNumeric(string,int,int,CalcEngineFunction,ArgumentRead[],FunctionFlags,AllowRange,int[])"/>
    /// does, but that rejects a logical value itself.
    /// Use it when Excel range checks some arguments before it reads later ones, so that
    /// <c>ACCRINT(-1,f,s,TRUE,p,2)</c> is <c>#NUM!</c> and not the <c>#VALUE!</c> of the boolean.
    /// </summary>
#pragma warning disable S107 // The RegisterFunction parameters plus the parameters that reject a range
    public void RegisterRejectingRanges(string functionName, int minParams, int maxParams, CalcEngineFunction fn,
        int[] scalarParams, FunctionFlags flags, AllowRange allowRanges = AllowRange.None, params int[] markedParams)
#pragma warning restore S107
    {
        Add(functionName, new FunctionDefinition(minParams, maxParams, fn, flags, allowRanges, markedParams, scalarParams));
    }

    private void Add(string functionName, FunctionDefinition definition)
    {
        definition.ParameterContexts = ArgumentContexts.Of(functionName);
        definition.ResultContext = ArgumentContexts.ResultOf(functionName);
        definition.KeepsReferencePerCell = ArgumentContexts.KeepsReferencePerCell(functionName);
        definition.ValueTakesReference = ArgumentContexts.ValueTakesReference(functionName);
        definition.TestsValue = ArgumentContexts.TestsValue(functionName);
        definition.TakesOneReference = ArgumentContexts.TakesOneReference(functionName);
        definition.GivesArrayOfOne = ArgumentContexts.GivesArrayOfOne(functionName);
        definition.CatchesError = ArgumentContexts.CatchesError(functionName);
        definition.PicksArgument = ArgumentContexts.PicksArgument(functionName);
        _func.Add(functionName, definition);
    }

    private static int[] SingleValueParams(int maxParams, AllowRange allowRanges, int[] markedParams)
    {
        var indexes = new List<int>(maxParams);
        for (var i = 0; i < maxParams; ++i)
        {
            if (FunctionDefinition.IsSingleValue(allowRanges, markedParams, i))
                indexes.Add(i);
        }

        return indexes.ToArray();
    }

    private static int[] IndexesOf(ArgumentRead[] reads) => System.Array.ConvertAll(reads, static read => read.Index);

    private static CalcEngineFunction ReadInOrder(CalcEngineFunction f, ArgumentRead[] reads)
    {
        return (ctx, args) =>
        {
            foreach (var read in reads)
            {
                if (read.Index >= args.Length)
                    continue;

                // FunctionDefinition has already replaced a multi-cell range with #VALUE!.
                if (!args[read.Index].TryReduceToScalar(ctx, out var value, out var error) || read.Rejects(ctx, value, out error))
                    return error;
            }

            return f(ctx, args);
        };
    }
}
