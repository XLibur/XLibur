using System;
using System.Collections.Generic;
using System.Threading;
using XLibur.Excel.CalcEngine.Functions;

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
        _func.Add(functionName, new FunctionDefinition(minParams, maxParams, fn, flags, allowRanges, markedParams));
    }

    /// <summary>
    /// Add a function whose listed numeric parameters give <c>#VALUE!</c> for a logical value and for a
    /// reference of more than one cell, as Excel does in EDATE, ERF, DEC2BIN and the like. Ordinary math
    /// functions read TRUE as 1 and intersect or lift a range, so they are registered with
    /// <see cref="RegisterFunction"/>. An array is accepted: Excel uses its first element, or lifts
    /// the function over it in an array formula, so a logical first element is <c>#VALUE!</c> too.
    /// List <paramref name="numericParams"/> in the order Excel reads them, which puts a last
    /// optional argument such as basis first. An error in the first of them that is present, or
    /// the first logical value, decides the result; <paramref name="fn"/> must read the rest in
    /// list order. A multi-cell range counts as the error <c>#VALUE!</c>, and a required argument
    /// left empty as <c>#N/A</c>, as for <see cref="RegisterAddIn"/>.
    /// </summary>
#pragma warning disable S107 // The RegisterFunction parameters plus the list of numeric parameters
    public void RegisterStrictNumeric(string functionName, int minParams, int maxParams, CalcEngineFunction fn,
        int[] numericParams, FunctionFlags flags, AllowRange allowRanges = AllowRange.None, params int[] markedParams)
#pragma warning restore S107
    {
        _func.Add(functionName, new FunctionDefinition(minParams, maxParams, StrictNumeric(fn, numericParams, minParams), flags,
            allowRanges, markedParams, numericParams));
    }

    /// <summary>
    /// Add a function of the Analysis ToolPak that reads its own arguments. Excel passes such a
    /// function an argument left empty as missing, so <c>PRICE(,m,r,y,p,2)</c> is <c>#N/A</c>. See
    /// <see cref="MissingArguments"/>.
    /// </summary>
    public void RegisterAddIn(string functionName, int minParams, int maxParams, CalcEngineFunction fn, FunctionFlags flags)
    {
        _func.Add(functionName, new FunctionDefinition(minParams, maxParams, MissingArguments(fn, minParams), flags, AllowRange.None, []));
    }

    /// <summary>
    /// The function as <see cref="RegisterStrictNumeric"/> registers it, with the first
    /// <paramref name="required"/> arguments required. Two functions need a count other than their
    /// fewest arguments: ACCRINTM's par must be written but takes 1000 when left empty, and ERF's
    /// upper limit can be left out but is <c>#N/A</c> when left empty, as it has no default.
    /// </summary>
    internal static CalcEngineFunction StrictNumeric(CalcEngineFunction fn, int[] numericParams, int required)
        => MissingArguments(ReadInOrder(fn, numericParams), required);

    /// <summary>
    /// Excel passes an Analysis ToolPak function an argument left empty, as in <c>EDATE(,1)</c>, as
    /// a missing argument, not as 0. Missing among the first <paramref name="required"/> arguments,
    /// it is <c>#N/A</c>, and Excel answers as it does for <c>#N/A</c> written in its place. An
    /// optional argument left empty takes its default, as if it were left out.
    /// </summary>
    internal static CalcEngineFunction MissingArguments(CalcEngineFunction fn, int required)
    {
        return (ctx, args) =>
        {
            var length = args.Length;
            while (length > required && args.IsOmitted(length - 1))
                length--;

            for (var i = 0; i < Math.Min(required, length); i++)
            {
                if (args.IsOmitted(i))
                    args[i] = XLError.NoValueAvailable;
            }

            return fn(ctx, args[..length]);
        };
    }

    /// <summary>
    /// Add a function whose listed parameters give <c>#VALUE!</c> for a reference of more than one
    /// cell, as <see cref="RegisterStrictNumeric"/> does, but that rejects a logical value itself.
    /// Use it when Excel range checks some arguments before it reads later ones, so that
    /// <c>ACCRINT(-1,f,s,TRUE,p,2)</c> is <c>#NUM!</c> and not the <c>#VALUE!</c> of the boolean.
    /// </summary>
    public void RegisterRejectingRanges(string functionName, int minParams, int maxParams, CalcEngineFunction fn,
        int[] scalarParams, FunctionFlags flags)
    {
        _func.Add(functionName, new FunctionDefinition(minParams, maxParams, fn, flags, AllowRange.None, [], scalarParams));
    }

    /// <remarks>
    /// <see cref="FunctionDefinition"/> has already replaced a multi-cell range with <c>#VALUE!</c>.
    /// Only an error in the first argument read wins outright. Excel checks each value as it reads
    /// it, so a later error loses to a value before it that is out of range or a text that does
    /// not convert, which only <paramref name="f"/> knows: <c>NETWORKDAYS(-1,#DIV/0!)</c> is
    /// <c>#NUM!</c>.
    /// </remarks>
    private static CalcEngineFunction ReadInOrder(CalcEngineFunction f, int[] numericParams)
    {
        return (ctx, args) =>
        {
            var firstRead = true;
            foreach (var index in numericParams)
            {
                if (index >= args.Length)
                    continue;

                var arg = ValueSeen(ctx, args[index]);
                if (arg.TryPickError(out var error))
                    return firstRead ? error : f(ctx, args);

                if (arg.IsLogical)
                    return XLError.IncompatibleValue;

                firstRead = false;
            }

            return f(ctx, args);
        };
    }

    private static AnyValue ValueSeen(CalcContext ctx, AnyValue arg)
    {
        if (arg.TryPickArray(out var array))
            return array![0, 0].ToAnyValue();

        return arg.TryPickReference(out var reference, out _) && reference!.TryGetSingleCellValue(out var value, ctx)
            ? value.ToAnyValue()
            : arg;
    }
}
