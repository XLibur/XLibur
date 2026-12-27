using System;
using System.Collections.Generic;
using XLibur.Excel.Coordinates;
using XLibur.Extensions;

namespace XLibur.Excel.CalcEngine;

/// <summary>
/// What the text of a formula shows of the reference a node gives. Excel reads it to decide whether a
/// normal formula lifts <c>IF</c> or <c>CHOOSE</c> over an array condition: it does where each branch is
/// one cell or no reference by its text alone, as <c>=ISBLANK(@IF({1},INDEX(A5:A6,1)))</c>, and writes the
/// <c>@</c> before the condition otherwise, as <c>=ISBLANK(@IF(@{1},INDEX(A5:A6,B2)))</c>.
/// </summary>
internal static class WrittenShape
{
    /// <summary>
    /// Whether the text of <paramref name="node"/> shows it gives one cell or no reference. A defined name
    /// does when it refers to a cell written alone or a constant, a name a <c>LET</c> binds when the text it is
    /// bound to does, and a parameter of a <c>LAMBDA</c> when its value is no reference:
    /// <c>=LET(n,A5,ISBLANK(IF({1},n)))</c> is FALSE for an empty A5, and
    /// <c>=LAMBDA(n,ISBLANK(IF({1},n)))(A5)</c> is TRUE. <c>=ISBLANK(IF({1},A5,MyName))</c> is FALSE for a
    /// name of 5 or <c>#REF!</c>, and TRUE for a name of <c>1+1</c> or a name that is not defined.
    /// </summary>
    public static bool IsOneCellOrValue(ValueNode node, CalcContext context) => IsOneCellOrValue(node, context.LetScope, context);

    /// <summary>
    /// Whether the body of a function a helper such as <c>MAP</c> calls is a <c>ROW</c> or <c>COLUMN</c> that a
    /// normal formula writes an <c>@</c> before, as its text does not show its argument is one cell. Excel gives
    /// no element then, but an error for the whole result: <c>=SUM(BYROW(A1:B2,LAMBDA(x,@ROW(x))))</c> is
    /// <c>#VALUE!</c> and <c>=SUM(SCAN(0,A1:A2,LAMBDA(a,x,@ROW(x))))</c> is <c>#CALC!</c>. No <c>@</c> is written
    /// before <c>ROW(A2)</c>, <c>(ROW(x))</c>, <c>-ROW(x)</c> or <c>IF(1,ROW(x))</c>, which give a number (#1507).
    /// </summary>
    public static bool IsReducedLines(LambdaFunction lambda, CalcContext context)
    {
        if (context.Reduction != ArrayReduction.Intersection || lambda.IsInDefinedName
            || lambda.Body is not FunctionNode { Prefix: null, IsParenthesized: false, Parameters.Count: 1 } call
            || !ArgumentContexts.GivesArrayOfOne(call.Name))
            return false;

        // Excel does not know what a parameter will be, so INDEX(x,1) can be many cells too.
        var scope = lambda.Scope;
        foreach (var parameter in lambda.Parameters)
            scope = new LetScope<AnyValue>(parameter, AnyValue.Missing, scope, UnknownArgument);

        return !IsOneCellOrValue(call.Parameters[0], scope, context);
    }

    /// <summary>A text whose shape is not known, for a parameter whose argument is not looked at.</summary>
    private static readonly CallNode UnknownArgument = new(new ScalarNode(ScalarValue.Blank), []);

    // scope holds the names bound around the node, with those a LET inside the branch binds.
    private static bool IsOneCellOrValue(ValueNode node, LetScope<AnyValue>? scope, CalcContext context)
    {
        switch (node)
        {
            case ReferenceNode reference:
                return !reference.IsArea;
            case UnaryNode unary:
                return unary.Operation != UnaryOp.SpillRange;
            case BinaryNode { Operation: BinaryOp.Intersection } intersection:
                return IsOneCellOrValue(intersection.LeftExpression, scope, context) || IsOneCellOrValue(intersection.RightExpression, scope, context);
            case BinaryNode binary:
                return binary.Operation is not (BinaryOp.Range or BinaryOp.Union);
            case NameNode { Prefix: null } name when scope?.Find(name.Name) is { } binding:
                // Kept, as names bound to IF(c,a,a) one after another would double the work each time.
                return binding.IsOneCellOrValue ??= binding.Text is null
                    ? !binding.Value.IsReference && !IsEmptyCell(binding.Value) && !ArrayOfReferences.HoldsReference(binding.Value)
                    : IsOneCellOrValue(binding.Text, binding.Outer, context);
            case NameNode name:
                return DefinedName(context, name) is ReferenceNode { IsArea: false } or ScalarNode or ArrayNode
                    or UnaryNode { Operation: UnaryOp.Subtract, Expression: ScalarNode };
            case FunctionNode { Prefix: null } call:
                return IsOneCellOrValueCall(call, scope, context);
            case FunctionNode call:
                return !ArgumentContexts.CanReturnReference(call.Name);
            default:
                return node is ScalarNode or ArrayNode;
        }
    }

    /// <summary>
    /// The value of an empty cell, given to a parameter: <c>=LAMBDA(n,ISBLANK(IF({1},n)))(+A5)</c> is TRUE, as
    /// with <c>(A5)</c>.
    /// </summary>
    private static bool IsEmptyCell(in AnyValue value) => value.IsBlank && !value.IsMissing;

    private static bool IsOneCellOrValueCall(FunctionNode call, LetScope<AnyValue>? scope, CalcContext context)
    {
        var args = call.Parameters;
        switch (call.Name.ToUpperInvariant())
        {
            case "LET":
                return IsOneCellOrValueLet(args, scope, context);
            case "INDEX":
                if (!AreNumbers(args, 1, Math.Min(args.Count, 3), static x => x != 0))
                    return false;

                // One index gives one cell of a column or a row, and Excel does not take these for one:
                // =ISBLANK(IF({1},INDEX(TAKE(A5:A6,1),1))) is TRUE for an empty A5, and with
                // INDEX(TAKE(A5:A6,1),1,1) or INDEX(INDIRECT("A5"),1) it is FALSE.
                return args.Count > 2 || args.Count > 0 && !IsOfUnknownShape(args[0], scope, context);
            case "OFFSET":
                if (!AreNumbers(args, 3, args.Count, static x => x is 1.0))
                    return false;

                return args.Count == 5 || args.Count > 0 && IsOneCellOrValue(args[0], scope, context);
            case "XLOOKUP":
                return args.Count >= 3 && IsOneCellLookup(args[1], args[2])
                       && (args.Count < 4 || IsOneCellOrValue(args[3], scope, context));
            case "IF":
            case "CHOOSE":
                return AreOneCellOrValues(args, 1, scope, context);
            // Excel reads one value of each argument here: IF({1;1},IFERROR(@A4:A5,1)).
            case "IFERROR":
            case "IFNA":
                return true;
            default:
                return !ArgumentContexts.CanReturnReference(call.Name) && !IsCallOfName(call, context);
        }
    }

    /// <summary>Whether <see cref="IsNumber"/> holds for the arguments from <paramref name="start"/> up to <paramref name="end"/>.</summary>
    private static bool AreNumbers(IReadOnlyList<ValueNode> args, int start, int end, Func<double, bool> isWanted)
    {
        for (var i = start; i < end; ++i)
        {
            if (!IsNumber(args[i], isWanted))
                return false;
        }

        return true;
    }

    /// <summary>
    /// Whether a node is a call that can return a reference whose size Excel does not tell from its text,
    /// a name a <c>LET</c> binds to one, or an <c>IF</c>, <c>CHOOSE</c> or <c>LET</c> that can give one.
    /// </summary>
    private static bool IsOfUnknownShape(ValueNode node, LetScope<AnyValue>? scope, CalcContext context) => node switch
    {
        CallNode => true,
        NameNode { Prefix: null } name when scope?.Find(name.Name) is { } binding =>
            binding.IsOfUnknownShape ??= binding.Text is not null && IsOfUnknownShape(binding.Text, binding.Outer, context),
        FunctionNode { Prefix: null } call => IsCallOfUnknownShape(call, scope, context),
        _ => false,
    };

    private static bool IsCallOfUnknownShape(FunctionNode call, LetScope<AnyValue>? scope, CalcContext context)
    {
        var args = call.Parameters;
        switch (call.Name.ToUpperInvariant())
        {
            case "TAKE" or "DROP" or "IFS" or "SWITCH":
                return true;
            case "IF" or "CHOOSE":
                for (var i = 1; i < args.Count; ++i)
                {
                    if (IsOfUnknownShape(args[i], scope, context))
                        return true;
                }

                return false;
            case "LET":
                return TryBindNames(args, ref scope) && IsOfUnknownShape(args[^1], scope, context);
            default:
                return IsCallOfName(call, context);
        }
    }

    /// <summary>Whether a call is of a <c>LAMBDA</c> a name stands for, as <c>f(A5)</c> in <c>LET(f,LAMBDA(x,x),f(A5))</c>.</summary>
    private static bool IsCallOfName(FunctionNode call, CalcContext context)
        => FormulaParser.IsCallOfName(context.CalcEngine.Functions, call.Name);

    private static bool IsOneCellOrValueLet(IReadOnlyList<ValueNode> args, LetScope<AnyValue>? scope, CalcContext context)
        => TryBindNames(args, ref scope) && IsOneCellOrValue(args[^1], scope, context);

    /// <summary>Adds the names of a <c>LET</c> to the scope by their texts, or gives false where it is not a valid one.</summary>
    private static bool TryBindNames(IReadOnlyList<ValueNode> args, ref LetScope<AnyValue>? scope)
    {
        if (args.Count < 3 || args.Count % 2 == 0)
            return false;

        for (var i = 0; i < args.Count - 1; i += 2)
        {
            if (args[i] is not NameNode { Prefix: null } name)
                return false;

            // The text alone gives the shape, so the name needs no value.
            scope = new LetScope<AnyValue>(name.Name, AnyValue.Missing, scope, args[i + 1]);
        }

        return true;
    }

    /// <summary>
    /// Whether <c>XLOOKUP</c> gives one cell: its return array is one cell across the lookup array, one
    /// column for a lookup array of one column. <c>XLOOKUP(1,A1:A4,A5:A8)</c> does, and
    /// <c>XLOOKUP(1,A1:A4,A5:B8)</c>, a row of two cells, does not.
    /// </summary>
    private static bool IsOneCellLookup(ValueNode lookupArray, ValueNode returnArray)
    {
        if (Size(lookupArray) is not { } lookup || Size(returnArray) is not { } result)
            return false;

        return lookup.Width == 1 ? result.Width == 1 : lookup.Height == 1 && result.Height == 1;
    }

    /// <summary>The rows and columns of a reference or an array constant as written, or null.</summary>
    private static (int Height, int Width)? Size(ValueNode node)
    {
        switch (node)
        {
            case ReferenceNode reference:
                var area = reference.ReferenceArea.ToSheetRange(new Point(1, 1));
                return (area.Height, area.Width);
            case ArrayNode array:
                return (array.Value.Height, array.Value.Width);
            default:
                return null;
        }
    }

    private static bool AreOneCellOrValues(IReadOnlyList<ValueNode> args, int first, LetScope<AnyValue>? scope, CalcContext context)
    {
        for (var i = first; i < args.Count; ++i)
        {
            if (!IsOneCellOrValue(args[i], scope, context))
                return false;
        }

        return true;
    }

    private static bool IsNumber(ValueNode node, Func<double, bool> accepts)
        => node is ScalarNode scalar && scalar.Value.TryPickNumber(out var number) && accepts(number);

    /// <summary>The parsed formula of the defined name a name node refers to, or null.</summary>
    private static ValueNode? DefinedName(CalcContext context, NameNode node)
    {
        IXLWorksheet sheet;
        if (node.Prefix is { Sheet: not null } prefix)
        {
            if (!prefix.GetWorksheet(context.Workbook).TryPickT0(out var prefixSheet, out _))
                return null;

            sheet = prefixSheet;
        }
        else if (node.Prefix is null && context.HasWorksheet)
        {
            sheet = context.Worksheet;
        }
        else
        {
            return null;
        }

        return node.TryGetNameRange(sheet, out var name) ? context.CalcEngine.ParseName(name.RefersTo) : null;
    }
}
