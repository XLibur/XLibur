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
    /// does when it refers to a cell written alone or a constant, and a name a <c>LET</c> binds when its value
    /// is no reference: <c>=ISBLANK(IF({1},A5,MyName))</c> is FALSE for a name of 5 or <c>#REF!</c>, and TRUE
    /// for a name of <c>1+1</c> or a name that is not defined.
    /// </summary>
    public static bool IsOneCellOrValue(ValueNode node, CalcContext context) => IsOneCellOrValue(node, null, context);

    // let holds whether each name a LET inside the branch binds is one cell or no reference.
    private static bool IsOneCellOrValue(ValueNode node, Dictionary<string, bool>? let, CalcContext context)
    {
        switch (node)
        {
            case ReferenceNode reference:
                return !reference.IsArea;
            case UnaryNode unary:
                return unary.Operation != UnaryOp.SpillRange;
            case BinaryNode { Operation: BinaryOp.Intersection } intersection:
                return IsOneCellOrValue(intersection.LeftExpression, let, context) || IsOneCellOrValue(intersection.RightExpression, let, context);
            case BinaryNode binary:
                return binary.Operation is not (BinaryOp.Range or BinaryOp.Union);
            case NameNode { Prefix: null } name when let is not null && let.TryGetValue(name.Name, out var isOneCell):
                return isOneCell;
            case NameNode { Prefix: null } name when context.LetScope is not null && context.LetScope.TryGetValue(name.Name, out var value):
                return !value.IsReference;
            case NameNode name:
                return DefinedName(context, name) is ReferenceNode { IsArea: false } or ScalarNode or ArrayNode
                    or UnaryNode { Operation: UnaryOp.Subtract, Expression: ScalarNode };
            case FunctionNode { Prefix: null } call:
                return IsOneCellOrValueCall(call, let, context);
            case FunctionNode call:
                return !ArgumentContexts.CanReturnReference(call.Name);
            default:
                return node is ScalarNode or ArrayNode;
        }
    }

    private static bool IsOneCellOrValueCall(FunctionNode call, Dictionary<string, bool>? let, CalcContext context)
    {
        var args = call.Parameters;
        switch (call.Name.ToUpperInvariant())
        {
            case "LET":
                return IsOneCellOrValueLet(args, let, context);
            case "INDEX":
                for (var i = 1; i < Math.Min(args.Count, 3); ++i)
                {
                    if (!IsNumber(args[i], static x => x != 0))
                        return false;
                }

                return true;
            case "OFFSET":
                for (var i = 3; i < args.Count; ++i)
                {
                    if (!IsNumber(args[i], static x => x is 1.0))
                        return false;
                }

                return args.Count > 0 && IsOneCellOrValue(args[0], let, context);
            case "XLOOKUP":
                return args.Count >= 3 && IsOneCellLookup(args[1], args[2])
                       && (args.Count < 4 || IsOneCellOrValue(args[3], let, context));
            case "IF":
            case "CHOOSE":
                return AreOneCellOrValues(args, 1, let, context);
            case "IFERROR":
            case "IFNA":
                return AreOneCellOrValues(args, 0, let, context);
            default:
                return !ArgumentContexts.CanReturnReference(call.Name);
        }
    }

    private static bool IsOneCellOrValueLet(IReadOnlyList<ValueNode> args, Dictionary<string, bool>? let, CalcContext context)
    {
        if (args.Count < 3 || args.Count % 2 == 0)
            return false;

        var scope = let is null
            ? new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase)
            : new Dictionary<string, bool>(let, StringComparer.OrdinalIgnoreCase);
        for (var i = 0; i < args.Count - 1; i += 2)
        {
            if (args[i] is not NameNode { Prefix: null } name)
                return false;

            scope[name.Name] = IsOneCellOrValue(args[i + 1], scope, context);
        }

        return IsOneCellOrValue(args[^1], scope, context);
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

    private static bool AreOneCellOrValues(IReadOnlyList<ValueNode> args, int first, Dictionary<string, bool>? let, CalcContext context)
    {
        for (var i = first; i < args.Count; ++i)
        {
            if (!IsOneCellOrValue(args[i], let, context))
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
