using System;
using System.Buffers;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.Runtime.ExceptionServices;
using System.Threading;
using XLibur.Parser;
using XLibur.Excel.CalcEngine.Exceptions;
using XLibur.Excel.Coordinates;
using XLibur.Excel.Tables;

namespace XLibur.Excel.CalcEngine;

internal sealed class CalculationVisitor : IFormulaVisitor<CalcContext, AnyValue>
{
    /// <summary>
    /// The most calls of a <c>LAMBDA</c> that can be evaluated one inside another. A deeper call is
    /// <c>#NUM!</c>, as in Excel (<see cref="LambdaDepthException"/>).
    /// </summary>
    internal const int MaxLambdaDepth = 1024;

    /// <summary>
    /// The stack of a thread a deep call goes on on (<see cref="OnFreshStack"/>): enough for every call
    /// <see cref="MaxLambdaDepth"/> allows, with room to spare.
    /// </summary>
    private const int FreshStackSize = 16 * 1024 * 1024;

    private readonly FunctionRegistry _functions;
    private readonly ArrayPool<AnyValue> _argsPool;
    /// <summary>
    /// The registry's <c>IF</c>, looked up at the first call: building an engine, as every load does,
    /// should not run the registrations of the built-in table.
    /// </summary>
    private FunctionDefinition? If => field ??= _functions.TryGetFunc("IF", out var definition) ? definition : null;

    private FunctionDefinition? Switch => field ??= _functions.TryGetFunc("SWITCH", out var definition) ? definition : null;

    public CalculationVisitor(FunctionRegistry functions)
    {
        _functions = functions;
        _argsPool = ArrayPool<AnyValue>.Create(XLConstants.MaxFunctionArguments, 100);
    }

    public AnyValue Visit(CalcContext context, ScalarNode node)
    {
        // The parser makes an argument written empty a blank constant, which no other formula text
        // can be.
        return node.Value.IsBlank ? AnyValue.Missing : node.Value.ToAnyValue();
    }

    public AnyValue Visit(CalcContext context, ArrayNode node)
    {
        return context.IntersectConstants ? context.ElementOf(node.Value) : node.Value;
    }

    public AnyValue Visit(CalcContext context, UnaryNode node)
    {
        if (node.Operation == UnaryOp.ImplicitIntersection)
            return EvaluateImplicitIntersection(context, IntersectionOperand(context, node.Expression));

        var arg = Operand(context, node.Expression, node.Operation is UnaryOp.Add or UnaryOp.Subtract or UnaryOp.Percentage);

        return node.Operation switch
        {
            // It keeps the type and value of a cell, and intersects a range as any operator does:
            // =SUM(+A4:A5) is =SUM(+@A4:A5).
            UnaryOp.Add => KeptOperand(ValuesOf(context, context.IntersectOperands ? arg.ReduceReference(context) : arg.UnaryPlus()), arg, arg),
            UnaryOp.Subtract => KeptOperand(arg.UnaryMinus(context), arg, arg),
            UnaryOp.Percentage => KeptOperand(arg.UnaryPercent(context), arg, arg),
            UnaryOp.SpillRange => EvaluateSpillRange(context, arg),
            _ => throw new NotSupportedException($"Unknown operator {node.Operation}.")
        };
    }

    public AnyValue Visit(CalcContext context, BinaryNode node)
    {
        var takesValues = node.Operation is not (BinaryOp.Range or BinaryOp.Union or BinaryOp.Intersection);
        var leftArg = Operand(context, node.LeftExpression, takesValues);
        var rightArg = Operand(context, node.RightExpression, takesValues);

        var result = node.Operation switch
        {
            BinaryOp.Range => AnyValue.ReferenceRange(leftArg, rightArg, context),
            BinaryOp.Union => AnyValue.ReferenceUnion(leftArg, rightArg),
            BinaryOp.Intersection => AnyValue.ReferenceIntersection(leftArg, rightArg, context),
            BinaryOp.Concat => AnyValue.Concat(leftArg, rightArg, context),
            BinaryOp.Add => AnyValue.BinaryPlus(leftArg, rightArg, context),
            BinaryOp.Sub => AnyValue.BinaryMinus(leftArg, rightArg, context),
            BinaryOp.Mult => AnyValue.BinaryMult(leftArg, rightArg, context),
            BinaryOp.Div => AnyValue.BinaryDiv(leftArg, rightArg, context),
            BinaryOp.Exp => AnyValue.BinaryExp(leftArg, rightArg, context),
            BinaryOp.Lt => AnyValue.IsLessThan(leftArg, rightArg, context),
            BinaryOp.Lte => AnyValue.IsLessThanOrEqual(leftArg, rightArg, context),
            BinaryOp.Eq => AnyValue.IsEqual(leftArg, rightArg, context),
            BinaryOp.Neq => AnyValue.IsNotEqual(leftArg, rightArg, context),
            BinaryOp.Gte => AnyValue.IsGreaterThanOrEqual(leftArg, rightArg, context),
            BinaryOp.Gt => AnyValue.IsGreaterThan(leftArg, rightArg, context),
            _ => throw new NotSupportedException($"Unknown operator {node.Operation}.")
        };
        return KeptOperand(result, leftArg, rightArg);
    }

    public AnyValue Visit(CalcContext context, FunctionNode node)
    {
        if (EvaluateSpecialForm(context, node) is { } special)
            return special;

        if (!_functions.TryGetFunc(node.Name, out var fn))
            return CallName(context, node);

        var parameters = node.Parameters;
        var pool = _argsPool.Rent(parameters.Count);
        var args = new Span<AnyValue>(pool, 0, parameters.Count);

        // D38. An argument is evaluated in the context its parameter supplies
        // (FunctionDefinition.ArgumentContextOf), so the flags are set for each argument. They must
        // be restored afterwards rather than assumed false: a function call can appear inside an
        // operand of a top-level operator (`=A1+SUM(B1:B3)*C1:C3`), and the operator after the
        // call still has to intersect.
        var outerRanges = context.IntersectOperands;
        var outerConstants = context.IntersectConstants;
        var outerReferenceConstants = context.IntersectReferenceConstants;
        var outerTakesReference = context.TakesReference;
        var outerTakesReferenceAsValue = context.TakesReferenceAsValue;
        var outerTakesCellValue = context.TakesCellValue;
        var outerIsArgument = context.IsArgument;
        var outerArgumentReducesCall = context.ArgumentReducesCall;
        var outerIsInValueTest = context.IsInValueTest;
        var outerReducedArray = context.ReducedArray;
        context.ReducedArray = false;

        var argumentRanges = ReducesArgumentRanges(fn!, outerRanges, outerReferenceConstants);
        try
        {
            if (EvaluateArguments(context, fn!, parameters, args, argumentRanges, outerConstants, outerReferenceConstants, out var takesLetArray, out var takesRange) is { } pickedFunction)
                return pickedFunction;

            context.KeepsReferencePerCell |= IsEvaluatedForEachCell(context, fn!, args, outerTakesReference);

            if (ReducesPickedCall(fn!, outerIsArgument, outerArgumentReducesCall, outerRanges, outerConstants)
                && PickElement(context, fn!, parameters, args) is { } picked)
                return picked;

            var liftsOverArrays = LiftsOverArrays(context, fn!, args, argumentRanges, outerConstants);
            var givesLiftedArray = liftsOverArrays && context.Reduction == ArrayReduction.Element
                                                   && fn!.HasManyToLiftOver(args, rangesToo: true);
            if (liftsOverArrays && context.Reduction == ArrayReduction.Intersection)
                IntersectRanges(context, fn!, args, argumentRanges);

            context.IsInValueTest = outerIsInValueTest;

            // The flags are off for the call itself. A few functions apply an operator to their own
            // arguments from inside the body — SWITCH compares with AnyValue.IsEqual — and an
            // operator reached that way is not a top-level operator of the formula, whatever the
            // enclosing context was. The finally restores them. The call sees its own place, which
            // the last argument set.
            context.IntersectOperands = false;
            context.IntersectConstants = false;
            context.TakesReference = outerTakesReference;
            context.TakesReferenceAsValue = outerTakesReferenceAsValue;
            context.TakesCellValue = outerTakesCellValue;
            context.IsArgument = outerIsArgument;
            var result = liftsOverArrays
                ? fn!.CallAsArray(context, args)
                : fn!.CallFunction(context, args);

            if (givesLiftedArray && result.IsArray && ReadsLiftedArrayAsValue(context, fn, outerRanges))
                return XLError.IncompatibleValue;

            if (!takesRange)
                result = ReduceResult(context, fn, result, outerRanges, outerConstants);

            var keepsLetArray = result.IsArray && (takesLetArray || takesRange || GivesLetArray(context, fn, parameters, args));
            return keepsLetArray ? KeptLetArray.Of(result) : result;
        }
        finally
        {
            context.IntersectOperands = outerRanges;
            context.IntersectConstants = outerConstants;
            context.IntersectReferenceConstants = outerReferenceConstants;
            context.TakesReference = outerTakesReference;
            context.TakesReferenceAsValue = outerTakesReferenceAsValue;
            context.TakesCellValue = outerTakesCellValue;
            context.IsArgument = outerIsArgument;
            context.ArgumentReducesCall = outerArgumentReducesCall;
            context.IsInValueTest = outerIsInValueTest;
            context.ReducedArray |= outerReducedArray;
            _argsPool.Return(pool);
        }
    }

    public AnyValue Visit(CalcContext context, ReferenceNode node)
    {
        return node.GetReference(context);
    }

    public AnyValue Visit(CalcContext context, NameNode node)
    {
        // A name a LET around this node has bound comes before a defined name of the same spelling.
        if (node.Prefix is null && context.LetScope is { } scope && scope.TryGetValue(node.Name, out var bound))
            return bound;

        if (node.Prefix is null && FormulaText.TryStripEtaPrefix(node.Name, out var functionName))
            return FunctionValue(functionName);

        // One of Excel's functions written by its name as a value, BYROW(D1:E2,SUM), unless a defined
        // name has its spelling. A file writes it _xleta.SUM.
        var value = KeptLetArray.Unwrapped(node.GetValue(context));
        if (node.Prefix is null && value.TryPickError(out var error) && error == XLError.NameNotRecognized &&
            _functions.TryGetFunc(node.Name, out _) && NamesNothing(context, node))
            return FunctionValue(node.Name);

        return value;
    }

    public AnyValue Visit(CalcContext context, NotSupportedNode node)
        => throw new UnsupportedFeatureException($"Evaluation of {node.FeatureName} is not implemented.");

    public AnyValue Visit(CalcContext context, CallNode node)
    {
        return Call(context, node.Target.Accept(context, this), node.Arguments);
    }

    public AnyValue Visit(CalcContext context, StructuredReferenceNode node)
    {
        if (!StructuredReferenceResolver.TryResolve(context, node, out var worksheet, out var range, out var error))
            return error;

        // The table's own sheet, not the formula's — a table name is workbook scoped and can be
        // referenced from anywhere in the workbook.
        return new Reference(XLRangeAddress.FromSheetRange(worksheet, range));
    }

    public AnyValue Visit(CalcContext context, PrefixNode node)
        => throw new InvalidOperationException("Node should never be visited.");

    public AnyValue Visit(CalcContext context, FileNode node)
        => throw new InvalidOperationException("Node should never be visited.");

    /// <summary>
    /// A call that can return a reference reduces a range, and the array of a call, where it reduces
    /// a constant too. So <c>=ROWS(OFFSET(A1,0,0,ROW(A2:A3)))</c> gives 2, the same as with
    /// <c>@ROW(A2:A3)</c> in it, where <c>=ROWS(ROW(A2:A3))</c> keeps the array (#1432).
    /// </summary>
    private static bool ReducesArgumentRanges(FunctionDefinition function, bool outerRanges, bool outerReferenceConstants) =>
        outerRanges || (function.ResultContext == CallResult.Reference && outerReferenceConstants);

    /// <summary>
    /// The value of a call of a function that reads its arguments before they are evaluated, or null
    /// for a call of any other function.
    /// </summary>
    /// <remarks>
    /// The arguments of LET and LAMBDA are names, and values evaluated in a scope of those names.
    /// ISOMITTED asks whether its argument is missing. No registered function can do either, as the
    /// arguments of one are all evaluated before it runs.
    /// </remarks>
    private AnyValue? EvaluateSpecialForm(CalcContext context, FunctionNode node)
    {
        if (node.Prefix is not null)
            return null;

        if (string.Equals(node.Name, "LET", StringComparison.OrdinalIgnoreCase))
            return EvaluateLet(context, node.Parameters);

        if (string.Equals(node.Name, "LAMBDA", StringComparison.OrdinalIgnoreCase))
            return DefineLambda(context, node.Parameters);

        if (string.Equals(node.Name, "ISOMITTED", StringComparison.OrdinalIgnoreCase))
            return EvaluateIsOmitted(context, node.Parameters);

        return null;
    }

    /// <summary>
    /// Evaluate the root of a cell formula. A root <c>+</c> or <c>-</c> sets a result at or very
    /// near zero to exactly 0, as Excel does for the last operation of a formula; a nested one,
    /// or one in parentheses at the root, does not (<see cref="AnyValue.RootBinaryMinus"/>).
    /// </summary>
    public AnyValue VisitRoot(CalcContext context, ValueNode root)
    {
        var value = EvaluateRoot(context, root);
        if (context.Reduction != ArrayReduction.Intersection)
            return value;

        // Excel writes an @ before a name or a call that can return a reference, =@IF(1,{1;2;3}),
        // and every other array it reduces is reduced by now. An array that is left is one no @
        // reduces, which a normal formula shows as #VALUE!: =N(IF(1,{1;2;3})) (#1377).
        value = IntersectAsReference(context, root, value);
        return value.IsArray ? XLError.IncompatibleValue : value;
    }

    private AnyValue EvaluateRoot(CalcContext context, ValueNode root)
    {
        if (root is not BinaryNode { Operation: BinaryOp.Add or BinaryOp.Sub, IsParenthesized: false } node)
            return root.Accept(context, this);

        var leftArg = Operand(context, node.LeftExpression);
        var rightArg = Operand(context, node.RightExpression);
        return node.Operation == BinaryOp.Add
            ? AnyValue.RootBinaryPlus(leftArg, rightArg, context)
            : AnyValue.RootBinaryMinus(leftArg, rightArg, context);
    }

    /// <summary>
    /// The operand of an operator. Where the operator intersects a range, Excel writes an
    /// <c>@</c> before a name or a call that can return a reference: <c>=SUM(CHOOSE({1,2},5,7)+0)</c>
    /// is <c>=SUM(@CHOOSE({1,2},5,7)+0)</c>.
    /// </summary>
    /// <remarks>
    /// An array formula in one cell has no <c>@</c> before a call, so an operator that
    /// <paramref name="takesValues"/> is lifted over the array of references the call returns, where
    /// it keeps a constant: <c>{=SUM(INDIRECT({"A1";"B2"})+0)}</c> is <c>#VALUE!</c>. An operator of
    /// references reduces the constant, as the normal formula does: <c>INDIRECT(@{"A1";"B2"}):B3</c>.
    /// </remarks>
    private AnyValue Operand(CalcContext context, ValueNode node, bool takesValues = true)
    {
        var outerTakesReference = context.TakesReference;
        var outerIsArgument = context.IsArgument;
        var outerTakesCellValue = context.TakesCellValue;
        context.TakesReference = !takesValues;
        context.TakesCellValue = takesValues;
        context.IsArgument = false;
        try
        {
            return OperandValue(context, node, takesValues);
        }
        finally
        {
            context.TakesReference = outerTakesReference;
            context.TakesCellValue = outerTakesCellValue;
            context.IsArgument = outerIsArgument;
        }
    }

    /// <summary>
    /// The operand of <c>@</c>, as an argument that keeps the array of a call: <c>@</c> takes the
    /// top-left element of the array <c>IF</c> gives, so <c>{=ISLOGICAL(@IF({0;1},7))}</c> is TRUE,
    /// where <c>{=ISLOGICAL(IF({0;1},7))}</c> picks the condition 0 (<see cref="PickElement"/>).
    /// </summary>
    private AnyValue IntersectionOperand(CalcContext context, ValueNode node)
    {
        var outerTakesReference = context.TakesReference;
        var outerIsArgument = context.IsArgument;
        var outerArgumentReducesCall = context.ArgumentReducesCall;
        var outerTakesCellValue = context.TakesCellValue;
        context.TakesReference = true;
        context.TakesCellValue = false;
        context.IsArgument = true;
        context.ArgumentReducesCall = false;
        try
        {
            var outerKeepsReference = context.KeepsReferencePerCell;
            var outerReducedArray = context.ReducedArray;
            context.ReducedArray = false;
            var value = node.Accept(context, this);

            // @ takes the first element of an array of values the formula does not reduce, whatever the cell:
            // over K1:K3, {=@INDEX(A1:A3,N(IF(1,{1;2;3})))} is A1 in each (#1222).
            if (!context.ReducedArray && GivesReferencePerCell(node) && value.IsArray && !ArrayOfReferences.HoldsReference(value))
                context.KeepsReferencePerCell = outerKeepsReference;

            context.ReducedArray |= outerReducedArray;
            return ArrayOfReferences.HoldsReference(value) ? value : Intersected(context, node, value);
        }
        finally
        {
            context.TakesReference = outerTakesReference;
            context.TakesCellValue = outerTakesCellValue;
            context.IsArgument = outerIsArgument;
            context.ArgumentReducesCall = outerArgumentReducesCall;
        }
    }

    private AnyValue OperandValue(CalcContext context, ValueNode node, bool takesValues)
    {
        // The formula reduces no array of references for an operator of references: =OFFSET(A1,N(IF(1,{0;1})),0):A3
        // is #VALUE!, where =INDIRECT({"A1";"B2"}):B3 reduces the constant (#1222).
        if (!takesValues && context.Reduction != ArrayReduction.None && node is FunctionNode)
        {
            var reference = node.Accept(context, this);
            return reference.IsArray ? XLError.IncompatibleValue : reference;
        }

        if (!takesValues || context.Reduction != ArrayReduction.Element || context.IntersectConstants)
            return Intersected(context, node, node.Accept(context, this));

        var outer = context.IntersectReferenceConstants;
        context.IntersectReferenceConstants = false;
        AnyValue value;
        try
        {
            value = node.Accept(context, this);
        }
        finally
        {
            context.IntersectReferenceConstants = outer;
        }

        return Intersected(context, node, value);
    }

    /// <summary>
    /// The result of an operator, which is an array no <c>@</c> reduces too where it is lifted over one
    /// (<see cref="KeptLetArray"/>).
    /// </summary>
    private static AnyValue KeptOperand(AnyValue result, in AnyValue left, in AnyValue right)
        => result.IsArray && (KeptLetArray.Is(left) || KeptLetArray.Is(right)) ? KeptLetArray.Of(result) : result;

    private AnyValue Intersected(CalcContext context, ValueNode node, AnyValue value)
        => context.IntersectOperands ? IntersectAsReference(context, node, value) : value;

    /// <summary>
    /// The element (<see cref="Element"/>) of an array that a name or a call that can return a
    /// reference gave, which Excel intersects as it does a range. Any other value is itself.
    /// </summary>
    private AnyValue IntersectAsReference(CalcContext context, ValueNode node, AnyValue value)
    {
        if (!value.IsArray)
            return value;

        var isWrittenAsReference = node switch
        {
            // Nor is there an @ before a name a LET binds to what an operator gives over the range of a row.
            NameNode or CallNode => !(context.IsInHelperLambda && KeptLetArray.Is(value)),
            FunctionNode { Prefix: null } call when DependenciesVisitor.IsLet(call.Name) => !KeptLetArray.Is(value),
            // INDIRECT and OFFSET lifted over the array a LET keeps have no @ either, where IF has one.
            FunctionNode call => _functions.TryGetFunc(call.Name, out var function) && function!.ResultContext == CallResult.Reference
                                 && (function.PicksArgument || !KeptLetArray.Is(value)),
            _ => false,
        };
        if (!isWrittenAsReference)
            return value;

        // An array formula reads no cell of an array of references as a value: {=OFFSET(A1,N(IF(1,{0;1})),0)+0}
        // is #VALUE!, where the normal formula writes the @ before OFFSET and reads A1 (#1222).
        var element = Element(context, value);
        return context.Reduction == ArrayReduction.Element && context.TakesCellValue && ReadsElementAsValue(context) && element.IsReference
               && value.GetArray() is ArrayOfReferences
            ? XLError.IncompatibleValue
            : RangeInLambda(context, value, element);
    }

    /// <summary>
    /// The reference an <c>@</c> took from an array of references, as the body of a <c>LAMBDA</c> reads it in a
    /// normal formula. With A1:B1 first in the array <c>t</c>, <c>=SUM(MAP({1},LAMBDA(q,SUM(@t+0))))</c> reads the
    /// whole range, 11, and so does the row <c>BYROW</c> gives its <c>LAMBDA</c>. In a <c>LAMBDA</c> no such function
    /// calls, <c>=LAMBDA(x,SUM(x+0))(t)</c> reads the top-left cell, 1. Outside any <c>LAMBDA</c> the formula
    /// intersects the range, and so does a <c>LAMBDA</c> a defined name holds (#1507).
    /// </summary>
    private static AnyValue RangeInLambda(CalcContext context, in AnyValue array, AnyValue element)
    {
        if (context.Reduction != ArrayReduction.Intersection || context.LambdaDepth == 0
            || context.IsInNamedLambda || !element.TryPickReference(out var reference, out _) || reference!.IsSingleCell())
            return element;

        if (!context.IsInHelperLambda)
            return ArrayOfReferences.TopLeftCell(array);

        // No @ reduces what an operator or a function gives over the range, as in IFERROR(x+0,99).
        var values = CellValues(context, element);
        return values.IsArray ? KeptLetArray.Of(values) : values;
    }

    /// <summary>
    /// Whether a node is a call that can return a reference: one of the functions that can, a
    /// <c>LET</c>, or a call of a <c>LAMBDA</c>. In a parameter that rejects a range Excel writes no
    /// <c>@</c> before such a call, and the array it returns there is <c>#VALUE!</c>:
    /// <c>=EDATE(IF(TRUE,{1}),1)</c> and <c>=EDATE(LET(m,{1},m),1)</c> are <c>#VALUE!</c>, where
    /// <c>=EDATE(SEQUENCE(1),1)</c> is <c>=EDATE(@SEQUENCE(1),1)</c>, 32.
    /// </summary>
    private static bool CanReturnReference(ValueNode node) => node switch
    {
        CallNode => true,
        FunctionNode { Prefix: null } call when DependenciesVisitor.IsLet(call.Name) => true,
        FunctionNode call => ArgumentContexts.CanReturnReference(call.Name),
        _ => false,
    };

    /// <summary>
    /// The element of an array a formula reduces it to (<see cref="CalcContext.ElementOf(Array)"/>):
    /// the top-left one, which for an array of references is the first reference, as
    /// <c>=SUM(ABS(@INDIRECT({"A1";"B2"})))</c> reads A1. An array formula over several cells that is
    /// evaluated for each cell gives the element at the position of the cell.
    /// </summary>
    private static AnyValue Element(CalcContext context, AnyValue value)
        => value.TryPickArray(out var array) ? context.ElementOf(array!) : value;

    /// <summary>
    /// Whether the call of <paramref name="function"/> is where Excel reduces an array, by the context
    /// its <see cref="CallResult"/> follows. The array a call with <see cref="CallResult.Constant"/> or
    /// <see cref="CallResult.Operand"/> returns is reduced there.
    /// </summary>
    private static bool IntersectsResult(FunctionDefinition function, bool outerRanges, bool outerConstants)
        => function.ResultContext == CallResult.Operand ? outerRanges : outerConstants;

    /// <summary>
    /// The result of a call, reduced where Excel reduces it (<see cref="IntersectsResult"/>). The
    /// reference a call with <see cref="CallResult.Operand"/> gives is intersected, where one with
    /// <see cref="CallResult.Constant"/>, such as TAKE, keeps it: <c>=IFERROR(1/0,A1:A3)</c> in K2 is
    /// 2, and <c>=ROW(TAKE(A1:B3,-2,-1))</c> is 2.
    /// </summary>
    private static AnyValue ReduceResult(CalcContext context, FunctionDefinition function, AnyValue result, bool outerRanges,
        bool outerConstants)
    {
        if (function.ResultContext is not (CallResult.Constant or CallResult.Operand) || !IntersectsResult(function, outerRanges, outerConstants))
            return KeptResult(context, function, function.ResultContext == CallResult.Operand ? ValuesOf(context, result) : result);

        // Evaluated for all its cells at once, an array formula only notes where it reduces an array.
        if (context.IsEvaluatedWhole)
            result = KeptResult(context, function, result);

        if (function.ResultContext == CallResult.Operand)
            return ReducedOperand(context, result);

        return ReducedElement(context, result);
    }

    private static AnyValue ReducedOperand(CalcContext context, AnyValue result)
    {
        if (result.IsReference)
            return CellValues(context, result.ReduceReference(context));

        var element = Element(context, result);
        return context.Reduction == ArrayReduction.Intersection && element.IsReference
            ? RangeInLambda(context, result, element).ReduceReference(context)
            : element;
    }

    /// <summary>
    /// The result of a call where the formula reduces no array. The number <c>ROW</c> or <c>COLUMN</c>
    /// gives is an array of one element there: <c>{=TYPE(ROW(A4))}</c> is 64, and
    /// <c>=SUMPRODUCT(INDIRECT("A"&amp;ROW(A4)))</c> is 0, as over an array of references (#1432).
    /// </summary>
    private static AnyValue KeptResult(CalcContext context, FunctionDefinition function, AnyValue result)
        => function.GivesArrayOfOne && context.Reduction != ArrayReduction.None
                                    && result.TryPickScalar(out var line, out _) && line.IsNumber
            ? new ScalarArray(line, 1, 1)
            : result;

    /// <summary>
    /// What a unary plus or <c>IFERROR</c> gives of a range: its values, as the result is no reference.
    /// <c>=ISREF(+A1:A3)</c> is FALSE, <c>=COUNTA(+C1)</c> is 1 for an empty C1, and
    /// <c>=AGGREGATE(9,6,IFERROR(1/0,A1:A3))</c>, which takes only references, is <c>#VALUE!</c> (#1432). A range too large for an array, such as A:XFD,
    /// stays one, of which a function reads the used cells.
    /// </summary>
    private static AnyValue ValuesOf(CalcContext context, AnyValue value)
        => value.TryPickReference(out var reference, out _) && reference!.AreaCount == 1
                                                           && Array.IsTooLarge(reference[0].RowSpan, reference[0].ColumnSpan)
            ? value
            : CellValues(context, value);

    /// <summary>The value of the cell of a reference, or the values of its cells. Any other value is itself.</summary>
    private static AnyValue CellValues(CalcContext context, AnyValue value)
    {
        if (!value.IsReference)
            return value;

        return value.TryPickSingleOrMultiValue(out var single, out var values, context) ? single.ToAnyValue() : values!;
    }

    /// <summary>
    /// Whether the formula reduces the array of a call <see cref="PickElement"/> evaluates. A call that
    /// can return a reference is reduced where its argument reads one value
    /// (<see cref="CalcContext.ArgumentReducesCall"/>), or at an operator that intersects.
    /// </summary>
    private static bool ReducesPickedCall(FunctionDefinition function, bool isArgument, bool argumentReducesCall,
        bool outerRanges, bool outerConstants)
    {
        if (!function.PicksArgument)
            return false;

        if (function.ResultContext != CallResult.Reference)
            return IntersectsResult(function, outerRanges, outerConstants);

        return isArgument ? argumentReducesCall : outerRanges;
    }

    /// <summary>See <see cref="CalcContext.ArgumentReducesCall"/>.</summary>
    private static bool ReducesCall(FunctionDefinition function, int index, ParameterContext parameter,
        bool intersectsRanges, bool keepsArray)
        => intersectsRanges && !keepsArray && (function.IsParameterSingleValue(index) || parameter.TakesValue);

    /// <summary>
    /// Where the formula reduces the array of a call of <c>IF</c>, <c>CHOOSE</c>, <c>IFS</c> or
    /// <c>SWITCH</c> lifted over its condition (<see cref="FunctionDefinition.PicksArgument"/>), the call
    /// is evaluated for the element it is reduced to, which picks the whole branch. A normal formula
    /// takes the top-left condition of <c>IF</c> and <c>CHOOSE</c>, and Excel writes
    /// <c>=@IF(@{1;1},A3:A4)</c>, which intersects A3:A4 and is <c>#VALUE!</c> in K1. An array formula
    /// evaluated for one cell takes the condition at the position of the cell, and the element of the
    /// branch there, which is <c>#N/A</c> where the branch does not reach it, as past the condition:
    /// over K1:K3, <c>{=IF({1;1;1},{1;2})+ISNA(A3:A4)*0}</c> is 1, 2 and <c>#N/A</c> (#1456).
    /// </summary>
    /// <returns>
    /// The result of an <c>IF</c> with no third argument whose picked condition is false: the condition
    /// itself, where it is evaluated for one element. <c>{=IF({0;1},7)}</c> is 0, <c>{=IF({FALSE},7)}</c> is
    /// FALSE, and over an empty A5:A6 <c>{=ISBLANK(IF(A5:A6,7))}</c> is TRUE, where <c>=IF(0,7)</c> and the
    /// array <c>IF</c> gives are FALSE. Otherwise null.
    /// </returns>
    private AnyValue? PickElement(CalcContext context, FunctionDefinition function, IReadOnlyList<ValueNode> parameters, Span<AnyValue> args)
    {
        var picksElement = context.Reduction == ArrayReduction.Element && !context.IsEvaluatedWhole;
        if (!picksElement && (context.Reduction != ArrayReduction.Intersection || function.ResultContext != CallResult.Reference))
            return null;

        if (!LiftsOverCondition(function, args))
            return null;

        var takesBranchAreas = picksElement && function.ResultContext == CallResult.Reference && HasBranchOfAreas(function, args);
        var liftsCondition = !picksElement && !HasBranchOfCells(context, function, parameters);
        for (var i = 0; i < args.Length; ++i)
        {
            if (ArgumentContextOf(function, i, args.Length).TakesValue)
                args[i] = ConditionElement(context, args[i], picksElement, takesBranchAreas);
            else if (picksElement)
                args[i] = context.IntersectionOf(args[i], XLError.NoValueAvailable);
            else if (liftsCondition)
                args[i] = LiftedBranch(context, args[i]);
        }

        if (picksElement && args.Length == 2 && ReferenceEquals(function, If) && FalseCondition(context, args[0]) is { } condition)
            return condition.ToAnyValue();

        return null;
    }

    /// <summary>The value of a condition that is false, or null.</summary>
    private static ScalarValue? FalseCondition(CalcContext context, in AnyValue condition)
    {
        ScalarValue value;
        if (condition.TryPickReference(out var cell, out _))
        {
            if (!cell!.TryGetSingleCellValue(out value, context))
                return null;
        }
        else if (!condition.TryPickScalar(out value, out _))
        {
            return null;
        }

        if (value.TryCoerceLogicalOrBlankOrNumberOrText(out var isTrue, out _) && !isTrue)
            return value;

        return null;
    }

    /// <summary>
    /// A branch of a call a normal formula lifts over its condition, as an element of the array the call
    /// gives: a missing branch or an empty cell is 0. <c>=ISNUMBER(IF({1;0},,7))</c> and
    /// <c>=ISNUMBER(IF({1},A5))</c> are TRUE for an empty A5.
    /// </summary>
    private static AnyValue LiftedBranch(CalcContext context, AnyValue branch)
    {
        if (branch.IsMissing)
            return 0;

        if (branch.TryPickArray(out var array))
            return ChosenArray.Of(context, array!, [branch], static _ => 0);

        if (branch.TryPickReference(out var reference, out _) && reference!.TryGetSingleCellValue(out var cell, context))
            return cell.IsBlank ? 0 : cell.ToAnyValue();

        return branch.TryPickScalar(out var scalar, out _) && scalar.IsBlank ? 0 : branch;
    }

    /// <summary>
    /// Whether the text of a branch does not show it is one cell or no reference
    /// (<see cref="WrittenShape"/>), where a normal formula reduces the condition, as Excel writes
    /// <c>=ISNUMBER(@IF(@{1;1},,A3:A4))</c>, and a missing branch or an empty cell is blank:
    /// <c>=ISBLANK(IF({1},A5:A5))</c> and <c>=ISBLANK(IF({1},INDIRECT("A5")))</c> are TRUE for an empty A5.
    /// With no such branch Excel lifts the call over the condition, and a missing branch or an empty cell
    /// is 0, as an element of an array: <c>=ISNUMBER(IF({1;0},,7))</c>, <c>=ISNUMBER(IF({1},A5))</c> and
    /// <c>=ISNUMBER(IF({1},INDEX(A5:A6,1)))</c> are TRUE.
    /// </summary>
    private bool HasBranchOfCells(CalcContext context, FunctionDefinition function, IReadOnlyList<ValueNode> parameters)
    {
        for (var i = 0; i < parameters.Count; ++i)
        {
            if (!ArgumentContextOf(function, i, parameters.Count).TakesValue
                && !WrittenShape.IsOneCellOrValue(parameters[i], context))
                return true;
        }

        return false;
    }

    /// <summary>Whether the array a call gives is one a <c>LET</c> keeps whole (<see cref="KeptLetArray"/>).</summary>
    private bool GivesLetArray(CalcContext context, FunctionDefinition function, IReadOnlyList<ValueNode> parameters,
        Span<AnyValue> args)
        => context.Reduction == ArrayReduction.Intersection && function is { PicksArgument: true, ResultContext: CallResult.Reference }
           && LiftsOverCondition(function, args) && HasBranchOfCells(context, function, parameters);

    /// <summary>
    /// Whether a branch of <c>IF</c> or <c>CHOOSE</c> is a reference of many areas, which Excel cannot
    /// intersect: the call it picks one element of is <c>#N/A</c>, whichever branch it picks.
    /// <c>{=IF({0;0},(A1:A2,B1:B2),5)}</c> is <c>#N/A</c>, where the normal formula is 5 and
    /// <c>IFS</c> and <c>SWITCH</c> pick the other branch.
    /// </summary>
    private bool HasBranchOfAreas(FunctionDefinition function, Span<AnyValue> args)
    {
        for (var i = 0; i < args.Length; ++i)
        {
            if (!ArgumentContextOf(function, i, args.Length).TakesValue
                && args[i].TryPickReference(out var reference, out _) && reference!.AreaCount > 1)
                return true;
        }

        return false;
    }

    private bool LiftsOverCondition(FunctionDefinition function, Span<AnyValue> args)
    {
        for (var i = 0; i < args.Length; ++i)
        {
            if (ArgumentContextOf(function, i, args.Length).TakesValue && (args[i].IsArray || IsRangeOfManyCells(args[i])))
                return true;
        }

        return false;
    }

    private static bool IsRangeOfManyCells(in AnyValue value)
        => value.TryPickReference(out var reference, out _) && (reference!.AreaCount > 1 || reference[0].NumberOfCells > 1);

    /// <summary>
    /// The condition of a call <see cref="PickElement"/> evaluates: the element at the position of the
    /// cell, which past the end of the condition is <c>#N/A</c>, or in a normal formula the top-left one.
    /// Where a branch has many areas (<see cref="HasBranchOfAreas"/>) an element inside the condition is
    /// <c>#N/A</c> in an array formula: <c>{=ISNA(IF({1;1},A3:A4,(A1:A2,B1:B2)))}</c> is TRUE (#1456).
    /// </summary>
    private static AnyValue ConditionElement(CalcContext context, AnyValue value, bool atPosition, bool takesBranchAreas)
    {
        var (row, column) = atPosition ? context.ElementPosition : (0, 0);
        AnyValue element;
        if (value.TryPickArray(out var array))
            element = ArrayOfReferences.GetBroadcastElement(array!, row, column);
        else if (atPosition && value.TryPickReference(out var reference, out _) && reference!.AreaCount == 1)
            element = context.ElementOf(reference[0]);
        else
            element = value;

        if (!takesBranchAreas || element.IsError)
            return element;

        return XLError.NoValueAvailable;
    }

    /// <summary>
    /// Whether the array of a call lifted over an array is read as one value where an array formula over
    /// several cells is evaluated for each cell. It is <c>#VALUE!</c> there in every cell: over K1:K3,
    /// <c>{=LEFT("abc",N(IF(1,{1;2;3})))&amp;ISNA(A1:A3)}</c>. The cell reduces a constant before the call, so
    /// <c>{=LEFT("abc",{1;2;3})&amp;ISNA(A1:A3)}</c> has a value. Where an IS function reads the array the cell is
    /// <c>#VALUE!</c>, not FALSE. Evaluated whole, the array of a call that can return a reference, in a place
    /// that takes one, has the formula evaluated for each cell: <c>{=N(INDEX(A1:A3,N(IF(1,{1;2;3}))))}</c> is
    /// <c>#VALUE!</c>, and without <c>N</c> it is A1, A2 and A3 (#1222).
    /// </summary>
    private static bool ReadsLiftedArrayAsValue(CalcContext context, FunctionDefinition function, bool reduces)
    {
        if (context.IsEvaluatedWhole)
            context.KeepsReferencePerCell |= context.IsArgument && context.TakesReference && function.KeepsReferencePerCell;

        if (!context.IsEvaluatedForEachCell || !context.TakesCellValue || !reduces)
            return false;

        context.ReducesLetArray |= context.IsInValueTest;
        return true;
    }

    /// <summary>
    /// Whether a call has an array formula over several cells evaluated for each cell. Excel keeps no
    /// array of references where a reference is taken, so a call that keeps a reference for each cell,
    /// lifted over an array in such a place, has it (#1222). So does an IS function lifted over an
    /// array or a range, which reads a cell outside it as <c>#N/A</c>: <c>{=ISNA(A3:A4)}</c> over
    /// K1:K3 is TRUE, FALSE and TRUE (#1414).
    /// </summary>
    private static bool IsEvaluatedForEachCell(CalcContext context, FunctionDefinition function, Span<AnyValue> args,
        bool outerTakesReference)
    {
        var keepsReference = context.ReducedArray && outerTakesReference && function.KeepsReferencePerCell;
        var readsCellsAsValues = context.IsEvaluatedWhole && function.ValueTakesReference;
        return (keepsReference || readsCellsAsValues) && function.HasManyToLiftOver(args, rangesToo: true);
    }

    /// <summary>
    /// The element a call with <see cref="CallResult.Constant"/>, a <c>LET</c> or a <c>LAMBDA</c> call reduces its array to,
    /// which is <c>#VALUE!</c> where a reference is read as a value (<see cref="ReadsElementAsValue"/>):
    /// <c>{=LET(x,SORT(INDIRECT({"B2";"A1"})),x)}</c> is <c>#VALUE!</c>, as <c>SORT</c> is there (#1412).
    /// An array formula over several cells that reduces an array of references in a place that takes a
    /// reference is evaluated for each cell.
    /// </summary>
    private static AnyValue ReducedElement(CalcContext context, AnyValue result)
    {
        if (context.IsEvaluatedWhole && context.TakesReference && ArrayOfReferences.HoldsReference(result))
            context.KeepsReferencePerCell = true;

        var element = Element(context, result);
        return result.IsArray && element.IsReference && ReadsElementAsValue(context)
            ? XLError.IncompatibleValue
            : element;
    }

    /// <summary>
    /// Whether the reference a call with <see cref="CallResult.Constant"/> reduces an array of
    /// references to is read as a value, which is <c>#VALUE!</c>, in an array formula. It is, unless a
    /// function takes it as a reference: <c>{=ABS(SORT(INDIRECT({"B2";"A1"})))}</c> and
    /// <c>{=ISERROR(TAKE(A1:B3,N(IF(1,{1;2}))))}</c> read <c>#VALUE!</c>, and
    /// <c>{=N(TAKE(A1:B3,N(IF(1,{1;2}))))}</c> is 1 (#1406, #1456).
    /// </summary>
    private static bool ReadsElementAsValue(CalcContext context)
    {
        var readsCellsAsValues = context.IsArgument && context.TakesReferenceAsValue;
        return context.IsArrayCalculation && (!context.TakesReference || readsCellsAsValues);
    }

    /// <summary>
    /// Whether a call is lifted over its arrays. A normal formula does it, as an array formula
    /// does, inside an argument that takes an array, over arrays and ranges:
    /// <c>=SUMPRODUCT(ABS(A1:A3-2))</c> adds three values. Where only a constant keeps its array it
    /// lifts over that: <c>=SUM(ABS({1,-2}))</c> is 3. Where both are reduced it lifts over an array
    /// that is left, which a call that returns one value or a reference passes on:
    /// <c>=SUM(INDEX(A1:A3,N(IF(1,{1;2;3}))))</c> is 6. Where a constant keeps its array it lifts
    /// over an array for a parameter that takes only references too. A call that can return a
    /// reference lifts over that array anywhere, as the <c>@</c> Excel writes before such a call
    /// reduces its result: <c>=OFFSET(LET(r,{#N/A},r),0,0)</c> is <c>#N/A</c>, and
    /// <c>=ROWS(OFFSET(LET(x,1,{3;4}),0,0))</c> is 2. A call with nothing to lift over is called as
    /// on its own.
    /// </summary>
    private static bool LiftsOverArrays(CalcContext context, FunctionDefinition function, Span<AnyValue> args,
        bool outerRanges, bool outerConstants)
    {
        if (context.IsArrayCalculation)
            return true;

        return context.Reduction != ArrayReduction.None
               && (function.HasManyToLiftOver(args, rangesToo: !outerRanges)
                   || (!outerConstants || function.ResultContext == CallResult.Reference) && function.HasArrayForReferences(args));
    }

    /// <summary>
    /// <c>LET(name1, value1, name2, value2, …, body)</c>: evaluates each value in turn, in a scope
    /// that holds the names bound before it, then the body in a scope that holds them all.
    /// </summary>
    /// <remarks>
    /// <para>
    /// A value is bound as it evaluates: a range stays a reference, so <c>LET(r,A1:A3,INDEX(r,2))</c>
    /// is 2, and an error is the value of its name, which reaches the result only where the name is
    /// used: <c>LET(x,1/0,5)</c> is 5, as in Excel. A value written empty is missing, and so is its
    /// name: <c>LET(a,,EDATE(a,1))</c> is <c>#N/A</c>. A computed array is bound through
    /// <see cref="MemoizedArray"/>, so a name read many times computes its elements once.
    /// </para>
    /// <para>
    /// Excel refuses a <c>LET</c> without a body, or with something other than a name where a name
    /// goes, as it is typed. A file from another producer can still hold one, and it is
    /// <c>#VALUE!</c>.
    /// </para>
    /// </remarks>
    private AnyValue EvaluateLet(CalcContext context, IReadOnlyList<ValueNode> parameters)
    {
        if (parameters.Count < 3 || parameters.Count % 2 == 0)
            return XLError.IncompatibleValue;

        for (var i = 0; i < parameters.Count - 1; i += 2)
        {
            if (parameters[i] is not NameNode { Prefix: null })
                return XLError.IncompatibleValue;
        }

        // Excel writes no @ before an array constant in a LET, and writes one before the LET where
        // it would before the constant: =SUMPRODUCT(INDEX(A1:B3,LET(x,{2,3},x),1)) has @LET(. An
        // operator in a LET always intersects: =SUMPRODUCT(LET(x,{1,2,3},x*2)) has @x*2, and is 2.
        // The constant of INDIRECT is reduced in a LET wherever the formula reduces one, so Excel
        // writes INDIRECT(@{"A1";"B2"}) in a LET under SUMPRODUCT, and the array formula that
        // reads it with IFERROR is 1 (#1415).
        // A name keeps the reference it is bound to, and so does the result: over K1:K3,
        // {=SUMPRODUCT(LET(x,1,INDIRECT({"A1";"B2"})))} is 1, 20 and #N/A, evaluated for each cell.
        // Each keeps the array of IF too, as Excel writes the @ before the LET: =ISNA(LET(x,1,IF({1;1},A3)))
        // reads A3, and is TRUE. Over a branch of many cells Excel writes no @ (KeptLetArray).
        var outerScope = context.LetScope;
        var outer = BindingFlags.Enter(context);
        try
        {
            for (var i = 0; i < parameters.Count - 1; i += 2)
            {
                // A computed array keeps each element once it is read, as a name can be read many
                // times; a reference stays a reference.
                var value = parameters[i + 1].Accept(context, this);
                if (value.TryPickArray(out var array))
                    value = MemoizedArray.Of(array!);

                context.LetScope = new LetScope<AnyValue>(((NameNode)parameters[i]).Name, value, context.LetScope, parameters[i + 1]);
            }

            context.TakesReferenceAsValue = outer.TakesReferenceAsValue;
            var result = parameters[^1].Accept(context, this);
            context.TakesReference = outer.TakesReference;
            context.IsArgument = outer.IsArgument;
            if (!outer.IntersectConstants || KeptLetArray.Is(result))
                return result;

            // A normal formula writes the @ before the LET here. An array formula evaluated for each
            // cell reduces no array of values there, and the cell is #VALUE!, not only the LET:
            // over K1:L3, {=LET(x,{2},x)+SUM(INDEX(A1:A3,{1;2;3}))*0} is #VALUE!, and over K1:K3
            // {=ISNUMBER(LET(x,1,IF({1;1},A4:A5)))} is #VALUE!, not FALSE. A value the body reduces
            // is read by the cell: {=LET(x,{1;2},SUM(INDEX(A1:B3,x,0)))} (#1454).
            // An IS function over an array of references is #VALUE! there too: over K1:K2,
            // {=ISERROR(LET(x,SORT(INDIRECT({"B2";"A1"})),x))} is #VALUE!, and without the LET it is TRUE.
            context.ReducesLetArray |= context.IsEvaluatedForEachCell
                                       && (IsArrayOfValues(result) || result.IsArray && ReadsElementAsValue(context));
            return ReducedElement(context, result);
        }
        finally
        {
            context.LetScope = outerScope;
            outer.Restore(context);
        }
    }

    /// <summary>
    /// Whether <paramref name="node"/> names no defined name where the formula is: a name whose value is
    /// <c>#NAME?</c> is still that name.
    /// </summary>
    private static bool NamesNothing(CalcContext context, NameNode node)
    {
        if (!context.HasWorkbook)
            return true;

        return context.HasWorksheet
            ? !node.TryGetNameRange(context.Worksheet, out _)
            : !context.Workbook.DefinedNamesInternal.TryGetValue(node.Name, out _);
    }

    /// <summary>
    /// One of Excel's functions as a value, <c>MAP(A1:A3,ABS)</c>, or <c>#NAME?</c> for a function
    /// XLibur does not have.
    /// </summary>
    private AnyValue FunctionValue(string name) =>
        _functions.TryGetFunc(name, out var function)
            ? AnyValue.From(new LambdaFunction(function!))
            : XLError.NameNotRecognized;

    /// <summary>
    /// A call of a name that is no function: a <c>LET</c> name or a parameter bound to a <c>LAMBDA</c>,
    /// or a defined name that refers to one. One of Excel's functions that XLibur lacks is <c>#NAME?</c>.
    /// </summary>
    private AnyValue CallName(CalcContext context, FunctionNode node)
    {
        return FormulaParser.IsCallOfName(_functions, node.Name)
            ? Call(context, ResolveCalledName(context, node), node.Parameters)
            : XLError.NameNotRecognized;
    }

    /// <summary>
    /// Evaluates the arguments of a call of <paramref name="function"/> into <paramref name="args"/>.
    /// </summary>
    /// <remarks>
    /// <para>
    /// Each argument is evaluated in the <see cref="ArgumentContext"/> of its parameter, which
    /// decides whether an operator in it intersects a range operand.
    /// </para>
    /// <para>
    /// A constant with <see cref="ArgumentContext.AsRange"/> follows the ranges where the function
    /// is called, <c>=SUM(VLOOKUP(2,A1:B3,{1,2},0))</c> is <c>VLOOKUP(2,A1:B3,@{1,2},0)</c>. For a
    /// function that can return a reference it follows the array of the call around the function
    /// instead (<see cref="CalcContext.IntersectReferenceConstants"/>), by the
    /// <see cref="ParameterContext.References"/> of the parameter it is given to: Excel keeps the
    /// constant of <c>INDIRECT</c> in <c>=SUM(N(INDIRECT({"A1";"B2"})))</c>, as it keeps the array
    /// <c>N</c> returns there, and reduces it in the array of <c>INDEX</c>.
    /// </para>
    /// <para>
    /// <c>IF</c> evaluates only the branch its condition picks, as Excel does, so a <c>LAMBDA</c> that
    /// calls itself inside <c>IF</c> stops at its base case. A branch left out is blank, which <c>IF</c>
    /// never reads.
    /// </para>
    /// </remarks>
    /// <returns>
    /// The result of the call where an argument alone decides it, otherwise null:
    /// <list type="bullet">
    ///   <item>The function the branch <c>IF</c> picks holds, as the array path, reading each argument as
    ///   values, would make it <c>#VALUE!</c>.</item>
    ///   <item>The cell that the element of an array of references is, in <c>IFERROR</c> and <c>IFNA</c>. To
    ///   Excel that element is a reference and no error, so an error in the cell is not caught: where A3 is
    ///   <c>#N/A</c>, <c>{=IFERROR(INDIRECT({"A3";"A1"}),5)}</c> is <c>#N/A</c>, and
    ///   <c>{=IFERROR(INDIRECT("A3"),5)}</c> is 5. An element that is an error is caught:
    ///   <c>{=IFERROR(INDIRECT({"X";"A1"}),5)}</c> is 5 (#1432).</item>
    /// </list>
    /// </returns>
    private AnyValue? EvaluateArguments(CalcContext context, FunctionDefinition function,
        IReadOnlyList<ValueNode> parameters, Span<AnyValue> args, bool outerRanges, bool outerConstants,
        bool outerReferenceConstants, out bool takesLetArray, out bool takesRange)
    {
        takesLetArray = false;
        takesRange = false;
        var takesElement = false;
        var isIf = ReferenceEquals(function, If);
        var constantsAsRange = function.ResultContext == CallResult.Reference ? outerReferenceConstants : outerRanges;
        var intersectsResult = IntersectsResult(function, outerRanges, outerConstants);
        var unused = 0;
        context.IsInValueTest |= function.TestsValue;
        for (var i = 0; i < parameters.Count; ++i)
        {
            if ((unused & (1 << i)) != 0)
            {
                args[i] = AnyValue.Blank;
                continue;
            }

            var parameter = ArgumentContextOf(function, i, parameters.Count);
            var reducesConstants = IntersectsConstants(context, parameter.Constants, constantsAsRange, outerConstants);
            var intersectsRanges = ReducesRanges(context, parameter, outerRanges, reducesConstants);
            var keepsArray = KeepsArray(context, function, i, parameters[i], intersectsRanges);
            context.IntersectOperands = intersectsRanges;
            context.IntersectConstants = !keepsArray && !KeepsCallArray(context, function, i, parameter, parameters[i]) && reducesConstants;
            context.TakesReference = ParameterTakesReference(function, i, parameter);
            context.TakesReferenceAsValue = function.ValueTakesReference;
            var takesOneReference = function.TakesOneReference || function.IsParameterSingleValue(i) && function.TakesReference(i);
            context.TakesCellValue = takesOneReference || function.ReadsCellValue || !context.TakesReference && !function.CatchesError;
            context.IsArgument = true;
            context.ArgumentReducesCall = ReducesCall(function, i, parameter, intersectsRanges, keepsArray);
            context.IntersectReferenceConstants = !LiftsOverReferences(context, function, i, parameter, reducesConstants) &&
                                                  IntersectsConstants(context, parameter.References, constantsAsRange, intersectsResult);
            var reducesReferences = ReducesReferencesFirst(context, function, i, parameter, reducesConstants, intersectsResult);
            var value = parameters[i].Accept(context, this);
            if (takesOneReference && context.IsEvaluatedWhole && value.IsArray && GivesReferencePerCell(parameters[i]))
                context.KeepsReferencePerCell = true;

            if (reducesReferences && RangeReadByCall(context, parameters[i], value) is { } range)
            {
                args[i] = range;
                takesRange = parameters.Count == 2 && WrittenShape.IsOneCellOrValue(parameters[1 - i], context);
                continue;
            }

            takesElement |= TakesElementOfValues(reducesReferences, value, parameters[i]);
            args[i] = ElementFirst(context, function, value, reducesReferences);
            if (i == 0 && reducesReferences && function.CatchesError && args[0].IsReference && ArrayOfReferences.HoldsReference(value))
                return CellValues(context, args[0].ReduceReference(context));

            if (IsValuesForReferenceInCell(context, function, i, parameter, reducesConstants, parameters[i], args[i]))
                args[i] = XLError.IncompatibleValue;

            if (intersectsRanges)
                args[i] = IntersectArgument(context, function, i, parameter, parameters[i], args[i], reducesConstants);

            if (KeptLetArray.Is(args[i]))
            {
                // A parameter for one value lifts the function over the array, and Excel writes no @ after it either.
                takesLetArray |= !function.TakesReference(i) && (function.IsParameterSingleValue(i) || parameter.TakesValue);
                args[i] = KeptLetArray.Unwrapped(args[i]);
            }

            args[i] = IndexSlice.Unwrapped(args[i]);

            if (!isIf)
                continue;

            if (i == 0)
                unused = UnusedIfBranches(context, args[0]);
            else if (unused != 0 && args[i].IsLambda)
                return args[i];
        }

        if (takesElement)
            BlankArgumentsAsZero(args);

        return null;
    }

    /// <summary>
    /// An argument where its parameter intersects a range. A parameter for one value reduces the array
    /// of a call that can return a reference, and its range is intersected when the function is called.
    /// A parameter XLibur registers as taking a range that Excel reads as one value
    /// (<see cref="ParameterContext.TakesValue"/>) intersects its range here. An array a parameter that
    /// takes a reference is given whole is <see cref="KeptArray"/>.
    /// </summary>
    private AnyValue IntersectArgument(CalcContext context, FunctionDefinition function, int index,
        ParameterContext parameter, ValueNode node, AnyValue value, bool reducesConstants)
    {
        if (KeepsArray(context, function, index, node, intersectsRanges: true) && value.TryPickArray(out var array))
            return KeptArray(context, node, value, array!, reducesConstants);

        if (function.IsParameterSingleValue(index))
        {
            // A normal formula intersects the range when the function is called. An array formula
            // lifts every call, so the range is reduced here, unless the parameter takes a reference,
            // which the function rejects or reads itself: {=MATCH(2,A1:A3,(B1,B2))} is #REF!.
            var reduced = IntersectAsReference(context, node, value);
            return context.Reduction == ArrayReduction.Element && !function.TakesReference(index)
                ? reduced.ReduceReference(context)
                : reduced;
        }

        return parameter.TakesValue
            ? IntersectAsReference(context, node, value).ReduceReference(context)
            : value;
    }

    /// <summary>
    /// An array given whole to a parameter that takes a reference (<see cref="KeepsArray"/>). An array
    /// of values is <c>#VALUE!</c> where the parameter <paramref name="reducesConstants"/>,
    /// <c>=EDATE(IF(TRUE,{1,2}),1)</c>, and the function is lifted over it where a constant keeps its
    /// array: <c>=SUM(EDATE(IF(TRUE,{1,2}),1))</c> is 65 (#1398). An array of references is not
    /// reduced, as the function takes a reference of it at a time:
    /// <c>=SUM(EDATE(INDIRECT({"A1";"B2"}),0))</c> adds the dates of A1 and B2 (#1376). Excel reduces
    /// the constant of <c>INDIRECT</c> inside a <c>LET</c> or a call of a <c>LAMBDA</c> there, so that
    /// gives its first reference: <c>=SUM(EDATE(LET(x,INDIRECT({"A1";"B2"}),x),0))</c> is 1.
    /// </summary>
    private static AnyValue KeptArray(CalcContext context, ValueNode node, AnyValue value, Array array, bool reducesConstants)
    {
        if (array is not ArrayOfReferences)
            return reducesConstants ? XLError.IncompatibleValue : value;

        return node is NameNode || node is FunctionNode call && ArgumentContexts.CanReturnReference(call.Name) ? value : Element(context, value);
    }

    /// <summary>
    /// Whether an array formula in one cell lifts the function over an array of references given
    /// for a parameter, in a place where the parameter keeps a constant. The normal formula writes
    /// the <c>@</c> before the call there, <c>=TYPE(@INDIRECT({"A1";"B2"}))</c>, as the parameter
    /// takes one value, and an array formula has no <c>@</c> before a call:
    /// <c>{=TYPE(INDIRECT({"A1";"B2"}))}</c> is 64. Where the normal formula writes the <c>@</c>
    /// before the constant, <c>=ROWS(INDIRECT(@{"A1";"B2"}))</c>, the array formula reduces the
    /// constant too.
    /// </summary>
    private static bool LiftsOverReferences(CalcContext context, FunctionDefinition function, int index,
        ParameterContext parameter, bool reducesConstants)
        => context.Reduction == ArrayReduction.Element && !reducesConstants && LiftsOverReferences(function, index, parameter);

    /// <summary>
    /// Whether an array formula takes the element of an array of references, where it would lift the
    /// function over it (<see cref="LiftsOverReferences(CalcContext,FunctionDefinition,int,ParameterContext,bool)"/>),
    /// because it reduces the array the call returns there. Excel evaluates the call for that element
    /// alone: <c>{=IFERROR(INDIRECT({"A1";"B2"}),0)}</c> is the value of A1, where
    /// <c>{=SUM(IFERROR(INDIRECT({"A1";"B2"}),5))}</c> lifts <c>IFERROR</c> and is 10 (#1406).
    /// </summary>
    private static bool ReducesReferencesFirst(CalcContext context, FunctionDefinition function, int index,
        ParameterContext parameter, bool reducesConstants, bool intersectsResult)
        => intersectsResult && function.ResultContext is CallResult.Operand or CallResult.Constant
           && context.Reduction != ArrayReduction.None && !reducesConstants && LiftsOverReferences(function, index, parameter);

    /// <summary>
    /// Whether a formula evaluates a call for one element of an array it is lifted over
    /// (<see cref="BlankArgumentsAsZero"/>), of an array of values that no call that can give a reference gave.
    /// </summary>
    private static bool TakesElementOfValues(bool reduces, in AnyValue value, ValueNode node)
        => reduces && value.IsArray && !CanReturnReference(node);

    /// <summary>
    /// The arguments of a call a formula evaluates for one element of an array it is lifted over
    /// (<see cref="ElementFirst"/>), as an element of the array the call gives, which holds no blank: a
    /// blank value is 0, and a reference stays one. For an empty A5, <c>=ISBLANK(IFERROR({#N/A},A5))</c>
    /// and <c>{=ISBLANK(IFERROR({#N/A},A5))}</c> are TRUE, and <c>{=ISBLANK(IFERROR({#N/A},IFERROR(A5,0)))}</c>
    /// is FALSE.
    /// </summary>
    private static void BlankArgumentsAsZero(Span<AnyValue> args)
    {
        for (var i = 0; i < args.Length; ++i)
        {
            if (args[i].TryPickScalar(out var scalar, out _) && scalar.IsBlank)
                args[i] = 0;
        }
    }

    private bool GivesReferencePerCell(ValueNode node)
        => node is FunctionNode { Prefix: null } call && _functions.TryGetFunc(call.Name, out var function) && function!.KeepsReferencePerCell;

    /// <summary>
    /// What <c>IFERROR</c> or <c>IFNA</c> reads in a normal formula of an array of references whose first element is
    /// a range, or null for any other argument. Excel writes the <c>@</c> before the argument, not before the call:
    /// <c>=SUM(BYROW(t,LAMBDA(x,SUM(IFERROR(@x,99)))))</c> is lifted over the whole first range of each row
    /// (<see cref="RangeInLambda"/>), and in <c>=SUM(LET(x,t,SUM(IFERROR(@x,99))))</c> the range that does not
    /// intersect is an error <c>IFERROR</c> catches, 99. The result is reduced too where the text of the other
    /// argument does not show it is one cell: <c>SUM(@IFERROR(@x,A1:A3))</c>. <c>TAKE</c> gets no <c>@</c>, and in
    /// a <c>LAMBDA</c> a helper function calls its range is an error too:
    /// <c>=SUM(MAP({1},LAMBDA(q,SUM(IFERROR(TAKE(A1:B3,N(IF(1,{1;2}))),99)))))</c> is 99 (#1507).
    /// </summary>
    private AnyValue? RangeReadByCall(CalcContext context, ValueNode node, AnyValue value)
    {
        if (context.Reduction != ArrayReduction.Intersection || !value.IsArray)
            return null;

        // The @ is written in the formula, IFERROR(@x,99), or before an operand, IFERROR(@x+0,99).
        if (node is UnaryNode { Operation: UnaryOp.ImplicitIntersection } || context.IsInHelperLambda && KeptLetArray.Is(value) && !CanReturnReference(node))
            return KeptLetArray.Unwrapped(value);

        if (!ArrayOfReferences.HoldsReference(value))
            return null;

        var range = IntersectAsReference(context, node, value);
        if (ArrayOfReferences.HoldsReference(range))
        {
            if (context.IsInHelperLambda && IsRangeOfManyCells(Element(context, value)))
                return XLError.IncompatibleValue;

            return null;
        }

        return KeptLetArray.Unwrapped(range.ReduceReference(context));
    }

    /// <summary>
    /// The element of an argument the formula <paramref name="reduces"/> before the call
    /// (<see cref="ReducesReferencesFirst"/>): of an array of references, and of any array or range for
    /// a call Excel reduces as it does a range (<see cref="CallResult.Operand"/>). A normal formula keeps
    /// the reference the call gives for that element, where the array the lifted call gives holds the
    /// values: <c>=ISBLANK(IFERROR({#N/A},A5))</c> is <c>=ISBLANK(@IFERROR({#N/A},A5))</c>, TRUE for an
    /// empty A5. An array formula evaluated for each cell calls the function with the element at that
    /// cell: <c>K1:K3{=ISERROR(IFERROR(A2:A3,0))}</c> is FALSE in K3, as <c>IFERROR</c> turns the
    /// <c>#N/A</c> outside A2:A3 into 0 (#1414). Any other value is itself.
    /// </summary>
    private static AnyValue ElementFirst(CalcContext context, FunctionDefinition function, AnyValue value, bool reduces)
    {
        if (!reduces)
            return value;

        // The function takes the slice INDEX gives as the array it is, and repeats it:
        // {=IFERROR(INDEX({1;2;3},2),9)} over K1:L3 is 2 in every cell.
        var reducesValues = function.ResultContext == CallResult.Operand;
        if (IndexSlice.Unwrapped(value).TryPickArray(out var array) && (array is ArrayOfReferences || reducesValues))
            return context.ElementOf(array!);

        return reducesValues && value.IsReference ? value.ReduceReference(context) : value;
    }

    /// <summary>
    /// <see cref="LiftsOverReferences(CalcContext,FunctionDefinition,int,ParameterContext,bool)"/> by the
    /// parameter alone, which <c>ArgumentContextTests</c> compares with what Excel recorded.
    /// </summary>
    internal static bool LiftsOverReferences(FunctionDefinition function, int index, ParameterContext parameter)
        => parameter.Constants != ArgumentContext.AsRange
           && (function.IsParameterSingleValue(index) || parameter.TakesValue);

    /// <summary>
    /// Whether an argument for a parameter is a place that takes a reference, where an array
    /// formula over several cells keeps a reference for each cell
    /// (<see cref="CalcContext.KeepsReferencePerCell"/>): a parameter that takes a range or a
    /// reference, or reads a constant as a range. <c>SUM</c>, <c>ROWS</c>, <c>N</c> and <c>EDATE</c>
    /// take one. Excel lifts a function over an array of references instead where it reads one
    /// value (<c>ABS</c>, <c>IFERROR</c>, <c>TYPE</c>), and where the parameter keeps the array
    /// (<c>SUMPRODUCT</c>, <c>MMULT</c>, <c>SORT</c>).
    /// </summary>
    private static bool ParameterTakesReference(FunctionDefinition function, int index, ParameterContext parameter)
        => !parameter.TakesValue && parameter.References != ArgumentContext.Array
           && (!function.IsParameterSingleValue(index) || function.TakesReference(index) || parameter.Constants == ArgumentContext.AsRange
               || function.ValueTakesReference);

    /// <summary>
    /// Whether an argument is given the whole array of a call that can return a reference, as a
    /// parameter that takes a reference is where it intersects (<see cref="CanReturnReference"/>).
    /// </summary>
    private static bool KeepsArray(CalcContext context, FunctionDefinition function, int index, ValueNode node, bool intersectsRanges)
        => context.Reduction == ArrayReduction.Intersection && intersectsRanges && function.TakesReference(index)
           && function.IsParameterSingleValue(index)
           && (CanReturnReference(node) || NamesReferences(context, node));

    /// <summary>Whether a node is a name a <c>LET</c> or a <c>LAMBDA</c> binds to an array of references.</summary>
    private static bool NamesReferences(CalcContext context, ValueNode node)
        => node is NameNode { Prefix: null } name && context.LetScope is { } scope && scope.TryGetValue(name.Name, out var bound)
           && ArrayOfReferences.HoldsReference(bound);

    /// <summary>
    /// Whether a normal formula keeps the array of a call that can return a reference, for a parameter
    /// that takes a range in the default context, as <c>N</c>, <c>T</c>, <c>ISEVEN</c> and <c>ISODD</c>
    /// do. Excel writes no <c>@</c> before such a call there, as it writes none before a range, so the
    /// function is lifted over the array, which the formula shows as <c>#VALUE!</c>:
    /// <c>=N(LET(x,1,{3;4}))</c> and <c>=N(TAKE({3;4},2))</c> are <c>#VALUE!</c>, where
    /// <c>=N(SORT({4;3}))</c> is <c>=N(@SORT({4;3}))</c>, 3. An array formula evaluated for each cell
    /// keeps it too (<see cref="IsValuesForReferenceInCell"/>), except the array of a call that picks
    /// one of its arguments, as it reduces the constant in it by the cell:
    /// <c>{=SUM(TAKE(A1:B3,N(IF(1,{1;2}))))}</c> over K1:L3 is 2 and 20 in its first row.
    /// </summary>
    private static bool KeepsCallArray(CalcContext context, FunctionDefinition function, int index, ParameterContext parameter,
        ValueNode node)
        => (context.Reduction == ArrayReduction.Intersection || context.IsEvaluatedForEachCell && !PicksArgument(node))
           && TakesRangeAsReference(function, index, parameter)
           && CanReturnReference(node);

    private static bool PicksArgument(ValueNode node)
        => node is FunctionNode { Prefix: null } call && ArgumentContexts.PicksArgument(call.Name);

    private static bool TakesRangeAsReference(FunctionDefinition function, int index, ParameterContext parameter)
        => !function.IsParameterSingleValue(index)
           && parameter is { Ranges: ArgumentContext.Inherit, Constants: ArgumentContext.Inherit, References: ArgumentContext.Inherit, TakesValue: false };

    /// <summary>
    /// Whether an array formula evaluated for each cell is given an array of values by a call that can
    /// return a reference, for a parameter that takes a reference, where the parameter
    /// <paramref name="reducesConstants"/>. A normal formula keeps the array there
    /// (<see cref="KeepsCallArray"/>, <see cref="KeptArray"/>), which it shows as <c>#VALUE!</c>, and
    /// Excel reads the formula in each cell as it does a normal formula: over K1:L3,
    /// <c>{=N(INDEX({1;2;3},2))+SUM(INDEX(A1:A3,{1;2;3}))*0}</c> and
    /// <c>{=EDATE(INDEX({1;2;3},2),0)+SUM(INDEX(A1:A3,{1;2;3}))*0}</c> are <c>#VALUE!</c>. A constant
    /// is reduced before, as the normal formula writes the <c>@</c> before it, so <c>N({2})</c> is 2.
    /// The array of a call that picks one of its arguments is read by the cell, as
    /// <see cref="KeepsCallArray"/> says (#1454).
    /// </summary>
    private static bool IsValuesForReferenceInCell(CalcContext context, FunctionDefinition function, int index,
        ParameterContext parameter, bool reducesConstants, ValueNode node, in AnyValue value)
        => reducesConstants && context.IsEvaluatedForEachCell && IsArrayOfValues(value) && CanReturnReference(node)
           && !PicksArgument(node)
           && (function.IsParameterSingleValue(index)
               ? function.TakesReference(index)
               : TakesRangeAsReference(function, index, parameter));

    private static bool IsArrayOfValues(in AnyValue value)
    {
        var unwrapped = IndexSlice.Unwrapped(value);
        return unwrapped.IsArray && !ArrayOfReferences.HoldsReference(unwrapped);
    }

    /// <summary>
    /// The context of an argument. The last argument of a <c>SWITCH</c> that no result follows is
    /// its default, a result Excel takes whole as it does the others, though a case value stands in
    /// that place in a longer call: <c>=ROWS(SWITCH(2,1,5,A1:A3))</c> is 3.
    /// </summary>
    private ParameterContext ArgumentContextOf(FunctionDefinition function, int index, int count)
    {
        var parameter = function.ArgumentContextOf(index);
        return IsSwitchDefault(function, index, count) ? parameter with { TakesValue = false } : parameter;
    }

    private bool IsSwitchDefault(FunctionDefinition function, int index, int count)
        => ReferenceEquals(function, Switch) && count % 2 == 0 && index == count - 1;

    /// <summary>
    /// A call that is lifted over its arrays is not lifted over a range where Excel intersects it:
    /// it stores <c>=SUMPRODUCT(VLOOKUP(A1:A3,B1:C3,2))</c> with <c>@A1:A3</c>.
    /// </summary>
    private static void IntersectRanges(CalcContext context, FunctionDefinition function, Span<AnyValue> args, bool outerRanges)
    {
        for (var i = 0; i < args.Length; ++i)
        {
            if (function.IsParameterSingleValue(i) && !function.TakesReference(i) &&
                Intersects(context, function.ArgumentContextOf(i).Ranges, outerRanges))
                args[i] = args[i].ImplicitIntersection(context);
        }
    }

    private static bool Intersects(CalcContext context, ArgumentContext parameter, bool outer) => parameter switch
    {
        ArgumentContext.Array => false,
        ArgumentContext.Value => context.Reduction != ArrayReduction.None,
        _ => outer,
    };

    /// <summary>
    /// <see cref="Intersects"/> for the ranges of a parameter. An array formula in one cell reduces
    /// a range where it reduces a constant: <c>{=SUM(INDEX(A1:A3,A2:A3))}</c> reads A2, and
    /// <c>{=SUM(IF(A1:A3>1,1,0))}</c> every cell.
    /// </summary>
    private static bool ReducesRanges(CalcContext context, ParameterContext parameter, bool outer, bool reducesConstants) =>
        context.Reduction == ArrayReduction.Element ? reducesConstants : Intersects(context, parameter.Ranges, outer);

    /// <summary>
    /// <see cref="Intersects"/> for the constants of a parameter, where
    /// <see cref="ArgumentContext.AsRange"/> follows <paramref name="asRange"/>.
    /// </summary>
    private static bool IntersectsConstants(CalcContext context, ArgumentContext parameter, bool asRange, bool outer) =>
        parameter == ArgumentContext.AsRange ? asRange : Intersects(context, parameter, outer);

    /// <summary>
    /// The branches of an <c>IF</c> its condition leaves unused, as bits by argument index: the false
    /// branch when the condition is true, the true branch when it is false, and both when it is an
    /// error, which is the result of the <c>IF</c>.
    /// </summary>
    /// <remarks>
    /// The condition is read as <c>IF</c> reads it when it is called: in a legacy formula a range is
    /// intersected to its one cell. A condition with many values picks a branch for each of them, and
    /// both are needed: an array formula, or an array the condition keeps in a legacy formula, as
    /// <c>=SUM(IF({0,1},5,7))</c> is 12.
    /// </remarks>
    private static int UnusedIfBranches(CalcContext context, in AnyValue condition)
    {
        const int both = (1 << 1) | (1 << 2);
        ScalarValue scalar;
        if (context.IsArrayCalculation || condition.IsArray)
        {
            if (!condition.TryPickSingleOrMultiValue(out scalar, out _, context))
                return 0;
        }
        else
        {
            var intersected = condition.ImplicitIntersection(context);
            if (!intersected.TryPickScalar(out scalar, out _) &&
                !(intersected.TryPickReference(out var reference, out _) && reference!.TryGetSingleCellValue(out scalar, context)))
                return both;
        }

        if (!scalar.TryCoerceLogicalOrBlankOrNumberOrText(out var isTrue, out _))
            return both;

        return isTrue ? 1 << 2 : 1 << 1;
    }

    /// <summary>
    /// <c>LAMBDA(parameter1, …, body)</c>: a function value, which keeps the names bound where it is
    /// written. The body is not evaluated until the function is called.
    /// </summary>
    /// <remarks>
    /// Excel refuses a <c>LAMBDA</c> without a body, with something other than a name where a parameter
    /// goes, with a parameter named twice, or with a required parameter after an optional one, as it is
    /// typed. A file from another producer can still hold one, and it is <c>#VALUE!</c>.
    /// </remarks>
    private static AnyValue DefineLambda(CalcContext context, IReadOnlyList<ValueNode> parameters)
    {
        if (parameters.Count == 0)
            return XLError.IncompatibleValue;

        var names = new string[parameters.Count - 1];
        var required = 0;
        for (var i = 0; i < names.Length; ++i)
        {
            if (ParameterName(parameters[i]) is not { } name)
                return XLError.IncompatibleValue;

            // The required parameters come first: Excel refuses one after an optional one as it is typed.
            var isOptional = LetScope<AnyValue>.IsOptionalParameter(name) || parameters[i] is StructuredReferenceNode;
            if (!isOptional && required++ != i)
                return XLError.IncompatibleValue;

            for (var j = 0; j < i; ++j)
            {
                if (LetScope<AnyValue>.IsSameName(names[j], name))
                    return XLError.IncompatibleValue;
            }

            names[i] = name;
        }

        return AnyValue.From(new LambdaFunction(names, required, parameters[^1], context.LetScope) { IsInDefinedName = context.IsDefinedName });
    }

    /// <summary>
    /// The name a parameter declares: a name, which a file writes <c>_xlpm.x</c>, or <c>_xlop.y</c> for
    /// an optional one; or <c>[y]</c>, an optional parameter as it is typed, which the parser reads as
    /// a structured reference with no table. Null for anything else.
    /// </summary>
    private static string? ParameterName(ValueNode node) => node switch
    {
        NameNode { Prefix: null } name => name.Name,
        StructuredReferenceNode { Prefix: null, Table: null, Area: StructuredReferenceArea.None } column
            when column.FirstColumn is not null && column.FirstColumn == column.LastColumn => column.FirstColumn,
        _ => null
    };

    /// <summary>
    /// <c>ISOMITTED(value)</c>: whether the value is missing (<see cref="AnyValue.Missing"/>), as a
    /// parameter is whose argument the call left out, and as <c>IF(TRUE,,1)</c> is. A blank value, such
    /// as an empty cell, is not. Its parameter takes an array, as Excel writes no <c>@</c> in it:
    /// <c>=ISOMITTED(MAP(1,LAMBDA(x,IF(TRUE,,1))))</c> is FALSE, as an array is not missing.
    /// </summary>
    private AnyValue EvaluateIsOmitted(CalcContext context, IReadOnlyList<ValueNode> parameters)
    {
        if (parameters.Count != 1)
            return XLError.IncompatibleValue;

        var outerRanges = context.IntersectOperands;
        var outerConstants = context.IntersectConstants;
        context.IntersectOperands = false;
        context.IntersectConstants = false;
        try
        {
            return parameters[0].Accept(context, this).IsMissing;
        }
        finally
        {
            context.IntersectOperands = outerRanges;
            context.IntersectConstants = outerConstants;
        }
    }

    /// <summary>
    /// The value of a name written as a function, <c>f(3)</c>, that is no function: what a <c>LET</c>
    /// or a call around it has bound it to, or else the value of the defined name, or <c>#NAME?</c>.
    /// </summary>
    private static AnyValue ResolveCalledName(CalcContext context, FunctionNode node)
    {
        if (node.Prefix is null && context.LetScope is { } scope && scope.TryGetValue(node.Name, out var bound))
            return bound;

        // XLWorkbook.EvaluateExpr evaluates without a workbook, which has no names to find.
        if (!context.HasWorkbook)
            return XLError.NameNotRecognized;

        return new NameNode(node.Prefix, node.Name).GetValue(context);
    }

    /// <summary>
    /// Calls the value of <paramref name="target"/> with <paramref name="arguments"/>. An error is the
    /// result, and any value other than a function is <c>#VALUE!</c>.
    /// </summary>
    /// <remarks>
    /// Each argument is evaluated where the call is, before the function, and an error is the value of
    /// its parameter, so <c>LAMBDA(x,5)(1/0)</c> is 5, as in Excel. An argument left empty, <c>(1,)</c>,
    /// is missing.
    /// </remarks>
    private AnyValue Call(CalcContext context, AnyValue target, IReadOnlyList<ValueNode> arguments)
    {
        if (!target.TryPickLambda(out var lambda))
            return target.TryPickError(out var error) ? error : XLError.IncompatibleValue;

        // As in a LET, Excel writes the @ before the call and not before a constant in it, and an
        // operator in an argument always intersects: =SUMPRODUCT(LAMBDA(x,x)(A1:A3+1)) has @A1:A3.
        // The constant of INDIRECT is reduced as in a LET (#1415), and an argument, bound to a name,
        // keeps a reference as the value of a LET name does. An argument and the body keep the array of
        // IF, as a LET does: =ISNA(LAMBDA(y,IF({1;1},A3:A4))(1)) reads A3, and is TRUE.
        var outer = BindingFlags.Enter(context);
        try
        {
            var values = new AnyValue?[arguments.Count];
            for (var i = 0; i < values.Length; ++i)
            {
                values[i] = arguments[i].Accept(context, this);
            }

            // The body takes a reference, as the result of a LET does: over K1:K2,
            // {=LAMBDA(y,INDIRECT({"B2";"A1"}))(1)} is the value of B2 and of A1, and so is a call by name.
            context.TakesReferenceAsValue = outer.TakesReferenceAsValue;
            var result = Invoke(context, lambda, values);
            context.TakesReference = outer.TakesReference;
            context.IsArgument = outer.IsArgument;
            return outer.IntersectConstants ? ReducedElement(context, result) : result;
        }
        finally
        {
            outer.Restore(context);
        }
    }

    /// <summary>
    /// The flags a <c>LET</c> and a <c>LAMBDA</c> call set while they bind names, kept to be restored after.
    /// </summary>
    private readonly record struct BindingFlags(bool IntersectOperands, bool IntersectConstants,
        bool IntersectReferenceConstants, bool TakesReference, bool TakesReferenceAsValue, bool TakesCellValue, bool IsArgument,
        bool ArgumentReducesCall)
    {
        public static BindingFlags Enter(CalcContext context)
        {
            var outer = new BindingFlags(context.IntersectOperands, context.IntersectConstants,
                context.IntersectReferenceConstants, context.TakesReference, context.TakesReferenceAsValue,
                context.TakesCellValue, context.IsArgument, context.ArgumentReducesCall);
            context.IntersectOperands = context.Reduction == ArrayReduction.Intersection;
            context.IntersectConstants = false;
            context.IntersectReferenceConstants = context.Reduction != ArrayReduction.None;
            context.TakesReference = true;
            context.TakesReferenceAsValue = false;
            context.TakesCellValue = false;
            context.IsArgument = true;
            context.ArgumentReducesCall = false;
            return outer;
        }

        public void Restore(CalcContext context)
        {
            context.IntersectOperands = IntersectOperands;
            context.IntersectConstants = IntersectConstants;
            context.IntersectReferenceConstants = IntersectReferenceConstants;
            context.TakesReference = TakesReference;
            context.TakesReferenceAsValue = TakesReferenceAsValue;
            context.TakesCellValue = TakesCellValue;
            context.IsArgument = IsArgument;
            context.ArgumentReducesCall = ArgumentReducesCall;
        }
    }

    /// <summary>
    /// Calls <paramref name="lambda"/> with <paramref name="arguments"/>, in which null is an argument
    /// left out. <c>MAP</c> and the other functions that take a <c>LAMBDA</c> call it through this.
    /// </summary>
    /// <remarks>
    /// The body is evaluated with each parameter bound to its argument, in the scope the lambda was
    /// written in, not the one it is called from, as a <c>LET</c> binds a value: a range stays a
    /// reference, and a computed array is memoized. An optional parameter whose argument the call left
    /// out is missing, as one whose argument is empty or a missing value is, and <c>ISOMITTED</c> tells
    /// it. A call with more arguments than parameters, or fewer than the required ones, is <c>#VALUE!</c>.
    /// </remarks>
    /// <exception cref="LambdaDepthException">The call is too deep.</exception>
    internal AnyValue Invoke(CalcContext context, LambdaFunction lambda, AnyValue?[] arguments)
    {
        // A function called by its name runs with the flags off, as a call written by its name does
        // (Visit(FunctionNode)). The body of a LAMBDA runs as the body of a LET, however it is called:
        // Excel stores =SUM(MAP(G1:G2,LAMBDA(x,SUM(A1:A3+x)))) with @A1:A3+@x.
        // No argument is around the body, so BYROW(t,LAMBDA(x,IF({1,0},1,2))) keeps the array of IF.
        var outerRanges = context.IntersectOperands;
        var outerConstants = context.IntersectConstants;
        var outerIsArgument = context.IsArgument;
        var outerArgumentReducesCall = context.ArgumentReducesCall;
        var outerIsInNamedLambda = context.IsInNamedLambda;
        context.IsInNamedLambda = lambda.IsInDefinedName;
        context.IntersectConstants = false;
        try
        {
            if (lambda.Function is { } function)
            {
                context.IntersectOperands = false;
                return InvokeFunction(context, function, arguments);
            }

            context.IntersectOperands = context.Reduction == ArrayReduction.Intersection;
            context.IsArgument = true;
            context.ArgumentReducesCall = false;
            return InvokeBody(context, lambda, arguments);
        }
        finally
        {
            context.IsArgument = outerIsArgument;
            context.ArgumentReducesCall = outerArgumentReducesCall;
            context.IsInNamedLambda = outerIsInNamedLambda;
            context.IntersectOperands = outerRanges;
            context.IntersectConstants = outerConstants;
        }
    }

    private AnyValue InvokeBody(CalcContext context, LambdaFunction lambda, AnyValue?[] arguments)
    {
        if (arguments.Length > lambda.Parameters.Count || arguments.Length < lambda.RequiredParameterCount)
            return XLError.IncompatibleValue;

        if (context.LambdaDepth >= MaxLambdaDepth)
            throw new LambdaDepthException();

        // A call takes a few kilobytes of stack, so a thread with the usual 1 MB runs out at a depth of
        // about 400. The call then goes on on a thread with a stack of its own, while this one waits,
        // so every thread reaches the same depth.
        if (!RuntimeHelpers.TryEnsureSufficientExecutionStack())
            return OnFreshStack((Visitor: this, Context: context, Lambda: lambda, Arguments: arguments),
                static s => s.Visitor.InvokeBody(s.Context, s.Lambda, s.Arguments));

        var scope = lambda.Scope;
        for (var i = 0; i < lambda.Parameters.Count; ++i)
        {
            var value = KeptLetArray.Unwrapped((i < arguments.Length ? arguments[i] : null) ?? AnyValue.Missing);
            if (value.TryPickArray(out var array))
                value = MemoizedArray.Of(array!);

            scope = new LetScope<AnyValue>(lambda.Parameters[i], value, scope);
        }

        var callerScope = context.LetScope;
        context.LetScope = scope;
        context.LambdaDepth++;
        try
        {
            return KeptLetArray.Unwrapped(lambda.Body!.Accept(context, this));
        }
        finally
        {
            context.LambdaDepth--;
            context.LetScope = callerScope;
        }
    }

    /// <summary>
    /// Calls one of Excel's functions passed by its name, <c>MAP(A1:A3,ABS)</c>, with values. The wrong
    /// number of arguments is <c>#VALUE!</c>, as Excel gives <c>MAP(A1:A3,IF)</c>.
    /// </summary>
    /// <remarks>
    /// It takes an array or a range element by element, in a normal formula too:
    /// <c>=SUM(LAMBDA(f,f(G1:G3))(ABS))</c> adds three values in any row, and <c>BYROW(G1:H2,ABS)</c>
    /// is <c>#CALC!</c>, as each row gives an array.
    /// </remarks>
    private static AnyValue InvokeFunction(CalcContext context, FunctionDefinition function, AnyValue?[] arguments)
    {
        if (arguments.Length < function.MinParams || (function.MaxParams >= 0 && arguments.Length > function.MaxParams))
            return XLError.IncompatibleValue;

        var values = new AnyValue[arguments.Length];
        for (var i = 0; i < values.Length; ++i)
            values[i] = arguments[i] ?? AnyValue.Missing;

        return function.CallAsArray(context, values);
    }

    /// <summary>
    /// Runs <paramref name="evaluate"/> on a new thread with a stack of <see cref="FreshStackSize"/>, and
    /// waits for it. Only one thread evaluates at a time, so nothing is shared between two that run.
    /// </summary>
    /// <exception cref="LambdaDepthException">The platform has no threads, as WebAssembly in a browser.</exception>
    private static AnyValue OnFreshStack<TState>(TState state, Func<TState, AnyValue> evaluate)
    {
        if (OperatingSystem.IsBrowser())
            throw new LambdaDepthException();

        var culture = CultureInfo.CurrentCulture;
        var uiCulture = CultureInfo.CurrentUICulture;
        var result = default(AnyValue);
        ExceptionDispatchInfo? failure = null;
        var thread = new Thread(() =>
        {
            CultureInfo.CurrentCulture = culture;
            CultureInfo.CurrentUICulture = uiCulture;
            try
            {
                result = evaluate(state);
            }
            catch (Exception e)
            {
                failure = ExceptionDispatchInfo.Capture(e);
            }
        }, FreshStackSize);
        thread.Start();
        thread.Join();
        failure?.Throw();
        return result;
    }

    /// <summary>
    /// Evaluates the <c>@</c> implicit intersection operator (e.g. <c>@A1:A10</c>): a range gives the
    /// cell on the formula's row or column, an array its top-left element, and anything else itself.
    /// </summary>
    /// <remarks>
    /// <para>
    /// A range that the formula's row and column both miss, or a reference of more than one area, is
    /// <c>#VALUE!</c>. The result of a range is a reference rather than its value, so the operand of
    /// <c>:</c> in <c>D3:@A1:A2</c> and the argument of <c>ROW(@A1:A10)</c> are still references.
    /// </para>
    /// <para>
    /// This is the operator Excel 2019 and later show in a formula. It differs from the implicit
    /// intersection that legacy Excel applies silently, <see cref="AnyValue.ImplicitIntersection"/>,
    /// only for an array: the silent one applies where a scalar is expected and leaves an array
    /// alone, while <c>@</c> applies wherever it is written, so it reduces an array too.
    /// </para>
    /// </remarks>
    private static AnyValue EvaluateImplicitIntersection(CalcContext context, AnyValue operand)
    {
        // The first element of an array of references is the whole range: {=SUM(@TAKE(A1:B3,N(IF(1,{2}))))} is 33.
        if (operand.TryPickArray(out var array))
        {
            var element = ArrayOfReferences.GetBroadcastElement(array!, 0, 0);

            // =LAMBDA(x,SUM(@x))(t) adds the range, and =LAMBDA(x,SUM(@x+0))(t) reads its top-left cell. In BYROW
            // SUMIF(@x,">0") takes the range too, and @x+0 reads the values of it.
            var readsOneValue = !context.IsArgument || context.ArgumentReducesCall;
            if (!readsOneValue)
                return element;

            return context.IsInHelperLambda ? CellValues(context, element) : RangeInLambda(context, operand, element);
        }

        return operand.ImplicitIntersection(context);
    }

    /// <summary>
    /// Evaluates the <c>#</c> spill-range operator (e.g. <c>A1#</c>): resolves the operand to a
    /// spill anchor and returns a <see cref="Reference"/> to that dynamic array's current
    /// footprint. Returns <c>#REF!</c> when the operand cell is not a spill anchor.
    /// </summary>
    private static AnyValue EvaluateSpillRange(CalcContext context, AnyValue operand)
    {
        // The operand of `#` must resolve to a single-cell reference: the spill anchor. A
        // multi-cell area (e.g. A1:B3#) is not a valid anchor, so it is a #REF!.
        if (!operand.TryPickArea(out var anchorArea, out var error))
            return error;

        if (anchorArea.FirstAddress.RowNumber != anchorArea.LastAddress.RowNumber ||
            anchorArea.FirstAddress.ColumnNumber != anchorArea.LastAddress.ColumnNumber)
            return XLError.CellReference;

        var sheet = anchorArea.Sheet as XLWorksheet ?? context.Worksheet;
        var anchorRow = anchorArea.FirstAddress.RowNumber;
        var anchorColumn = anchorArea.FirstAddress.ColumnNumber;

        // Force the anchor to be current before reading its footprint: for a dirty anchor this
        // throws GettingDataException so the calc chain evaluates the anchor (spilling it and
        // updating its Range) before this formula. The returned value itself is unused.
        _ = context.GetCellValue(sheet, anchorRow, anchorColumn);

        var formula = sheet.Internals.CellsCollection.FormulaSlice.Get(new Point(anchorRow, anchorColumn));
        if (formula is null || !formula.IsDynamicArray)
            return XLError.CellReference; // #REF! — the cell is not a spill anchor.

        var footprint = formula.Range;
        if (footprint == default)
            return XLError.CellReference; // Anchor exists but hasn't produced a footprint yet.

        var rangeAddress = new XLRangeAddress(
            new XLAddress(sheet, footprint.TopRow, footprint.LeftColumn, true, true),
            new XLAddress(sheet, footprint.BottomRow, footprint.RightColumn, true, true));
        return new Reference(rangeAddress);
    }
}
