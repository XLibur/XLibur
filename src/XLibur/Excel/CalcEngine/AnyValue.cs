using System;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using XLibur.Excel.CalcEngine.Functions;
using XLibur.Extensions;
using CollectionValue = XLibur.Excel.CalcEngine.OneOf<XLibur.Excel.CalcEngine.Array, XLibur.Excel.CalcEngine.Reference>;

#pragma warning disable S1244 // Intentional exact float comparison for Excel formula compatibility

namespace XLibur.Excel.CalcEngine;

/// <summary>
/// A discriminated union representing any value that can be passed around in the formula evaluation.
/// </summary>
internal readonly struct AnyValue
{
    private const int BlankValue = 0;
    private const int LogicalValue = 1;
    private const int NumberValue = 2;
    private const int TextValue = 3;
    private const int ErrorValue = 4;
    private const int ArrayValue = 5;
    private const int ReferenceValue = 6;
    private const int LambdaValue = 7;
    private const int MissingValue = 8;

    private readonly byte _index;
    private readonly bool _logical;
    private readonly double _number;
    private readonly XLError _error;

    /// <summary>
    /// Holds the reference-typed payload — <see cref="string"/> when <see cref="_index"/>
    /// is <see cref="TextValue"/>, an <see cref="CalcEngine.Array"/> when it is
    /// <see cref="ArrayValue"/>, a <see cref="CalcEngine.Reference"/> when it is
    /// <see cref="ReferenceValue"/>, and a <see cref="LambdaFunction"/> when it is
    /// <see cref="LambdaValue"/>. <c>null</c> for the value-type cases. Collapsing the
    /// three previously-separate nullable reference fields into one slot saves 16 bytes per
    /// struct copy and confines the null-forgiving cast to the three accessor properties
    /// below.
    /// </summary>
    private readonly object? _ref;

    private AnyValue(byte index, bool logical, double number, XLError error, object? @ref)
    {
        _index = index;
        _logical = logical;
        _number = number;
        _error = error;
        _ref = @ref;
    }

    /// <summary>
    /// A value of a blank cell. Conversion methods mostly treat blank like 0 or an empty string.
    /// </summary>
    public static readonly AnyValue Blank = new(BlankValue, false, 0, default, null);

    /// <summary>
    /// The value of an argument written empty, as the first one of <c>IF(TRUE,,1)</c>, or of a
    /// <c>LAMBDA</c> parameter the call left out. It is blank to everything that reads a value: an
    /// operator, a cell, an element of an array and most functions. Excel keeps it apart from a blank
    /// value only while it is passed on as it is, by <c>LET</c>, a <c>LAMBDA</c>, parentheses, unary
    /// plus and a function with <see cref="FunctionFlags.ReturnsMissing"/>, so that
    /// <c>EDATE(IF(TRUE,,1),1)</c> is <c>#N/A</c> as <c>EDATE(,1)</c> is, and <c>ISOMITTED</c> is TRUE
    /// for it (#1246).
    /// </summary>
    public static readonly AnyValue Missing = new(MissingValue, false, 0, default, null);

    public static AnyValue From(bool logical) => new(LogicalValue, logical, 0, default, null);

    public static AnyValue From(double number) => new(NumberValue, false, number, default, null);

    public static AnyValue From(string text)
    {
        ArgumentNullException.ThrowIfNull(text);
        return new AnyValue(TextValue, false, 0, default, text);
    }

    public static AnyValue From(XLError error) => new(ErrorValue, false, 0, error, null);

    public static AnyValue From(Array array)
    {
        ArgumentNullException.ThrowIfNull(array);
        return new AnyValue(ArrayValue, false, 0, default, array);
    }

    public static AnyValue From(Reference reference)
    {
        ArgumentNullException.ThrowIfNull(reference);
        return new AnyValue(ReferenceValue, false, 0, default, reference);
    }

    /// <summary>
    /// A function value. Anything that reads it as a value, an operator or a function's argument,
    /// reads <c>#VALUE!</c>, as in Excel; only a call, a <c>LET</c> name and a defined name keep it.
    /// </summary>
    public static AnyValue From(LambdaFunction lambda)
    {
        ArgumentNullException.ThrowIfNull(lambda);
        return new AnyValue(LambdaValue, false, 0, default, lambda);
    }

    // Internal accessors that centralize the null-forgiving cast. Each caller is responsible
    // for verifying the matching tag in <see cref="_index"/> first; in exchange the cast is
    // confined to one place per type instead of being scattered with a `!` at every use site.
    private string RefAsText => (string)_ref!;
    private Array RefAsArray => (Array)_ref!;
    private Reference RefAsReference => (Reference)_ref!;
    private LambdaFunction RefAsLambda => (LambdaFunction)_ref!;

    public static implicit operator AnyValue(bool logical) => From(logical);

    public static implicit operator AnyValue(double number) => From(number);

    public static implicit operator AnyValue(string text) => From(text);

    public static implicit operator AnyValue(XLError error) => From(error);

    public static implicit operator AnyValue(Array array) => From(array);

    public static implicit operator AnyValue(Reference reference) => From(reference);

    public bool IsBlank => _index is BlankValue or MissingValue;

    public bool IsMissing => _index == MissingValue;

    public bool IsLogical => _index == LogicalValue;

    public bool IsNumber => _index == NumberValue;

    public bool IsText => _index == TextValue;

    public bool IsError => _index == ErrorValue;

    public bool IsArray => _index == ArrayValue;

    public bool IsReference => _index == ReferenceValue;

    public bool IsLambda => _index == LambdaValue;

    /// <summary>
    /// Is the value a scalar (blank, logical, number, text or error).
    /// </summary>
    public bool IsScalarType => IsBlank || IsLogical || IsNumber || IsText || IsError;

    public bool TryPickScalar(out ScalarValue scalar, out CollectionValue collection)
    {
        scalar = _index switch
        {
            BlankValue or MissingValue => ScalarValue.Blank,
            LogicalValue => _logical,
            NumberValue => _number,
            TextValue => RefAsText,
            ErrorValue => _error,
            LambdaValue => XLError.IncompatibleValue,
            _ => default
        };
        collection = _index switch
        {
            ArrayValue => RefAsArray,
            ReferenceValue => RefAsReference,
            _ => default
        };

        // A function value read as a value is #VALUE!, so everything that reduces an argument or an
        // operand to a scalar reads that, as Excel does: SUM(LAMBDA(x,x)) and LAMBDA(x,x)&"a" are both
        // #VALUE!.
        return _index <= ErrorValue || _index is LambdaValue or MissingValue;
    }

    public bool TryPickLambda([NotNullWhen(true)] out LambdaFunction? lambda)
    {
        lambda = _index == LambdaValue ? RefAsLambda : null;
        return lambda is not null;
    }

    public bool TryPickError(out XLError error)
    {
        if (_index == ErrorValue)
        {
            error = _error;
            return true;
        }

        error = default;
        return false;
    }

    public bool TryPickArray(out Array? array)
    {
        if (_index == ArrayValue)
        {
            array = RefAsArray;
            return true;
        }

        array = null;
        return false;
    }

    public bool TryPickReference(out Reference? reference, out XLError error)
    {
        if (_index == ReferenceValue)
        {
            reference = RefAsReference;
            error = default;
            return true;
        }

        reference = null;
        error = _index == ErrorValue ? _error : XLError.IncompatibleValue;
        return false;
    }

    /// <summary>
    /// Try to get a reference that is a one area from the value.
    /// </summary>
    /// <param name="area">The found area.</param>
    /// <param name="error">Original error, if the value is error, <c>#VALUE!</c> if type is not a reference or #REF! if more than one area in the reference.</param>
    /// <returns>True if area could be determined, false otherwise.</returns>
    public bool TryPickArea(out XLRangeAddress area, out XLError error)
    {
        if (_index != ReferenceValue)
        {
            area = default;
            error = _index == ErrorValue ? _error : XLError.IncompatibleValue;
            return false;
        }

        var reference = RefAsReference;
        if (reference.AreaCount > 1)
        {
            area = default;
            error = XLError.CellReference;
            return false;
        }

        area = reference[0];
        error = default;
        return true;
    }

    /// <summary>
    /// Return array from a single area reference or array. If value is scalar, return false.
    /// </summary>
    public bool TryPickCollectionArray(out Array? array, CalcContext ctx)
    {
        if (TryPickArea(out var areaAddress, out _))
        {
            array = new ReferenceArray(areaAddress, ctx);
            return true;
        }

        if (TryPickArray(out array))
            return true;

        array = null;
        return false;
    }

    /// <summary>
    /// <para>
    /// Reduce this value to the single scalar a function's scalar parameter wants: already a
    /// scalar; the first element of an array; the one cell of a single-cell reference; the
    /// implicit intersection of a larger reference against the calling formula's own address; or
    /// the appropriate error for a multi-area reference or an intersection that selects nothing.
    /// </para>
    /// <para>
    /// This is the one place the reduction is implemented — every caller that needs a scalar out
    /// of an argument uses this, rather than re-deriving the ladder (or a subset of it) itself.
    /// It reproduces what <see cref="XLCalcEngine"/> has always done to reduce a cell's own
    /// formula result to the value stored in the cell.
    /// </para>
    /// </summary>
    public bool TryReduceToScalar(CalcContext ctx, out ScalarValue scalar, out XLError error)
    {
        if (TryPickScalar(out scalar, out var collection))
        {
            error = default;
            return true;
        }

        // Any array reduces to its first element, not just a 1x1 one. This is what makes a cell
        // store a non-spilled =SEQUENCE(3) as 1, so the branch cannot be narrowed to the 1x1 case
        // without breaking cell content. It does mean the few callers that used to reject arrays
        // outright now drop the remaining elements instead of erroring; that is the point of having
        // one ladder, since the majority of scalar parameters already behaved this way.
        if (collection.TryPickT0(out var array, out var reference))
        {
            scalar = array[0, 0];
            error = default;
            return true;
        }

        if (reference.TryGetSingleCellValue(out scalar, ctx))
        {
            error = default;
            return true;
        }

        var intersected = reference.ImplicitIntersection(ctx.FormulaSheetPoint);
        if (!intersected.TryPickT0(out var singleCellReference, out error))
        {
            scalar = default;
            return false;
        }

        if (!singleCellReference.TryGetSingleCellValue(out scalar, ctx))
            throw new InvalidOperationException("Got multi cell reference instead of single cell reference.");

        error = default;
        return true;
    }

    /// <summary>
    /// <see cref="TryReduceToScalar"/>, with a failed reduction returned as its error value.
    /// </summary>
    public ScalarValue ReduceToScalar(CalcContext ctx)
        => TryReduceToScalar(ctx, out var scalar, out var error) ? scalar : error;

    /// <summary>
    /// Reduce this value to a scalar (see <see cref="TryReduceToScalar"/>) and convert it to a
    /// number. A blank is <c>0</c>; text is parsed in the context's culture.
    /// </summary>
    public bool TryReduceToNumber(CalcContext ctx, out double number, out XLError error)
    {
        if (!TryReduceToScalar(ctx, out var scalar, out error))
        {
            number = 0;
            return false;
        }

        return scalar.ToNumber(ctx).TryPickT0(out number, out error);
    }

    /// <summary>
    /// Reduce this value to a number (see <see cref="TryReduceToNumber"/>) and truncate it toward
    /// zero. A blank becomes <paramref name="blankValue"/>, which lets an optional argument written
    /// as an empty placeholder mean "use the default".
    /// </summary>
    public bool TryReduceToInt(CalcContext ctx, int blankValue, out int number, out XLError error)
    {
        if (!TryReduceToScalar(ctx, out var scalar, out error))
        {
            number = 0;
            return false;
        }

        if (scalar.IsBlank)
        {
            number = blankValue;
            return true;
        }

        if (!scalar.ToNumber(ctx).TryPickT0(out var value, out error))
        {
            number = 0;
            return false;
        }

        number = (int)Math.Truncate(value);
        return true;
    }

    /// <summary>
    /// Reduce this value to a scalar (see <see cref="TryReduceToScalar"/>) and coerce it to a
    /// logical: a blank is <c>FALSE</c>, a number is <c>TRUE</c> unless zero, and text must read
    /// <c>TRUE</c> or <c>FALSE</c>.
    /// </summary>
    public bool TryReduceToLogical(CalcContext ctx, out bool logical, out XLError error)
    {
        if (!TryReduceToScalar(ctx, out var scalar, out error))
        {
            logical = false;
            return false;
        }

        return scalar.TryCoerceLogicalOrBlankOrNumberOrText(out logical, out error);
    }

    /// <summary>
    /// <para>
    /// Try to get a value more in line with an array formula semantic. The output is always
    /// either single value or an array.
    /// </para>
    /// <para>
    /// Single cell references are turned into a scalar, multi-area references are turned
    /// into <see cref="XLError.IncompatibleValue"/> and single-area references are turned
    /// into arrays.
    /// </para>
    /// </summary>
    /// <remarks>
    /// Note the difference in nomenclature: <em>single/multi value</em> vs <em>scalar/collection type</em>.
    /// </remarks>
    internal bool TryPickSingleOrMultiValue(out ScalarValue scalar, out Array? array, CalcContext ctx)
    {
        if (TryPickScalar(out scalar, out var collection))
        {
            array = null;
            return true;
        }

        // For some weird reason, 1x1 array doesn't count as a scalar, unlike single cell reference
        // proof {=TYPE(A1+1)} is 1 (scalar), but {=TYPE({1}+1)} is 64 (array).
        if (collection.TryPickT0(out array, out var reference))
        {
            scalar = default;
            return false;
        }

        if (reference.TryGetSingleCellValue(out scalar, ctx))
        {
            return true;
        }

        if (reference.AreaCount > 1)
        {
            scalar = XLError.IncompatibleValue;
            return true;
        }

        array = new ReferenceArray(reference[0], ctx);
        return false;
    }

    public TResult Match<TResult>(Func<TResult> transformBlank, Func<bool, TResult> transformLogical,
        Func<double, TResult> transformNumber, Func<string, TResult> transformText,
        Func<XLError, TResult> transformError, Func<Array, TResult> transformArray,
        Func<Reference, TResult> transformReference)
    {
        return _index switch
        {
            BlankValue or MissingValue => transformBlank(),
            LogicalValue => transformLogical(_logical),
            NumberValue => transformNumber(_number),
            TextValue => transformText(RefAsText),
            ErrorValue => transformError(_error),
            ArrayValue => transformArray(RefAsArray),
            ReferenceValue => transformReference(RefAsReference),
            LambdaValue => transformError(XLError.IncompatibleValue),
            _ => throw new InvalidOperationException()
        };
    }

    #region Reference operators

    /// <summary>
    /// Implicit intersection for arguments of functions that don't accept range as a parameter (Excel 2016).
    /// </summary>
    /// <returns>Unchanged value for anything other than reference. Reference is changed into a single cell/#VALUE!</returns>
    /// <remarks>
    /// Written as a tag test rather than as a <see cref="Match"/> over all seven cases, which is
    /// what it used to be. Every arm but the reference one returned its input unchanged, and the
    /// reference arm captured <paramref name="context"/> — so merely calling <c>Match</c> allocated
    /// a closure and a delegate. D38 turned this from a per-scalar-argument call into a per-operand
    /// one on every in-cell legacy formula, which put those allocations on the hottest path in the
    /// engine, <c>=A1+B1</c> included. An array is deliberately left alone: implicit intersection
    /// does not apply to it as an operand, e.g. <c>MMULT(COS({0,0});COS({0;0})) = 2</c>.
    /// </remarks>
    public AnyValue ImplicitIntersection(CalcContext context)
    {
        if (_index != ReferenceValue)
            return this;

        var reference = RefAsReference;
        if (reference.IsSingleCell())
            return this;

        return reference.ImplicitIntersection(context.FormulaSheetPoint)
            .TryPickT0(out var singleCellReference, out var error)
            ? singleCellReference
            : error;
    }

    /// <summary>
    /// A reference of many cells as the one cell the formula reads where it reduces a range. In an
    /// array formula evaluated for one of its cells (<see cref="ArrayReduction.Element"/>) that is
    /// the cell at the position of that cell (<see cref="CalcContext.ElementOf(XLRangeAddress)"/>),
    /// and a reference of many areas is <c>#VALUE!</c>. With any other <see cref="CalcContext.Reduction"/>,
    /// and for any value that is not a reference, it is what <see cref="ImplicitIntersection"/> gives.
    /// </summary>
    internal AnyValue ReduceReference(CalcContext context)
    {
        if (context.Reduction != ArrayReduction.Element || _index != ReferenceValue)
            return ImplicitIntersection(context);

        var reference = RefAsReference;
        if (reference.IsSingleCell())
            return this;

        context.ReducedArray = true;
        if (context.IsEvaluatedWhole)
            return this;

        return reference.AreaCount == 1 ? context.ElementOf(reference[0]) : XLError.IncompatibleValue;
    }

    /// <summary>
    /// Create a new reference that has one area that contains both operands or #VALUE! if not possible.
    /// </summary>
    public static AnyValue ReferenceRange(in AnyValue left, in AnyValue right, CalcContext ctx)
    {
        var leftConversionResult = ConvertToReference(left);
        if (!leftConversionResult.TryPickT0(out var leftReference, out var leftError))
            return leftError;

        var rightConversionResult = ConvertToReference(right);
        if (!rightConversionResult.TryPickT0(out var rightReference, out var rightError))
            return rightError;

        return Reference.RangeOp(leftReference, rightReference, ctx.Worksheet).Match<AnyValue>(
            reference => reference!,
            error => error);
    }

    /// <summary>
    /// Create a new reference by combining areas of both arguments. Areas of the new reference can overlap = some overlapping
    /// cells might be counted multiple times (<c>SUM((A1;A1)) = 2</c> if <c>A1</c> is <c>1</c>).
    /// </summary>
    public static AnyValue ReferenceUnion(in AnyValue left, in AnyValue right)
    {
        var leftConversionResult = ConvertToReference(left);
        if (!leftConversionResult.TryPickT0(out var leftReference, out var leftError))
            return leftError;

        var rightConversionResult = ConvertToReference(right);
        if (!rightConversionResult.TryPickT0(out var rightReference, out var rightError))
            return rightError;

        return Reference.UnionOp(leftReference, rightReference);
    }

    /// <summary>
    /// Create a new reference to the cells both arguments have in common: the intersection operator,
    /// a space. It is <c>#NULL!</c> if they have no cell in common, and <c>#VALUE!</c> if either
    /// argument is not a reference or the two are on different sheets.
    /// </summary>
    public static AnyValue ReferenceIntersection(in AnyValue left, in AnyValue right, CalcContext ctx)
    {
        var leftConversionResult = ConvertToReference(left);
        if (!leftConversionResult.TryPickT0(out var leftReference, out var leftError))
            return leftError;

        var rightConversionResult = ConvertToReference(right);
        if (!rightConversionResult.TryPickT0(out var rightReference, out var rightError))
            return rightError;

        return Reference.Intersect(leftReference, rightReference, ctx).Match<AnyValue>(
            reference => reference!,
            error => error);
    }

    private static OneOf<Reference, XLError> ConvertToReference(in AnyValue value)
    {
        return value._index switch
        {
            ReferenceValue => value.RefAsReference,
            ErrorValue => value._error,
            _ => XLError.IncompatibleValue
        };
    }

    #endregion

    #region Arithmetic unary operations

    public AnyValue UnaryPlus()
    {
        // Unary plus doesn't even convert to number. Type and value is retained.
        return this;
    }

    public AnyValue UnaryMinus(CalcContext context)
        => UnaryOperation(this, x => -x, context);

    public AnyValue UnaryPercent(CalcContext context)
        => UnaryOperation(this, x => XLMath.ZeroIfSubnormal(x / 100.0), context);

    private static AnyValue UnaryOperation(in AnyValue value, Func<double, double> operatorFn, CalcContext context)
    {
        // D38. A unary operator intersects its operand for the same reason a binary one does:
        // Excel stores `=-B1:B3` in C3 as `=-@B1:B3` and shows -B3. Postfix `%` takes this path
        // too (`=B1:B3%` is stored as `=@B1:B3%`).
        var intersected = context.IntersectOperands ? value.ReduceReference(context) : value;

        var isSingle = intersected.TryPickSingleOrMultiValue(out var single, out var array, context);
        if (isSingle)
            return UnaryArithmeticOp(single, operatorFn, context).ToAnyValue();

        return array!.Apply(arrayConst => UnaryArithmeticOp(arrayConst, operatorFn, context));
    }

    private static ScalarValue UnaryArithmeticOp(ScalarValue value, Func<double, double> op, CalcContext ctx)
    {
        var conversionResult = value.ToNumber(ctx);
        if (!conversionResult.TryPickT0(out var number, out var error))
            return error;

        return op(number);
    }

    #endregion

    #region Arithmetic binary operators

    public static AnyValue BinaryPlus(in AnyValue left, in AnyValue right, CalcContext context)
    {
        return BinaryOperation(in left, in right,
            static (in leftItem, in rightItem, ctx) =>
            {
                return BinaryArithmeticOp(in leftItem, in rightItem, static (lhs, rhs) => lhs + rhs, ctx);
            }, context);
    }

    public static AnyValue BinaryMinus(in AnyValue left, in AnyValue right, CalcContext context)
    {
        return BinaryOperation(in left, in right,
            static (in leftItem, in rightItem, ctx) =>
            {
                return BinaryArithmeticOp(in leftItem, in rightItem, static (lhs, rhs) => lhs - rhs, ctx);
            }, context);
    }

    /// <summary>
    /// The <c>+</c> at the root of a cell formula, where a sum at or very near zero is exactly 0
    /// (see <see cref="XLMath.ZeroIfCancelled"/>).
    /// </summary>
    public static AnyValue RootBinaryPlus(in AnyValue left, in AnyValue right, CalcContext context)
    {
        return BinaryOperation(in left, in right,
            static (in leftItem, in rightItem, ctx) =>
            {
                return BinaryArithmeticOp(in leftItem, in rightItem, static (lhs, rhs) => XLMath.ZeroIfCancelled(lhs, lhs + rhs), ctx);
            }, context);
    }

    /// <summary>
    /// The <c>-</c> at the root of a cell formula, where a difference at or very near zero is
    /// exactly 0 (see <see cref="XLMath.ZeroIfCancelled"/>).
    /// </summary>
    public static AnyValue RootBinaryMinus(in AnyValue left, in AnyValue right, CalcContext context)
    {
        return BinaryOperation(in left, in right,
            static (in leftItem, in rightItem, ctx) =>
            {
                return BinaryArithmeticOp(in leftItem, in rightItem, static (lhs, rhs) => XLMath.ZeroIfCancelled(lhs, lhs - rhs), ctx);
            }, context);
    }

    public static AnyValue BinaryMult(in AnyValue left, in AnyValue right, CalcContext context)
    {
        return BinaryOperation(in left, in right,
            static (in leftItem, in rightItem, ctx) =>
            {
                return BinaryArithmeticOp(in leftItem, in rightItem, static (lhs, rhs) => XLMath.ZeroIfSubnormal(lhs * rhs), ctx);
            }, context);
    }

    public static AnyValue BinaryDiv(in AnyValue left, in AnyValue right, CalcContext context)
    {
        return BinaryOperation(in left, in right,
            static (in leftItem, in rightItem, ctx) =>
            {
                return BinaryArithmeticOp(in leftItem, in rightItem, XLMath.Divide, ctx);
            }, context);
    }

    public static AnyValue BinaryExp(in AnyValue left, in AnyValue right, CalcContext context)
    {
        return BinaryOperation(in left, in right,
            static (in leftItem, in rightItem, ctx) =>
            {
                return BinaryArithmeticOp(in leftItem, in rightItem, XLMath.Power, ctx);
            }, context);
    }

    #endregion

    #region Comparison operators

    public static AnyValue IsEqual(in AnyValue left, in AnyValue right, CalcContext context)
    {
        return BinaryOperation(in left, in right, static (in leftItem, in rightItem, ctx) =>
        {
            return CompareValues(leftItem, rightItem, ctx.Culture).Match<ScalarValue>(
                static cmp => cmp == 0,
                static error => error);
        }, context);
    }

    public static AnyValue IsNotEqual(in AnyValue left, in AnyValue right, CalcContext context)
    {
        return BinaryOperation(in left, in right, static (in leftItem, in rightItem, ctx) =>
        {
            return CompareValues(leftItem, rightItem, ctx.Culture).Match<ScalarValue>(
                static cmp => cmp != 0,
                static error => error);
        }, context);
    }

    public static AnyValue IsGreaterThan(in AnyValue left, in AnyValue right, CalcContext context)
    {
        return BinaryOperation(in left, in right, static (in leftItem, in rightItem, ctx) =>
        {
            return CompareValues(leftItem, rightItem, ctx.Culture).Match<ScalarValue>(
                static cmp => cmp > 0,
                static error => error);
        }, context);
    }

    public static AnyValue IsGreaterThanOrEqual(in AnyValue left, in AnyValue right, CalcContext context)
    {
        return BinaryOperation(in left, in right, static (in leftItem, in rightItem, ctx) =>
        {
            return CompareValues(leftItem, rightItem, ctx.Culture).Match<ScalarValue>(
                static cmp => cmp >= 0,
                static error => error);
        }, context);
    }

    public static AnyValue IsLessThan(in AnyValue left, in AnyValue right, CalcContext context)
    {
        return BinaryOperation(in left, in right, static (in leftItem, in rightItem, ctx) =>
        {
            return CompareValues(leftItem, rightItem, ctx.Culture).Match<ScalarValue>(
                static cmp => cmp < 0,
                static error => error);
        }, context);
    }

    public static AnyValue IsLessThanOrEqual(in AnyValue left, in AnyValue right, CalcContext context)
    {
        return BinaryOperation(in left, in right, static (in leftItem, in rightItem, ctx) =>
        {
            return CompareValues(leftItem, rightItem, ctx.Culture).Match<ScalarValue>(
                static cmp => cmp <= 0,
                static error => error);
        }, context);
    }

    #endregion

    public static AnyValue Concat(in AnyValue left, in AnyValue right, CalcContext context)
    {
        return BinaryOperation(in left, in right, static (in leftItem, in rightItem, ctx) =>
        {
            var leftTextResult = leftItem.ToText(ctx.Culture);
            if (!leftTextResult.TryPickT0(out var leftText, out var leftError))
                return leftError;

            var rightTextResult = rightItem.ToText(ctx.Culture);
            if (!rightTextResult.TryPickT0(out var rightText, out var rightError))
                return rightError;

            return leftText + rightText;
        }, context);
    }

    private static AnyValue BinaryOperation(in AnyValue left, in AnyValue right, BinaryFunc func, CalcContext context)
    {
        // D38. A reference operand is intersected against the formula's own cell before the
        // operator sees it, so `=A1+B:B` in C3 is `42 + B3`, not `42 + B1`. CalculationVisitor
        // decides where that applies; see CalcContext.IntersectOperands. Gating this on the
        // formula-level `!IsArrayCalculation` instead — the shape the first attempt used — fails
        // six tests, because `MIN(A1:A2-B1)` and `SUMPRODUCT((A1:C2-E1:G2)^2/E1:G2)` are legacy
        // formulas too and must keep the array. Do not reapply that version.
        //
        // Intersecting also spares the materialisation: an intersected operand is one cell, so the
        // whole-column case stops building a 1,048,576-element array to discard all but one of it.
        var intersectedLeft = context.IntersectOperands ? left.ReduceReference(context) : left;
        var intersectedRight = context.IntersectOperands ? right.ReduceReference(context) : right;

        var isLeftSingle = intersectedLeft.TryPickSingleOrMultiValue(out var leftSingle, out var leftArray, context);
        var isRightSingle = intersectedRight.TryPickSingleOrMultiValue(out var rightSingle, out var rightArray, context);

        if (isLeftSingle && isRightSingle)
            return func(in leftSingle, in rightSingle, context).ToAnyValue();

        if (isLeftSingle)
        {
            var broadcastedLeftArray = new ScalarArray(leftSingle, rightArray!.Width, rightArray.Height);
            return broadcastedLeftArray.Apply(rightArray, func, context);
        }

        if (isRightSingle)
        {
            var broadcastedRightArray = new ScalarArray(rightSingle, leftArray!.Width, leftArray.Height);
            return leftArray.Apply(broadcastedRightArray, func, context);
        }

        var unifiedRows = Math.Max(leftArray!.Height, rightArray!.Height);
        var unifiedColumns = Math.Max(leftArray.Width, rightArray.Width);

        var leftBroadcastedArray = leftArray.Broadcast(unifiedRows, unifiedColumns);
        var rightBroadcastedArray = rightArray.Broadcast(unifiedRows, unifiedColumns);

        return leftBroadcastedArray.Apply(rightBroadcastedArray, func, context);
    }

    private static ScalarValue BinaryArithmeticOp(in ScalarValue left, in ScalarValue right, BinaryNumberFunc func,
        CalcContext ctx)
    {
        var leftConversionResult = left.ToNumber(ctx);
        if (!leftConversionResult.TryPickT0(out var leftNumber, out var leftError))
        {
            return leftError;
        }

        var rightConversionResult = right.ToNumber(ctx);
        if (!rightConversionResult.TryPickT0(out var rightNumber, out var rightError))
        {
            return rightError;
        }

        return func(leftNumber, rightNumber).Match<ScalarValue>(
            number => number,
            error => error);
    }

    /// <summary>
    /// Compare two scalar values using Excel semantic. Rules for comparison are following:
    /// <list type="bullet">
    ///     <item>Logical is always greater than any text (thus transitively greater than any number)</item>
    ///     <item>Text is always greater than any number, even if empty string</item>
    ///     <item>Logical are compared by value</item>
    ///     <item>Numbers are compared rounded to 15 significant digits (see <see cref="NumberComparison"/>)</item>
    ///     <item>Text is compared by through case insensitive comparison for workbook culture.</item>
    ///     <item>
    ///         If any argument is error, return error (general rule for all operators).
    ///         If all args are errors, pick leftmost error (technically it is left to
    ///         implementation, but excel sems to be using left one)
    ///     </item>
    /// </list>
    /// </summary>
    /// <param name="left">Left hand operand of the comparison.</param>
    /// <param name="right">Right hand operand of the comparison.</param>
    /// <param name="culture">Culture to use for comparison.</param>
    /// <returns>
    ///     Return -1 (negative)  if left less than right
    ///     Return 1 (positive) if left greater than left
    ///     Return 0 if both operands are considered equal.
    /// </returns>
    private static OneOf<int, XLError> CompareValues(ScalarValue left, ScalarValue right, CultureInfo culture)
    {
        return left.Match(culture,
            _ => right.Match<OneOf<int, XLError>, CultureInfo>(culture,
                _ => 0,
                (rightLogical, _) => false.CompareTo(rightLogical),
                (rightNumber, _) => 0.0.CompareTo(rightNumber),
                (rightText, culture) => string.Compare(string.Empty, rightText, culture, CompareOptions.IgnoreCase),
                (rightError, _) => rightError),
            (leftLogical, _) => right.Match<OneOf<int, XLError>, bool>(leftLogical,
                leftLogical => leftLogical.CompareTo(false),
                (rightLogical, leftLogical) => leftLogical.CompareTo(rightLogical),
                (rightNumber, _) => 1,
                (rightText, _) => 1,
                (rightError, _) => rightError),
            (leftNumber, _) => right.Match<OneOf<int, XLError>, double>(leftNumber,
                leftNumber => leftNumber.CompareTo(0.0),
                (rightLogical, _) => -1,
                (rightNumber, leftNumber) => NumberComparison.Compare(leftNumber, rightNumber),
                (rightText, _) => -1,
                (rightError, _) => rightError),
            (leftText, culture) => right.Match<OneOf<int, XLError>, string, CultureInfo>(leftText, culture,
                (leftText, culture) => string.Compare(leftText, string.Empty, culture, CompareOptions.IgnoreCase),
                (rightLogical, _, _) => -1,
                (rightNumber, _, _) => 1,
                (rightText, leftText, culture) =>
                    string.Compare(leftText, rightText, culture, CompareOptions.IgnoreCase),
                (rightError, _, _) => rightError),
            (leftError, _) => leftError);
    }

    public override string ToString()
    {
        return _index switch
        {
            BlankValue => "Blank",
            MissingValue => "Missing",
            LogicalValue => $"Logical: {_logical.ToString().ToUpper()}",
            NumberValue => $"Number: {_number}",
            TextValue => $"Text: {RefAsText}",
            ErrorValue => $"Error: {_error.ToDisplayString()}",
            ArrayValue => $"Array{RefAsArray.Height}x{RefAsArray.Width}",
            ReferenceValue => FormatReference(RefAsReference),
            LambdaValue => $"Lambda: {RefAsLambda.Parameters.Count} parameters",
            _ => throw new InvalidOperationException()
        };
    }

    /// <summary>
    /// Get 2d size of the value. For scalars, it's 1x1, for multi-area references,
    /// it's also 1x1,because it is converted to <c>#VALUE!</c> error.
    /// </summary>
    public (int Rows, int Columns) GetArraySize()
    {
        if (IsScalarType)
            return (1, 1);

        if (TryPickArray(out var array))
            return (array!.Height, array.Width);

        if (TryPickArea(out var area, out _))
            return (area.RowSpan, area.ColumnSpan);

        // Multi area is just error = scalar
        return (1, 1);
    }

    /// <summary>
    /// Return the array value.
    /// </summary>
    /// <exception cref="InvalidCastException" />
    public Array GetArray() => _index == ArrayValue ? RefAsArray : throw new InvalidCastException();

    private static string FormatReference(Reference reference)
    {
        var sb = new System.Text.StringBuilder("Reference: ");
        var first = true;
        foreach (var a in reference)
        {
            if (!first) sb.Append(',');
            sb.Append(a.FirstAddress).Append(':').Append(a.LastAddress);
            first = false;
        }
        return sb.ToString();
    }

    private delegate OneOf<double, XLError> BinaryNumberFunc(double lhs, double rhs);
}

internal delegate ScalarValue BinaryFunc(in ScalarValue lhs, in ScalarValue rhs, CalcContext ctx);
