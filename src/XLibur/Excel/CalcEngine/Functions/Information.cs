using System;
using XLibur.Excel.Coordinates;
using static XLibur.Excel.CalcEngine.Functions.SignatureAdapter;

#pragma warning disable S1244 // Intentional exact float comparison for Excel formula compatibility

namespace XLibur.Excel.CalcEngine.Functions;

internal static class Information
{
    public static void Register(FunctionRegistry ce)
    {
        ce.RegisterFunction("CELL", 1, 2, CellInfo.Cell, FunctionFlags.Range | FunctionFlags.Volatile | FunctionFlags.TakesReferences, AllowRange.Only, 1);
        // A function value is no error (#868): Excel gives #N/A, FALSE, FALSE and 128 for LAMBDA(x,x).
        ce.RegisterFunction("ERROR.TYPE", 1, 1, WithFunctionValue(Adapt(ErrorType), XLError.NoValueAvailable), FunctionFlags.TakesFunctionValue);
        ce.RegisterFunction("ISBLANK", 1, 1, Adapt(IsBlank), FunctionFlags.Scalar);
        ce.RegisterFunction("ISERR", 1, 1, WithFunctionValue(Adapt(IsErr), false), FunctionFlags.TakesFunctionValue);
        ce.RegisterFunction("ISERROR", 1, 1, WithFunctionValue(Adapt(IsError), false), FunctionFlags.TakesFunctionValue);
        ce.RegisterFunction("ISEVEN", 1, 1, Adapt(IsEven), FunctionFlags.Range, AllowRange.All);
        ce.RegisterFunction("ISFORMULA", 1, 1, IsFormula, FunctionFlags.Range | FunctionFlags.ReturnsArray | FunctionFlags.TakesReferences | FunctionFlags.Future, AllowRange.Only, 0);
        ce.RegisterFunction("ISLOGICAL", 1, 1, Adapt(IsLogical), FunctionFlags.Scalar);
        ce.RegisterFunction("ISNA", 1, 1, Adapt(IsNa), FunctionFlags.Scalar);
        ce.RegisterFunction("ISNONTEXT", 1, 1, Adapt(IsNonText), FunctionFlags.Scalar);
        ce.RegisterFunction("ISNUMBER", 1, 1, Adapt(IsNumber), FunctionFlags.Scalar);
        ce.RegisterFunction("ISODD", 1, 1, Adapt(IsOdd), FunctionFlags.Range, AllowRange.All);
        // ReturnsArray passes the argument whole in an array formula, as ROW does, so a reference stays one.
        ce.RegisterFunction("ISREF", 1, 1, Adapt(IsRef), FunctionFlags.Range | FunctionFlags.ReturnsArray, AllowRange.All);
        ce.RegisterFunction("ISTEXT", 1, 1, Adapt(IsText), FunctionFlags.Scalar);
        ce.RegisterFunction("N", 1, 1, Adapt(N), FunctionFlags.Range | FunctionFlags.ReadsReferencedCells, AllowRange.All);
        ce.RegisterFunction("NA", 0, 0, NA, FunctionFlags.Scalar);
        ce.RegisterFunction("TYPE", 1, 1, WithFunctionValue(Adapt(Type), 128), FunctionFlags.Range | FunctionFlags.TakesFunctionValue, AllowRange.All);
    }

    private static AnyValue ErrorType(CalcContext ctx, ScalarValue value)
    {
        if (!value.TryPickError(out var error))
            return XLError.NoValueAvailable;

        // A member's value is one less than its ERROR.TYPE number. #PYTHON! is the exception: it has
        // no number of its own, because [MS-XLSX] records it as the #EXTERNAL! of the Python service.
        if (error == XLError.Python)
            return (int)XLError.External + 1;

        return (int)error + 1;
    }

    private static AnyValue IsBlank(CalcContext ctx, ScalarValue value)
    {
        return value.IsBlank;
    }

    private static AnyValue IsErr(CalcContext ctx, ScalarValue value)
    {
        return value.TryPickError(out var error) && error != XLError.NoValueAvailable;
    }

    private static AnyValue IsError(CalcContext ctx, ScalarValue value)
    {
        return value.TryPickError(out _);
    }

    private static AnyValue IsEven(CalcContext ctx, AnyValue value)
    {
        return GetParity(ctx, value, static (scalar, ctx) =>
        {
            if (scalar.IsLogical)
                return XLError.IncompatibleValue;

            if (!scalar.ToNumber(ctx).TryPickT0(out var number, out var error))
                return error;

            return Math.Truncate(number) % 2 == 0;
        });
    }

    /// <summary>
    /// Whether the cells of the first area of a reference hold a formula: an array of them, and a
    /// bool for one cell unless the formula is an array formula, as <c>=SUM(ISFORMULA(A1))</c> is 1
    /// and <c>{=SUM(ISFORMULA(A1))}</c> is 0. A cell a dynamic array spills into holds none.
    /// </summary>
    private static AnyValue IsFormula(CalcContext ctx, Span<AnyValue> p)
    {
        if (!p[0].TryPickReference(out var reference, out var error))
            return error;

        var area = reference![0];
        var formulas = (area.Sheet ?? ctx.Worksheet).Internals.CellsCollection.FormulaSlice;
        var firstRow = area.FirstAddress.RowNumber;
        var firstColumn = area.FirstAddress.ColumnNumber;
        var height = area.LastAddress.RowNumber - firstRow + 1;
        var width = area.LastAddress.ColumnNumber - firstColumn + 1;
        var isArrayFormula = ctx.IsArrayCalculation && !ctx.IsDynamicArrayCalculation;
        if (height == 1 && width == 1 && !isArrayFormula)
            return formulas.Get(new Point(firstRow, firstColumn)) is not null;

        var array = new ScalarValue[height, width];
        for (var y = 0; y < height; ++y)
        {
            for (var x = 0; x < width; ++x)
                array[y, x] = formulas.Get(new Point(firstRow + y, firstColumn + x)) is not null;
        }

        return new ConstArray(array);
    }

    private static AnyValue IsLogical(CalcContext ctx, ScalarValue value)
    {
        return value.IsLogical;
    }

    private static AnyValue IsNa(CalcContext ctx, ScalarValue value)
    {
        return value.TryPickError(out var error) && error == XLError.NoValueAvailable;
    }

    private static AnyValue IsNonText(CalcContext ctx, ScalarValue value)
    {
        return !value.IsText;
    }

    private static AnyValue IsNumber(CalcContext ctx, ScalarValue value)
    {
        return value.IsNumber;
    }

    private static AnyValue IsOdd(CalcContext ctx, AnyValue value)
    {
        return GetParity(ctx, value, static (scalar, ctx) =>
        {
            if (scalar.IsLogical)
                return XLError.IncompatibleValue;

            if (!scalar.ToNumber(ctx).TryPickT0(out var number, out var error))
                return error;

            return Math.Truncate(number) % 2 != 0;
        });
    }

    private static AnyValue IsRef(CalcContext ctx, AnyValue value)
    {
        return value.IsReference;
    }

    private static AnyValue IsText(CalcContext ctx, ScalarValue value)
    {
        return value.IsText;
    }

    private static AnyValue N(CalcContext ctx, AnyValue value)
    {
        if (value.TryPickScalar(out var scalar, out var collection))
            return NToNumber(scalar).ToAnyValue();

        if (collection.TryPickT0(out var array, out var reference))
            return array.Apply(static v => NToNumber(v));

        var area = reference[0];
        var referenceValue = ctx.GetCellValue(area.Sheet, area.FirstAddress.RowNumber, area.FirstAddress.ColumnNumber);
        return NToNumber(referenceValue).ToAnyValue();
    }

    private static ScalarValue NToNumber(ScalarValue scalar)
    {
        if (scalar.TryPickNumber(out var number))
            return number;
        if (scalar.TryPickLogical(out var logical))
            return logical ? 1 : 0;
        if (scalar.TryPickError(out var error))
            return error;

        return 0; // Blank, text
    }

    private static AnyValue NA(CalcContext ctx, Span<AnyValue> value)
    {
        return XLError.NoValueAvailable;
    }

    /// <summary>
    /// <c>TYPE(value)</c>. A multi-cell range is an array (64). A legacy formula intersects it before
    /// the call (<see cref="ParameterContext.TakesValue"/>), as Excel does: <c>TYPE(A1:A3)</c> in K1 is
    /// the type of A1, and <c>SUMPRODUCT(TYPE(A1:A3))</c> is 64.
    /// </summary>
    private static AnyValue Type(CalcContext ctx, AnyValue value)
    {
        if (!value.TryPickScalar(out var scalar, out var collection))
        {
            var isArray = collection.TryPickT0(out _, out var reference);
            if (isArray)
                return 64;
            if (reference!.AreaCount > 1)
                return 16;
            if (!reference.TryGetSingleCellValue(out scalar, ctx))
                return 64;
        }

        return ScalarTypeCode(scalar);
    }

    private static AnyValue ScalarTypeCode(ScalarValue scalar)
    {
        if (scalar.IsBlank || scalar.IsNumber)
            return 1;
        if (scalar.IsText)
            return 2;
        if (scalar.IsLogical)
            return 4;
        if (scalar.IsError)
            return 16;

        // There is a "composite type", but no idea what exactly it is. Shouldn't happen.
        throw new InvalidOperationException("Unknown type.");
    }

    private static AnyValue GetParity(CalcContext ctx, AnyValue value, Func<ScalarValue, CalcContext, ScalarValue> f)
    {
        // IsOdd/IsEven has very strange semantic that is different for pretty much every other function
        // Array behaves differently for multi-cell references, in-place blank vs cell blank give different value...
        if (value.TryPickScalar(out var scalar, out var coll))
        {
            if (scalar.IsBlank)
                return XLError.NoValueAvailable;

            return f(scalar, ctx).ToAnyValue();
        }

        if (coll.TryPickT0(out var array, out var reference))
            return array.Apply(x => f(x, ctx));

        if (!reference.TryGetSingleCellValue(out var cellValue, ctx))
            return XLError.IncompatibleValue;

        return f(cellValue, ctx).ToAnyValue();
    }
}
