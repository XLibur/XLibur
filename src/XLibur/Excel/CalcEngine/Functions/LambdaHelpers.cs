using System;
using XLibur.Excel.Coordinates;

namespace XLibur.Excel.CalcEngine.Functions;

/// <summary>
/// The functions that take a <c>LAMBDA</c> and call it for each element, row or column of an array:
/// <c>MAP</c>, <c>REDUCE</c>, <c>SCAN</c>, <c>BYROW</c>, <c>BYCOL</c> and <c>MAKEARRAY</c> (#847, spec 08
/// phase 3). The function can also be one of Excel's passed by its name, <c>BYROW(D1:E2,SUM)</c>.
/// </summary>
/// <remarks>
/// <para>
/// Every rule here is what Excel 365 calculated for the formulas in <c>LambdaHelperTests</c>, typed over
/// COM. An element of a range is passed as a reference to its cell, so <c>MAP(A1:A3,LAMBDA(v,ROW(v)))</c>
/// is 1, 2, 3, and a row of a range as a reference to the row. A function whose parameters do not take
/// the arguments the helper passes is <c>#VALUE!</c> for the whole result. A result for an element that
/// is itself many values, such as an array, makes the whole result <c>#CALC!</c>.
/// </para>
/// <para>
/// They take every argument as it is, a range staying a reference, and return their array whole, so
/// they are registered as functions that return an array and accept a range for every parameter. The
/// size of <c>MAKEARRAY</c> is the exception: it takes a single value, so an array there is lifted.
/// </para>
/// </remarks>
internal static class LambdaHelpers
{
    private const FunctionFlags Spilling = FunctionFlags.Range | FunctionFlags.ReturnsArray;

    public static void Register(FunctionRegistry ce)
    {
        ce.RegisterFunction("BYCOL", 2, 2, ByCol, Spilling, AllowRange.All); // Applies a LAMBDA to each column and returns an array of the results
        ce.RegisterFunction("BYROW", 2, 2, ByRow, Spilling, AllowRange.All); // Applies a LAMBDA to each row and returns an array of the results
        ce.RegisterFunction("MAKEARRAY", 3, 3, MakeArray, Spilling, AllowRange.Except, 0, 1); // Returns a calculated array of a specified row and column size, by applying a LAMBDA
        ce.RegisterFunction("MAP", 2, 255, Map, Spilling, AllowRange.All); // Returns an array formed by mapping each value in the array(s) to a new value by applying a LAMBDA
        ce.RegisterFunction("REDUCE", 3, 3, Reduce, Spilling | FunctionFlags.ReturnsMissing, AllowRange.All); // Reduces an array to an accumulated value by applying a LAMBDA to each value
        ce.RegisterFunction("SCAN", 3, 3, Scan, Spilling, AllowRange.All); // Scans an array by applying a LAMBDA to each value and returns an array that has each intermediate value
    }

    /// <summary>
    /// <c>MAP(array1, [array2, …], lambda)</c>: the function of the elements at each position of the
    /// arrays. An array smaller than the others has <c>#N/A</c> where it has no element.
    /// </summary>
    private static AnyValue Map(CalcContext ctx, Span<AnyValue> args)
    {
        var arrays = new Elements[args.Length - 1];
        var rows = 0;
        var columns = 0;
        XLError error;
        for (var i = 0; i < arrays.Length; ++i)
        {
            if (!Elements.TryCreate(args[i], i == 0, out arrays[i], out error))
                return error;

            rows = Math.Max(rows, arrays[i].Rows);
            columns = Math.Max(columns, arrays[i].Columns);
        }

        if (!TryGetFunction(args[^1], args.Length - 1, out var lambda, out error))
            return error;

        if (WrittenShape.IsReducedLines(lambda, ctx))
            return XLError.IncompatibleValue;

        var result = new ScalarValue[rows, columns];
        var arguments = new AnyValue?[arrays.Length];
        for (var row = 0; row < rows; ++row)
        {
            for (var column = 0; column < columns; ++column)
            {
                if (!TryGetElements(arrays, row, column, arguments))
                {
                    result[row, column] = XLError.NoValueAvailable;
                    continue;
                }

                if (!TryGetSingle(ctx.CalcEngine.Invoke(ctx, lambda, arguments), ctx, out result[row, column]))
                    return XLError.Calc;
            }
        }

        return new ConstArray(result);
    }

    /// <summary>
    /// <c>REDUCE([initial_value], array, lambda(accumulator, value))</c>: the accumulator after the
    /// function has taken each element in turn, by rows. An initial value written empty starts the
    /// accumulator at the first element, which the function then does not take. The result can be many
    /// values, which spill, or missing, as the function gave it.
    /// </summary>
    private static AnyValue Reduce(CalcContext ctx, Span<AnyValue> args)
    {
        if (!TryGetAccumulation(args, out var accumulator, out var first, out var array, out var lambda, out var error))
            return error;

        if (WrittenShape.IsReducedLines(lambda, ctx))
            return XLError.Calc;

        var arguments = new AnyValue?[2];
        for (var i = first; i < array.Count; ++i)
        {
            arguments[0] = accumulator;
            arguments[1] = array[i];
            accumulator = Computed(ctx.CalcEngine.Invoke(ctx, lambda, arguments));
        }

        return accumulator;
    }

    /// <summary>
    /// <paramref name="value"/>, with an array computed into its elements. An array an operation gives,
    /// such as <c>a+v</c>, holds the operation and its operands, so an accumulator that is one, carried
    /// through many steps, would hold an operation for each step, and reading it would go as deep.
    /// </summary>
    private static AnyValue Computed(AnyValue value)
    {
        value = IndexSlice.Unwrapped(value);
        if (!value.TryPickArray(out var array) || array is ConstArray or ArrayOfReferences)
            return value;

        var elements = new ScalarValue[array!.Height, array.Width];
        for (var row = 0; row < array.Height; ++row)
        {
            for (var column = 0; column < array.Width; ++column)
                elements[row, column] = array[row, column];
        }

        return new ConstArray(elements);
    }

    /// <summary>
    /// <c>SCAN([initial_value], array, lambda(accumulator, value))</c>: as <c>REDUCE</c>, with the
    /// accumulator after each element, in an array the shape of <c>array</c>.
    /// </summary>
    private static AnyValue Scan(CalcContext ctx, Span<AnyValue> args)
    {
        if (!TryGetAccumulation(args, out var accumulator, out var first, out var array, out var lambda, out var error))
            return error;

        if (WrittenShape.IsReducedLines(lambda, ctx))
            return XLError.Calc;

        var result = new ScalarValue[array.Rows, array.Columns];
        // An element is always one value, so this cannot fail.
        if (first == 1)
            _ = TryGetSingle(accumulator, ctx, out result[0, 0]);

        var arguments = new AnyValue?[2];
        for (var i = first; i < array.Count; ++i)
        {
            arguments[0] = accumulator;
            arguments[1] = array[i];
            accumulator = ctx.CalcEngine.Invoke(ctx, lambda, arguments);
            if (!TryGetSingle(accumulator, ctx, out result[i / array.Columns, i % array.Columns]))
                return XLError.Calc;
        }

        return new ConstArray(result);
    }

    /// <summary><c>BYROW(array, lambda(row))</c>: a column of the function of each row.</summary>
    private static AnyValue ByRow(CalcContext ctx, Span<AnyValue> args)
    {
        if (!Elements.TryCreate(args[0], true, out var array, out var error) ||
            !TryGetFunction(args[1], 1, out var lambda, out error))
            return error;

        if (WrittenShape.IsReducedLines(lambda, ctx))
            return XLError.IncompatibleValue;

        var result = new ScalarValue[array.Rows, 1];
        var arguments = new AnyValue?[1];
        for (var row = 0; row < array.Rows; ++row)
        {
            arguments[0] = array.Row(row);
            if (!TryGetSingle(ctx.CalcEngine.Invoke(ctx, lambda, arguments), ctx, out result[row, 0]))
                return XLError.Calc;
        }

        return new ConstArray(result);
    }

    /// <summary><c>BYCOL(array, lambda(column))</c>: a row of the function of each column.</summary>
    private static AnyValue ByCol(CalcContext ctx, Span<AnyValue> args)
    {
        if (!Elements.TryCreate(args[0], true, out var array, out var error) ||
            !TryGetFunction(args[1], 1, out var lambda, out error))
            return error;

        if (WrittenShape.IsReducedLines(lambda, ctx))
            return XLError.IncompatibleValue;

        var result = new ScalarValue[1, array.Columns];
        var arguments = new AnyValue?[1];
        for (var column = 0; column < array.Columns; ++column)
        {
            arguments[0] = array.Column(column);
            if (!TryGetSingle(ctx.CalcEngine.Invoke(ctx, lambda, arguments), ctx, out result[0, column]))
                return XLError.Calc;
        }

        return new ConstArray(result);
    }

    /// <summary>
    /// <c>MAKEARRAY(rows, columns, lambda(row, column))</c>: the function of each row and column number,
    /// from 1. The size must be whole numbers from 1: Excel gives <c>#VALUE!</c> for 0, and for 1.9.
    /// It is not limited to the sheet, only to a 32-bit integer: 2000000 rows is a value (#1368).
    /// </summary>
    private static AnyValue MakeArray(CalcContext ctx, Span<AnyValue> args)
    {
        if (!TryGetSize(args[0], ctx, out var rows, out var error) ||
            !TryGetSize(args[1], ctx, out var columns, out error))
            return error;

        if (Array.IsTooLarge(rows, columns))
            return XLError.NumberInvalid;

        if (!TryGetFunction(args[2], 2, out var lambda, out error))
            return error;

        if (WrittenShape.IsReducedLines(lambda, ctx))
            return XLError.Calc;

        var result = new ScalarValue[rows, columns];
        var arguments = new AnyValue?[2];
        for (var row = 0; row < rows; ++row)
        {
            for (var column = 0; column < columns; ++column)
            {
                arguments[0] = row + 1;
                arguments[1] = column + 1;
                if (!TryGetSingle(ctx.CalcEngine.Invoke(ctx, lambda, arguments), ctx, out result[row, column]))
                    return XLError.Calc;
            }
        }

        return new ConstArray(result);
    }

    /// <summary>
    /// The arguments of <c>REDUCE</c> and <c>SCAN</c>: the initial accumulator, the index of the first
    /// element the function takes, the array, and the function of the accumulator and a value. An
    /// initial value written empty is missing, and the accumulator starts at the first element, as is,
    /// so a cell is a reference: Excel gives 6 for <c>REDUCE(,{5,2},LAMBDA(a,x,a+1))</c> and "a" for
    /// <c>REDUCE(,{"a"},LAMBDA(a,x,1))</c>. A blank value, from an empty cell, is a start like any other.
    /// </summary>
    private static bool TryGetAccumulation(Span<AnyValue> args, out AnyValue initial, out int first,
        out Elements array, out LambdaFunction lambda, out XLError error)
    {
        initial = args[0];
        first = 0;
        lambda = null!;
        if (!Elements.TryCreate(args[1], true, out array, out error) || !TryGetFunction(args[2], 2, out lambda, out error))
            return false;

        if (initial.IsMissing)
        {
            initial = array[0];
            first = 1;
        }

        return true;
    }

    /// <summary>
    /// The function an argument holds, which must take <paramref name="argumentCount"/> arguments. One of
    /// Excel's functions is checked only when it is called, as Excel gives <c>#VALUE!</c> for each
    /// element of <c>MAP(A1:A3,IF)</c> and for the whole of <c>MAP(A1:A3,LAMBDA(a,b,a))</c>. Anything else
    /// is <c>#VALUE!</c>, an error too: <c>BYROW(1,NA())</c> is <c>#VALUE!</c> (#1337).
    /// </summary>
    private static bool TryGetFunction(in AnyValue value, int argumentCount, out LambdaFunction lambda, out XLError error)
    {
        error = XLError.IncompatibleValue;
        if (!value.TryPickLambda(out var function))
        {
            lambda = null!;
            return false;
        }

        lambda = function;
        return function.Function is not null ||
               (argumentCount <= function.Parameters.Count && argumentCount >= function.RequiredParameterCount);
    }

    /// <summary>The elements of the arrays at a position, or <c>false</c> when one of them has none there.</summary>
    private static bool TryGetElements(Elements[] arrays, int row, int column, AnyValue?[] elements)
    {
        for (var i = 0; i < arrays.Length; ++i)
        {
            if (row >= arrays[i].Rows || column >= arrays[i].Columns)
                return false;

            elements[i] = arrays[i][row, column];
        }

        return true;
    }

    /// <summary>
    /// The one value a call gave for an element. <c>false</c> when it gave many, such as an array, or a
    /// function, which make the whole result <c>#CALC!</c>. A blank value, missing or read from an
    /// empty cell, is a missing element: Excel gives <c>#N/A</c> for
    /// <c>SUM(MAP({1,3},LAMBDA(x,IF(x=1,A1,x))))</c> with A1 empty. The blank element of a one-element
    /// array stays blank, as <c>SUM(MAP({1,3},LAMBDA(x,IF(x=1,CHOOSECOLS(A1:B1,1),x))))</c> is 3.
    /// An array of references is many values too: <c>BYROW(INDIRECT({"A1";"B2"}),LAMBDA(r,r))</c>
    /// is <c>#CALC!</c>.
    /// </summary>
    private static bool TryGetSingle(in AnyValue result, CalcContext ctx, out ScalarValue value)
    {
        if (result.IsLambda || (IndexSlice.Unwrapped(result).TryPickArray(out var references) && ArrayOfReferences.IsReferenceAt(references!, 0, 0)))
        {
            value = default;
            return false;
        }

        if (result.TryPickSingleOrMultiValue(out value, out var array, ctx))
        {
            if (value.IsBlank)
                value = ScalarValue.Missing;

            return true;
        }

        if (array!.Width == 1 && array.Height == 1)
        {
            value = array[0, 0];
            return true;
        }

        return false;
    }

    /// <summary>A size of <c>MAKEARRAY</c>. A missing one is 1, but an empty cell is 0 (#1337).</summary>
    private static bool TryGetSize(in AnyValue value, CalcContext ctx, out int size, out XLError error)
    {
        size = 1;
        if (value.IsMissing)
        {
            error = default;
            return true;
        }

        if (!value.TryReduceToNumber(ctx, out var number, out error))
            return false;

        error = XLError.IncompatibleValue;
        if (number < 1 || number > int.MaxValue || !double.IsInteger(number))
            return false;

        size = (int)number;
        return true;
    }

    /// <summary>
    /// An array argument, element by element: a range gives each cell, row or column as a reference, an
    /// array its values, and a single value is a 1×1 array. An array of references gives each
    /// reference, and each row or column as an array of references:
    /// <c>MAP(INDIRECT({"A1";"B2"}),LAMBDA(x,ISREF(x)))</c> is TRUE for both.
    /// </summary>
    private readonly struct Elements
    {
        private readonly XLRangeAddress _area;
        private readonly Array? _array;
        private readonly AnyValue _single;
        private readonly bool _isArea;

        private Elements(XLRangeAddress area)
        {
            _area = area;
            _isArea = true;
            Rows = area.RowSpan;
            Columns = area.ColumnSpan;
        }

        private Elements(Array array)
        {
            _array = array;
            Rows = array.Height;
            Columns = array.Width;
        }

        private Elements(AnyValue single)
        {
            _single = single;
            Rows = 1;
            Columns = 1;
        }

        internal int Rows { get; }

        internal int Columns { get; }

        internal int Count => Rows * Columns;

        /// <summary>The element at an index that counts the elements by rows.</summary>
        internal AnyValue this[int index] => this[index / Columns, index % Columns];

        internal AnyValue this[int row, int column] => _isArea
            ? Area(row, column, row, column)
            : _array switch
            {
                ArrayOfReferences references => references.ElementAt(row, column),
                null => _single,
                _ => _array[row, column].ToAnyValue(),
            };

        internal AnyValue Row(int row)
        {
            if (_isArea)
                return Area(row, 0, row, Columns - 1);

            return _array is null ? _single : Slice(row, 0, 1, Columns);
        }

        internal AnyValue Column(int column)
        {
            if (_isArea)
                return Area(0, column, Rows - 1, column);

            return _array is null ? _single : Slice(0, column, Rows, 1);
        }

        /// <summary>
        /// Read an array argument as the dynamic array functions do: a missing value or a reference of
        /// several areas is <c>#VALUE!</c>, and a single error is the result (#1335, #1337). A later
        /// array of <c>MAP</c> takes no single value, so <paramref name="takesSingle"/> is false there:
        /// <c>MAP(1,2,LAMBDA(a,b,a+b))</c> is <c>#VALUE!</c>, though a cell or <c>{2}</c> is fine.
        /// </summary>
        internal static bool TryCreate(in AnyValue value, bool takesSingle, out Elements elements, out XLError error)
        {
            elements = default;
            error = XLError.IncompatibleValue;
            if (value.IsReference)
            {
                if (!value.TryPickArea(out var area, out _))
                    return false;

                elements = new Elements(area);
                error = default;
                return true;
            }

            if (value.TryPickArray(out var array))
            {
                elements = new Elements(array!);
                error = default;
                return true;
            }

            if (!takesSingle || value.IsMissing || value.IsLambda || value.TryPickError(out error))
                return false;

            elements = new Elements(value);
            return true;
        }

        private AnyValue Area(int firstRow, int firstColumn, int lastRow, int lastColumn)
        {
            var top = _area.FirstAddress.RowNumber;
            var left = _area.FirstAddress.ColumnNumber;
            var area = new Area(top + firstRow, left + firstColumn, top + lastRow, left + lastColumn);
            return new Reference(XLRangeAddress.FromSheetRange(_area.Sheet as XLWorksheet, area));
        }

        private Array Slice(int firstRow, int firstColumn, int rows, int columns)
        {
            if (_array is ArrayOfReferences)
                return ArrayOfReferences.Slice(_array, firstRow, rows, firstColumn, columns);

            var slice = new ScalarValue[rows, columns];
            for (var row = 0; row < rows; ++row)
            {
                for (var column = 0; column < columns; ++column)
                    slice[row, column] = _array![firstRow + row, firstColumn + column];
            }

            return new ConstArray(slice);
        }
    }
}
