using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using XLibur.Excel.Coordinates;
using XLibur.Extensions;
using static XLibur.Excel.CalcEngine.Functions.SignatureAdapter;

namespace XLibur.Excel.CalcEngine.Functions;

internal static class Lookup
{
    public static void Register(FunctionRegistry ce)
    {
        ce.RegisterFunction("ADDRESS", 2, 5, Address, FunctionFlags.Scalar); // Returns a reference as text to a single cell in a worksheet
        ce.RegisterFunction("AREAS", 1, 1, Areas, FunctionFlags.Range | FunctionFlags.TakesReferences, AllowRange.Only, 0); // Returns the number of areas in a reference
        ce.RegisterFunction("CHOOSE", 2, 254, Choose, FunctionFlags.Range | FunctionFlags.ReturnsArray | FunctionFlags.ReturnsMissing, AllowRange.All); // Chooses a value from a list of values
        ce.RegisterFunction("COLUMN", 0, 1, Column, FunctionFlags.Range | FunctionFlags.ReturnsArray | FunctionFlags.TakesReferences, AllowRange.All); // Returns the column number of a reference
        ce.RegisterFunction("COLUMNS", 1, 1, Adapt(Columns), FunctionFlags.Range, AllowRange.All); // Returns the number of columns in a reference
        //ce.RegisterFunction("FORMULATEXT", , Formulatext); // Returns the formula at the given reference as text
        //ce.RegisterFunction("GETPIVOTDATA", , Getpivotdata); // Returns data stored in a PivotTable report
        ce.RegisterFunction("HLOOKUP", 3, 4, AdaptLastOptional(Hlookup, true), FunctionFlags.Range | FunctionFlags.ReturnsMissing, AllowRange.Only, 1); // Looks in the top row of an array and returns the value of the indicated cell
        ce.RegisterFunction("HYPERLINK", 1, 2, Adapt(Hyperlink), FunctionFlags.Scalar | FunctionFlags.SideEffect); // Creates a shortcut or jump that opens a document stored on a network server, an intranet, or the Internet
        ce.RegisterFunction("INDEX", 2, 4, AdaptIndex(Index), FunctionFlags.Range | FunctionFlags.ReturnsArray | FunctionFlags.ReturnsMissing, AllowRange.Only, 0); // Uses an index to choose a value from a reference or array
        ce.RegisterFunction("INDIRECT", 1, 2, Indirect, FunctionFlags.Range | FunctionFlags.Volatile | FunctionFlags.ReturnsReference); // Returns a reference indicated by a text value
        ce.RegisterFunction("LOOKUP", 2, 3, LookupVectorOrArray, FunctionFlags.Range | FunctionFlags.ReturnsMissing, AllowRange.Only, 1, 2); // Looks up values in a vector or array
        ce.RegisterTakingReferences("MATCH", 2, 3, Match, [2], FunctionFlags.Range, AllowRange.Only, 1); // Looks up values in a reference or array
        ce.RegisterFunction("OFFSET", 3, 5, Offset, FunctionFlags.Range | FunctionFlags.Volatile | FunctionFlags.ReturnsReference | FunctionFlags.TakesReferences, AllowRange.Only, 0); // Returns a reference offset from a given reference
        ce.RegisterFunction("ROW", 0, 1, Row, FunctionFlags.Range | FunctionFlags.ReturnsArray | FunctionFlags.TakesReferences, AllowRange.All); // Returns the row number of a reference
        ce.RegisterFunction("ROWS", 1, 1, Adapt(Rows), FunctionFlags.Range, AllowRange.All); // Returns the number of rows in a reference
        //ce.RegisterFunction("RTD", , Rtd); // Retrieves real-time data from a program that supports COM automation
        ce.RegisterFunction("TRANSPOSE", 1, 1, Adapt(Transpose), FunctionFlags.Range | FunctionFlags.ReturnsArray, AllowRange.All); // Returns the transpose of an array
        ce.RegisterFunction("VLOOKUP", 3, 4, AdaptLastOptional(Vlookup, true), FunctionFlags.Range | FunctionFlags.ReturnsMissing, AllowRange.Only, 1); // Looks in the first column of an array and moves across the row to return the value of a cell
    }

    /// <summary>
    /// Excel refuses a formula that gives AREAS no reference, so only a function can, and that is
    /// <c>#VALUE!</c>, as is a union of areas on two sheets.
    /// </summary>
    private static AnyValue Areas(CalcContext ctx, Span<AnyValue> p)
    {
        if (!p[0].TryPickReference(out var reference, out var error))
            return error;

        var sheet = reference![0].Sheet ?? ctx.Worksheet;
        foreach (var area in reference)
        {
            if ((area.Sheet ?? ctx.Worksheet) != sheet)
                return XLError.IncompatibleValue;
        }

        return reference.AreaCount;
    }

    private static AnyValue Column(CalcContext ctx, Span<AnyValue> p)
    {
        if (p.Length == 0)
            return FormulaLines(ctx, columns: true);

        if (!p[0].TryPickArea(out var area, out var error))
            return error;

        var firstColumn = area.FirstAddress.ColumnNumber;
        var lastColumn = area.LastAddress.ColumnNumber;
        if (firstColumn == lastColumn)
            return firstColumn;

        var span = lastColumn - firstColumn + 1;
        var array = new ScalarValue[1, span];
        for (var col = firstColumn; col <= lastColumn; col++)
            array[0, col - firstColumn] = col;

        return new ConstArray(array);
    }

    /// <summary>
    /// <c>ROW()</c> or <c>COLUMN()</c>: a number, or for an array formula over several cells an
    /// array of them, a column of rows or a row of columns.
    /// </summary>
    private static AnyValue FormulaLines(CalcContext ctx, bool columns)
    {
        var (first, count) = ctx.FormulaLines(columns);
        if (count == 1)
            return first;

        var array = columns ? new ScalarValue[1, count] : new ScalarValue[count, 1];
        for (var i = 0; i < count; ++i)
            array[columns ? 0 : i, columns ? i : 0] = first + i;

        return new ConstArray(array);
    }

    private static AnyValue Columns(CalcContext _, AnyValue value)
    {
        return RowsOrColumns(value, false);
    }

    private static AnyValue Hlookup(CalcContext ctx, ScalarValue lookupValue, AnyValue rangeValue, double rowNumber, bool approximateSearchFlag)
    {
        if (!NormalizeLookupValue(lookupValue).TryPickT0(out lookupValue, out var lookupError))
            return lookupError;

        if (!ResolveRangeToArray(rangeValue, ctx).TryPickT0(out var array, out var rangeError))
            return rangeError;

        var rowIndex = (int)Math.Truncate(rowNumber) - 1;
        if (rowIndex < 0)
            return XLError.IncompatibleValue;

        var column = approximateSearchFlag
            ? MatchAscending(lookupValue, new TransposedArray(array), ScalarValueComparer.SortIgnoreCase)
            : ExactSearchColumn(array, lookupValue);
        if (column == -1)
            return XLError.NoValueAvailable;

        if (rowIndex >= array.Height)
            return XLError.CellReference;

        return array[rowIndex, column].ToAnyValue();
    }

    /// <summary>The friendly name, or else the link. A blank or missing friendly name is 0 (#1340).</summary>
    private static AnyValue Hyperlink(CalcContext ctx, string linkLocation, ScalarValue? friendlyName)
    {
        if (friendlyName is not { } name)
            return linkLocation;

        return name.IsBlank ? 0 : name.ToAnyValue();
    }

    public static AnyValue Index(CalcContext ctx, AnyValue value, List<int> p)
    {
        var areaNumber = p.Count > 2 ? p[2] : 1;
        if (areaNumber < 1)
            return XLError.IncompatibleValue;

        if (!value.IsReference && areaNumber > 1)
            return XLError.CellReference;

        // There must be two paths, one for an array and one for reference. Reference path
        // must return reference, so it behaves correctly with implicit intersection.
        if (!ResolveIndexData(value, areaNumber).TryPickT0(out var data, out var dataError))
            return dataError;

        var width = data.Match(static area => area.ColumnSpan, static array => array!.Width);
        var height = data.Match(static area => area.RowSpan, static array => array!.Height);

        var (rowNumber, colNumber) = ResolveIndexNumbers(p, height);

        // Check the bounded values
        if (rowNumber < 0 || colNumber < 0)
            return XLError.IncompatibleValue;

        if (rowNumber > height || colNumber > width)
            return XLError.CellReference;

        // One index into a range picks a row or column only when the range is a single column or
        // row: INDEX(A1:B3,2) is #REF!, even with an index of 0. Into an array it picks a row:
        // SUM(INDEX({1,2;3,4;5,6},2)) is 7 (#1453).
        if (!data.TryPickT0(out var area, out var array))
            return IndexArray(array, rowNumber, colNumber);

        if (p.Count == 1 && width > 1 && height > 1)
            return XLError.CellReference;

        return IndexArea(area, rowNumber, colNumber);
    }

    /// <summary>
    /// INDEX over a reference: return the whole area, one column, one row or a single cell, as a
    /// reference so that implicit intersection still applies to the result.
    /// </summary>
    private static Reference IndexArea(XLRangeAddress area, int rowNumber, int colNumber)
    {
        // Return the whole area
        if (rowNumber == 0 && colNumber == 0)
            return new Reference(area);

        // Return one column at colNumber
        if (rowNumber == 0)
        {
            var topCell = new XLAddress(area.Sheet, area.FirstAddress.RowNumber, area.FirstAddress.ColumnNumber + colNumber - 1, true, true);
            var bottomCell = new XLAddress(area.Sheet, area.LastAddress.RowNumber, area.FirstAddress.ColumnNumber + colNumber - 1, true, true);
            return new Reference(new XLRangeAddress(topCell, bottomCell));
        }

        // Return one row at rowNumber
        if (colNumber == 0)
        {
            var leftCell = new XLAddress(area.Sheet, area.FirstAddress.RowNumber + rowNumber - 1, area.FirstAddress.ColumnNumber, true, true);
            var rightCell = new XLAddress(area.Sheet, area.FirstAddress.RowNumber + rowNumber - 1, area.LastAddress.ColumnNumber, true, true);
            return new Reference(new XLRangeAddress(leftCell, rightCell));
        }

        // Return a single cell reference.
        var areaCorner = area.FirstAddress;
        var cellAddress = new XLAddress(area.Sheet, areaCorner.RowNumber + rowNumber - 1, areaCorner.ColumnNumber + colNumber - 1, true, true);
        return new Reference(new XLRangeAddress(cellAddress, cellAddress));
    }

    /// <summary>
    /// INDEX over an array: return the whole array, one column, one row or a single value. Over an
    /// array of references, the element is the reference itself:
    /// <c>ROWS(INDEX(INDIRECT({"A1:A3";"B1:B3"}),2,1))</c> is 3.
    /// </summary>
    private static AnyValue IndexArray(Array array, int rowNumber, int colNumber)
    {
        // Return a single value
        if (rowNumber != 0 && colNumber != 0)
        {
            return array is ArrayOfReferences references
                ? references.ElementAt(rowNumber - 1, colNumber - 1)
                : array[rowNumber - 1, colNumber - 1].ToAnyValue();
        }

        // Return the whole array, one column at colNumber, or one row at rowNumber
        var (allRows, allColumns) = (rowNumber == 0, colNumber == 0);
        var (rowStart, rowCount) = allRows ? (0, array.Height) : (rowNumber - 1, 1);
        var (colStart, colCount) = allColumns ? (0, array.Width) : (colNumber - 1, 1);
        var slice = allRows && allColumns ? array : ArrayOfReferences.Slice(array, rowStart, rowCount, colStart, colCount);
        return array is ArrayOfReferences ? slice : new IndexSlice(slice, allRows, allColumns);
    }

    private static AnyValue Match(CalcContext ctx, Span<AnyValue> args)
    {
        if (!ToScalarValue(args[0], ctx).TryPickT0(out var target, out var targetError))
            return targetError;

        if (target.TryPickError(out var error))
            return error;

        // A lookup array that is a single value is read as a number, before the match type, and
        // never searched: MATCH(1,1/0,"x") is #DIV/0!, MATCH(1,"x",0) is #VALUE!, MATCH(1,1,0) is #N/A.
        var lookupArray = args[1];
        if (lookupArray.TryPickScalar(out var scalar, out _)
            && !scalar.ToNumber(ctx).TryPickT0(out _, out var lookupArrayError))
            return lookupArrayError;

        var matchTypeConverted = args.Length > 2 ? MatchType(args[2], ctx) : 1;
        if (!matchTypeConverted.TryPickT0(out var matchTypeNumber, out var matchTypeError))
            return matchTypeError;

        if (target.IsBlank || !lookupArray.TryPickCollectionArray(out var array, ctx))
            return XLError.NoValueAvailable;

        var matchType = (int)matchTypeNumber;

        // Match only supports arrays with one row or one column.
        // Normalize to an array with one column in both cases.
        if (array!.Height == 1 && array.Width > 1)
            array = new TransposedArray(array);

        if (array.Width != 1)
            return XLError.NoValueAvailable;

        var index = matchType switch
        {
            < 0 => MatchDescending(target, array, ScalarValueComparer.SortIgnoreCase),
            0 => MatchUnsorted(target, array, ctx),
            > 0 => MatchAscending(target, array, ScalarValueComparer.SortIgnoreCase),
        };

        if (index < 0)
            return XLError.NoValueAvailable;

        return index + 1;
    }

    /// <summary>
    /// The match_type of MATCH, which takes a reference whole, and a call lifted over an array of
    /// references gets a reference of it at a time. Excel reads the cell where the formula reduces
    /// the reference, and a reference it cannot reduce, or a cell whose value is no number, is
    /// <c>#REF!</c>. A value given directly keeps its own error: with text in C3,
    /// <c>MATCH(2,A1:A3,C3)</c> is <c>#REF!</c>, and <c>MATCH(2,A1:A3,"x")</c> is <c>#VALUE!</c> (#1399).
    /// </summary>
    private static OneOf<double, XLError> MatchType(in AnyValue matchType, CalcContext ctx)
    {
        if (!matchType.IsReference)
            return ToNumber(matchType, ctx);

        return ToNumber(matchType.ReduceReference(ctx), ctx).TryPickT0(out var number, out _)
            ? number
            : XLError.CellReference;
    }

    /// <summary>
    /// MATCH with a positive match type, and the approximate VLOOKUP and HLOOKUP: data in ascending
    /// order, found by bisection. Excel runs the same search for all three, so unsorted data gives
    /// the element the bisection lands on: VLOOKUP(2,{3;1;2},1) is 2.
    /// </summary>
    private static int MatchAscending(ScalarValue target, Array data, ScalarValueComparer comparer)
    {
        var index = Bisection(target, data, comparer);
        if (index == -1)
            return index;

        // When there are multiple same elements, return the position of the last one
        while (index < data.Height - 1 && comparer.Compare(data[index + 1, 0], data[index, 0]) == 0)
            index++;

        return index;
    }

    /// <summary>MATCH with match type 0: the first element that satisfies the target as a criteria.</summary>
    private static int MatchUnsorted(ScalarValue target, Array data, CalcContext ctx)
    {
        var criteria = Criteria.CreateLookup(target, ctx);
        for (var i = 0; i < data.Height; ++i)
        {
            var value = data[i, 0];
            if (target.HaveSameType(value) && criteria.Match(value))
                return i;
        }

        return -1;
    }

    /// <summary>MATCH with a negative match type: data in descending order, scanned linearly.</summary>
    private static int MatchDescending(ScalarValue target, Array data, ScalarValueComparer comparer)
    {
        // Data should be in descending order, but Excel doesn't use bisection.
        var found = -1;
        for (var i = 0; i < data.Height; i++)
        {
            var value = data[i, 0];
            if (!value.HaveSameType(target))
                continue;

            var compare = comparer.Compare(target, value);
            if (compare == 0)
                return i;

            if (compare > 0) // target > value
                return found;

            // value > target, so there might be an exact match later
            found = i;
        }

        return found;
    }

    /// <summary>
    /// Find index of the greatest element smaller or equal to the <paramref name="target"/>.
    /// </summary>
    /// <param name="target">Value to look for.</param>
    /// <param name="data">Data in ascending order.</param>
    /// <param name="comparer">A comparator for comparing two values.</param>
    /// <returns>Index of the found element. If the <paramref name="data"/> contains
    ///   a sequence of <paramref name="target"/> values, it can be an index of them.
    /// </returns>
    private static int Bisection(ScalarValue target, Array data, IComparer<ScalarValue> comparer)
    {
        // This should match Excel logic perfectly. Make sure to do some fuzzy testing when changing the code.
        var low = 0;
        var high = data.Height - 1;
        while (low < high)
        {
            var (middle, compare) = FindMiddleAbove(low, high, target, data, comparer);

            if (compare == 0)
                return middle;

            // target < value
            if (compare < 0)
                high = Math.Max(low, middle - 1);

            // target > value
            if (compare > 0)
                low = Math.Min(high, middle + 1);
        }

        // The final index might point to an element greater than the lookup
        // (e.g. { 1, 2 } with lookup 1.5). The data should be ascending,
        // so just go in the expected order.
        return FindLastNotGreaterDownFrom(low, target, data, comparer);
    }

    private static (int Middle, int Comparison) FindMiddleAbove(int low, int high, ScalarValue target, Array data, IComparer<ScalarValue> comparer)
    {
        var initial = (low + high) / 2;
        var middle = initial;
        while (middle <= high)
        {
            if (data[middle, 0].HaveSameType(target))
                return (middle, comparer.Compare(target, data[middle, 0]));

            middle++;
        }

        // There is nothing left in the higher half. Target must be in the lower half.
        return (initial, -1);
    }

    private static int FindLastNotGreaterDownFrom(int start, ScalarValue target, Array data, IComparer<ScalarValue> comparer)
    {
        for (var i = start; i >= 0; --i)
        {
            if (!data[i, 0].HaveSameType(target))
                continue;

            var compare = comparer.Compare(data[i, 0], target);
            if (compare <= 0) // data[i] <= target
                return i;
        }

        return -1;
    }

    private static AnyValue Row(CalcContext ctx, Span<AnyValue> p)
    {
        if (p.Length == 0)
            return FormulaLines(ctx, columns: false);

        if (!p[0].TryPickArea(out var area, out var error))
            return error;

        var firstRow = area.FirstAddress.RowNumber;
        var lastRow = area.LastAddress.RowNumber;
        if (firstRow == lastRow)
            return firstRow;

        var span = lastRow - firstRow + 1;
        var array = new ScalarValue[span, 1];
        for (var row = firstRow; row <= lastRow; row++)
            array[row - firstRow, 0] = row;

        return new ConstArray(array);
    }

    private static AnyValue Rows(CalcContext _, AnyValue value)
    {
        return RowsOrColumns(value, true);
    }

    /// <summary>
    /// A single value is itself, except that a blank or missing one is 0, the value a cell would
    /// show. An element of an array stays blank (#1340).
    /// </summary>
    private static AnyValue Transpose(CalcContext ctx, AnyValue value)
    {
        if (value.TryPickSingleOrMultiValue(out var single, out var multi, ctx))
            return single.IsBlank ? 0 : single.ToAnyValue();

        return ArrayOfReferences.Transpose(multi!);
    }

    private static AnyValue Vlookup(CalcContext ctx, ScalarValue lookupValue, AnyValue rangeValue, double columnNumber, bool approximateSearchFlag)
    {
        if (!NormalizeLookupValue(lookupValue).TryPickT0(out lookupValue, out var lookupError))
            return lookupError;

        if (!ResolveRangeToArray(rangeValue, ctx).TryPickT0(out var array, out var rangeError))
            return rangeError;

        var columnIdx = (int)Math.Truncate(columnNumber) - 1;
        if (columnIdx < 0)
            return XLError.IncompatibleValue;

        var row = approximateSearchFlag
            ? MatchAscending(lookupValue, array, ScalarValueComparer.SortIgnoreCase)
            : ExactSearchRow(array, lookupValue);
        if (row == -1)
            return XLError.NoValueAvailable;

        if (columnIdx >= array.Width)
            return XLError.CellReference;

        return array[row, columnIdx].ToAnyValue();
    }

    /// <summary>
    /// Validate and normalize a lookup value for HLOOKUP/VLOOKUP.
    /// Blank is converted to 0, errors are propagated, and text longer than 255 is rejected.
    /// </summary>
    private static OneOf<ScalarValue, XLError> NormalizeLookupValue(ScalarValue lookupValue)
    {
        if (lookupValue.IsError)
            return lookupValue.GetError();

        // Only the lookup value is converted to 0, not values in the range
        if (lookupValue.IsBlank)
            return (ScalarValue)0;

        if (lookupValue.TryPickText(out var lookupText, out _) && lookupText!.Length > 255)
            return XLError.IncompatibleValue;

        return lookupValue;
    }

    /// <summary>
    /// Resolve a range value to an <see cref="Array"/> for HLOOKUP/VLOOKUP.
    /// </summary>
    private static OneOf<Array, XLError> ResolveRangeToArray(AnyValue rangeValue, CalcContext ctx)
    {
        // A table that is neither a reference nor an array is read as a number and never searched:
        // HLOOKUP(2,"5",2) is #N/A, HLOOKUP(2,"x",2) is #VALUE!.
        if (rangeValue.TryPickScalar(out var scalar, out var range))
            return scalar.ToNumber(ctx).TryPickT0(out _, out var tableError) ? XLError.NoValueAvailable : tableError;

        if (!range.TryPickT0(out var array, out var reference))
        {
            if (reference.AreaCount > 1)
                return XLError.NoValueAvailable;

            array = new ReferenceArray(reference[0], ctx);
        }

        return array;
    }

    /// <summary>
    /// Linear exact search across the first row of an array. Returns the column index or -1.
    /// Supports wildcards (<c>*</c>, <c>?</c>, <c>~</c>) when the lookup value is text.
    /// </summary>
    private static int ExactSearchColumn(Array array, ScalarValue lookupValue)
    {
        return ExactSearchFirstLine(array, lookupValue, horizontal: true);
    }

    /// <summary>
    /// Linear exact search down the first column of an array. Returns the row index or -1.
    /// Supports wildcards (<c>*</c>, <c>?</c>, <c>~</c>) when the lookup value is text.
    /// </summary>
    private static int ExactSearchRow(Array array, ScalarValue lookupValue)
    {
        return ExactSearchFirstLine(array, lookupValue, horizontal: false);
    }

    /// <summary>
    /// Linear exact search along the first row (<paramref name="horizontal"/>) or the first
    /// column of an array. Returns the index of the first match or -1.
    /// </summary>
    private static int ExactSearchFirstLine(Array array, ScalarValue lookupValue, bool horizontal)
    {
        var length = horizontal ? array.Width : array.Height;
        if (lookupValue.TryPickText(out var lookupText, out _) && ContainsWildcardChars(lookupText!))
            return WildcardSearchFirstLine(array, new Wildcard(lookupText!), length, horizontal);

        for (var index = 0; index < length; index++)
        {
            var currentValue = FirstLineValue(array, index, horizontal);
            var comparison = ScalarValueComparer.SortIgnoreCase.Compare(currentValue, lookupValue);
            if (comparison == 0)
                return index;
        }

        return -1;
    }

    private static int WildcardSearchFirstLine(Array array, in Wildcard wildcard, int length, bool horizontal)
    {
        for (var index = 0; index < length; index++)
        {
            var currentValue = FirstLineValue(array, index, horizontal);
            if (currentValue.TryPickText(out var cellText, out _) && wildcard.Matches(cellText!.AsSpan()))
                return index;
        }

        return -1;
    }

    private static ScalarValue FirstLineValue(Array array, int index, bool horizontal)
    {
        return horizontal ? array[0, index] : array[index, 0];
    }

    /// <summary>
    /// Returns <c>true</c> if the text contains wildcard syntax: unescaped <c>*</c> or <c>?</c>,
    /// or <c>~</c> escape sequences (<c>~*</c>, <c>~?</c>, <c>~~</c>).
    /// </summary>
    private static bool ContainsWildcardChars(string text)
    {
        for (var i = 0; i < text.Length; i++)
        {
            var c = text[i];
            switch (c)
            {
                case '*' or '?':
                    return true;
                case '~' when i + 1 < text.Length:
                    {
                        var next = text[i + 1];
                        if (next is '*' or '?' or '~')
                            return true;
                        break;
                    }
            }
        }

        return false;
    }

    /// <summary>
    /// Resolve the data argument for the INDEX function into either a range address or an array.
    /// </summary>
    private static OneOf<OneOf<XLRangeAddress, Array>, XLError> ResolveIndexData(AnyValue value, int areaNumber)
    {
        if (value.TryPickScalar(out var scalar, out var collection))
        {
            if (scalar.IsBlank)
                return XLError.IncompatibleValue;

            return (OneOf<XLRangeAddress, Array>)new ScalarArray(scalar, 1, 1);
        }

        if (collection.TryPickT0(out var valueArray, out var reference))
            return (OneOf<XLRangeAddress, Array>)valueArray;

        if (areaNumber > reference.AreaCount)
            return XLError.CellReference;

        return (OneOf<XLRangeAddress, Array>)reference[areaNumber - 1];
    }

    /// <summary>
    /// Determine row and column numbers from the INDEX parameter list, given the data dimensions.
    /// </summary>
    private static (int RowNumber, int ColNumber) ResolveIndexNumbers(List<int> p, int height)
    {
        var rowNumber = 0;
        var colNumber = 0;
        if (p.Count == 1)
        {
            // One index into one row picks an element of it, which is a value: TYPE(INDEX({1,2},1))
            // is 1 in Excel. Into one column it picks a row, an array of one element:
            // TYPE(INDEX({1;2},1)) is 64.
            if (height == 1)
                (rowNumber, colNumber) = (1, p[0]);
            else
                rowNumber = p[0];
        }

        if (p.Count >= 2)
        {
            rowNumber = p[0];
            colNumber = p[1];
        }

        return (rowNumber, colNumber);
    }

    private static AnyValue RowsOrColumns(AnyValue value, bool rows)
    {
        if (value.TryPickArea(out var area, out _))
            return rows ? area.RowSpan : area.ColumnSpan;

        if (value.TryPickArray(out var array))
            return rows ? array!.Height : array!.Width;

        if (value.TryPickError(out var error))
            return error;

        if (value.IsLogical || value.IsNumber || value.IsText)
            return 1;

        if (value.IsBlank)
            return XLError.IncompatibleValue;

        // Only thing left, if reference has multiple areas
        return XLError.CellReference;
    }

    private static AnyValue Offset(CalcContext ctx, Span<AnyValue> p)
    {
        if (!p[0].TryPickReference(out var reference, out var error))
            return error;

        if (!p[1].TryReduceToNumber(ctx, out var rows, out error)
            || !p[2].TryReduceToNumber(ctx, out var columns, out error)
            || !TryReadSize(ctx, p, 3, out var height, out error)
            || !TryReadSize(ctx, p, 4, out var width, out error))
            return error;

        if (reference!.AreaCount > 1)
            return XLError.IncompatibleValue;

        var area = reference[0];
        var top = area.FirstAddress.RowNumber + Math.Truncate(rows);
        var left = area.FirstAddress.ColumnNumber + Math.Truncate(columns);
        if (!TrySpan(top, height ?? area.RowSpan, XLHelper.MaxRowNumber, out var firstRow, out var lastRow)
            || !TrySpan(left, width ?? area.ColumnSpan, XLHelper.MaxColumnNumber, out var firstColumn, out var lastColumn))
            return XLError.CellReference;

        return new Reference(new XLRangeAddress(
            new XLAddress(area.Sheet, firstRow, firstColumn, true, true),
            new XLAddress(area.Sheet, lastRow, lastColumn, true, true)));
    }

    /// <summary>
    /// The height or width of OFFSET, null when it is left out, so the size of the reference applies.
    /// </summary>
    private static bool TryReadSize(CalcContext ctx, Span<AnyValue> p, int index, out double? size, out XLError error)
    {
        size = null;
        error = default;
        if (index >= p.Length || p[index].IsMissing)
            return true;

        if (!p[index].TryReduceToNumber(ctx, out var number, out error))
            return false;

        size = number;
        return true;
    }

    /// <summary>
    /// The rows or columns <paramref name="size"/> covers from <paramref name="start"/>, inside the sheet.
    /// Excel truncates the size toward zero but takes its sign from the number before that, and ends
    /// a positive size one short of start + size and a negative one one past it. So a height of 0.5
    /// covers the row and the one above, and -0.5 the row and the one below.
    /// </summary>
    private static bool TrySpan(double start, double size, int max, out int first, out int last)
    {
        first = 0;
        last = 0;
        if (size is 0)
            return false;

        var end = start + Math.Truncate(size) + (size > 0 ? -1 : 1);
        var low = Math.Min(start, end);
        var high = Math.Max(start, end);
        if (low < 1 || high > max)
            return false;

        first = (int)low;
        last = (int)high;
        return true;
    }

    private static AnyValue Indirect(CalcContext ctx, Span<AnyValue> p)
    {
        var refTextResult = ToText(p[0], ctx);
        if (!refTextResult.TryPickT0(out var refText, out var textError))
            return textError;

        // Optional second arg: TRUE = A1 style (default), FALSE = R1C1 style
        var isA1 = true;
        if (p.Length > 1 && !p[1].IsBlank)
        {
            var a1Result = CoerceToLogical(p[1], ctx);
            if (!a1Result.TryPickT0(out isA1, out var a1Error))
                return a1Error;
        }

        if (string.IsNullOrEmpty(refText))
            return XLError.CellReference;

        // Handle sheet prefix: "Sheet1!A1" or "'Sheet Name'!A1"
        var worksheet = ctx.Worksheet;
        var addressText = refText;

        var bangIndex = refText.LastIndexOf('!');
        if (bangIndex >= 0)
        {
            // Unescape once, then look the sheet up by the name it has: TryGetWorksheet would
            // unescape again and turn a sheet named O''Kelly into O'Kelly.
            var sheetName = refText[..bangIndex].UnescapeSheetName();
            addressText = refText[(bangIndex + 1)..];
            if (!ctx.Workbook.WorksheetsInternal.TryGetWorksheetByRawName(sheetName, out worksheet))
                return XLError.CellReference;
        }

        addressText = DropWhitespaceAfterTokens(addressText, followsSheet: bangIndex >= 0);
        return isA1
            ? TryParseA1Reference(ctx, worksheet, addressText)
            : TryParseR1C1Reference(worksheet, addressText);
    }

    /// <summary>
    /// Excel reads INDIRECT's text as formula syntax, where spaces and line feeds may follow a
    /// token. Drops them at the end, on both sides of the first ':', and at the start when the text
    /// followed a '!'. Leading whitespace of the whole text, and any other whitespace character,
    /// stays, as Excel gives <c>#REF!</c> for those (#820).
    /// </summary>
    private static string DropWhitespaceAfterTokens(string addressText, bool followsSheet)
    {
        const string tokenWhitespace = " \n";
        var span = addressText.AsSpan().TrimEnd(tokenWhitespace);
        if (followsSheet)
            span = span.TrimStart(tokenWhitespace);

        var colon = span.IndexOf(':');
        if (colon >= 0)
        {
            var first = span[..colon].TrimEnd(tokenWhitespace);
            var second = span[(colon + 1)..].TrimStart(tokenWhitespace);
            if (first.Length + 1 + second.Length != addressText.Length)
                return string.Concat(first, ":", second);
        }

        return span.Length == addressText.Length ? addressText : span.ToString();
    }

    private static AnyValue TryParseA1Reference(CalcContext ctx, XLWorksheet? worksheet, string addressText)
    {
        if (!XLHelper.IsValidA1Address(addressText) && !XLHelper.IsValidRangeAddress(addressText))
            return TryResolveDefinedName(ctx, worksheet, addressText);

        try
        {
            var rangeAddress = new XLRangeAddress(worksheet, addressText);
            if (!XLHelper.IsValidRangeAddress(rangeAddress))
                return XLError.CellReference;

            return new Reference(rangeAddress.Normalize());
        }
        catch (Exception ex) when (ex is FormatException or ArgumentException or OverflowException)
        {
            // The checks above admit only address-shaped text, which can still name a cell that does
            // not exist - XLAddress.Create reads the row with int.Parse.
            return XLError.CellReference;
        }
    }

    private static AnyValue TryParseR1C1Reference(XLWorksheet? worksheet, string addressText)
    {
        // Support single cell (R1C1) and range (R1C1:R5C3)
        var parts = addressText.Split(':');
        if (parts.Length > 2)
            return XLError.CellReference;

        if (!TryParseAbsoluteR1C1Cell(parts[0], out var firstRow, out var firstCol))
            return XLError.CellReference;

        int lastRow, lastCol;
        if (parts.Length == 2)
        {
            if (!TryParseAbsoluteR1C1Cell(parts[1], out lastRow, out lastCol))
                return XLError.CellReference;
        }
        else
        {
            lastRow = firstRow;
            lastCol = firstCol;
        }

        if (!IsWithinSheetBounds(firstRow, firstCol) || !IsWithinSheetBounds(lastRow, lastCol))
            return XLError.CellReference;

        var firstAddress = new XLAddress(worksheet, firstRow, firstCol, true, true);
        var lastAddress = new XLAddress(lastRow, lastCol, true, true);
        var rangeAddress = new XLRangeAddress(firstAddress, lastAddress);
        return new Reference(rangeAddress.Normalize());
    }

    private static bool TryParseAbsoluteR1C1Cell(string text, out int row, out int column)
    {
        // A scan, not a regex. This was '^R(\d+)C(\d+)$' with a 150 ms timeout, and the timeout is
        // wall-clock time: a thread descheduled or paused by GC mid-match threw
        // RegexMatchTimeoutException out of the cell's value, whatever the text (#818).
        // The regex's '\d' also matched non-ASCII digits, which int.TryParse then rejected, so
        // ASCII digits alone give the same result. Its '$' matched before a final line feed too;
        // trailing whitespace is now dropped before this, by DropWhitespaceAfterTokens (#820).
        // Each number is checked to be ASCII digits before int.TryParse reads it. NumberStyles.None
        // rejects a sign and whitespace, but int.TryParse still ignores trailing NULs, so 'R1C1\0'
        // would resolve where the regex gave #REF!. XLHelper.IsValidRow avoids it for the same reason.
        row = 0;
        column = 0;
        var span = text.AsSpan();
        if (span.Length == 0 || span[0] is not ('R' or 'r'))
            return false;

        var columnLetter = span.IndexOfAny('C', 'c');
        if (columnLetter < 0)
            return false;

        var rowDigits = span[1..columnLetter];
        var columnDigits = span[(columnLetter + 1)..];
        if (rowDigits.IsEmpty || rowDigits.ContainsAnyExceptInRange('0', '9')
            || columnDigits.IsEmpty || columnDigits.ContainsAnyExceptInRange('0', '9')
            || !int.TryParse(rowDigits, NumberStyles.None, CultureInfo.InvariantCulture, out row)
            || !int.TryParse(columnDigits, NumberStyles.None, CultureInfo.InvariantCulture, out column))
        {
            row = 0;
            column = 0;
            return false;
        }

        return true;
    }

    private static bool IsWithinSheetBounds(int row, int column)
    {
        return row >= 1 && column >= 1
            && row <= XLHelper.MaxRowNumber && column <= XLHelper.MaxColumnNumber;
    }

    private static AnyValue TryResolveDefinedName(CalcContext ctx, XLWorksheet? worksheet, string name)
    {
        // Resolve in the target worksheet's scope first, then workbook-level
        var ws = worksheet ?? ctx.Worksheet;
        if (ws.DefinedNames.TryGetValue(name, out var sheetDefinedName))
            return EvaluateDefinedName(ctx, sheetDefinedName);

        if (ctx.Workbook.DefinedNamesInternal.TryGetValue(name, out var bookDefinedName))
            return EvaluateDefinedName(ctx, bookDefinedName);

        return XLError.CellReference;
    }

    // A defined name holds formula text, which has no leading '='.
    private static AnyValue EvaluateDefinedName(CalcContext ctx, IXLDefinedName definedName)
        => ctx.CalcEngine.EvaluateName(definedName.RefersTo, ctx);

    private static AnyValue Address(CalcContext ctx, Span<AnyValue> p)
    {
        if (!p[0].TryReduceToNumber(ctx, out var rowNumber, out var rowError))
            return rowError;
        if (!p[1].TryReduceToNumber(ctx, out var columnNumber, out var columnError))
            return columnError;

        if (!TryReadAddressOptions(ctx, p, out var absNumber, out var isA1, out var sheetName, out var optionError))
            return optionError;

        rowNumber = Math.Truncate(rowNumber);
        columnNumber = Math.Truncate(columnNumber);
        absNumber = Math.Truncate(absNumber);
        if (rowNumber < 1 || rowNumber > XLHelper.MaxRowNumber
            || columnNumber < 1 || columnNumber > XLHelper.MaxColumnNumber
            || absNumber < 1 || absNumber > 4)
            return XLError.IncompatibleValue;

        var cell = FormatAddressCell((int)rowNumber, (int)columnNumber, absNumber, isA1);
        return sheetName is null ? cell : string.Concat(sheetName.EscapeSheetName(), "!", cell);
    }

    /// <summary>
    /// Reads the optional <c>abs_num</c>, <c>a1</c> and <c>sheet_text</c> arguments of ADDRESS, in that
    /// order, so the first one that is an error decides the result.
    /// </summary>
    private static bool TryReadAddressOptions(CalcContext ctx, Span<AnyValue> p, out double absNumber, out bool isA1,
        out string? sheetName, out XLError error)
    {
        absNumber = 1d;
        isA1 = true;
        sheetName = null;
        error = default;

        if (p.Length > 2 && !p[2].IsBlank && !p[2].TryReduceToNumber(ctx, out absNumber, out error))
            return false;

        if (p.Length > 3 && !p[3].IsBlank && !CoerceToLogical(p[3], ctx).TryPickT0(out isA1, out error))
            return false;

        return !(p.Length > 4 && !p[4].IsBlank && !ToText(p[4], ctx).TryPickT0(out sheetName, out error));
    }

    private static string FormatAddressCell(int row, int column, double absNumber, bool isA1)
    {
        var rowIsAbsolute = absNumber is 1 or 2;
        var columnIsAbsolute = absNumber is 1 or 3;

        if (isA1)
        {
            return string.Concat(
                columnIsAbsolute ? "$" : "",
                XLHelper.GetColumnLetterFromNumber(column),
                rowIsAbsolute ? "$" : "",
                row.ToString(CultureInfo.InvariantCulture));
        }

        return string.Concat(
            rowIsAbsolute ? $"R{row}" : $"R[{row}]",
            columnIsAbsolute ? $"C{column}" : $"C[{column}]");
    }

    /// <summary>
    /// <c>CHOOSE(index_num, value1, [value2], ...)</c>. The chosen argument is returned as it came, so
    /// a reference stays a reference and <c>SUM(CHOOSE(2,A1:A2,B1:B2))</c> reads the range.
    /// </summary>
    private static AnyValue Choose(CalcContext ctx, Span<AnyValue> p)
    {
        if (!p[0].TryPickScalar(out _, out var indexCollection))
        {
            if (indexCollection.TryPickT0(out var indexArray, out var indexReference))
            {
                if (indexArray.Width > 1 || indexArray.Height > 1)
                    return ChooseEach(ctx, indexArray, p[1..]);
            }
            else if (ctx.IsArrayCalculation && indexReference.AreaCount == 1 && indexReference[0].NumberOfCells > 1)
            {
                return ChooseEach(ctx, new ReferenceArray(indexReference[0], ctx), p[1..]);
            }
        }

        if (!p[0].TryReduceToNumber(ctx, out var indexNumber, out var indexError))
            return indexError;

        indexNumber = Math.Truncate(indexNumber);
        if (indexNumber < 1 || indexNumber >= p.Length)
            return XLError.IncompatibleValue;

        return p[(int)indexNumber];
    }

    /// <summary>
    /// CHOOSE with an array index chooses for each element, so <c>CHOOSE({1,2},A1:A9,B1:B9)</c> is
    /// the two columns side by side. A dimension of 1 is repeated, as in array arithmetic, and an
    /// element past the end of a smaller argument is #N/A.
    /// </summary>
    private static AnyValue ChooseEach(CalcContext ctx, Array index, Span<AnyValue> values)
    {
        var count = values.Length;
        return ChosenArray.Of(ctx, index, values, indexValue =>
        {
            if (!indexValue.ToNumber(ctx).TryPickT0(out var number, out var error))
                return error;

            number = Math.Truncate(number);
            if (number < 1 || number > count)
                return XLError.IncompatibleValue;

            return (int)number - 1;
        });
    }

    /// <summary>
    /// <c>LOOKUP(lookup_value, lookup_vector, [result_vector])</c> and the array form
    /// <c>LOOKUP(lookup_value, array)</c>. Both find the last value not greater than the lookup value
    /// by the binary search VLOOKUP uses for an approximate match. The array form searches the first
    /// row of a wide array and the first column of a tall or square one, and returns from the last
    /// column or row.
    /// </summary>
    private static AnyValue LookupVectorOrArray(CalcContext ctx, Span<AnyValue> p)
    {
        if (!p[0].TryReduceToScalar(ctx, out var lookupArgument, out var argumentError))
            return argumentError;

        if (!NormalizeLookupValue(lookupArgument).TryPickT0(out var lookupValue, out var lookupError))
            return lookupError;

        if (!ResolveLookupVector(p[1], ctx).TryPickT0(out var array, out var rangeError))
            return rangeError;

        if (p.Length == 2)
            return LookupInArray(lookupValue, array);

        if (array.Height != 1 && array.Width != 1)
            return XLError.NoValueAvailable;

        if (!ResolveLookupVector(p[2], ctx).TryPickT0(out var result, out var resultError))
            return resultError;

        var index = MatchAscending(lookupValue, array.Height == 1 ? new TransposedArray(array) : array, ScalarValueComparer.SortIgnoreCase);
        if (index == -1)
            return XLError.NoValueAvailable;

        var resultLength = result.Height * result.Width;
        if (result.Height != 1 && result.Width != 1 || index >= resultLength)
            return XLError.NoValueAvailable;

        return (result.Height == 1 ? result[0, index] : result[index, 0]).ToAnyValue();
    }

    /// <summary>
    /// Unlike the table of VLOOKUP, a single value is a vector of one, in a legacy formula too:
    /// LOOKUP(5,5,7) is 7 and LOOKUP(5,"a") is #N/A. An error is returned before any search:
    /// LOOKUP(5,6,1/0) is #DIV/0!. A missing value is #VALUE!, as in LOOKUP(1,1,IF(TRUE,,1)).
    /// </summary>
    private static OneOf<Array, XLError> ResolveLookupVector(AnyValue value, CalcContext ctx)
    {
        if (value.IsMissing)
            return XLError.IncompatibleValue;

        if (!value.TryPickScalar(out var scalar, out _))
            return ResolveRangeToArray(value, ctx);

        return scalar.TryPickError(out var error) ? error : new ScalarArray(scalar, 1, 1);
    }

    /// <summary>The array form of LOOKUP: search the first row or column, return from the last.</summary>
    private static AnyValue LookupInArray(ScalarValue lookupValue, Array array)
    {
        var isWide = array.Width > array.Height;
        var found = MatchAscending(lookupValue, isWide ? new TransposedArray(array) : array, ScalarValueComparer.SortIgnoreCase);
        if (found == -1)
            return XLError.NoValueAvailable;

        return (isWide ? array[array.Height - 1, found] : array[found, array.Width - 1]).ToAnyValue();
    }
}
