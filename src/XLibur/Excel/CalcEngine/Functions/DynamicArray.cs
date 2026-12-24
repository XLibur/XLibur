using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Diagnostics;
using System.Diagnostics.CodeAnalysis;
using System.Linq;
using System.Text.RegularExpressions;
using XLibur.Excel.CalcEngine.Functions;

namespace XLibur.Excel.CalcEngine;

/// <summary>
/// Modern dynamic-array worksheet functions (SEQUENCE, UNIQUE, SORT, SORTBY, FILTER, XLOOKUP,
/// XMATCH). They are registered as <see cref="FunctionFlags.ReturnsArray"/> so the array-formula
/// engine (see <c>FunctionDefinition.CallAsArray</c>) uses their whole array output. A parameter that
/// takes a single value, such as the size of SEQUENCE or the lookup value of XLOOKUP, is marked, and
/// the engine calls the function once for each element of an array given there (#1270). In a plain
/// (non-array) formula the result collapses to its top-left element, matching Excel's implicit-
/// intersection behaviour for pre-spill hosts; entered as an array formula the full result is
/// written across the range. Actual grid <em>spilling</em> is a separate, later piece of work.
/// </summary>
internal static class DynamicArray
{
    /// <summary>
    /// The error of a dynamic-array function that would produce nothing at all: every row
    /// dropped, every value ignored or filtered out.
    /// </summary>
    private const XLError EmptyResult = XLError.Calc;

    private const FunctionFlags Spilling = FunctionFlags.Range | FunctionFlags.ReturnsArray;

    private const FunctionFlags Slicing = Spilling | FunctionFlags.NoReferenceWhenLifted;

    private const FunctionFlags ReadingArraysOnce = Spilling | FunctionFlags.ReadsArraysOnce;

    /// <summary>The sort_order parameters of SORTBY, every second one after the first by_array.</summary>
    private static readonly int[] SortOrderParams = Enumerable.Range(1, 127).Select(static i => 2 * i).ToArray();

    /// <summary>
    /// How long one match mode 3 lookup may run over the whole lookup array. The pattern comes from
    /// the workbook, so it is bounded. A timeout is wall-clock time, so it is long enough that a
    /// thread paused mid-match does not reach it (#817).
    /// </summary>
    internal static TimeSpan RegexBudget { get; set; } = TimeSpan.FromSeconds(1);

    /// <summary>
    /// The regular expressions built for match mode 3, by PCRE2 pattern. A translated pattern can
    /// be tens of kilobytes, since <c>\b</c> spells out every word character, so a workbook that
    /// repeats a lookup builds it once.
    /// </summary>
    private static readonly ConcurrentDictionary<(string Pattern, TimeSpan Budget), Regex> Regexes = new();

    private const int RegexCacheSize = 64;

    public static void Register(FunctionRegistry ce)
    {
        ce.RegisterFunction("CHOOSECOLS", 2, 255, ChooseCols, Spilling, AllowRange.All); // Returns the specified columns from an array
        ce.RegisterFunction("CHOOSEROWS", 2, 255, ChooseRows, Spilling, AllowRange.All); // Returns the specified rows from an array
        ce.RegisterFunction("DROP", 2, 3, Drop, Slicing, AllowRange.Except, 1, 2); // Drops rows or columns from the start or end of an array
        ce.RegisterFunction("EXPAND", 2, 4, Expand, Spilling, AllowRange.Except, 1, 2); // Expands an array to the given dimensions
        ce.RegisterFunction("FILTER", 2, 3, Filter, Spilling, AllowRange.All); // Filters a range or array based on criteria
        ce.RegisterFunction("HSTACK", 1, 255, HStack, Spilling, AllowRange.All); // Appends arrays side by side
        ce.RegisterFunction("SEQUENCE", 1, 4, Sequence, FunctionFlags.ReturnsArray, AllowRange.None); // Generates a list of sequential numbers
        ce.RegisterFunction("SORT", 1, 4, Sort, ReadingArraysOnce, AllowRange.Except, 3); // Sorts the contents of a range or array
        ce.RegisterFunction("SORTBY", 2, 255, SortBy, ReadingArraysOnce, AllowRange.Except, SortOrderParams); // Sorts a range or array based on the values in a corresponding range or array
        ce.RegisterFunction("TAKE", 2, 3, Take, Slicing, AllowRange.Except, 1, 2); // Takes rows or columns from the start or end of an array
        ce.RegisterFunction("TOCOL", 1, 3, ToCol, Spilling, AllowRange.Except, 1, 2); // Returns the array as one column
        ce.RegisterFunction("TOROW", 1, 3, ToRow, Spilling, AllowRange.Except, 1, 2); // Returns the array as one row
        ce.RegisterFunction("UNIQUE", 1, 3, Unique, ReadingArraysOnce, AllowRange.Except, 1, 2); // Returns the distinct values from a range or array
        ce.RegisterFunction("VSTACK", 1, 255, VStack, Spilling, AllowRange.All); // Appends arrays one below another
        ce.RegisterFunction("WRAPCOLS", 2, 3, WrapCols, Spilling, AllowRange.Except, 1, 2); // Wraps a vector into columns of a given length
        ce.RegisterFunction("WRAPROWS", 2, 3, WrapRows, Spilling, AllowRange.Except, 1, 2); // Wraps a vector into rows of a given length
        ce.RegisterFunction("XLOOKUP", 3, 6, XLookup, Spilling | FunctionFlags.ReturnsMissing | FunctionFlags.ReducesLiftedElement, AllowRange.Except, 0, 4, 5); // Searches a range or array and returns the matching item(s)
        ce.RegisterFunction("XMATCH", 2, 4, XMatch, FunctionFlags.Range, AllowRange.Except, 0, 2, 3); // Returns the relative position of an item in a range or array
    }

    /// <summary>
    /// Read an argument the function takes as an array. Excel reads a single value there as an
    /// array of one, so TAKE(5,1) is 5, but a single error is the result: VSTACK(1,NA()) is #N/A
    /// where VSTACK(1,{#N/A}) stacks it. A blank value is 0, as an array holds no blank:
    /// ISBLANK(HSTACK(IFERROR(A5,0),{1})) is FALSE for an empty A5. A missing value is #VALUE!, as in
    /// TAKE(,1). SORT, SORTBY, UNIQUE and EXPAND <paramref name="keepBlank"/>: they read a missing value
    /// as a blank (#1319), and ISBLANK(SORT(IFERROR(A5,0),{1})) is TRUE.
    /// A reference of several areas is <paramref name="multiAreaError"/>, which is #REF! for
    /// CHOOSECOLS, CHOOSEROWS and FILTER (#1335).
    /// </summary>
    private static bool TryPickArrayArg(this in AnyValue value, CalcContext ctx, [NotNullWhen(true)] out Array? array, out XLError error,
        bool keepBlank = false, XLError multiAreaError = XLError.IncompatibleValue)
    {
        array = null;
        error = XLError.IncompatibleValue;
        if (value.IsMissing && !keepBlank)
            return false;

        if (value.TryPickScalar(out var scalar, out _))
        {
            if (scalar.TryPickError(out error))
                return false;

            array = new ScalarArray(scalar.IsBlank && !keepBlank ? 0 : scalar, 1, 1);
            return true;
        }

        if (!value.TryPickCollectionArray(out var collection, ctx))
        {
            if (value.IsReference)
                error = multiAreaError;

            return false;
        }

        array = collection!;
        return true;
    }

    /// <summary>
    /// Read an argument of VSTACK, HSTACK, TOCOL or TOROW into <paramref name="arrays"/>. Each area
    /// of a reference of several areas is its own array, so VSTACK((A1,B1)) is VSTACK(A1,B1) (#1335).
    /// </summary>
    private static bool TryAddArrayArgs(this in AnyValue value, CalcContext ctx, List<Array> arrays, out XLError error)
    {
        if (value.TryPickReference(out var reference, out _) && reference!.AreaCount > 1)
        {
            for (var i = 0; i < reference.AreaCount; i++)
                arrays.Add(new ReferenceArray(reference[i], ctx));

            error = default;
            return true;
        }

        if (!value.TryPickArrayArg(ctx, out var array, out error))
            return false;

        arrays.Add(array);
        return true;
    }

    #region Stacking

    private static AnyValue VStack(CalcContext ctx, Span<AnyValue> args)
        => Stack(ctx, args, vertically: true);

    private static AnyValue HStack(CalcContext ctx, Span<AnyValue> args)
        => Stack(ctx, args, vertically: false);

    /// <summary>
    /// Append the arguments along one axis. The other axis grows to the widest (or tallest)
    /// argument, and the arguments that fall short are padded with <c>#N/A</c>.
    /// </summary>
    private static AnyValue Stack(CalcContext ctx, Span<AnyValue> args, bool vertically)
    {
        var parts = new List<Array>(args.Length);
        foreach (var arg in args)
        {
            if (!arg.TryAddArrayArgs(ctx, parts, out var error))
                return error;
        }

        if (!vertically)
            parts = parts.ConvertAll(ArrayOfReferences.Transpose);

        var width = 0;
        long height = 0;
        foreach (var part in parts)
        {
            width = Math.Max(width, part.Width);
            height += part.Height;
        }

        if (IsPastAxisLimit(height, width) || Array.IsTooLarge((int)height, width))
            return XLError.NumberInvalid;

        var data = new ElementCopy((int)height, width, parts.Exists(static part => part is ArrayOfReferences));
        var row = 0;
        foreach (var part in parts)
            row = CopyPaddedRows(part, data, row, width);

        return Orient(data.ToArray(), !vertically);
    }

    /// <summary>
    /// Copy the rows of <paramref name="part"/> into <paramref name="data"/> from
    /// <paramref name="firstRow"/>, padding columns past its width with <c>#N/A</c>. Returns the row
    /// after the last one written.
    /// </summary>
    private static int CopyPaddedRows(Array part, ElementCopy data, int firstRow, int width)
    {
        var row = firstRow;
        for (var y = 0; y < part.Height; y++, row++)
        {
            for (var x = 0; x < width; x++)
            {
                if (x < part.Width)
                    data.Copy(row, x, part, y, x);
                else
                    data.Set(row, x, XLError.NoValueAvailable);
            }
        }

        return row;
    }

    #endregion

    #region Flattening and wrapping

    private static AnyValue ToRow(CalcContext ctx, Span<AnyValue> args)
        => Flatten(ctx, args, intoRow: true);

    private static AnyValue ToCol(CalcContext ctx, Span<AnyValue> args)
        => Flatten(ctx, args, intoRow: false);

    /// <summary>
    /// TOROW/TOCOL(array, [ignore], [scan_by_column]) — read every value in scan order, optionally
    /// skipping blanks (1), errors (2) or both (3), and lay the result out along a single axis. The
    /// areas of a reference of several areas are read one after another.
    /// </summary>
    private static AnyValue Flatten(CalcContext ctx, Span<AnyValue> args, bool intoRow)
    {
        var arrays = new List<Array>(1);
        if (!args[0].TryAddArrayArgs(ctx, arrays, out var arrayError))
            return arrayError;

        if (!TryGetFlattenOptions(ctx, args, out var ignore, out var byColumn, out var optionError))
            return optionError;

        var skipBlanks = (ignore & 1) != 0;
        var skipErrors = (ignore & 2) != 0;

        var kept = new List<(Array Source, int Y, int X)>();
        foreach (var array in arrays)
        {
            // Scanning by column is the same walk over the transpose.
            var source = byColumn ? ArrayOfReferences.Transpose(array) : array;
            KeepValues(source, skipBlanks, skipErrors, kept);
        }

        if (kept.Count == 0)
            return EmptyResult;
        if (IsPastAxisLimit(kept.Count, 1))
            return XLError.NumberInvalid;

        // Build the column and let TOROW read it sideways, rather than branching per value.
        var data = new ElementCopy(kept.Count, 1, arrays.Exists(static array => array is ArrayOfReferences));
        for (var i = 0; i < kept.Count; i++)
            data.Copy(i, 0, kept[i].Source, kept[i].Y, kept[i].X);

        return Orient(data.ToArray(), intoRow);
    }

    /// <summary>
    /// Read the optional <c>ignore</c> and <c>scan_by_column</c> arguments of TOROW/TOCOL, in that
    /// order.
    /// </summary>
    private static bool TryGetFlattenOptions(CalcContext ctx, Span<AnyValue> args, out int ignore, out bool byColumn, out XLError error)
    {
        ignore = 0;
        byColumn = false;
        error = default;
        if (args.Length > 1 && !args[1].TryReduceToInt(ctx, 0, out ignore, out error))
            return false;

        if (ignore is < 0 or > 3)
        {
            error = XLError.IncompatibleValue;
            return false;
        }

        return args.Length <= 2 || args[2].TryReduceToLogical(ctx, out byColumn, out error);
    }

    /// <summary>
    /// Add the positions of the values of <paramref name="source"/> to <paramref name="kept"/> in
    /// scan order, less the skipped kinds. A reference is neither blank nor an error.
    /// </summary>
    private static void KeepValues(Array source, bool skipBlanks, bool skipErrors, List<(Array Source, int Y, int X)> kept)
    {
        for (var y = 0; y < source.Height; y++)
        {
            for (var x = 0; x < source.Width; x++)
            {
                if (!ArrayOfReferences.IsReferenceAt(source, y, x))
                {
                    var value = source[y, x];
                    if ((skipBlanks && value.IsBlank) || (skipErrors && value.IsError))
                        continue;
                }

                kept.Add((source, y, x));
            }
        }
    }

    private static AnyValue WrapRows(CalcContext ctx, Span<AnyValue> args)
        => Wrap(ctx, args, intoRows: true);

    private static AnyValue WrapCols(CalcContext ctx, Span<AnyValue> args)
        => Wrap(ctx, args, intoRows: false);

    /// <summary>
    /// WRAPROWS/WRAPCOLS(vector, wrap_count, [pad_with]) — cut a one-dimensional vector into pieces
    /// of <c>wrap_count</c> values. Only the last piece can be short, and it is padded.
    /// </summary>
    private static AnyValue Wrap(CalcContext ctx, Span<AnyValue> args, bool intoRows)
    {
        if (!args[0].TryPickArrayArg(ctx, out var array, out var arrayError))
            return arrayError;

        // The input has to be a vector; a rectangle has no unambiguous reading order to wrap. Excel
        // also rejects a single empty cell, though it wraps an array of one blank (#1336).
        if (array.Width != 1 && array.Height != 1)
            return XLError.IncompatibleValue;
        if (!args[0].IsArray && array is { Width: 1, Height: 1 } && array[0, 0].IsBlank)
            return XLError.IncompatibleValue;

        if (!args[1].TryReduceToNumber(ctx, out var wrapCount, out var wrapCountError))
            return wrapCountError;
        if (wrapCount is < 1 or >= PastInt32)
            return XLError.NumberInvalid;

        var padding = args.Length > 2 ? ScalarOf(ctx, args[2]) : XLError.NoValueAvailable;

        // Lay the pieces out as rows and let WRAPCOLS read them as columns, rather than branching
        // on the orientation for every value. A count past the vector gives one piece as long as
        // the vector: WRAPROWS({1,2,3},5) has 3 columns (#1368).
        var data = WrapIntoRows(array, Math.Min((int)wrapCount, array.Height * array.Width), padding);
        return Orient(data, !intoRows);
    }

    /// <summary>
    /// Cut the values of <paramref name="vector"/>, a row or a column, into rows of
    /// <paramref name="wrapCount"/>, padding the short last row with <paramref name="padding"/>.
    /// </summary>
    private static Array WrapIntoRows(Array vector, int wrapCount, ScalarValue padding)
    {
        var count = vector.Height * vector.Width;
        var pieces = (count + wrapCount - 1) / wrapCount;
        var data = new ElementCopy(pieces, wrapCount, vector is ArrayOfReferences);
        for (var piece = 0; piece < pieces; piece++)
        {
            for (var offset = 0; offset < wrapCount; offset++)
            {
                var index = piece * wrapCount + offset;
                if (index < count)
                    data.Copy(piece, offset, vector, index / vector.Width, index % vector.Width);
                else
                    data.Set(piece, offset, padding);
            }
        }

        return data.ToArray();
    }

    #endregion

    #region Selecting rows and columns

    private static AnyValue ChooseRows(CalcContext ctx, Span<AnyValue> args)
        => Choose(ctx, args, byRow: true);

    private static AnyValue ChooseCols(CalcContext ctx, Span<AnyValue> args)
        => Choose(ctx, args, byRow: false);

    /// <summary>
    /// CHOOSEROWS/CHOOSECOLS(array, num1, …) — pick lines out of the array in the order asked for,
    /// repeats included. A negative index counts back from the end.
    /// </summary>
    private static AnyValue Choose(CalcContext ctx, Span<AnyValue> args, bool byRow)
    {
        if (!args[0].TryPickArrayArg(ctx, out var array, out var arrayError, multiAreaError: XLError.CellReference))
            return arrayError;

        var source = byRow ? array : ArrayOfReferences.Transpose(array);
        var count = source.Height;

        var selected = new List<int>();
        for (var i = 1; i < args.Length; i++)
        {
            if (!TryAddChosenLines(ctx, args[i], count, selected, out var error))
                return error;
        }

        if (selected.Count == 0)
            return EmptyResult;

        return Orient(BuildRows(source, selected), !byRow);
    }

    /// <summary>
    /// Resolve one CHOOSEROWS/CHOOSECOLS index argument into zero-based line numbers and append them
    /// to <paramref name="selected"/>, stopping at the first index that is not valid.
    /// </summary>
    private static bool TryAddChosenLines(CalcContext ctx, in AnyValue arg, int count, List<int> selected, out XLError error)
    {
        // An argument is usually a single index, but Excel also accepts a whole array of them,
        // as in CHOOSEROWS(A1:C5, {1,3}).
        IEnumerable<ScalarValue> indices;
        if (arg.TryPickScalar(out var scalar, out _))
            indices = [scalar];
        else if (arg.TryPickCollectionArray(out var indexArray, ctx))
            indices = indexArray!;
        else
        {
            error = XLError.IncompatibleValue;
            return false;
        }

        foreach (var index in indices)
        {
            if (!TryResolveChosenLine(ctx, index, count, out var line, out error))
                return false;

            selected.Add(line);
        }

        error = default;
        return true;
    }

    /// <summary>Turn one CHOOSEROWS/CHOOSECOLS index into a zero-based line within <paramref name="count"/>.</summary>
    private static bool TryResolveChosenLine(CalcContext ctx, ScalarValue index, int count, out int line, out XLError error)
    {
        line = 0;
        if (!index.ToNumber(ctx).TryPickT0(out var number, out error))
            return false;

        var oneBased = (int)Math.Truncate(number);

        // A negative index counts back from the end: -1 is the last line.
        if (oneBased < 0)
            oneBased = count + oneBased + 1;

        if (oneBased < 1 || oneBased > count)
        {
            error = XLError.IncompatibleValue;
            return false;
        }

        line = oneBased - 1;
        return true;
    }

    #endregion

    #region Slicing and padding

    private static AnyValue Take(CalcContext ctx, Span<AnyValue> args)
        => Slice(ctx, args, dropping: false);

    private static AnyValue Drop(CalcContext ctx, Span<AnyValue> args)
        => Slice(ctx, args, dropping: true);

    /// <summary>
    /// TAKE/DROP(array, rows, [columns]) — keep (or discard) that many lines from the start of each
    /// axis, or from the end when the count is negative. An omitted count leaves the axis alone.
    /// What is left of a range is a reference, as in Excel: <c>ROW(DROP(A1:A3,1))</c> is 2, and a
    /// legacy formula intersects it with its cell.
    /// </summary>
    private static AnyValue Slice(CalcContext ctx, Span<AnyValue> args, bool dropping)
    {
        if (!args[0].TryPickArrayArg(ctx, out var array, out var arrayError))
            return arrayError;

        if (!TryOptionalIntArg(ctx, args, 1, out var rows, out var rowsError))
            return rowsError;
        if (!TryOptionalIntArg(ctx, args, 2, out var columns, out var columnsError))
            return columnsError;

        if (!TrySliceAxis(array.Height, rows, dropping, out var rowOffset, out var rowCount) ||
            !TrySliceAxis(array.Width, columns, dropping, out var columnOffset, out var columnCount))
        {
            return EmptyResult;
        }

        if (args[0].TryPickArea(out var area, out _))
            return Reference.Slice(area, rowOffset, rowCount, columnOffset, columnCount);

        if (rowOffset == 0 && rowCount == array.Height && columnOffset == 0 && columnCount == array.Width)
            return array;

        return ArrayOfReferences.Slice(array, rowOffset, rowCount, columnOffset, columnCount);
    }

    /// <summary>Resolve one axis of TAKE/DROP into an offset and a length, or false if nothing is left.</summary>
    private static bool TrySliceAxis(int length, int? count, bool dropping, out int offset, out int result)
    {
        offset = 0;
        result = length;
        if (count is null)
            return true;

        var requested = count.Value;
        var magnitude = Math.Min(Math.Abs(requested), length);

        // DROP(n) keeps what TAKE(-(length - n)) would; both directions collapse to "how many
        // lines survive, counted from which end".
        var kept = dropping ? length - magnitude : magnitude;
        if (kept <= 0)
            return false;

        var fromEnd = requested < 0 ? !dropping : dropping;
        offset = fromEnd ? length - kept : 0;
        result = kept;
        return true;
    }

    /// <summary>
    /// EXPAND(array, rows, [columns], [pad_with]) — grow the array to the given size, filling the
    /// new cells. Shrinking is not expansion, so a smaller size is rejected.
    /// </summary>
    private static AnyValue Expand(CalcContext ctx, Span<AnyValue> args)
    {
        if (!args[0].TryPickArrayArg(ctx, out var array, out var arrayError, keepBlank: true))
            return arrayError;

        if (!TryExpandSizeArg(ctx, args, 1, array.Height, out var height, out var rowsError))
            return rowsError;
        if (!TryExpandSizeArg(ctx, args, 2, array.Width, out var width, out var columnsError))
            return columnsError;

        var sizeError = CheckExpandSize(array, height, width);
        if (sizeError is not null)
            return sizeError.Value;

        ScalarValue padding = XLError.NoValueAvailable;
        if (args.Length > 3 && !args[3].TryReducePadding(ctx, out padding))
            return XLError.IncompatibleValue;

        return PadToSize(array, height, width, padding);
    }

    /// <summary>
    /// An EXPAND size, truncated, or <paramref name="current"/> when it is left out. One past the
    /// largest 32-bit integer is #VALUE!, where a smaller one too large is #NUM! (#1368). An empty
    /// cell is a size of 0, also as the element an array formula passes for it:
    /// <c>{=EXPAND(A1:A3,J9)}</c> is <c>#VALUE!</c>.
    /// </summary>
    private static bool TryExpandSizeArg(CalcContext ctx, Span<AnyValue> args, int index, int current, out int size, out XLError error)
    {
        size = current;
        error = default;
        if (!IsGiven(args, index))
            return true;

        if (!args[index].TryReduceToNumber(ctx, out var number, out error))
            return false;

        if (number >= PastInt32)
        {
            error = XLError.IncompatibleValue;
            return false;
        }

        size = (int)Math.Truncate(number);
        return true;
    }

    /// <summary>
    /// The error for an EXPAND size that would shrink <paramref name="array"/> or pass Excel's limit,
    /// or <c>null</c> when the size is fine.
    /// </summary>
    private static XLError? CheckExpandSize(Array array, int height, int width)
    {
        if (height < array.Height || width < array.Width)
            return XLError.IncompatibleValue;
        if (IsPastAxisLimit(height, width) || Array.IsTooLarge(height, width))
            return XLError.NumberInvalid;

        return null;
    }

    /// <summary>
    /// The first number past the largest 32-bit integer, where Excel stops reading a size.
    /// </summary>
    private const double PastInt32 = 2147483648d;

    /// <summary>
    /// Whether an array is larger than Excel allows from VSTACK, HSTACK, TOCOL, TOROW and EXPAND, which
    /// is 1048576 on each axis, columns included. MAKEARRAY and WRAPROWS have no such limit (#1368).
    /// </summary>
    private static bool IsPastAxisLimit(long height, long width)
        => height > XLHelper.MaxRowNumber || width > XLHelper.MaxRowNumber;

    /// <summary>
    /// Copy <paramref name="array"/> into a grid of the given size, filling the new cells with
    /// <paramref name="padding"/>.
    /// </summary>
    private static Array PadToSize(Array array, int height, int width, ScalarValue padding)
    {
        var data = new ElementCopy(height, width, array is ArrayOfReferences);
        for (var y = 0; y < height; y++)
        {
            for (var x = 0; x < width; x++)
            {
                if (y < array.Height && x < array.Width)
                    data.Copy(y, x, array, y, x);
                else
                    data.Set(y, x, padding);
            }
        }

        return data.ToArray();
    }

    #endregion

    /// <summary>
    /// Read an argument that may be left out entirely or written as an empty placeholder, as in
    /// <c>TAKE(A1:C3,,2)</c>. Both mean "leave this axis alone". An empty cell is a count of 0, also
    /// as the element an array formula passes for it: <c>{=TAKE(A1:A3,J9)}</c> is <c>#CALC!</c>.
    /// </summary>
    private static bool TryOptionalIntArg(CalcContext ctx, Span<AnyValue> args, int index, out int? value, out XLError error)
    {
        value = null;
        error = default;
        if (!IsGiven(args, index))
            return true;

        if (!args[index].TryReduceToInt(ctx, 0, out var number, out error))
            return false;

        value = number;
        return true;
    }

    private static ScalarValue ScalarOf(CalcContext ctx, in AnyValue value)
        => value.TryReduceToScalar(ctx, out var scalar, out _) ? scalar : XLError.NoValueAvailable;

    /// <summary>
    /// Whether the argument at <paramref name="index"/> is given. Excel reads one written empty, or
    /// missing through IF, LET or a LAMBDA, as one left out, so it takes its default. An empty cell
    /// is given, and reads as 0.
    /// </summary>
    private static bool IsGiven(Span<AnyValue> args, int index) => index < args.Length && !args[index].IsMissing;

    private static AnyValue Sequence(CalcContext ctx, Span<AnyValue> args)
    {
        double rows = 1;
        if (IsGiven(args, 0) && !args[0].TryReduceToNumber(ctx, out rows, out var rowsError))
            return rowsError;

        double columns = 1;
        if (IsGiven(args, 1) && !args[1].TryReduceToNumber(ctx, out columns, out var columnsError))
            return columnsError;

        double start = 1;
        if (IsGiven(args, 2) && !args[2].TryReduceToNumber(ctx, out start, out var startError))
            return startError;

        double step = 1;
        if (IsGiven(args, 3) && !args[3].TryReduceToNumber(ctx, out step, out var stepError))
            return stepError;

        if (CheckSequenceSize(rows, columns) is { } sizeError)
            return sizeError;

        return new ConstArray(SequenceData((int)rows, (int)columns, start, step));
    }

    /// <summary>
    /// The error for a SEQUENCE size, or <c>null</c> when it is fine. Excel truncates a size, but a
    /// negative one, even -0.5, or one past 1048576 is #VALUE!, on either axis. That wins over a
    /// size that truncates to 0, which is #CALC! (#1325).
    /// </summary>
    private static XLError? CheckSequenceSize(double rows, double columns)
    {
        const double limit = XLHelper.MaxRowNumber + 1;
        if (rows is < 0 or >= limit || columns is < 0 or >= limit)
            return XLError.IncompatibleValue;
        if (rows < 1 || columns < 1)
            return EmptyResult;
        if (Array.IsTooLarge((int)rows, (int)columns))
            return XLError.NumberInvalid;

        return null;
    }

    /// <summary>Numbers from <paramref name="start"/> by <paramref name="step"/>, row by row.</summary>
    private static ScalarValue[,] SequenceData(int rows, int columns, double start, double step)
    {
        var data = new ScalarValue[rows, columns];
        var current = start;
        for (var r = 0; r < rows; r++)
        {
            for (var c = 0; c < columns; c++)
            {
                data[r, c] = current;
                current += step;
            }
        }

        return data;
    }

    private static AnyValue Unique(CalcContext ctx, Span<AnyValue> args)
    {
        if (!args[0].TryPickArrayArg(ctx, out var array, out var arrayError, keepBlank: true))
            return arrayError;

        var byColumn = false;
        if (args.Length > 1 && !args[1].TryReduceToLogical(ctx, out byColumn, out var byColumnError))
            return byColumnError;

        var exactlyOnce = false;
        if (args.Length > 2 && !args[2].TryReduceToLogical(ctx, out exactlyOnce, out var exactlyOnceError))
            return exactlyOnceError;

        // Work row-wise; when comparing columns, operate on the transpose and transpose back.
        var source = byColumn ? ArrayOfReferences.Transpose(array) : array;

        var kept = FindUniqueRows(source, exactlyOnce);
        if (kept.Count == 0)
            return EmptyResult;

        return Orient(BuildRows(source, kept), byColumn);
    }

    /// <summary>
    /// Group equal rows and return the index of the first row of each group, in order of first
    /// appearance. With <paramref name="exactlyOnce"/>, only groups of a single row are returned.
    /// </summary>
    private static List<int> FindUniqueRows(Array source, bool exactlyOnce)
    {
        var width = source.Width;
        var representatives = new List<int>();
        var counts = new List<int>();
        for (var r = 0; r < source.Height; r++)
        {
            var matched = IndexOfEqualRow(source, r, representatives, width);
            if (matched == -1)
            {
                representatives.Add(r);
                counts.Add(1);
            }
            else
            {
                counts[matched]++;
            }
        }

        var kept = new List<int>();
        for (var k = 0; k < representatives.Count; k++)
        {
            if (!exactlyOnce || counts[k] == 1)
                kept.Add(representatives[k]);
        }

        return kept;
    }

    /// <summary>Position within <paramref name="representatives"/> of the row equal to <paramref name="row"/>, or -1.</summary>
    private static int IndexOfEqualRow(Array source, int row, List<int> representatives, int width)
    {
        for (var k = 0; k < representatives.Count; k++)
        {
            if (RowsEqual(source, row, representatives[k], width))
                return k;
        }

        return -1;
    }

    private static AnyValue Sort(CalcContext ctx, Span<AnyValue> args)
    {
        if (!args[0].TryPickArrayArg(ctx, out var array, out var arrayError, keepBlank: true))
            return arrayError;

        if (!TryGetSortOptions(ctx, args, out var sortIndexes, out var sortOrders, out var byColumn, out var optionError))
            return optionError;

        var source = byColumn ? ArrayOfReferences.Transpose(array) : array;
        if (!TryPairSortKeys(source, sortIndexes, sortOrders, out var keys))
            return XLError.IncompatibleValue;

        var comparer = ScalarValueComparer.SortIgnoreCase;
        // OrderBy is a stable sort, so equal keys keep their original order (Excel behaviour).
        var order = Enumerable.Range(0, source.Height)
            .OrderBy(r => r, Comparer<int>.Create((a, b) => CompareBySortKeys(keys, comparer, a, b)))
            .ToList();

        return Orient(BuildRows(source, order), byColumn);
    }

    /// <summary>
    /// Pair each SORT sort_index with its sort order and read its column. One order applies to
    /// every key, or else each key has its own. Excel takes no more keys than columns, though a
    /// key may repeat, and each order is 1 or -1.
    /// </summary>
    private static bool TryPairSortKeys(Array source, List<int> indexes, List<int> orders, out List<(SortKey[] Values, int Order)> keys)
    {
        keys = new List<(SortKey[] Values, int Order)>(indexes.Count);
        if (indexes.Count > source.Width || (orders.Count != 1 && orders.Count != indexes.Count))
            return false;

        for (var i = 0; i < indexes.Count; i++)
        {
            var index = indexes[i];
            var order = orders.Count == 1 ? orders[0] : orders[i];
            if (index < 1 || index > source.Width || (order != 1 && order != -1))
                return false;

            keys.Add((ReadColumn(source, index - 1), order));
        }

        return true;
    }

    /// <summary>
    /// The values of one column, read before a sort compares them. Reading a cell can calculate it
    /// and fail with a cycle, and a sort wraps an exception from its comparer in an
    /// <see cref="InvalidOperationException"/> that no entry point recognises (#1096).
    /// </summary>
    private static SortKey[] ReadColumn(Array source, int column)
    {
        var values = new SortKey[source.Height];
        for (var row = 0; row < values.Length; row++)
        {
            var topRow = ArrayOfReferences.TopRowAt(source, row, column);
            values[row] = new SortKey(topRow is null ? source[row, column] : ScalarValue.Blank, topRow);
        }

        return values;
    }

    /// <summary>
    /// What SORT and SORTBY compare an element by: its value, or the row of its top-left cell
    /// when it is a reference. Excel ranks a reference after the logicals and before the errors,
    /// and two references by their first row only: <c>SORT(INDIRECT({"B1:B3";"A1:A3"}))</c> keeps
    /// <c>B1:B3</c> first.
    /// </summary>
    private readonly record struct SortKey(ScalarValue Value, int? TopRow)
    {
        public int CompareTo(SortKey other, ScalarValueComparer comparer)
        {
            if (TopRow is null && other.TopRow is null)
                return comparer.Compare(Value, other.Value);
            if (TopRow is not null && other.TopRow is not null)
                return TopRow.Value.CompareTo(other.TopRow.Value);

            return TopRow is null ? RankAgainstReference(Value) : -RankAgainstReference(other.Value);
        }

        /// <summary>Where a value ranks against a reference: a number, text or logical before, an error or blank after.</summary>
        private static int RankAgainstReference(ScalarValue value)
            => value.IsNumber || value.IsText || value.IsLogical ? -1 : 1;
    }

    /// <summary>
    /// Read the optional <c>sort_index</c>, <c>sort_order</c> and <c>by_col</c> arguments of SORT,
    /// in that order.
    /// </summary>
    private static bool TryGetSortOptions(CalcContext ctx, Span<AnyValue> args, out List<int> sortIndexes, out List<int> sortOrders, out bool byColumn, out XLError error)
    {
        sortIndexes = [1];
        sortOrders = [1];
        byColumn = false;
        error = default;
        if (IsGiven(args, 1) && !TryReadSortNumbers(ctx, args[1], out sortIndexes, out error))
            return false;
        if (IsGiven(args, 2) && !TryReadSortNumbers(ctx, args[2], out sortOrders, out error))
            return false;

        return !IsGiven(args, 3) || args[3].TryReduceToLogical(ctx, out byColumn, out error);
    }

    /// <summary>
    /// Read a sort_index or sort_order of SORT: one number, or a row or column of them to sort on
    /// several keys. A single error is the result, but an element of an array that is not a
    /// number is <c>#VALUE!</c>: SORT(A1:B4,NA()) is #N/A and SORT(A1:B4,{#N/A}) is #VALUE!. So is a
    /// number past the int range, which no sort index or order can be.
    /// </summary>
    private static bool TryReadSortNumbers(CalcContext ctx, in AnyValue arg, out List<int> numbers, out XLError error)
    {
        numbers = [];
        if (arg.TryPickSingleOrMultiValue(out _, out var vector, ctx))
        {
            if (!arg.TryReduceToNumber(ctx, out var single, out error))
                return false;

            error = XLError.IncompatibleValue;
            return TryAddSortNumber(numbers, single);
        }

        error = XLError.IncompatibleValue;
        if (vector!.Width != 1 && vector.Height != 1)
            return false;

        foreach (var element in vector)
        {
            if (!element.ToNumber(ctx).TryPickT0(out var value, out _) || !TryAddSortNumber(numbers, value))
                return false;
        }

        return true;
    }

    /// <summary>
    /// Add a sort index or order rounded down, as Excel reads it: order -0.5 is -1 and -1.5 is -2,
    /// which is not an order (#1334).
    /// </summary>
    private static bool TryAddSortNumber(List<int> numbers, double value)
    {
        var floored = Math.Floor(value);
        if (floored is < int.MinValue or > int.MaxValue)
            return false;

        numbers.Add((int)floored);
        return true;
    }

    private static AnyValue SortBy(CalcContext ctx, Span<AnyValue> args)
    {
        if (!args[0].TryPickArrayArg(ctx, out var array, out var arrayError, keepBlank: true))
            return arrayError;

        var height = array.Height;
        if (!TryParseSortKeys(ctx, args, height, out var keys, out var keysError))
            return keysError;

        var columns = keys.ConvertAll(k => (Values: ReadColumn(k.By, 0), k.Order));
        var comparer = ScalarValueComparer.SortIgnoreCase;
        var indices = Enumerable.Range(0, height)
            .OrderBy(r => r, Comparer<int>.Create((a, b) => CompareBySortKeys(columns, comparer, a, b)))
            .ToList();

        return BuildRows(array, indices);
    }

    /// <summary>
    /// Parse the SORTBY (by_array, [sort_order]) pairs, which Excel reads by position: the
    /// arguments after the array alternate between a by_array and its sort order (1 ascending,
    /// -1 descending).
    /// </summary>
    private static bool TryParseSortKeys(CalcContext ctx, Span<AnyValue> args, int height, out List<(Array By, int Order)> keys, out XLError error)
    {
        keys = new List<(Array By, int Order)>();
        error = default;
        for (var i = 1; i < args.Length; i += 2)
        {
            if (!args[i].TryPickArrayArg(ctx, out var by, out error, keepBlank: true))
                return false;

            var order = 1;
            if (i + 1 < args.Length && !TrySortOrderArg(ctx, args[i + 1], out order, out error))
                return false;

            if (by.Width != 1 || by.Height != height)
            {
                error = XLError.IncompatibleValue;
                return false;
            }

            keys.Add((by, order));
        }

        return true;
    }

    /// <summary>
    /// Read a SORTBY sort order, rounded down as for SORT, which must be 1 (ascending) or -1
    /// (descending). A missing one is 1, as for SORT.
    /// </summary>
    private static bool TrySortOrderArg(CalcContext ctx, in AnyValue arg, out int order, out XLError error)
    {
        order = 1;
        error = default;
        if (arg.IsMissing)
            return true;
        if (!arg.TryReduceToNumber(ctx, out var number, out error))
            return false;

        order = Math.Floor(number) switch { 1 => 1, -1 => -1, _ => 0 };
        error = XLError.IncompatibleValue;
        return order != 0;
    }

    /// <summary>Compare two rows by each SORTBY key in turn; the first key that differs decides.</summary>
    private static int CompareBySortKeys(List<(SortKey[] Values, int Order)> keys, ScalarValueComparer comparer, int a, int b)
    {
        foreach (var (values, order) in keys)
        {
            var cmp = order * values[a].CompareTo(values[b], comparer);
            if (cmp != 0)
                return cmp;
        }

        return 0;
    }

    private static AnyValue Filter(CalcContext ctx, Span<AnyValue> args)
    {
        if (!args[0].TryPickArrayArg(ctx, out var array, out var arrayError, multiAreaError: XLError.CellReference))
            return arrayError;
        if (!args[1].TryPickArrayArg(ctx, out var include, out var includeError, multiAreaError: XLError.CellReference))
            return includeError;

        if (!TryGetFilterDirection(include, array.Height, array.Width, out var filterRows))
            return XLError.IncompatibleValue;

        // Keeping columns is keeping the rows of the transpose, so only the row case is written out.
        var source = filterRows ? array : ArrayOfReferences.Transpose(array);

        if (!TryGetIncludedRows(include, filterRows, source.Height, out var kept, out var maskError))
            return maskError;

        if (kept.Count == 0)
            return args.Length > 2 && !args[2].IsMissing ? args[2] : EmptyResult;

        return Orient(BuildRows(source, kept), !filterRows);
    }

    /// <summary>
    /// The mask selects rows when it's a column vector matching the height, or columns when it's
    /// a row vector matching the width. Any other shape selects nothing and returns <c>false</c>.
    /// </summary>
    private static bool TryGetFilterDirection(Array include, int height, int width, out bool filterRows)
    {
        filterRows = include.Width == 1 && include.Height == height;
        return filterRows || (include.Height == 1 && include.Width == width);
    }

    /// <summary>
    /// Indices of the lines whose mask value is true. The first mask value that isn't a logical
    /// stops the walk with its error.
    /// </summary>
    private static bool TryGetIncludedRows(Array include, bool filterRows, int count, out List<int> kept, out XLError error)
    {
        kept = new List<int>();
        for (var i = 0; i < count; i++)
        {
            var mask = filterRows ? include[i, 0] : include[0, i];
            if (!mask.TryCoerceLogicalOrBlankOrNumberOrText(out var flag, out error))
                return false;
            if (flag)
                kept.Add(i);
        }

        error = default;
        return true;
    }

    private static AnyValue XLookup(CalcContext ctx, Span<AnyValue> args)
    {
        if (!args[0].TryReduceToScalar(ctx, out var lookupValue, out _))
            return XLError.IncompatibleValue;
        if (lookupValue.TryPickError(out var lookupError))
            return lookupError;

        if (!ToLookupArray(args[1], ctx).TryPickT0(out var lookupArray, out var lookupArrayError))
            return lookupArrayError;
        if (!ToLookupArray(args[2], ctx).TryPickT0(out var returnArray, out var returnArrayError))
            return returnArrayError;

        if (!TryGetMatchAndSearchMode(ctx, args, 4, out var matchMode, out var searchMode, out var modeError))
            return modeError;

        // A lookup array of one is both a row and a column, so the return array decides:
        // XLOOKUP(5,5,{7;8}) returns the column {7;8}.
        var vertical = lookupArray.Height == 1 && lookupArray.Width == 1
            ? returnArray.Height == 1
            : !(lookupArray.Height == 1 && lookupArray.Width > 1);
        var length = vertical ? lookupArray.Height : lookupArray.Width;

        if (!FindMatch(lookupArray, vertical, lookupValue, matchMode, searchMode, ctx).TryPickT0(out var index, out var matchError))
            return matchError;
        if (index < 0)
            return args.Length > 3 && !args[3].IsMissing ? args[3] : XLError.NoValueAvailable;

        return args[2].TryPickArea(out var returnArea, out _)
            ? ReturnLine(returnArea, vertical, length, index)
            : ReturnLine(returnArray, vertical, length, index);
    }

    /// <summary>
    /// The lookup or return array of XLOOKUP and XMATCH. A single value is an array of one, so
    /// XLOOKUP(5,5,7) is 7, and its error is passed on. An omitted argument is #VALUE!, and a
    /// reference of more than one area is #N/A.
    /// </summary>
    private static OneOf<Array, XLError> ToLookupArray(AnyValue value, CalcContext ctx)
    {
        if (!value.TryPickScalar(out var scalar, out _))
            return value.TryPickCollectionArray(out var array, ctx) ? array! : XLError.NoValueAvailable;

        if (scalar.TryPickError(out var error))
            return error;

        return scalar.IsBlank ? XLError.IncompatibleValue : new ScalarArray(scalar, 1, 1);
    }

    /// <summary>
    /// Read the optional <c>match_mode</c> and <c>search_mode</c> arguments at
    /// <paramref name="matchModeIndex"/> and the one after it, in that order. Excel reads both before
    /// it checks either, so <c>XMATCH(5,{5,6},4,1/0)</c> is <c>#DIV/0!</c>. A match mode must be 0,
    /// -1, 1, 2 or 3 and a search mode 1, -1, 2 or -2, and a wildcard or regex match cannot use a
    /// binary search.
    /// </summary>
    private static bool TryGetMatchAndSearchMode(CalcContext ctx, Span<AnyValue> args, int matchModeIndex, out int matchMode, out int searchMode, out XLError error)
    {
        matchMode = 0;
        searchMode = 1;
        if (args.Length > matchModeIndex && !TryGetMode(ctx, args[matchModeIndex], 0, out matchMode, out error))
            return false;

        var searchModeIndex = matchModeIndex + 1;
        if (args.Length > searchModeIndex && !TryGetMode(ctx, args[searchModeIndex], 1, out searchMode, out error))
            return false;

        error = XLError.IncompatibleValue;
        return matchMode is >= -1 and <= 3 && searchMode is (-2 or -1 or 1 or 2) && (matchMode < 2 || Math.Abs(searchMode) == 1);
    }

    /// <summary>
    /// Read a mode rounded down, as Excel does: search mode -0.5 is -1. A mode written empty is
    /// <paramref name="missingValue"/>, the default, but a blank one, such as an empty cell, is 0:
    /// <c>XMATCH(5,{5,6},0,)</c> is 1 and <c>XMATCH(5,{5,6},0,J10)</c> is <c>#VALUE!</c>. A mode
    /// beyond ±4 is read as ±4, which is as invalid as any value that far out.
    /// </summary>
    private static bool TryGetMode(CalcContext ctx, in AnyValue arg, int missingValue, out int mode, out XLError error)
    {
        mode = missingValue;
        error = default;
        if (arg.IsMissing)
            return true;
        if (!arg.TryReduceToScalar(ctx, out var scalar, out error))
            return false;
        if (!scalar.ToNumber(ctx).TryPickT0(out var number, out error))
            return false;

        mode = (int)Math.Clamp(Math.Floor(number), -4, 4);
        return true;
    }

    /// <summary>
    /// Return the matching row (vertical lookup) or column (horizontal lookup) of
    /// <paramref name="returnArray"/>. A horizontal lookup returns the matching row of the
    /// transpose, so only one case is written out and the result is turned back the right way
    /// round at the end.
    /// </summary>
    private static AnyValue ReturnLine(Array returnArray, bool vertical, int length, int index)
    {
        var source = vertical ? returnArray : ArrayOfReferences.Transpose(returnArray);
        if (source.Height != length)
            return XLError.IncompatibleValue;
        if (source.Width == 1)
            return source is ArrayOfReferences references ? references.ElementAt(index, 0) : source[index, 0].ToAnyValue();

        return Orient(ArrayOfReferences.Slice(source, index, 1, 0, source.Width), !vertical);
    }

    /// <summary>
    /// The matching row or column of a range, as a reference: <c>ROW(XLOOKUP(2,A1:A3,B1:B3))</c>
    /// is 2 in Excel.
    /// </summary>
    private static AnyValue ReturnLine(XLRangeAddress returnArea, bool vertical, int length, int index)
    {
        if ((vertical ? returnArea.RowSpan : returnArea.ColumnSpan) != length)
            return XLError.IncompatibleValue;

        return vertical
            ? Reference.Slice(returnArea, index, 1, 0, returnArea.ColumnSpan)
            : Reference.Slice(returnArea, 0, returnArea.RowSpan, index, 1);
    }

    private static AnyValue XMatch(CalcContext ctx, Span<AnyValue> args)
    {
        if (!args[0].TryReduceToScalar(ctx, out var lookupValue, out _))
            return XLError.IncompatibleValue;
        if (lookupValue.TryPickError(out var lookupError))
            return lookupError;

        if (!ToLookupArray(args[1], ctx).TryPickT0(out var lookupArray, out var lookupArrayError))
            return lookupArrayError;

        if (!TryGetMatchAndSearchMode(ctx, args, 2, out var matchMode, out var searchMode, out var modeError))
            return modeError;

        var vertical = !(lookupArray.Height == 1 && lookupArray.Width > 1);
        if (!FindMatch(lookupArray, vertical, lookupValue, matchMode, searchMode, ctx).TryPickT0(out var index, out var matchError))
            return matchError;

        return index < 0 ? XLError.NoValueAvailable : index + 1;
    }

    /// <summary>
    /// Find the index of <paramref name="target"/> within a one-dimensional lookup array, honouring
    /// XLOOKUP/XMATCH match modes (0 exact, -1 exact-or-next-smaller, 1 exact-or-next-larger,
    /// 2 wildcard, 3 regular expression) and search modes (1 first-to-last, -1 last-to-first; binary
    /// modes fall back to a linear scan, which is correct if slower). The index is -1 when nothing
    /// matches.
    /// </summary>
    private static OneOf<int, XLError> FindMatch(Array array, bool vertical, ScalarValue target, int matchMode, int searchMode, CalcContext ctx)
    {
        var length = vertical ? array.Height : array.Width;
        var comparer = ScalarValueComparer.SortIgnoreCase;

        if (matchMode == 3)
        {
            return target.ToText(ctx.Culture).TryPickT0(out var regexPattern, out var patternError)
                ? FindRegexMatch(array, vertical, regexPattern, length, searchMode, ctx)
                : patternError;
        }

        if (matchMode == 2 && target.TryPickText(out var pattern, out _))
            return FindWildcardMatch(array, vertical, pattern!, length, searchMode);

        var best = -1;
        var bestValue = ScalarValue.Blank;
        foreach (var i in SearchOrder(length, searchMode))
        {
            var value = Element(array, vertical, i);
            if (!target.HaveSameType(value))
                continue;

            var compare = comparer.Compare(value, target);
            if (compare == 0)
                return i;

            if (IsBetterApproximateMatch(comparer, matchMode, compare, best == -1, value, bestValue))
            {
                best = i;
                bestValue = value;
            }
        }

        return best;
    }

    /// <summary>XLOOKUP/XMATCH match mode 2: the first text element, in search order, that matches the wildcard pattern.</summary>
    private static int FindWildcardMatch(Array array, bool vertical, string pattern, int length, int searchMode)
    {
        var wildcard = new Wildcard(pattern);
        foreach (var i in SearchOrder(length, searchMode))
        {
            if (Element(array, vertical, i).TryPickText(out var text, out _) && wildcard.Matches(text!.AsSpan()))
                return i;
        }

        return -1;
    }

    /// <summary>
    /// XLOOKUP/XMATCH match mode 3: the first element, in search order, whose text the regular
    /// expression <paramref name="pattern"/> matches anywhere, case sensitive. A number is read as its
    /// text, a blank as the empty text, and an error element is skipped. An invalid pattern, or a scan
    /// that runs past <see cref="RegexBudget"/>, is <c>#VALUE!</c>, as Excel answers when PCRE2 gives
    /// up on a catastrophic pattern. The budget is checked before each element and also bounds each
    /// match, so a scan ends within twice the budget. The pattern is PCRE2 syntax, which
    /// <see cref="Pcre2Pattern"/> rewrites for .NET.
    /// </summary>
    private static OneOf<int, XLError> FindRegexMatch(Array array, bool vertical, string pattern, int length, int searchMode, CalcContext ctx)
    {
        try
        {
            if (Regexes.Count >= RegexCacheSize)
                Regexes.Clear();

            var regex = Regexes.GetOrAdd((pattern, RegexBudget), static key => new Regex(Pcre2Pattern.ToDotNet(key.Pattern), RegexOptions.CultureInvariant, key.Budget));
            var start = Stopwatch.GetTimestamp();
            foreach (var i in SearchOrder(length, searchMode))
            {
                if (Stopwatch.GetElapsedTime(start) > RegexBudget)
                    return XLError.IncompatibleValue;

                if (Element(array, vertical, i).ToText(ctx.Culture).TryPickT0(out var text, out _) && regex.IsMatch(text))
                    return i;
            }

            return -1;
        }
        catch (Exception ex) when (ex is ArgumentException or RegexMatchTimeoutException)
        {
            return XLError.IncompatibleValue;
        }
    }

    /// <summary>
    /// Is <paramref name="value"/> (which compared to the target as <paramref name="compare"/>) a
    /// closer approximate match than the best so far? Match mode -1 wants the largest value below
    /// the target, match mode 1 the smallest value above it; other modes take no approximate match.
    /// </summary>
    private static bool IsBetterApproximateMatch(ScalarValueComparer comparer, int matchMode, int compare, bool noneYet, ScalarValue value, ScalarValue bestValue)
    {
        if (matchMode == -1 && compare < 0)
            return noneYet || comparer.Compare(value, bestValue) > 0;

        if (matchMode == 1 && compare > 0)
            return noneYet || comparer.Compare(value, bestValue) < 0;

        return false;
    }

    private static ScalarValue Element(Array array, bool vertical, int index)
        => vertical ? array[index, 0] : array[0, index];

    private static IEnumerable<int> SearchOrder(int length, int searchMode)
    {
        if (searchMode == -1)
        {
            for (var i = length - 1; i >= 0; i--)
                yield return i;
        }
        else
        {
            for (var i = 0; i < length; i++)
                yield return i;
        }
    }

    /// <summary>
    /// Whether two rows are the same to UNIQUE. Excel takes two references with the same first row
    /// as equal, and a reference as unlike any value: <c>UNIQUE(INDIRECT({"A1";"B1"}))</c> is one
    /// row.
    /// </summary>
    private static bool RowsEqual(Array array, int rowA, int rowB, int width)
    {
        for (var c = 0; c < width; c++)
        {
            var topRowA = ArrayOfReferences.TopRowAt(array, rowA, c);
            var topRowB = ArrayOfReferences.TopRowAt(array, rowB, c);
            var equal = topRowA is null && topRowB is null
                ? ScalarValueComparer.SortIgnoreCase.Compare(array[rowA, c], array[rowB, c]) == 0
                : topRowA == topRowB;
            if (!equal)
                return false;
        }

        return true;
    }

    private static Array BuildRows(Array source, List<int> rowOrder)
    {
        var result = new ElementCopy(rowOrder.Count, source.Width, source is ArrayOfReferences);
        for (var i = 0; i < rowOrder.Count; i++)
        {
            for (var c = 0; c < source.Width; c++)
                result.Copy(i, c, source, rowOrder[i], c);
        }

        return result.ToArray();
    }

    private static AnyValue Orient(Array array, bool transposed)
        => transposed ? ArrayOfReferences.Transpose(array) : array;
}
