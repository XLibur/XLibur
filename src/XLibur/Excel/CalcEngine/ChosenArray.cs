using System;
using System.Linq;

namespace XLibur.Excel.CalcEngine;

/// <summary>
/// An array whose each element comes from one of several arrays, the one picked by the element of
/// an index array at the same place: <c>CHOOSE</c> with an array index and <c>IF</c> with an array
/// condition. A dimension of 1 is repeated, as in array arithmetic, and an element past the end of
/// a smaller argument is #N/A. A blank element, of an empty cell or a missing argument, is 0, as an
/// array holds no blank: <c>=COUNT(IF({1;0},,7))</c> is 2.
/// </summary>
internal sealed class ChosenArray : Array
{
    private readonly Array _index;
    private readonly Array[] _choices;
    private readonly Func<ScalarValue, OneOf<int, XLError>> _pick;

    private ChosenArray(Array index, Array[] choices, Func<ScalarValue, OneOf<int, XLError>> pick)
    {
        _index = index;
        _choices = choices;
        _pick = pick;
        Width = choices.Append(index).Max(a => a.Width);
        Height = choices.Append(index).Max(a => a.Height);
    }

    /// <summary>
    /// The array of <paramref name="values"/> chosen by each element of <paramref name="index"/>. A
    /// value that is a reference of more than one area is a single #VALUE!, so only the elements that
    /// pick it are #VALUE!, as in Excel. <paramref name="pick"/> gives the position in
    /// <paramref name="values"/> an index element picks, or an error.
    /// </summary>
    internal static Array Of(CalcContext ctx, Array index, ReadOnlySpan<AnyValue> values,
        Func<ScalarValue, OneOf<int, XLError>> pick)
    {
        var choices = new Array[values.Length];
        for (var i = 0; i < values.Length; i++)
        {
            if (values[i].TryPickScalar(out var scalar, out var collection))
                choices[i] = new ScalarArray(scalar, 1, 1);
            else if (collection.TryPickT0(out var array, out var reference))
                choices[i] = array;
            else if (reference.AreaCount == 1)
                choices[i] = new ReferenceArray(reference[0], ctx);
            else
                choices[i] = new ScalarArray(XLError.IncompatibleValue, 1, 1);
        }

        return new ChosenArray(index, choices, pick);
    }

    public override int Width { get; }

    public override int Height { get; }

    public override ScalarValue this[int y, int x]
    {
        get
        {
            if (!TryGet(_index, y, x, out var indexValue))
                return XLError.NoValueAvailable;

            if (!_pick(indexValue).TryPickT0(out var choice, out var error))
                return error;

            if (!TryGet(_choices[choice], y, x, out var value))
                return XLError.NoValueAvailable;

            return value.IsBlank ? 0 : value;
        }
    }

    /// <summary>
    /// The element at a position of the array repeated in a dimension of 1, or false past its end.
    /// </summary>
    internal static bool TryGet(Array array, int y, int x, out ScalarValue value)
    {
        var row = array.Height == 1 ? 0 : y;
        var column = array.Width == 1 ? 0 : x;
        if (row >= array.Height || column >= array.Width)
        {
            value = default;
            return false;
        }

        value = array[row, column];
        return true;
    }
}
