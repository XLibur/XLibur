namespace XLibur.Excel.CalcEngine;

/// <summary>
/// The array a <see cref="FunctionFlags.ReturnsReference"/> function gives when it is lifted over an
/// array, as <c>INDIRECT({"A1:A3";"B1:B3"})</c> does. Its value at each position is the top-left
/// value of that element, which is what <c>SUM</c> and every other function reads. A
/// <see cref="FunctionFlags.TakesReferences"/> function reads the elements and runs once for each.
/// </summary>
internal sealed class ArrayOfReferences : Array
{
    private readonly ScalarValue[,] _values;
    private readonly AnyValue[,] _elements;

    public ArrayOfReferences(ScalarValue[,] values, AnyValue[,] elements)
    {
        _values = values;
        _elements = elements;
    }

    public override int Width => _values.GetLength(1);

    public override int Height => _values.GetLength(0);

    public override ScalarValue this[int y, int x] => _values[y, x];

    /// <summary>
    /// The element at a position of the array broadcast to a larger size, as
    /// <see cref="Array.Broadcast"/> does: a single row or column repeats, and a position past
    /// the end of a longer side is <c>#N/A</c>.
    /// </summary>
    public AnyValue GetBroadcastElement(int row, int column)
    {
        var y = Height == 1 ? 0 : row;
        var x = Width == 1 ? 0 : column;
        return y < Height && x < Width ? _elements[y, x] : XLError.NoValueAvailable;
    }
}
