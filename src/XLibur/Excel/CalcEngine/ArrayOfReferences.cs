namespace XLibur.Excel.CalcEngine;

/// <summary>
/// The array a <see cref="FunctionFlags.ReturnsReference"/> function gives when it is lifted over an
/// array, as <c>INDIRECT({"A1:A3";"B1:B3"})</c> does. Read as a value, an element that is a reference
/// is <c>#VALUE!</c>, as Excel reads it: <c>=COUNT(INDIRECT({"A1";"B2"}))</c> is 0. A
/// <see cref="FunctionFlags.ReadsReferencedCells"/> function reads the top-left cell of each element
/// instead (<see cref="CellValues"/>), and a <see cref="FunctionFlags.TakesReferences"/> function reads
/// the elements and runs once for each.
/// </summary>
internal sealed class ArrayOfReferences : Array
{
    private readonly ScalarValue[,] _cellValues;
    private readonly AnyValue[,] _elements;

    public ArrayOfReferences(ScalarValue[,] cellValues, AnyValue[,] elements)
    {
        _cellValues = cellValues;
        _elements = elements;
    }

    public override int Width => _cellValues.GetLength(1);

    public override int Height => _cellValues.GetLength(0);

    public override ScalarValue this[int y, int x] => _elements[y, x].IsReference ? XLError.IncompatibleValue : _cellValues[y, x];

    /// <summary>
    /// The value of the top-left cell of each element, and an element that is an error as it is.
    /// </summary>
    public Array CellValues => new ConstArray(_cellValues);

    /// <summary>
    /// The array SUMPRODUCT reads, in which an element that is a reference is no number.
    /// </summary>
    public Array WithReferencesBlank()
    {
        var values = new ScalarValue[Height, Width];
        for (var y = 0; y < Height; ++y)
        {
            for (var x = 0; x < Width; ++x)
                values[y, x] = _elements[y, x].IsReference ? ScalarValue.Blank : _cellValues[y, x];
        }

        return new ConstArray(values);
    }

    /// <summary>
    /// The array with its rows as columns, which <c>TRANSPOSE</c> gives: its elements stay references,
    /// so <c>{=SUM(TRANSPOSE(INDIRECT({"A1:A3";"B1:B3"})))}</c> adds A1 and B1 as it does without
    /// the <c>TRANSPOSE</c>.
    /// </summary>
    public ArrayOfReferences Transposed()
    {
        var values = new ScalarValue[Width, Height];
        var elements = new AnyValue[Width, Height];
        for (var y = 0; y < Height; ++y)
        {
            for (var x = 0; x < Width; ++x)
            {
                values[x, y] = _cellValues[y, x];
                elements[x, y] = _elements[y, x];
            }
        }

        return new ArrayOfReferences(values, elements);
    }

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
