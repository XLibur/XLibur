namespace XLibur.Excel.CalcEngine;

/// <summary>
/// The array a <see cref="FunctionFlags.ReturnsReference"/> function gives when it is lifted over an
/// array, as <c>INDIRECT({"A1:A3";"B1:B3"})</c> does. Read as a value, an element that is a reference
/// is <c>#VALUE!</c>, as Excel reads it: <c>=COUNT(INDIRECT({"A1";"B2"}))</c> is 0. A
/// <see cref="FunctionFlags.ReadsReferencedCells"/> function reads the top-left cell of each element
/// instead (<see cref="CellValuesIn"/>), and a <see cref="FunctionFlags.TakesReferences"/> function reads
/// the elements and runs once for each. A function that reshapes an array, such as <c>VSTACK</c> or
/// <c>SORT</c>, passes each reference on (<see cref="ElementCopy"/>).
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
    /// The value of the cell of each element, and an element that is an error as it is. A reference
    /// of many cells is reduced to the cell the formula reads where it reduces a range
    /// (<see cref="AnyValue.ReduceReference"/>): <c>=SUM(OFFSET(A1,0,0,N(IF(1,{1;2})),2))</c> is
    /// <c>#VALUE!</c> in K1, which no row of A1:B1 meets, and <c>{=SUM(OFFSET(A1,0,0,N(IF(1,{1;2})),2))}</c>
    /// adds A1 twice. An array formula over several cells that reads one is evaluated for each cell. A
    /// formula that reduces no array reads the top-left cell, and so does the body of a <c>LAMBDA</c>
    /// where it does not reduce the range (<see cref="CalcContext.ReadsTopLeftCells"/>).
    /// </summary>
    public Array CellValuesIn(CalcContext ctx)
    {
        if (ctx.ReadsTopLeftCells)
            return TopLeftCells();

        var values = new ScalarValue[Height, Width];
        for (var y = 0; y < Height; ++y)
        {
            for (var x = 0; x < Width; ++x)
                values[y, x] = CellValueIn(ctx, y, x);
        }

        return new ConstArray(values);
    }

    /// <summary>The value of the top-left cell of each element, and an element that is an error as it is.</summary>
    public Array TopLeftCells() => new ConstArray(_cellValues);

    private ScalarValue CellValueIn(CalcContext ctx, int y, int x)
    {
        if (!_elements[y, x].TryPickReference(out var reference, out _) || reference!.IsSingleCell())
            return _cellValues[y, x];

        if (ctx.IsEvaluatedWhole)
            ctx.KeepsReferencePerCell = true;

        return _elements[y, x].ReduceReference(ctx).TryPickSingleOrMultiValue(out var value, out var array, ctx)
            ? value
            : array![0, 0];
    }

    /// <summary>
    /// The element at a position: a reference, or the value of an element that is none.
    /// </summary>
    public AnyValue ElementAt(int y, int x) => _elements[y, x];

    /// <summary>
    /// Whether a value is an array of references that holds a reference, not only errors and values.
    /// </summary>
    public static bool HoldsReference(in AnyValue value)
    {
        if (!value.TryPickArray(out var array) || array is not ArrayOfReferences references)
            return false;

        foreach (var element in references._elements)
        {
            if (element.IsReference)
                return true;
        }

        return false;
    }

    /// <summary>
    /// The value of the top-left cell of the element at a position.
    /// </summary>
    public ScalarValue CellValueAt(int y, int x) => _cellValues[y, x];

    /// <summary>
    /// The value of the top-left cell of the first element of an array that holds references.
    /// </summary>
    public static AnyValue TopLeftCell(in AnyValue array)
        => IndexSlice.Unwrapped(array).GetArray() is ArrayOfReferences references
            ? references._cellValues[0, 0].ToAnyValue()
            : XLError.IncompatibleValue;

    /// <summary>
    /// The array SUMPRODUCT reads, in which an element that is a reference is text, so no number. It is
    /// not blank, as one blank cell is <c>#VALUE!</c> to SUMPRODUCT and <c>SUMPRODUCT(INDIRECT({"A1"}))</c> is 0.
    /// </summary>
    public Array WithReferencesAsText() => WithReferencesAs(string.Empty);

    /// <summary>
    /// The array the functions that read two arrays in pairs, and XNPV, read, in which an element
    /// that is a reference is missing: <c>SUMX2PY2(INDIRECT({"A1";"B2"}),{1;1})</c> is <c>#NUM!</c>.
    /// </summary>
    public Array WithReferencesMissing() => WithReferencesAs(ScalarValue.Missing);

    /// <summary>
    /// The array XIRR reads, in which an element that is a reference to one cell is the value of the
    /// cell, and a larger reference is <c>#VALUE!</c>: <c>XIRR({-1;2},INDIRECT({"A1";"B2"}))</c>
    /// reads its dates from A1 and B2.
    /// </summary>
    public Array WithSingleCellsRead()
    {
        var values = new ScalarValue[Height, Width];
        for (var y = 0; y < Height; ++y)
        {
            for (var x = 0; x < Width; ++x)
            {
                values[y, x] = _elements[y, x].TryPickReference(out var reference, out _) && !reference!.IsSingleCell()
                    ? XLError.IncompatibleValue
                    : _cellValues[y, x];
            }
        }

        return new ConstArray(values);
    }

    private ConstArray WithReferencesAs(ScalarValue reference)
    {
        var values = new ScalarValue[Height, Width];
        for (var y = 0; y < Height; ++y)
        {
            for (var x = 0; x < Width; ++x)
                values[y, x] = _elements[y, x].IsReference ? reference : _cellValues[y, x];
        }

        return new ConstArray(values);
    }

    /// <summary>
    /// The element at a position of an array broadcast to a larger size, as
    /// <see cref="Array.Broadcast"/> does: a single row or column repeats, and a position past
    /// the end of a longer side is <c>#N/A</c>. The element of an array of references may be a
    /// reference.
    /// </summary>
    public static AnyValue GetBroadcastElement(Array array, int row, int column)
    {
        var y = array.Height == 1 ? 0 : row;
        var x = array.Width == 1 ? 0 : column;
        if (y >= array.Height || x >= array.Width)
            return XLError.NoValueAvailable;

        return array is ArrayOfReferences references ? references._elements[y, x] : array[y, x].ToAnyValue();
    }

    /// <summary>
    /// The array turned on its side, its references kept: the transpose of an array of references
    /// is one, where <see cref="TransposedArray"/> would read it as values.
    /// </summary>
    public static Array Transpose(Array array)
    {
        if (array is not ArrayOfReferences references)
            return new TransposedArray(array);

        var copy = new ElementCopy(references.Width, references.Height, keepsReferences: true);
        for (var row = 0; row < references.Height; ++row)
        {
            for (var column = 0; column < references.Width; ++column)
                copy.Copy(column, row, references, row, column);
        }

        return copy.ToArray();
    }

    /// <summary>
    /// A rectangle of the array, its references kept, as <see cref="Transpose"/> keeps them.
    /// </summary>
    public static Array Slice(Array array, int rowOffset, int rowCount, int columnOffset, int columnCount)
    {
        if (array is not ArrayOfReferences)
            return new SlicedArray(array, rowOffset, rowCount, columnOffset, columnCount);

        var copy = new ElementCopy(rowCount, columnCount, keepsReferences: true);
        for (var y = 0; y < rowCount; ++y)
        {
            for (var x = 0; x < columnCount; ++x)
                copy.Copy(y, x, array, y + rowOffset, x + columnOffset);
        }

        return copy.ToArray();
    }

    /// <summary>
    /// Whether the element at a position of an array is a reference, which no other array than an
    /// array of references holds.
    /// </summary>
    public static bool IsReferenceAt(Array array, int y, int x)
        => array is ArrayOfReferences references && references._elements[y, x].IsReference;

    /// <summary>
    /// The row of the top-left cell of the element at a position, when it is a reference: what
    /// <c>SORT</c> and <c>UNIQUE</c> compare two references by. <c>null</c> for a value.
    /// </summary>
    public static int? TopRowAt(Array array, int y, int x)
    {
        if (array is not ArrayOfReferences references || !references._elements[y, x].TryPickReference(out var reference, out _))
            return null;

        return reference![0].FirstAddress.RowNumber;
    }
}

/// <summary>
/// The result of a function that copies the elements of its arrays into a new one, as
/// <c>VSTACK</c> and <c>SORT</c> do. Excel passes each reference of an array of references on:
/// <c>=SUM(VSTACK(INDIRECT({"A1";"B2"})))</c> adds A1 and B2. When a source is an
/// <see cref="ArrayOfReferences"/>, the result is one too.
/// </summary>
internal sealed class ElementCopy
{
    private readonly ScalarValue[,] _values;
    private readonly AnyValue[,]? _elements;

    public ElementCopy(int height, int width, bool keepsReferences)
    {
        _values = new ScalarValue[height, width];
        _elements = keepsReferences ? new AnyValue[height, width] : null;
    }

    /// <summary>
    /// Copy the element of <paramref name="source"/> at <paramref name="sourceY"/>,
    /// <paramref name="sourceX"/> to <paramref name="y"/>, <paramref name="x"/>.
    /// </summary>
    public void Copy(int y, int x, Array source, int sourceY, int sourceX)
    {
        if (_elements is not null && source is ArrayOfReferences references)
        {
            _values[y, x] = references.CellValueAt(sourceY, sourceX);
            _elements[y, x] = references.ElementAt(sourceY, sourceX);
            return;
        }

        Set(y, x, source[sourceY, sourceX]);
    }

    /// <summary>
    /// Put a value no array holds, such as the padding of <c>EXPAND</c>, at a position.
    /// </summary>
    public void Set(int y, int x, ScalarValue value)
    {
        _values[y, x] = value;
        if (_elements is not null)
            _elements[y, x] = value.ToAnyValue();
    }

    public Array ToArray() => _elements is null ? new ConstArray(_values) : new ArrayOfReferences(_values, _elements);
}
