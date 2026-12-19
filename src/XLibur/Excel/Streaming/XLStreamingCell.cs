namespace XLibur.Excel.Streaming;

/// <summary>
/// One cell of the current row of an <see cref="XLStreamingSheetReader"/>. It is a plain value, so a copy taken
/// out of <see cref="XLStreamingSheetReader.Cells"/> stays valid after the reader moves on.
/// </summary>
public readonly struct XLStreamingCell
{
    internal XLStreamingCell(int columnNumber, XLCellValue value, int styleIndex, bool hasFormula, string? formulaA1)
    {
        ColumnNumber = columnNumber;
        Value = value;
        StyleIndex = styleIndex;
        HasFormula = hasFormula;
        FormulaA1 = formulaA1;
    }

    /// <summary>The 1-based column number.</summary>
    public int ColumnNumber { get; }

    /// <summary>
    /// The value as <see cref="XLWorkbook"/> loads it into <see cref="IXLCell.CachedValue"/>. For a formula cell
    /// this is the result the file holds, and <see cref="Blank.Value"/> when it holds none.
    /// </summary>
    public XLCellValue Value { get; }

    /// <summary>
    /// The cell's index in the workbook's cell formats, the <c>s</c> attribute, or 0 when it has none. See
    /// <see cref="XLStreamingReader.GetNumberFormat"/>.
    /// </summary>
    public int StyleIndex { get; }

    /// <summary>
    /// Whether the cell has an <c>&lt;f&gt;</c> element. It is set without
    /// <see cref="XLStreamingReaderOptions.ReadFormulas"/> too. The cells of an array formula other than its
    /// first have none, where <see cref="IXLCell.HasFormula"/> is true for them.
    /// </summary>
    public bool HasFormula { get; }

    /// <summary>
    /// The formula in A1 notation, without '=', when <see cref="XLStreamingReaderOptions.ReadFormulas"/> is set,
    /// as <see cref="IXLCell.FormulaA1"/> gives it. Each cell of a shared formula gets its own text. Otherwise
    /// null, and null for an <c>&lt;f&gt;</c> the model loads no formula from.
    /// </summary>
    public string? FormulaA1 { get; }
}
