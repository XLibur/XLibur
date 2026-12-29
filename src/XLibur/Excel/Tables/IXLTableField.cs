namespace XLibur.Excel;

public enum XLTotalsRowFunction
{
    None,
    Sum,
    Minimum,
    Maximum,
    Average,
    Count,
    CountNumbers,
    StandardDeviation,
    Variance,
    Custom
}

public interface IXLTableField
{
    /// <summary>
    /// Gets the corresponding column for this table field.
    /// Includes the header and footer cells
    /// </summary>
    /// <value>
    /// The column.
    /// </value>
    IXLRangeColumn Column { get; }

    /// <summary>
    /// Gets the collection of data cells for this field
    /// Excludes the header and footer cells
    /// </summary>
    /// <value>
    /// The data cells
    /// </value>
    IXLCells DataCells { get; }

    /// <summary>
    /// Gets the footer cell for the table field.
    /// </summary>
    /// <value>
    /// The footer cell. <c>null</c>, if the table
    /// doesn't have set <see cref="IXLTable.ShowTotalsRow"/>.
    /// </value>
    IXLCell? TotalsCell { get; }

    /// <summary>
    /// Gets the header cell for the table field.
    /// </summary>
    /// <value>
    /// The header cell.<c>null</c>, if the table
    /// doesn't have set <see cref="IXLTable.ShowHeaderRow"/>.
    /// </value>
    IXLCell? HeaderCell { get; }

    /// <summary>
    /// Gets the index of the column (0-based).
    /// </summary>
    /// <value>
    /// The index.
    /// </value>
    int Index { get; }

    /// <summary>
    /// Gets or sets the name/header of this table field.
    /// The corresponding header cell's value will change if you set this.
    /// </summary>
    /// <value>
    /// The name.
    /// </value>
    string Name { get; set; }

    /// <summary>
    /// Gets the underlying table for this table field.
    /// </summary>
    IXLTable Table { get; }

    /// <summary>
    /// Gets or sets the totals row formula in A1 format. While <see cref="IXLTable.ShowTotalsRow"/> is
    /// <c>false</c>, the field keeps the formula, and the totals cell gets it when the row is turned on.
    /// </summary>
    /// <value>
    /// The totals row formula a1.
    /// </value>
    string TotalsRowFormulaA1 { get; set; }

    /// <summary>
    /// Gets or sets the totals row formula in R1C1 format. While <see cref="IXLTable.ShowTotalsRow"/> is
    /// <c>false</c>, the formula is relative to the cell below the last row of the table.
    /// </summary>
    /// <value>
    /// The totals row formula r1 c1.
    /// </value>
    string TotalsRowFormulaR1C1 { get; set; }

    /// <summary>
    /// Gets or sets the total row function. While <see cref="IXLTable.ShowTotalsRow"/> is <c>false</c>,
    /// the field keeps the function, and the totals cell gets its formula when the row is turned on.
    /// </summary>
    /// <value>
    /// The total row function.
    /// </value>
    XLTotalsRowFunction TotalsRowFunction { get; set; }

    /// <summary>
    /// Gets or sets the total row label (the leftmost cell in the totals row). While
    /// <see cref="IXLTable.ShowTotalsRow"/> is <c>false</c>, the field keeps the label, and the totals cell
    /// gets it when the row is turned on.
    /// </summary>
    /// <value>
    /// The total row label.
    /// </value>
    string? TotalsRowLabel { get; set; }

    /// <summary>
    /// Deletes this table field from the table.
    /// </summary>
    void Delete();

    /// <summary>
    /// Determines whether all cells in this table field have a consistent data type.
    /// </summary>
    bool IsConsistentDataType();

    /// <summary>
    /// Determines whether all cells in this table field have a consistent formula.
    /// </summary>
    bool IsConsistentFormula();

    /// <summary>
    /// Determines whether all cells in this table field have a consistent style.
    /// </summary>
    bool IsConsistentStyle();
}
