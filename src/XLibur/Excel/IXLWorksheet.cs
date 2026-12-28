using System;
using System.Collections.Generic;
using System.IO;
using XLibur.Excel.CalcEngine.Exceptions;
using XLibur.Excel.Drawings;

namespace XLibur.Excel;

public enum XLWorksheetVisibility
{
    Visible,
    Hidden,
    VeryHidden
}

public interface IXLWorksheet : IXLRangeBase, IXLProtectable<IXLSheetProtection, XLSheetProtectionElements>
{
    /// <summary>
    /// Gets the workbook that contains this worksheet
    /// </summary>
    XLWorkbook Workbook { get; }

    /// <summary>
    /// Gets or sets the default column width for this worksheet.
    /// </summary>
    double ColumnWidth { get; set; }

    /// <summary>
    /// Gets or sets the default row height for this worksheet.
    /// </summary>
    double RowHeight { get; set; }

    /// <summary>
    /// Gets or sets whether rows are hidden unless shown one by one, as Excel's <c>zeroHeight</c>
    /// does. When <c>true</c>, a row with a value or a formula is shown, and any other row is hidden;
    /// either can be changed with <see cref="IXLRow.Hide"/> and <see cref="IXLRow.Unhide"/>. Hiding the rows below
    /// the data this way costs one attribute in the file, where hiding them one by one writes a
    /// record per row.
    /// </summary>
    /// <remarks>
    /// <para>
    /// A row hidden or shown one by one stays so when this changes. Every other row follows it, and
    /// follows its own cells: giving a hidden empty row a value shows it.
    /// </para>
    /// <para>
    /// <c>Rows(firstRow, XLHelper.MaxRowNumber).Hide()</c> sets this to <c>true</c> when
    /// <c>firstRow</c> is in the top half of the sheet. It hides each row below
    /// <c>firstRow</c> that has a value one by one, and the rows above keep how they look.
    /// A value written below <c>firstRow</c> afterwards shows its row, as above; hide that
    /// row with <see cref="IXLRow.Hide"/>. When <c>firstRow</c> is in the bottom half,
    /// the rows are hidden one by one and this does not change. <c>Unhide()</c> on the same rows
    /// works the other way round.
    /// </para>
    /// </remarks>
    bool RowsHiddenByDefault { get; set; }

    /// <summary>
    /// Gets or sets the name (caption) of this worksheet. The sheet rename also renames a sheet
    /// in formulas and defined names.
    /// </summary>
    string Name { get; set; }

    /// <summary>
    /// Gets or sets the position of the sheet.
    /// <para>When setting the Position, all other sheets' positions are shifted accordingly.</para>
    /// </summary>
    int Position { get; set; }

    /// <summary>
    /// Gets an object to manipulate the sheet's print options.
    /// </summary>
    IXLPageSetup PageSetup { get; }

    /// <summary>
    /// Gets an object to manipulate the Outline levels.
    /// </summary>
    IXLOutline Outline { get; }

    /// <summary>
    /// All hyperlinks in the sheet.
    /// </summary>
    IXLHyperlinks Hyperlinks { get; }

    /// <summary>
    /// Gets the first row of the worksheet.
    /// </summary>
    IXLRow FirstRow();

    /// <summary>
    /// Gets the first non-empty row of the worksheet that contains a cell with a value.
    /// <para>Formatted empty cells do not count.</para>
    /// </summary>
    IXLRow? FirstRowUsed();

    /// <summary>
    /// Gets the first non-empty row of the worksheet that contains a cell with a value.
    /// </summary>
    /// <param name="options">The options to determine whether a cell are used.</param>
    IXLRow? FirstRowUsed(XLCellsUsedOptions options);

    /// <summary>
    /// Gets the last row of the worksheet.
    /// </summary>
    IXLRow LastRow();

    /// <summary>
    /// Gets the last non-empty row of the worksheet that contains a cell with a value.
    /// </summary>
    IXLRow? LastRowUsed();

    /// <summary>
    /// Gets the last non-empty row of the worksheet that contains a cell with a value.
    /// </summary>
    /// <param name="options">The option to determine whether a cell is used.</param>
    IXLRow? LastRowUsed(XLCellsUsedOptions options);

    /// <summary>
    /// Gets the first column of the worksheet.
    /// </summary>
    IXLColumn FirstColumn();

    /// <summary>
    /// Gets the first non-empty column of the worksheet that contains a cell with a value.
    /// </summary>
    IXLColumn? FirstColumnUsed();

    /// <summary>
    /// Gets the first non-empty column of the worksheet that contains a cell with a value.
    /// </summary>
    /// <param name="options">The option to determine whether a cell is used.</param>
    IXLColumn? FirstColumnUsed(XLCellsUsedOptions options);

    /// <summary>
    /// Gets the last column of the worksheet.
    /// </summary>
    IXLColumn LastColumn();

    /// <summary>
    /// Gets the last non-empty column of the worksheet that contains a cell with a value.
    /// </summary>
    IXLColumn? LastColumnUsed();

    /// <summary>
    /// Gets the last non-empty column of the worksheet that contains a cell with a value.
    /// </summary>
    /// <param name="options">The option to determine whether a cell is used.</param>
    IXLColumn? LastColumnUsed(XLCellsUsedOptions options);

    /// <summary>
    /// Gets a collection of all columns in this worksheet.
    /// </summary>
    IXLColumns Columns();

    /// <summary>
    /// Gets a collection of the specified columns in this worksheet, separated by commas.
    /// <para>e.g., Columns("G:H"), Columns("10:11,13:14"), Columns("P:Q,S:T"), Columns("V")</para>
    /// </summary>
    /// <param name="columns">The columns to return.</param>
    IXLColumns Columns(string columns);

    /// <summary>
    /// Gets a collection of the specified columns in this worksheet.
    /// </summary>
    /// <param name="firstColumn">The first column to return.</param>
    /// <param name="lastColumn">The last column to return.</param>
    IXLColumns Columns(string firstColumn, string lastColumn);

    /// <summary>
    /// Gets a collection of the specified columns in this worksheet.
    /// </summary>
    /// <param name="firstColumn">The first column to return.</param>
    /// <param name="lastColumn">The last column to return.</param>
    IXLColumns Columns(int firstColumn, int lastColumn);

    /// <summary>
    /// Gets a collection of all rows in this worksheet.
    /// </summary>
    IXLRows Rows();

    /// <summary>
    /// Gets a collection of the specified rows in this worksheet, separated by commas.
    /// <para>e.g., Rows("4:5"), Rows("7:8,10:11"), Rows("13")</para>
    /// </summary>
    /// <param name="rows">The rows to return.</param>
    IXLRows Rows(string rows);

    /// <summary>
    /// Gets a collection of the specified rows in this worksheet.
    /// </summary>
    /// <param name="firstRow">The first row to return.</param>
    /// <param name="lastRow">The last row to return.</param>
    IXLRows Rows(int firstRow, int lastRow);

    /// <summary>
    /// Gets the specified row of the worksheet.
    /// </summary>
    /// <param name="row">The worksheet's row.</param>
    IXLRow Row(int row);

    /// <summary>
    /// Gets the specified column of the worksheet.
    /// </summary>
    /// <param name="column">The worksheet's column.</param>
    IXLColumn Column(int column);

    /// <summary>
    /// Gets the specified column of the worksheet.
    /// </summary>
    /// <param name="column">The worksheet's column.</param>
    IXLColumn Column(string column);

    /// <summary>
    /// Gets the cell at the specified row and column.
    /// </summary>
    /// <param name="row">The cell's row.</param>
    /// <param name="column">The cell's column.</param>
    IXLCell Cell(int row, int column);

    /// <summary>Gets the cell at the specified address.</summary>
    /// <param name="cellAddressInRange">The cell address in the worksheet.</param>
    /// <exception cref="ArgumentException">Address is not A1 or workbook-scoped named range.</exception>
    IXLCell Cell(string cellAddressInRange);

    /// <summary>
    /// Gets the cell at the specified row and column.
    /// </summary>
    /// <param name="row">The cell's row.</param>
    /// <param name="column">The cell's column.</param>
    IXLCell Cell(int row, string column);

    /// <summary>Gets the cell at the specified address.</summary>
    /// <param name="cellAddressInRange">The cell address in the worksheet.</param>
    IXLCell Cell(IXLAddress cellAddressInRange);

    /// <summary>
    /// Returns the specified range.
    /// </summary>
    /// <param name="rangeAddress">The range boundaries.</param>
    IXLRange Range(IXLRangeAddress rangeAddress);

    /// <summary>Returns the specified range.</summary>
    /// <para>e.g., Range("A1"), Range("A1:C2")</para>
    /// <param name="rangeAddress">The range boundaries.</param>
    /// <exception cref="ArgumentException"><paramref name="rangeAddress"/> is not a valid address or named range.</exception>
    IXLRange Range(string rangeAddress);

    /// <summary>Returns the specified range.</summary>
    /// <param name="firstCell">The first cell in the range.</param>
    /// <param name="lastCell"> The last cell in the range.</param>
    IXLRange Range(IXLCell firstCell, IXLCell lastCell);

    /// <summary>Returns the specified range.</summary>
    /// <param name="firstCellAddress">The first cell address in the worksheet.</param>
    /// <param name="lastCellAddress"> The last cell address in the worksheet.</param>
    IXLRange Range(string firstCellAddress, string lastCellAddress);

    /// <summary>Returns the specified range.</summary>
    /// <param name="firstCellAddress">The first cell address in the worksheet.</param>
    /// <param name="lastCellAddress"> The last cell address in the worksheet.</param>
    IXLRange Range(IXLAddress firstCellAddress, IXLAddress lastCellAddress);

    /// <summary>Returns the specified range.</summary>
    /// <param name="firstCellRow">   The first cell's row of the range to return.</param>
    /// <param name="firstCellColumn">The first cell's column of the range to return.</param>
    /// <param name="lastCellRow">    The last cell's row of the range to return.</param>
    /// <param name="lastCellColumn"> The last cell's column of the range to return.</param>
    /// <returns>.</returns>
    IXLRange Range(int firstCellRow, int firstCellColumn, int lastCellRow, int lastCellColumn);

    /// <summary>Returns a collection of ranges, separated by commas.</summary>
    /// <para>e.g., Ranges("A1"), Ranges("A1:C2"), Ranges("A1:B2,D1:D4")</para>
    /// <param name="ranges">The ranges to return.</param>
    IXLRanges Ranges(string ranges);

    /// <summary>Gets the number of rows in this worksheet.</summary>
    int RowCount();

    /// <summary>Gets the number of columns in this worksheet.</summary>
    int ColumnCount();

    /// <summary>
    /// Collapses all outlined rows.
    /// </summary>
    IXLWorksheet CollapseRows();

    /// <summary>
    /// Collapses the outlined rows of the specified level.
    /// </summary>
    /// <param name="outlineLevel">The outline level.</param>
    IXLWorksheet CollapseRows(int outlineLevel);

    /// <summary>
    /// Collapses all outlined columns.
    /// </summary>
    IXLWorksheet CollapseColumns();

    /// <summary>
    /// Collapses the outlined columns of the specified level.
    /// </summary>
    /// <param name="outlineLevel">The outline level.</param>
    IXLWorksheet CollapseColumns(int outlineLevel);

    /// <summary>
    /// Expands all outlined rows.
    /// </summary>
    IXLWorksheet ExpandRows();

    /// <summary>
    /// Expands the outlined rows of the specified level.
    /// </summary>
    /// <param name="outlineLevel">The outline level.</param>
    IXLWorksheet ExpandRows(int outlineLevel);

    /// <summary>
    /// Expands all outlined columns.
    /// </summary>
    IXLWorksheet ExpandColumns();

    /// <summary>
    /// Expands the outlined columns of the specified level.
    /// </summary>
    /// <param name="outlineLevel">The outline level.</param>
    IXLWorksheet ExpandColumns(int outlineLevel);

    /// <summary>
    /// Deletes this worksheet.
    /// </summary>
    void Delete();

    /// <summary>
    /// Gets an object to manage this worksheet's defined names.
    /// </summary>
    IXLDefinedNames DefinedNames { get; }

    /// <summary>
    /// Gets the specified defined name.
    /// </summary>
    /// <param name="name">Name identifier of defined name, without sheet name.</param>
    /// <exception cref="ArgumentException">The name wasn't found in sheets defined names.</exception>
    IXLDefinedName DefinedName(string name);

    /// <summary>
    /// Gets an object to manage how the worksheet is going to display by Excel.
    /// </summary>
    IXLSheetView SheetView { get; }

    /// <summary>
    /// Gets the Excel table of the given index
    /// </summary>
    /// <param name="index">Index of the table to return</param>
    IXLTable Table(int index);

    /// <summary>
    /// Gets the Excel table of the given name
    /// </summary>
    /// <param name="name">Name of the table to return</param>
    IXLTable Table(string name);

    /// <summary>
    /// Gets an object to manage this worksheet's Excel tables
    /// </summary>
    IXLTables Tables { get; }

    /// <summary>
    /// Copies to the sheet
    /// </summary>
    /// <param name="newSheetName"></param>
    IXLWorksheet CopyTo(string newSheetName);

    IXLWorksheet CopyTo(string newSheetName, int position);

    IXLWorksheet CopyTo(XLWorkbook workbook);

    /// <summary>
    /// Copy a worksheet from this workbook to a different workbook as a new sheet.
    /// </summary>
    /// <param name="workbook">Workbook into which copy this sheet.</param>
    /// <param name="newSheetName">Name of the new sheet in the <paramref name="workbook"/> where will the data be copied. Sheet will be in the last position.</param>
    /// <returns>Newly created sheet in the <paramref name="workbook"/>.</returns>
    IXLWorksheet CopyTo(XLWorkbook workbook, string newSheetName);

    IXLWorksheet CopyTo(XLWorkbook workbook, string newSheetName, int position);

    IXLRange? RangeUsed();

    IXLRange? RangeUsed(XLCellsUsedOptions options);

    IXLDataValidations DataValidations { get; }

    XLWorksheetVisibility Visibility { get; set; }

    IXLWorksheet Hide();

    IXLWorksheet Unhide();

    IXLSortElements SortRows { get; }

    IXLSortElements SortColumns { get; }

    IXLRange Sort();

    IXLRange Sort(string columnsToSortBy, XLSortOrder sortOrder = XLSortOrder.Ascending, bool matchCase = false,
        bool ignoreBlanks = true);

    IXLRange Sort(int columnToSortBy, XLSortOrder sortOrder = XLSortOrder.Ascending, bool matchCase = false,
        bool ignoreBlanks = true);

    IXLRange SortLeftToRight(XLSortOrder sortOrder = XLSortOrder.Ascending, bool matchCase = false,
        bool ignoreBlanks = true);

    IXLCharts Charts { get; }

    bool ShowFormulas { get; set; }

    bool ShowGridLines { get; set; }

    bool ShowOutlineSymbols { get; set; }

    bool ShowRowColHeaders { get; set; }

    bool ShowRuler { get; set; }

    bool ShowWhiteSpace { get; set; }

    bool ShowZeros { get; set; }

    IXLWorksheet SetShowFormulas();
    IXLWorksheet SetShowFormulas(bool value);

    IXLWorksheet SetShowGridLines();
    IXLWorksheet SetShowGridLines(bool value);

    IXLWorksheet SetShowOutlineSymbols();
    IXLWorksheet SetShowOutlineSymbols(bool value);

    IXLWorksheet SetShowRowColHeaders();
    IXLWorksheet SetShowRowColHeaders(bool value);

    IXLWorksheet SetShowRuler();
    IXLWorksheet SetShowRuler(bool value);

    IXLWorksheet SetShowWhiteSpace();
    IXLWorksheet SetShowWhiteSpace(bool value);

    IXLWorksheet SetShowZeros();
    IXLWorksheet SetShowZeros(bool value);

    XLColor TabColor { get; set; }

    IXLWorksheet SetTabColor(XLColor color);

    bool TabSelected { get; set; }

    bool TabActive { get; set; }

    IXLWorksheet SetTabSelected();
    IXLWorksheet SetTabSelected(bool value);

    IXLWorksheet SetTabActive();
    IXLWorksheet SetTabActive(bool value);

    IXLPivotTable PivotTable(string name);

    IXLPivotTables PivotTables { get; }

    /// <summary>
    /// The slicers drawn on this worksheet, whether they filter a pivot table or a table.
    /// </summary>
    /// <remarks>
    /// The worksheet owns its slicers because that is where Excel draws them. What each one filters
    /// is a separate relationship — see <see cref="IXLSlicer.PivotTables"/> and
    /// <see cref="IXLSlicer.Table"/> — and a slicer may filter something on another sheet.
    /// </remarks>
    IXLSlicers Slicers { get; }

    /// <summary>
    /// The timelines drawn on this worksheet. The worksheet owns them; what each one filters is
    /// reached through <see cref="IXLTimeline.PivotTables"/>.
    /// </summary>
    IXLTimelines Timelines { get; }

    bool RightToLeft { get; set; }

    IXLWorksheet SetRightToLeft();
    IXLWorksheet SetRightToLeft(bool value);

    IXLAutoFilter AutoFilter { get; }

    IXLRows RowsUsed(XLCellsUsedOptions options = XLCellsUsedOptions.AllContents, Func<IXLRow, bool>? predicate = null);

    IXLRows RowsUsed(Func<IXLRow, bool>? predicate);

    IXLColumns ColumnsUsed(XLCellsUsedOptions options = XLCellsUsedOptions.AllContents,
        Func<IXLColumn, bool>? predicate = null);

    IXLColumns ColumnsUsed(Func<IXLColumn, bool>? predicate);

    IXLRanges MergedRanges { get; }

    IXLConditionalFormats ConditionalFormats { get; }

    IXLSparklineGroups SparklineGroups { get; }

    IXLRanges SelectedRanges { get; }

    /// <summary>
    /// The active cell of the worksheet.
    /// </summary>
    IXLCell? ActiveCell { get; set; }

    /// <summary>
    /// Sets the active cell and collapses the selection to that single cell. Does NOT change
    /// the scroll position. Use <see cref="FocusCell(string)"/> to also scroll the cell into view.
    /// </summary>
    /// <param name="address">The A1-style address of the cell to activate.</param>
    IXLWorksheet SetActiveCell(string address);

    /// <inheritdoc cref="SetActiveCell(string)"/>
    /// <param name="cell">The cell to activate. Must belong to this worksheet.</param>
    IXLWorksheet SetActiveCell(IXLCell cell);

    /// <summary>
    /// Sets the active cell and selection (like <see cref="SetActiveCell(string)"/>) and scrolls
    /// the sheet so the cell is visible at the top-left of the scrollable region. On a frozen
    /// sheet this sets <c>&lt;pane topLeftCell&gt;</c>; otherwise it sets <c>&lt;sheetView topLeftCell&gt;</c>.
    /// The orthogonal scroll axis is reset to its origin so the cell is not parked off-screen sideways.
    /// </summary>
    /// <param name="address">The A1-style address of the cell to focus.</param>
    IXLWorksheet FocusCell(string address);

    /// <inheritdoc cref="FocusCell(string)"/>
    /// <param name="cell">The cell to focus. Must belong to this worksheet.</param>
    IXLWorksheet FocusCell(IXLCell cell);

    /// <summary>
    /// Evaluate a formula and return a result.
    /// </summary>
    /// <param name="expression">Formula to evaluate.</param>
    /// <param name="formulaAddress">A cell address that is used to provide context for formula calculation (mostly implicit intersection).</param>
    /// <exception cref="XLNoWorksheetContextException">If <paramref name="formulaAddress"/> was needed for some part of calculation and was not supplied.</exception>
    /// <exception cref="XLCircularReferenceException">The expression reads a cell whose formula is part of a circular reference.</exception>
    XLCellValue Evaluate(string expression, string? formulaAddress = null);

    /// <summary>
    /// Evaluates a formula as <see cref="Evaluate"/> does, and returns a refused formula, a circular
    /// reference and an unsupported feature as an <see cref="XLFormulaIssue"/> instead of throwing.
    /// </summary>
    /// <param name="expression">Formula to evaluate.</param>
    /// <param name="formulaAddress">A cell address that is used to provide context for formula calculation (mostly implicit intersection).</param>
    /// <remarks>
    /// A successful result holds the value that <see cref="Evaluate"/> returns. A defect in XLibur is
    /// still thrown, and so is <see cref="XLNoWorksheetContextException"/>: a missing
    /// <paramref name="formulaAddress"/> is a mistake in the call, not a problem in the workbook.
    /// </remarks>
    XLEvaluationResult TryEvaluate(string expression, string? formulaAddress = null);

    /// <summary>
    /// Force recalculation of all cell formulas in the sheet while leaving other sheets without change, even if their dirty cells.
    /// </summary>
    /// <remarks>
    /// The cells of a circular reference, and the formulas that depend on them, are left dirty and
    /// everything else is calculated. Reading one of those cells throws
    /// <see cref="XLCircularReferenceException"/>. A formula the parser cannot read, or one that uses
    /// a feature XLibur does not evaluate, is left dirty the same way, and reading it throws
    /// <see cref="XLibur.Excel.CalcEngine.ExpressionParseException"/> or
    /// <see cref="System.NotImplementedException"/>.
    /// </remarks>
    void RecalculateAllFormulas();

    /// <summary>
    /// Iterate every cell in the worksheet that holds a non-blank value, without
    /// allocating a wrapper per cell. Designed for high-throughput read scenarios
    /// (analytics, ETL) where the overhead of <see cref="IXLCells"/> wrapper
    /// allocation and <c>IEnumerable</c> virtual dispatch is a bottleneck.
    /// </summary>
    /// <returns>
    /// A <c>foreach</c>-compatible <see cref="XLUsedCellEnumerable"/>. Yields each used
    /// cell as a <see cref="XLUsedCell"/> snapshot containing the cell's row, column,
    /// and value. Mutating the worksheet during iteration is not supported.
    /// </returns>
    /// <remarks>
    /// This method is the read-side counterpart to the slice-direct internal write
    /// path used by <c>SheetDataWriter</c>. It surfaces the underlying value slice
    /// directly, skipping the <see cref="IXLCells"/> materialisation pipeline. Use
    /// <c>CellsUsed()</c> when you need the full <see cref="IXLCell"/> API
    /// (style cascade, formula access, comments) or LINQ composition.
    /// </remarks>
    XLUsedCellEnumerable EnumerateUsedCells();

    string Author { get; set; }

    IXLPictures Pictures { get; }

    /// <summary>The drawing shapes on this worksheet: preset geometries and text boxes (<c>xdr:sp</c>).</summary>
    IXLShapes Shapes { get; }

    /// <summary>The picture groups (<c>xdr:grpSp</c>) on this worksheet.</summary>
    IEnumerable<IXLPictureGroup> PictureGroups { get; }

    IXLPicture Picture(string pictureName);

    IXLPicture AddPicture(Stream stream);

    IXLPicture AddPicture(Stream stream, string name);

    IXLPicture AddPicture(Stream stream, XLPictureFormat format);

    IXLPicture AddPicture(Stream stream, XLPictureFormat format, string name);

    IXLPicture AddPicture(string imageFile);

    IXLPicture AddPicture(string imageFile, string name);

    /// <summary>
    /// Sets a cell value directly at the given row and column without allocating
    /// an intermediate <see cref="IXLCell"/> object. This is significantly faster
    /// for bulk data population scenarios.
    /// </summary>
    /// <remarks>
    /// <para>This method only sets the cell value and adjusts the number format
    /// for date/time types. It does not clear formulas, check merged ranges,
    /// or refresh table headers. Use <see cref="IXLCell.SetValue"/> for the
    /// full-featured API.</para>
    /// <para>Formulas that read the cell are marked for recalculation, as they are
    /// when a cell's value is set.</para>
    /// </remarks>
    /// <param name="row">Row number (1-based).</param>
    /// <param name="column">Column number (1-based).</param>
    /// <param name="value">The value to set.</param>
    /// <exception cref="System.InvalidOperationException">The cell is one of the cells of a larger array
    /// formula.</exception>
    void SetCellValue(int row, int column, XLCellValue value);

    /// <summary>
    /// Reads the value of a cell and converts it to <typeparamref name="T"/>, without creating a cell
    /// object. It gives the same result as <c>Cell(row, column).GetValue&lt;T&gt;()</c>, and it is the
    /// cheaper call when a program reads many cells by coordinates.
    /// </summary>
    /// <remarks>
    /// <para>If the cell holds a formula that needs recalculation, the formula is evaluated first, as
    /// <see cref="IXLCell.Value"/> does.</para>
    /// <para>The conversion rules are those of <see cref="IXLCell.GetValue{T}"/>.</para>
    /// </remarks>
    /// <typeparam name="T">The type to convert the value to.</typeparam>
    /// <param name="row">Row number (1-based).</param>
    /// <param name="column">Column number (1-based).</param>
    /// <returns>The converted value.</returns>
    /// <exception cref="InvalidCastException">The value cannot be converted to <typeparamref name="T"/>,
    /// or the formula in the cell cannot be evaluated. The message names the cell and the type, as
    /// <see cref="IXLCell.GetValue{T}"/> does.</exception>
    /// <exception cref="ArgumentOutOfRangeException"><paramref name="row"/> or <paramref name="column"/> is outside the sheet.</exception>
    T GetValue<T>(int row, int column);
}
