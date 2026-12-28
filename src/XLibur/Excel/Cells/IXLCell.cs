using System;
using System.Diagnostics.CodeAnalysis;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using XLibur.Excel.Drawings;

namespace XLibur.Excel;

public interface IXLCell
{
    /// <summary>
    /// Is this cell the <see cref="IXLWorksheet.ActiveCell">active cell of the worksheet</see>?
    /// Setting false deactivates a cell only when the cell is currently active. 
    /// </summary>
    bool Active { get; set; }

    /// <summary>Gets this cell's address, relative to the worksheet.</summary>
    /// <value>The cell's address.</value>
    XLAddress Address { get; }

    /// <summary>
    /// Get the value of a cell without evaluation of a formula. If the cell contains
    /// a formula, it returns the last calculated value or a blank value. If the cell
    /// doesn't contain a formula, it returns same value as <see cref="Value"/>.
    /// May hold invalid value when <see cref="NeedsRecalculation"/> flag is True.
    /// </summary>
    /// <remarks>Can be useful to decrease the number of formula evaluations.</remarks>
    XLCellValue CachedValue { get; }

    /// <summary>
    /// Returns the current region. The current region is a range bounded by any combination of blank rows and blank columns
    /// </summary>
    /// <value>
    /// The current region.
    /// </value>
    IXLRange CurrentRegion { get; }

    /// <summary>
    /// Gets the type of this cell's data.
    /// </summary>
    /// <value>
    /// The type of the cell's data.
    /// </value>
    XLDataType DataType { get; }

    /// <summary>
    /// Gets or sets the cell's formula with A1 references.
    /// </summary>
    /// <remarks>
    /// Setter trims the formula and if formula starts with an <c>=</c>, it is removed. If the
    /// formula contains unprefixed future function (e.g. <c>CONCAT</c>), it will be correctly
    /// prefixed (e.g. <c>_xlfn.CONCAT</c>).
    /// </remarks>
    /// <value>The formula with A1 references.</value>
    string FormulaA1 { get; set; }

    /// <summary>
    /// Gets or sets the cell's formula with R1C1 references.
    /// </summary>
    /// <remarks>
    /// Setter trims the formula and if formula starts with an <c>=</c>, it is removed. If the
    /// formula contains unprefixed future function (e.g. <c>CONCAT</c>), it will be correctly
    /// prefixed (e.g. <c>_xlfn.CONCAT</c>).
    /// </remarks>
    /// <value>The formula with R1C1 references.</value>
    string FormulaR1C1 { get; set; }

    /// <summary>
    /// An indication that the value of this cell is calculated by an array formula
    /// that calculates values for cells in the referenced address. Null if not part of such a formula.
    /// </summary>
    /// <exception cref="ArgumentException">Set to <c>null</c>, or to a range that does not start at the
    /// formula's first cell, on an array or data table formula.</exception>
    IXLRangeAddress? FormulaReference { get; set; }

    bool HasArrayFormula { get; }

    bool HasComment { get; }

    /// <summary>
    /// Returns <c>true</c> if the cell carries an Office 365 style comment thread. Mutually
    /// exclusive with <see cref="HasComment"/>.
    /// </summary>
    bool HasThreadedComment { get; }

    bool HasDataValidation { get; }

    bool HasFormula { get; }

    bool HasHyperlink { get; }

    bool HasRichText { get; }

    bool HasSparkline { get; }

    /// <summary>
    /// Returns <c>true</c> if the cell contains an in-cell image ("Place in Cell" feature, Excel 365+).
    /// </summary>
    bool HasCellImage { get; }

    /// <summary>
    /// Set an in-cell image on this cell, replacing any existing value or formula.
    /// The image format is auto-detected from the stream content.
    /// </summary>
    /// <param name="imageStream">Stream containing image data.</param>
    /// <param name="format">Image format.</param>
    /// <param name="altText">Alt text for accessibility.</param>
    /// <exception cref="NotSupportedException">The workbook was loaded with rich values that are
    /// not in-cell images, such as data types. XLibur keeps them as loaded, but cannot write them
    /// together with new in-cell images.</exception>
    IXLCell SetCellImage(Stream imageStream, XLPictureFormat format, string altText = "");

    /// <summary>
    /// Remove the in-cell image from this cell. The cell is left blank. Does nothing if the cell
    /// has no in-cell image.
    /// </summary>
    void RemoveCellImage();

    /// <summary>
    /// Flag indicating that a previously calculated cell value may be not valid anymore and has to be re-evaluated.
    /// Only cells with formula may return <c>true</c>, value cells always return <c>false</c>.
    /// </summary>
    bool NeedsRecalculation { get; }

    /// <summary>
    /// Gets or sets a value indicating whether this cell's text should be shared or not.
    /// </summary>
    /// <value>
    ///   If false, the cell's text will not be shared and stored as an inline value.
    /// </value>
    bool ShareString { get; set; }

    IXLSparkline? Sparkline { get; }

    /// <summary>
    /// Gets or sets the cell's style.
    /// </summary>
    IXLStyle Style { get; set; }

    /// <summary>
    /// Gets or sets the cell's value.
    /// <para>
    /// Getter will return the value of a cell or value of a formula. Getter will evaluate a formula, if the cell
    /// <see cref="NeedsRecalculation"/>, before returning up-to-date value.
    /// </para>
    /// <para>
    /// Setter will clear a formula if the cell contains a formula. A value set in a cell that a
    /// dynamic-array formula spilled into stays there, and the formula shows <c>#SPILL!</c>.
    /// If the value is a text that starts with a single quote, setter will prefix the value with a single quote through
    /// <see cref="IXLStyle.IncludeQuotePrefix"/> in Excel too and the value of cell is set to to non-quoted text.
    /// </para>
    /// </summary>
    /// <exception cref="System.InvalidOperationException">On set, when the cell is one of the cells of a
    /// larger array formula. As in Excel, only all of its cells can change, for example through
    /// <see cref="IXLRangeBase.Value"/>.</exception>
    XLCellValue Value { get; set; }

    /// <summary>
    /// Reads <see cref="Value"/>, evaluating the formula first if the cell
    /// <see cref="NeedsRecalculation"/>, and returns a refused formula, a circular reference and an
    /// unsupported feature as an <see cref="XLFormulaIssue"/> instead of throwing.
    /// </summary>
    /// <remarks>
    /// A successful result holds the value that <see cref="Value"/> returns, an Excel error value such
    /// as <c>#DIV/0!</c> included. After a failure the cell is left as <see cref="Value"/> leaves it:
    /// dirty, with no new cached value, so repeating the call gives the same issue. A defect in XLibur
    /// is still thrown.
    /// </remarks>
    XLEvaluationResult TryEvaluate();

    IXLWorksheet Worksheet { get; }

    /// <summary>
    /// Should the cell show phonetic (i.e., furigana) above the rich text of the cell?
    /// It shows phonetic runs in the rich text, it is not autogenerated. Default
    /// is <c>false</c>.
    /// </summary>
    bool ShowPhonetic { get; set; }

    IXLConditionalFormat AddConditionalFormat();

    /// <summary>
    /// Creates a named range out of this cell.
    /// <para>If the named range exists, it will add this range to that named range.</para>
    /// <para>The default scope for the named range is Workbook.</para>
    /// </summary>
    /// <param name="rangeName">Name of the range.</param>
    IXLCell AddToNamed(string rangeName);

    /// <summary>
    /// Creates a named range out of this cell.
    /// <para>If the named range exists, it will add this range to that named range.</para>
    /// <param name="rangeName">Name of the range.</param>
    /// <param name="scope">The scope for the named range.</param>
    /// </summary>
    IXLCell AddToNamed(string rangeName, XLScope scope);

    /// <summary>
    /// Creates a named range out of this cell.
    /// <para>If the named range exists, it will add this range to that named range.</para>
    /// <param name="rangeName">Name of the range.</param>
    /// <param name="scope">The scope for the named range.</param>
    /// <param name="comment">The comments for the named range.</param>
    /// </summary>
    IXLCell AddToNamed(string rangeName, XLScope scope, string comment);

    /// <summary>
    /// Returns this cell as an IXLRange.
    /// </summary>
    IXLRange AsRange();

    IXLCell CellAbove();

    IXLCell CellAbove(int step);

    IXLCell CellBelow();

    IXLCell CellBelow(int step);

    IXLCell CellLeft();

    IXLCell CellLeft(int step);

    IXLCell CellRight();

    IXLCell CellRight(int step);

    /// <summary>
    /// Clears the contents of this cell.
    /// </summary>
    /// <param name="clearOptions">Specify what you want to clear.</param>
    IXLCell Clear(XLClearOptions clearOptions = XLClearOptions.All);

    IXLCell CopyFrom(IXLCell otherCell);

    IXLCell CopyFrom(string otherCell);

    /// <summary>
    /// Copy range content to an area of the same size starting at the cell.
    /// The original content of cells is overwritten.
    /// </summary>
    /// <param name="rangeBase">Range whose content to copy.</param>
    /// <returns>This cell.</returns>
    IXLCell CopyFrom(IXLRangeBase rangeBase);

    IXLCell CopyTo(IXLCell target);

    IXLCell CopyTo(string target);

    /// <summary>
    /// Creates a new comment for the cell, replacing the existing one.
    /// </summary>
    IXLComment CreateComment();

    /// <summary>
    /// Creates a new data validation rule for the cell, replacing the existing one.
    /// </summary>
    IXLDataValidation CreateDataValidation();

    /// <summary>
    /// Creates a new hyperlink replacing the existing one.
    /// </summary>
    XLHyperlink CreateHyperlink();

    /// <summary>
    /// Replaces a value of the cell with a newly created rich text object, which starts with the
    /// text of the value. A formula of the cell is removed.
    /// </summary>
    IXLRichText CreateRichText();

    /// <summary>
    /// Deletes the current cell and shifts the surrounding cells according to the shiftDeleteCells parameter.
    /// </summary>
    /// <param name="shiftDeleteCells">How to shift the surrounding cells.</param>
    void Delete(XLShiftDeletedCells shiftDeleteCells);

    /// <summary>
    /// Returns the comment for the cell or create a new instance if there is no comment on the cell.
    /// </summary>
    IXLComment GetComment();

    /// <summary>
    /// Returns the root of the cell's comment thread, or null when the cell has none. Unlike
    /// <see cref="GetComment"/> this never creates one — use <see cref="CreateThreadedComment"/>.
    /// </summary>
    IXLThreadedComment? GetThreadedComment();

    /// <summary>
    /// Starts a comment thread on the cell, replacing any thread already there.
    /// </summary>
    /// <param name="author">
    /// The thread author. A person from another workbook is matched against this workbook's
    /// <see cref="IXLWorkbook.Persons"/> by display name and identity provider, and added when absent.
    /// </param>
    /// <param name="text">The text of the first comment in the thread.</param>
    /// <exception cref="InvalidOperationException">
    /// When the cell already has a legacy note. A cell cannot carry both.
    /// </exception>
    IXLThreadedComment CreateThreadedComment(IXLPerson author, string text);

    /// <summary>
    /// Returns a data validation rule assigned to the cell, if any, or creates a new instance of data validation rule if no rule exists.
    /// </summary>
    IXLDataValidation GetDataValidation();

    /// <summary>
    /// Gets the cell's value as a Boolean.
    /// </summary>
    /// <remarks>Shortcut for <c>Value.GetBoolean()</c></remarks>
    /// <exception cref="InvalidCastException">If the value of the cell is not a logical.</exception>
    bool GetBoolean();

    /// <summary>
    /// Gets the cell's value as a Double.
    /// </summary>
    /// <remarks>Shortcut for <c>Value.GetNumber()</c></remarks>
    /// <exception cref="InvalidCastException">If the value of the cell is not a number.</exception>
    double GetDouble();

    /// <summary>
    /// Gets the cell's value as a String.
    /// </summary>
    /// <remarks>Shortcut for <c>Value.GetText()</c>. Returned value is never null.</remarks>
    /// <exception cref="InvalidCastException">If the value of the cell is not a text.</exception>
    string GetText();

    /// <summary>
    /// Gets the cell's value as a XLError.
    /// </summary>
    /// <remarks>Shortcut for <c>Value.GetError()</c></remarks>
    /// <exception cref="InvalidCastException">If the value of the cell is not an error.</exception>
    XLError GetError();

    /// <summary>
    /// Gets the cell's value as a DateTime.
    /// </summary>
    /// <remarks>Shortcut for <c>Value.GetDateTime()</c></remarks>
    /// <exception cref="InvalidCastException">If the value of the cell is not a DateTime.</exception>
    DateTime GetDateTime();

    /// <summary>
    /// Gets the cell's value as a TimeSpan.
    /// </summary>
    /// <remarks>Shortcut for <c>Value.GetTimeSpan()</c></remarks>
    /// <exception cref="InvalidCastException">If the value of the cell is not a TimeSpan.</exception>
    TimeSpan GetTimeSpan();

    /// <summary>
    /// Try to get cell's value converted to the T type.
    /// <para>
    /// Supported <typeparamref name="T"/> types:
    /// <list type="bullet">
    ///   <item>Boolean - uses a logic of <see cref="XLCellValue.TryConvert(out Boolean)"/></item>
    ///   <item>Number (<c>s/byte</c>, <c>u/short</c>, <c>u/int</c>, <c>u/long</c>, <c>float</c>, <c>double</c>, or <c>decimal</c>)
    ///         - uses a logic of <see cref="XLCellValue.TryConvert(out Double, System.Globalization.CultureInfo)"/> and succeeds,
    ///         if the value fits into the target type.</item>
    ///   <item>String - sets the result to a text representation of a cell value (using current culture).</item>
    ///   <item>DateTime - uses a logic of <see cref="XLCellValue.TryConvert(out DateTime)"/>, but a number is a
    ///         serial of the workbook's date system: 42383 is 2020-01-15 in a workbook that uses the 1904 date system.</item>
    ///   <item>TimeSpan - uses a logic of <see cref="XLCellValue.TryConvert(out TimeSpan, System.Globalization.CultureInfo)"/></item>
    ///   <item>XLError - if the value is of type <see cref="XLDataType.Error"/>, it will return the value.</item>
    ///   <item>Enum - tries to parse a value to a member by comparing the text of a cell value and a member name.</item>
    /// </list>
    /// </para>
    /// <para>
    /// If the <typeparamref name="T"/> is a nullable value type and the value of cell is blank or empty string, return null value.
    /// </para>
    /// <para>
    /// If the cell value can't be determined because formula function is not implemented, the method always returns <c>false</c>.
    /// </para>
    /// </summary>
    /// <typeparam name="T">The requested type into which will the value be converted.</typeparam>
    /// <param name="value">Value to store the value.</param>
    /// <returns><c>true</c> if the value was converted and the result is in the <paramref name="value"/>, <c>false</c> otherwise.</returns>
    bool TryGetValue<T>(out T value);

    /// <summary>
    /// <inheritdoc cref="TryGetValue{T}"/>
    /// </summary>
    /// <remarks>Conversion logic is identical with <see cref="TryGetValue{T}"/>.</remarks>
    /// <typeparam name="T">The requested type into which will the value be converted.</typeparam>
    /// <exception cref="InvalidCastException">If the value can't be converted to the type of T</exception>
    T GetValue<T>();

    /// <summary>
    /// Return cell's value represented as a string. Doesn't use cell's formatting or style.
    /// </summary>
    string GetString();

    /// <summary>
    /// Gets the cell's value formatted depending on the cell's data type and style.
    /// </summary>
    /// <param name="culture">Culture used to format the string. If <c>null</c> (default value), use current culture.</param>
    string GetFormattedString(CultureInfo? culture = null);

    /// <summary>
    /// Returns a hyperlink for the cell, if any, or creates a new instance is there is no hyperlink.
    /// </summary>
    XLHyperlink GetHyperlink();

    /// <summary>
    /// Returns the value of the cell if it formatted as a rich text.
    /// </summary>
    /// <remarks>
    /// A cell without a rich text gets one, as from <see cref="CreateRichText"/>, but keeps its formula
    /// until the rich text is changed.
    /// </remarks>
    IXLRichText GetRichText();

    IXLCells InsertCellsAbove(int numberOfRows);

    IXLCells InsertCellsAfter(int numberOfColumns);

    IXLCells InsertCellsBefore(int numberOfColumns);

    IXLCells InsertCellsBelow(int numberOfRows);

    /// <summary>
    /// Inserts the IEnumerable data elements and returns the range it occupies.
    /// The data takes the place of the formulas in the range.
    /// </summary>
    /// <param name="data">The IEnumerable data.</param>
    [RequiresUnreferencedCode("Reads the public fields and properties of the item type by reflection, which trimming can remove.")]
    [RequiresDynamicCode("Builds arrays of the items' runtime types, which native AOT cannot always precompile.")]
    IXLRange? InsertData(IEnumerable data);

    /// <summary>
    /// Inserts the IEnumerable data elements and returns the range it occupies.
    /// The data takes the place of the formulas in the range.
    /// </summary>
    /// <param name="data">The IEnumerable data.</param>
    /// <param name="transpose">if set to <c>true</c> the data will be transposed before inserting.</param>
    [RequiresUnreferencedCode("Reads the public fields and properties of the item type by reflection, which trimming can remove.")]
    [RequiresDynamicCode("Builds arrays of the items' runtime types, which native AOT cannot always precompile.")]
    IXLRange? InsertData(IEnumerable data, bool transpose);

    /// <summary>
    /// Inserts the data of a data table. The data takes the place of the formulas in the range.
    /// </summary>
    /// <param name="dataTable">The data table.</param>
    /// <returns>The range occupied by the inserted data</returns>
    IXLRange? InsertData(DataTable dataTable);

    /// <summary>
    /// Inserts the IEnumerable data elements as a table and returns it.
    /// <para>The new table will receive a generic name: Table#</para>
    /// </summary>
    /// <param name="data">The table data.</param>
    [RequiresUnreferencedCode("Reads the public fields and properties of the item type by reflection, which trimming can remove.")]
    [RequiresDynamicCode("Builds arrays of the items' runtime types, which native AOT cannot always precompile.")]
    IXLTable InsertTable<T>(IEnumerable<T> data);

    /// <summary>
    /// Inserts the IEnumerable data elements as a table and returns it.
    /// <para>The new table will receive a generic name: Table#</para>
    /// </summary>
    /// <param name="data">The table data.</param>
    /// <param name="createTable">
    /// if set to <c>true</c> it will create an Excel table.
    /// <para>if set to <c>false</c> the table will be created in memory.</para>
    /// </param>
    [RequiresUnreferencedCode("Reads the public fields and properties of the item type by reflection, which trimming can remove.")]
    [RequiresDynamicCode("Builds arrays of the items' runtime types, which native AOT cannot always precompile.")]
    IXLTable InsertTable<T>(IEnumerable<T> data, bool createTable);

    /// <summary>
    /// Creates an Excel table from the given IEnumerable data elements.
    /// </summary>
    /// <param name="data">The table data.</param>
    /// <param name="tableName">Name of the table.</param>
    [RequiresUnreferencedCode("Reads the public fields and properties of the item type by reflection, which trimming can remove.")]
    [RequiresDynamicCode("Builds arrays of the items' runtime types, which native AOT cannot always precompile.")]
    IXLTable InsertTable<T>(IEnumerable<T> data, string tableName);

    /// <summary>
    /// Inserts the IEnumerable data elements as a table and returns it.
    /// </summary>
    /// <param name="data">The table data.</param>
    /// <param name="tableName">Name of the table.</param>
    /// <param name="createTable">
    /// if set to <c>true</c> it will create an Excel table.
    /// <para>if set to <c>false</c> the table will be created in memory.</para>
    /// </param>
    [RequiresUnreferencedCode("Reads the public fields and properties of the item type by reflection, which trimming can remove.")]
    [RequiresDynamicCode("Builds arrays of the items' runtime types, which native AOT cannot always precompile.")]
    IXLTable InsertTable<T>(IEnumerable<T> data, string tableName, bool createTable);

    /// <summary>
    /// Inserts the DataTable data elements as a table and returns it.
    /// <para>The new table will receive a generic name: Table#</para>
    /// </summary>
    /// <param name="data">The table data.</param>
    IXLTable? InsertTable(DataTable data);

    /// <summary>
    /// Inserts the DataTable data elements as a table and returns it.
    /// <para>The new table will receive a generic name: Table#</para>
    /// </summary>
    /// <param name="data">The table data.</param>
    /// <param name="createTable">
    /// if set to <c>true</c> it will create an Excel table.
    /// <para>if set to <c>false</c> the table will be created in memory.</para>
    /// </param>
    IXLTable? InsertTable(DataTable data, bool createTable);

    /// <summary>
    /// Creates an Excel table from the given DataTable data elements.
    /// </summary>
    /// <param name="data">The table data.</param>
    /// <param name="tableName">Name of the table.</param>
    IXLTable? InsertTable(DataTable data, string tableName);

    /// <summary>
    /// Inserts the DataTable data elements as a table and returns it.
    /// </summary>
    /// <param name="data">The table data.</param>
    /// <param name="tableName">Name of the table.</param>
    /// <param name="createTable">
    /// if set to <c>true</c> it will create an Excel table.
    /// <para>if set to <c>false</c> the table will be created in memory.</para>
    /// </param>
    IXLTable? InsertTable(DataTable data, string? tableName, bool createTable);

    /// <summary>
    /// Invalidate <see cref="CachedValue"/> so the formula will be re-evaluated next time <see cref="Value"/> is accessed.
    /// If cell does not contain formula nothing happens.
    /// </summary>
    void InvalidateFormula();

    bool IsEmpty();

    bool IsEmpty(XLCellsUsedOptions options);

    bool IsMerged();

    IXLRange? MergedRange();

    void Select();

    IXLCell SetActive(bool value = true);

    /// <summary>
    /// Makes this cell the active cell, collapses the selection to it, and scrolls the sheet so
    /// the cell is visible at the top-left of the scrollable region. Equivalent to
    /// <see cref="IXLWorksheet.FocusCell(IXLCell)"/> for this cell.
    /// </summary>
    IXLCell Focus();

    IXLCell SetFormulaA1(string formula);

    /// <summary>
    /// Set a formula that uses the Excel 365+ dynamic array engine. Unlike
    /// <see cref="SetFormulaA1"/>, a dynamic array formula won't get the
    /// implicit intersection operator <c>@</c> prepended by Excel. Use this
    /// for modern functions such as <c>IMAGE</c>, <c>FILTER</c>,
    /// <c>SORT</c>, <c>UNIQUE</c>, <c>SEQUENCE</c>, etc.
    /// </summary>
    /// <param name="formula">Formula text (with or without leading <c>=</c>).</param>
    IXLCell SetDynamicFormulaA1(string formula);

    IXLCell SetFormulaR1C1(string formula);

    /// <summary>
    /// Set a hyperlink of a cell. When a user clicks on a cell with hyperlink,
    /// the Excel opens the target or moves the cursor to the target cells in a
    /// worksheet. The text of hyperlink is a cell value, the hyperlink
    /// target and tooltip are defined by the <paramref name="hyperlink"/>
    /// parameter.
    /// </summary>
    /// <remarks>
    /// If the cell uses worksheet style, the method also sets <see cref="XLThemeColor.Hyperlink">
    /// hyperlink font color from theme</see> and the underline property.
    /// </remarks>
    /// <param name="hyperlink">The new cell hyperlink. Use <c>null</c> to
    ///   remove the hyperlink.</param>
    void SetHyperlink(XLHyperlink? hyperlink);

    /// <inheritdoc cref="Value"/>
    /// <returns>This cell.</returns>
    IXLCell SetValue(XLCellValue value);

    XLTableCellType TableCellType();

    /// <summary>
    /// Returns a string that represents the current state of the cell according to the format.
    /// </summary>
    /// <param name="format">A: address, F: formula, NF: number format, BG: background color, FG: foreground color, V: formatted value</param>
    string ToString(string format);

    IXLColumn WorksheetColumn();

    IXLRow WorksheetRow();
}
