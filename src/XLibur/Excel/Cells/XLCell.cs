using System;
using System.Diagnostics.CodeAnalysis;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using XLibur.Excel.CalcEngine;
using XLibur.Excel.CalcEngine.Exceptions;
using XLibur.Excel.Coordinates;
using XLibur.Excel.Drawings;
using XLibur.Excel.InsertData;
using XLibur.Excel.RichText;
using XLibur.Excel.Tables;
using XLibur.Extensions;
using XLibur.Graphics;

namespace XLibur.Excel;

[DebuggerDisplay("{Address}")]
internal sealed class XLCell : XLStylizedBase, IXLCell, IXLStylized
{
    private readonly XLCellsCollection _cellsCollection;

    private readonly Point _point;

    internal XLCell(XLWorksheet worksheet, int row, int column)
        : this(worksheet, new Point(row, column))
    {
    }

    internal XLCell(XLWorksheet worksheet, Point point)
    {
        _cellsCollection = worksheet.Internals.CellsCollection;
        _point = point;
    }

    public XLWorksheet Worksheet => _cellsCollection.Worksheet;

    public XLAddress Address => new(Worksheet, _point.Row, _point.Column, false, false);

    internal Point SheetPoint => _point;

    #region Slice fields

    /// <summary>
    /// A flag indicating if a string should be stored in the shared table or inline.
    /// </summary>
    public bool ShareString
    {
        get => _cellsCollection.ValueSlice.GetShareString(SheetPoint);
        set => _cellsCollection.ValueSlice.SetShareString(SheetPoint, value);
    }

    /// <summary>
    /// Gets the effective style by resolving inheritance (cell → row → column → worksheet).
    /// Sets an explicit style on the cell, overriding inheritance.
    /// </summary>
    internal override XLStyleValue StyleValue
    {
        get => GetInheritedStyle();
        private protected set => _cellsCollection.StyleSlice.Set(_point, value);
    }

    private protected override XLStyle GetStyleFacade() => _cellsCollection.GetCellStyle(this);

    internal int MemorySstId => _cellsCollection.ValueSlice.GetShareStringId(SheetPoint);

    internal XLImmutableRichText? RichText => SliceRichText;

    internal XLCellValue SliceCellValue
    {
        get => _cellsCollection.ValueSlice.GetCellValue(SheetPoint);
        set
        {
            _cellsCollection.ValueSlice.SetCellValue(SheetPoint, value);
            Worksheet.Workbook.CalcEngine.MarkDirty(Worksheet, SheetPoint);
        }
    }

    internal XLImmutableRichText? SliceRichText
    {
        get => _cellsCollection.ValueSlice.GetRichText(SheetPoint);
        set => _cellsCollection.ValueSlice.SetRichText(SheetPoint, value!);
    }

    internal XLComment? SliceComment
    {
        get => _cellsCollection.MiscSlice[_point].Comment;
        set
        {
            ref readonly var original = ref _cellsCollection.MiscSlice.RefAt(_point);
            if (original.Comment != value)
            {
                var modified = original;
                modified.Comment = value;
                _cellsCollection.MiscSlice.Set(_point, in modified);
            }
        }
    }

    internal XLThreadedComment? SliceThreadedComment
    {
        get => _cellsCollection.MiscSlice[_point].ThreadedComment;
        set
        {
            ref readonly var original = ref _cellsCollection.MiscSlice.RefAt(_point);
            if (original.ThreadedComment != value)
            {
                var modified = original;
                modified.ThreadedComment = value;
                _cellsCollection.MiscSlice.Set(_point, in modified);
            }
        }
    }

    internal uint? CellMetaIndex
    {
        get => _cellsCollection.MiscSlice[_point].CellMetaIndex;
        set
        {
            ref readonly var original = ref _cellsCollection.MiscSlice.RefAt(_point);
            if (original.CellMetaIndex != value)
            {
                var modified = original;
                modified.CellMetaIndex = value;
                _cellsCollection.MiscSlice.Set(_point, in modified);
            }
        }
    }

    internal uint? ValueMetaIndex
    {
        get => _cellsCollection.MiscSlice[_point].ValueMetaIndex;
        set
        {
            ref readonly var original = ref _cellsCollection.MiscSlice.RefAt(_point);
            if (original.ValueMetaIndex != value)
            {
                var modified = original;
                modified.ValueMetaIndex = value;
                _cellsCollection.MiscSlice.Set(_point, in modified);
            }
        }
    }

    internal XLCellImage? CellImage
    {
        get => _cellsCollection.MiscSlice[_point].CellImage;
        set
        {
            ref readonly var original = ref _cellsCollection.MiscSlice.RefAt(_point);
            if (original.CellImage != value)
            {
                var modified = original;
                modified.CellImage = value;

                // The vm index of an image cell names the image's value metadata. The save numbers
                // it again for each image it writes, but not for a cell whose image is gone, which
                // then kept an index past the end of the value metadata, so Excel refused the file,
                // or one that now named another cell's image (#739).
                if (value is null)
                    modified.ValueMetaIndex = null;

                _cellsCollection.MiscSlice.Set(_point, in modified);
            }
        }
    }

    /// <summary>
    /// A formula in the cell. Null, if cell doesn't contain formula.
    /// </summary>
    internal XLCellFormula? Formula
    {
        get => _cellsCollection.FormulaSlice.Get(SheetPoint);
        set
        {
            _cellsCollection.FormulaSlice.Set(SheetPoint, value);

            // Because text values of evaluated formulas are stored in a worksheet part, mark it as inlined string and store in sst.
            // If we are clearing formula, we should enable shareString back on, because it is a default position.
            // If we are setting formula, we should disable shareString (=inline), because it must be written to the worksheet part
            var clearFormula = value is null;
            ShareString = clearFormula;
            Worksheet.Workbook.CalcEngine.MarkDirty(Worksheet, SheetPoint);
        }
    }

    #endregion Slice fields

    internal XLComment GetComment()
    {
        return SliceComment ?? CreateComment();
    }

    internal XLComment CreateComment(int? shapeId = null)
    {
        if (SliceThreadedComment is not null)
        {
            throw new InvalidOperationException(
                $"Cell {Address} has a threaded comment. A cell cannot have both a threaded comment " +
                "and a note; delete the threaded comment first.");
        }

        return SliceComment = new XLComment(this, shapeId: shapeId);
    }

    internal XLThreadedComment CreateThreadedComment(IXLPerson author, string text)
    {
        ArgumentNullException.ThrowIfNull(author);
        ArgumentNullException.ThrowIfNull(text);

        if (SliceComment is not null)
        {
            throw new InvalidOperationException(
                $"Cell {Address} has a note. A cell cannot have both a threaded comment and a note; " +
                "delete the note first.");
        }

        var mapped = Worksheet.Workbook.PersonsInternal.Map(author);
        return SliceThreadedComment = new XLThreadedComment(Worksheet, Guid.NewGuid(), mapped, text,
            XLThreadedComment.UtcNowForFile());
    }

    public XLRichText GetRichText()
    {
        var sliceRichText = SliceRichText;
        if (sliceRichText is not null)
            return new XLRichText(this, sliceRichText);

        // The value is a part of a larger result, which a read must not change.
        if (IsPartOfArrayResult())
            return CreateRichTextOfValue(isStored: false);

        // This is a read, and the loader uses it for a formula whose result is a rich text. So a
        // formula stays, until an edit of the text removes it (see XLRichText.OnContentChanged).
        return Formula is null ? CreateRichText() : StoreValueAsRichText();
    }

    public XLRichText CreateRichText()
    {
        XLArrayFormulaPartGuard.EnsureNotPart(Worksheet, _point);
        var richText = StoreValueAsRichText();

        // The rich text takes the place of a formula, as a value does. A formula left here would write
        // its own value over the text (#1566).
        RemoveFormula();

        // The value is a text now, also when it was a number.
        Worksheet.Workbook.CalcEngine.MarkDirty(Worksheet, SheetPoint);
        return richText;
    }

    /// <summary>
    /// Removes the formula of the cell, if it has one, and keeps the value.
    /// </summary>
    internal void RemoveFormula()
    {
        if (Formula is not null)
            Formula = null;
    }

    /// <summary>
    /// Is the value a part of the result of a formula that gives more than one cell its value?
    /// </summary>
    internal bool IsPartOfArrayResult()
    {
        var engine = Worksheet.Workbook.CalcEngine;
        return !engine.IsLoading && (Formula is { IsMultiCellArray: true } || engine.IsSpilledCell(Worksheet, _point));
    }

    private XLRichText CreateRichTextOfValue(bool isStored)
    {
        var font = new XLFont(GetStyleForRead().Font.Key);

        // Don't include rich text string with 0 length to a new rich text
        return DataType == XLDataType.Blank
            ? new XLRichText(this, font) { IsStored = isStored }
            : new XLRichText(this, GetFormattedString(), font) { IsStored = isStored };
    }

    private XLRichText StoreValueAsRichText()
    {
        var richText = CreateRichTextOfValue(isStored: true);
        SliceRichText = XLImmutableRichText.Create(richText);
        return richText;
    }

    #region IXLCell Members

    IXLWorksheet IXLCell.Worksheet => Worksheet;


    IXLRange IXLCell.AsRange()
    {
        return AsRange();
    }

    internal IXLCell SetValue(XLCellValue value, bool setTableHeader, bool checkMergedRanges)
    {
        if (checkMergedRanges && IsInferiorMergedCell())
            return this;

        var point = _point;
        XLArrayFormulaPartGuard.EnsureNotPart(Worksheet, point);

        SetValueAndStyle(value, point);

        // Only clear formula if cell actually has one, to avoid unnecessary
        // property setter overhead (TrimFormulaEqual, InvalidateFormula, etc.)
        if (_cellsCollection.FormulaSlice.Get(point) is not null)
            FormulaA1 = string.Empty;

        if (setTableHeader && Worksheet.Tables.Count > 0)
        {
            var cellRange = new Area(point, point);
            foreach (var table in Worksheet.Tables)
                table.RefreshFieldsFromCells(cellRange);
        }

        return this;
    }

    /// <summary>
    /// Set value of a cell and its format (if necessary) from the passed value.
    /// It doesn't clear formulas or checks merged cells or tables.
    /// </summary>
    private void SetValueAndStyle(XLCellValue value, Point point)
    {
        var modifiedStyleValue = Worksheet.GetStyleForValue(value, point);
        if (modifiedStyleValue is not null)
            StyleValue = modifiedStyleValue;

        // Modify value after style, because we might strip the '
        if (value.Type == XLDataType.Text)
        {
            var text = value.GetText();
            if (text.Length > 0 && text[0] == '\'')
            {
                value = text.Substring(1);
            }
        }

        _cellsCollection.ValueSlice.SetCellValue(point, value.ZeroIfSubnormal());
        Worksheet.Workbook.CalcEngine.MarkDirty(Worksheet, point);
    }

    public bool GetBoolean() => Value.GetBoolean();

    public double GetDouble() => Value.GetNumber();

    public string GetText() => Value.GetText();

    public XLError GetError() => Value.GetError();

    public DateTime GetDateTime() => Value.GetDateTime();

    public TimeSpan GetTimeSpan() => Value.GetTimeSpan();

    // One implementation of the tolerant read and its message, shared with the wrapper-free
    // XLWorksheet.GetValue<T>(row, column) so the two cannot drift (#842).
    public bool TryGetValue<T>(out T value) => Worksheet.TryGetCellValue(_point.Row, _point.Column, out value);

    public T GetValue<T>() => Worksheet.GetCellValue<T>(_point.Row, _point.Column);

    public string GetString() => Value.ToString(CultureInfo.CurrentCulture);

    public string GetFormattedString(CultureInfo? culture = null)
    {
        try
        {
            // The formula might be out of date, or its value was never set at all.
            Worksheet.EvaluateIfDirty(SheetPoint);
        }
        catch (Exception ex) when (EvaluationPolicy.For(EvaluationEntryPoint.TolerantRead, ex) == EvaluationOutcome.NoValue)
        {
            // A formula that cannot be evaluated shows what was last calculated for it.
        }

        return GetCachedFormattedString(culture);
    }

    /// <summary>
    /// The text the cell shows for the value it holds, without calculating a formula first.
    /// </summary>
    internal string GetCachedFormattedString(CultureInfo? culture = null)
    {
        culture ??= CultureInfo.CurrentCulture;
        var format = GetFormat();
        var value = CachedValue;
        var use1904DateSystem = Worksheet.Workbook.Use1904DateSystem;

        // A date in a 1904 workbook shows its 1904 serial: an elapsed time such as [h]:mm counts
        // from the first day of the date system, and a day before 1904 has a negative serial.
        if (value.IsDateTime && use1904DateSystem)
            return _cellsCollection.ValueSlice.GetEntry(SheetPoint).DateSerial(use1904DateSystem: true)
                .ToExcelFormat(format, culture, isDate1904: true);

        // A date is otherwise shown from its 1900 serial. Any other number is a serial of the
        // workbook's date system when its format shows a date, as a formula's result is.
        if (value.IsUnifiedNumber)
            return value.GetUnifiedNumber().ToExcelFormat(format, culture, !value.IsDateTime && use1904DateSystem);

        if (value.IsText)
            return value.GetText().ToExcelFormat(format, culture);

        return value.ToString(culture);
    }

    public void InvalidateFormula()
    {
        if (Formula is null)
        {
            return;
        }

        Formula.MarkExplicitlyDirty();
        if (Formula.IsDynamicArray)
            Worksheet.Workbook.CalcEngine.OnDynamicArrayInvalidated();
    }

    /// <summary>
    /// Perform an evaluation of cell formula. If cell does not contain formula nothing happens, if cell does not need
    /// recalculation (<see cref="NeedsRecalculation"/> is False) nothing happens either, unless <paramref name="force"/> flag is specified.
    /// Otherwise recalculation is performed, result value is preserved in <see cref="CachedValue"/> and returned.
    /// </summary>
    /// <param name="force">Flag indicating whether a recalculation must be performed even is cell does not need it.</param>
    /// <returns>Null if cell does not contain a formula. Calculated value otherwise.</returns>
    public void Evaluate(bool force)
    {
        if (!force)
        {
            // A single-cell attempt that falls back has already run the full recalculation by the time
            // it returns false, so there is nothing left for a second pass to do. The rule is shared
            // with the wrapper-free reads (#842).
            Worksheet.EvaluateIfDirty(SheetPoint);
            return;
        }

        if (Formula is null)
        {
            return;
        }

        var wb = Worksheet.Workbook;
        wb.CalcEngine.Recalculate(wb, null);
    }

    /// <summary>
    /// Set only value, don't clear formula, don't set format.
    /// Sets the value even for merged cells.
    /// </summary>
    internal void SetOnlyValue(XLCellValue value)
    {
        SliceCellValue = value;
    }

    public IXLCell SetValue(XLCellValue value)
    {
        return SetValue(value, true, true);
    }

    public override string ToString() => ToString("A");

    public string ToString(string format)
    {
        return (format.ToUpper()) switch
        {
            "A" => Address.ToString(),
            "F" => HasFormula ? FormulaA1 : string.Empty,
            "NF" => Style.NumberFormat.Format,
            "FG" => Style.Font.FontColor.ToString(),
            "BG" => Style.Fill.BackgroundColor.ToString(),
            "V" => GetFormattedString(),
            _ => throw new FormatException($"Format {format} was not recognised."),
        };
    }

    public XLCellValue Value
    {
        get
        {
            Worksheet.EvaluateIfDirty(SheetPoint);
            return SliceCellValue;
        }
        set => SetValue(value);
    }

    public XLEvaluationResult TryEvaluate() => EvaluationPolicy.TryEvaluate(this, static cell => cell.Value);

    [RequiresUnreferencedCode("Reads the public fields and properties of the item type by reflection, which trimming can remove.")]
    [RequiresDynamicCode("Builds arrays of the items' runtime types, which native AOT cannot always precompile.")]
    public IXLTable InsertTable<T>(IEnumerable<T> data)
    {
        return InsertTable(data, null, true);
    }

    [RequiresUnreferencedCode("Reads the public fields and properties of the item type by reflection, which trimming can remove.")]
    [RequiresDynamicCode("Builds arrays of the items' runtime types, which native AOT cannot always precompile.")]
    public IXLTable InsertTable<T>(IEnumerable<T> data, bool createTable)
    {
        return InsertTable(data, null, createTable);
    }

    [RequiresUnreferencedCode("Reads the public fields and properties of the item type by reflection, which trimming can remove.")]
    [RequiresDynamicCode("Builds arrays of the items' runtime types, which native AOT cannot always precompile.")]
    public IXLTable InsertTable<T>(IEnumerable<T> data, string tableName)
    {
        return InsertTable(data, tableName, true);
    }

    [RequiresUnreferencedCode("Reads the public fields and properties of the item type by reflection, which trimming can remove.")]
    [RequiresDynamicCode("Builds arrays of the items' runtime types, which native AOT cannot always precompile.")]
    public IXLTable InsertTable<T>(IEnumerable<T> data, string? tableName, bool createTable)
    {
        return InsertTable(data, tableName, createTable, addHeadings: true, transpose: false);
    }

    [RequiresUnreferencedCode("Reads the public fields and properties of the item type by reflection, which trimming can remove.")]
    [RequiresDynamicCode("Builds arrays of the items' runtime types, which native AOT cannot always precompile.")]
    public IXLTable InsertTable<T>(IEnumerable<T> data, string? tableName, bool createTable, bool addHeadings,
        bool transpose)
    {
        var reader = InsertDataReaderFactory.CreateReader(data);
        return Worksheet.InsertTable(SheetPoint, reader, tableName, createTable, addHeadings, transpose);
    }

    public IXLTable? InsertTable(DataTable data)
    {
        return InsertTable(data, null, true);
    }

    public IXLTable? InsertTable(DataTable data, bool createTable)
    {
        return InsertTable(data, null, createTable);
    }

    public IXLTable? InsertTable(DataTable data, string tableName)
    {
        return InsertTable(data, tableName, true);
    }

    public IXLTable? InsertTable(DataTable data, string? tableName, bool createTable)
    {
        if (data == null || data.Columns.Count == 0)
            return null;

        if (createTable && Worksheet.Tables.Any<XLTable>(t => t.Contains(this)))
            throw new InvalidOperationException($"This cell '{Address}' is already part of a table.");

        var reader = InsertDataReaderFactory.CreateReader(data);
        return Worksheet.InsertTable(SheetPoint, reader, tableName, createTable, addHeadings: true, transpose: false);
    }

    public XLTableCellType TableCellType()
    {
        var table = Worksheet.Tables.FirstOrDefault<XLTable>(t => t.AsRange().Contains(this));
        if (table == null) return XLTableCellType.None;

        if (table.ShowHeaderRow && table.HeadersRow()!.RowNumber().Equals(_point.Row)) return XLTableCellType.Header;
        if (table.ShowTotalsRow && table.TotalsRow()!.RowNumber().Equals(_point.Row)) return XLTableCellType.Total;

        return XLTableCellType.Data;
    }

    [RequiresUnreferencedCode("Reads the public fields and properties of the item type by reflection, which trimming can remove.")]
    [RequiresDynamicCode("Builds arrays of the items' runtime types, which native AOT cannot always precompile.")]
    public IXLRange? InsertData(IEnumerable data)
    {
        return data is null or string ? null : InsertData(data, transpose: false);
    }

    [RequiresUnreferencedCode("Reads the public fields and properties of the item type by reflection, which trimming can remove.")]
    [RequiresDynamicCode("Builds arrays of the items' runtime types, which native AOT cannot always precompile.")]
    public IXLRange? InsertData(IEnumerable data, bool transpose)
    {
        if (data is null or string)
            return null;

        var reader = InsertDataReaderFactory.CreateReader(data);
        return Worksheet.InsertData(SheetPoint, reader, addHeadings: false, transpose: transpose);
    }

    public IXLRange? InsertData(DataTable dataTable)
    {
        if (dataTable == null)
            return null;

        var reader = InsertDataReaderFactory.CreateReader(dataTable);
        return Worksheet.InsertData(SheetPoint, reader, addHeadings: false, transpose: false);
    }

    public XLDataType DataType => SliceCellValue.Type;

    public IXLCell Clear(XLClearOptions clearOptions = XLClearOptions.All)
    {
        return Clear(clearOptions, false);
    }

    internal IXLCell Clear(XLClearOptions clearOptions, bool calledFromRange)
    {
        if (!calledFromRange && IsMerged())
        {
            var firstOrDefault = Worksheet.Internals.MergedRanges.GetIntersectedRanges(Address).FirstOrDefault();
            firstOrDefault?.Clear(clearOptions);
        }
        else
        {
            ClearCellContent(clearOptions);
        }

        return this;
    }

    private void ClearCellContent(XLClearOptions clearOptions)
    {
        if (clearOptions.HasFlag(XLClearOptions.Contents))
        {
            XLArrayFormulaPartGuard.EnsureNotPart(Worksheet, _point);
            SetHyperlink(null);
            SliceCellValue = Blank.Value;
            FormulaA1 = string.Empty;
            CellImage = null;
        }

        if (clearOptions.HasFlag(XLClearOptions.NormalFormats))
            SetStyle(Worksheet.Style);

        if (clearOptions.HasFlag(XLClearOptions.ConditionalFormats))
            AsRange().RemoveConditionalFormatting();

        if (clearOptions.HasFlag(XLClearOptions.Comments))
        {
            SliceComment = null;
            SliceThreadedComment = null;
        }

        if (clearOptions.HasFlag(XLClearOptions.Sparklines))
            AsRange().RemoveSparklines();

        if (clearOptions.HasFlag(XLClearOptions.DataValidation) && HasDataValidation)
        {
            var validation = CreateDataValidation();
            Worksheet.DataValidations.Delete(validation);
        }

        if (clearOptions.HasFlag(XLClearOptions.MergedRanges) && IsMerged())
            ClearMerged();
    }

    public void Delete(XLShiftDeletedCells shiftDeleteCells)
    {
        Worksheet.Range(Address, Address).Delete(shiftDeleteCells);
    }

    public string FormulaA1
    {
        get => Formula?.A1 ?? string.Empty;

        set
        {
            if (IsInferiorMergedCell())
                return;

            XLArrayFormulaPartGuard.EnsureNotPart(Worksheet, _point);
            var formula = value.TrimFormulaEqual();
            if (!string.IsNullOrWhiteSpace(formula))
            {
                var fixedFunctionsFormula =
                    FormulaText.AddFuturePrefixes(formula, Worksheet.Name, SheetPoint, Worksheet.DefinedNameTest);
                Formula = XLCellFormula.NormalA1(fixedFunctionsFormula);
            }
            else
            {
                Formula = null;
            }

            InvalidateFormula();
        }
    }

    public string FormulaR1C1
    {
        get => Formula?.GetFormulaR1C1(SheetPoint) ?? string.Empty;

        set
        {
            if (IsInferiorMergedCell())
                return;

            XLArrayFormulaPartGuard.EnsureNotPart(Worksheet, _point);
            var formula = value.TrimFormulaEqual();
            if (!string.IsNullOrWhiteSpace(formula))
            {
                // Setting FormulaR1C1 is a public edge: a refused formula reaches the caller as
                // ExpressionParseException.
                if (!FormulaText.TryConvert(formula, SheetPoint, FormulaNotation.A1, out var formulaA1, out var refusal))
                    throw refusal.ToException();

                var fixedFunctionsFormulaA1 =
                    FormulaText.AddFuturePrefixes(formulaA1, Worksheet.Name, SheetPoint, Worksheet.DefinedNameTest);
                Formula = XLCellFormula.NormalA1(fixedFunctionsFormulaA1);
            }
            else
            {
                Formula = null;
            }

            InvalidateFormula();
        }
    }

    public XLHyperlink GetHyperlink()
    {
        if (Worksheet.Hyperlinks.TryGet(SheetPoint, out var hyperlink))
            return hyperlink;

        return CreateHyperlink();
    }

    /// <inheritdoc />
    public void SetHyperlink(XLHyperlink? hyperlink)
    {
        Worksheet.Hyperlinks.TryGet(SheetPoint, out var existingHyperlink);
        if (hyperlink is not null && hyperlink != existingHyperlink)
            Worksheet.Hyperlinks.ThrowIfAttached(hyperlink);

        if (existingHyperlink is not null)
            Worksheet.Hyperlinks.Delete(existingHyperlink);

        if (hyperlink is null)
            return;

        Worksheet.Hyperlinks.Add(SheetPoint, hyperlink);

        if (GetStyleForRead().Font.FontColor.Equals(Worksheet.StyleValue.Font.FontColor))
            Style.Font.FontColor = XLColor.FromTheme(XLThemeColor.Hyperlink);

        if (GetStyleForRead().Font.Underline == Worksheet.StyleValue.Font.Underline)
            Style.Font.Underline = XLFontUnderlineValues.Single;
    }

    internal void SetCellHyperlink(XLHyperlink hyperlink)
    {
        Worksheet.Hyperlinks.Clear(SheetPoint);
        Worksheet.Hyperlinks.Add(SheetPoint, hyperlink);
    }

    public XLHyperlink CreateHyperlink()
    {
        SetHyperlink(new XLHyperlink());
        return GetHyperlink();
    }

    public IXLCells InsertCellsAbove(int numberOfRows)
    {
        return AsRange().InsertRowsAbove(numberOfRows).Cells();
    }

    public IXLCells InsertCellsBelow(int numberOfRows)
    {
        return AsRange().InsertRowsBelow(numberOfRows).Cells();
    }

    public IXLCells InsertCellsAfter(int numberOfColumns)
    {
        return AsRange().InsertColumnsAfter(numberOfColumns).Cells();
    }

    public IXLCells InsertCellsBefore(int numberOfColumns)
    {
        return AsRange().InsertColumnsBefore(numberOfColumns).Cells();
    }

    public IXLCell AddToNamed(string rangeName)
    {
        AsRange().AddToNamed(rangeName);
        return this;
    }

    public IXLCell AddToNamed(string rangeName, XLScope scope)
    {
        AsRange().AddToNamed(rangeName, scope);
        return this;
    }

    public IXLCell AddToNamed(string rangeName, XLScope scope, string comment)
    {
        AsRange().AddToNamed(rangeName, scope, comment);
        return this;
    }

    /// <summary>
    /// Flag indicating that previously calculated cell value may be not valid anymore and has to be re-evaluated.
    /// </summary>
    public bool NeedsRecalculation => Formula is not null && Formula.IsDirty();

    public XLCellValue CachedValue => SliceCellValue;

    IXLRichText IXLCell.GetRichText() => GetRichText();

    public bool HasRichText => SliceRichText is not null;

    IXLRichText IXLCell.CreateRichText() => CreateRichText();

    IXLComment IXLCell.GetComment() => GetComment();

    public bool HasComment
    {
        get { return SliceComment != null; }
    }

    IXLComment IXLCell.CreateComment()
    {
        return CreateComment(shapeId: null);
    }

    IXLThreadedComment? IXLCell.GetThreadedComment() => SliceThreadedComment;

    IXLThreadedComment IXLCell.CreateThreadedComment(IXLPerson author, string text)
        => CreateThreadedComment(author, text);

    public bool HasThreadedComment => SliceThreadedComment is not null;

    public bool IsMerged()
    {
        // Short-circuit on the count before touching the range index. This runs on every
        // cell.Value / cell.FormulaA1 assignment via IsInferiorMergedCell, and the overwhelmingly
        // common case is a sheet with no merged ranges at all — where Contains cannot be true,
        // but still costs a boxed address plus an iterator chain to establish that.
        var mergedRanges = Worksheet.Internals.MergedRanges;
        if (mergedRanges.Count == 0)
            return false;

        // Pass the address as a struct: the IXLCell overload would box it.
        var address = Address;
        return mergedRanges.Contains(in address);
    }

    public IXLRange? MergedRange()
    {
        return Worksheet
            .Internals
            .MergedRanges
            .GetIntersectedRanges(this)
            .FirstOrDefault();
    }

    public bool IsEmpty()
    {
        return IsEmpty(XLCellsUsedOptions.AllContents);
    }

    public bool IsEmpty(XLCellsUsedOptions options)
    {
        if (!IsContentEmpty())
            return false;

        return !IsFormattedOrMerged(options) && !IsAnnotated(options);
    }

    /// <summary>
    /// Is the cell used through its format or a merged range (only for aspects requested by <paramref name="options"/>)?
    /// </summary>
    private bool IsFormattedOrMerged(XLCellsUsedOptions options)
    {
        if (options.HasFlag(XLCellsUsedOptions.NormalFormats) && !IsFormatEmpty())
            return true;

        return options.HasFlag(XLCellsUsedOptions.MergedRanges) && IsMerged();
    }

    /// <summary>
    /// Is the cell used through a comment, data validation, conditional format or sparkline (only for
    /// aspects requested by <paramref name="options"/>)?
    /// </summary>
    private bool IsAnnotated(XLCellsUsedOptions options)
    {
        if (options.HasFlag(XLCellsUsedOptions.Comments) && (HasComment || HasThreadedComment))
            return true;

        if (options.HasFlag(XLCellsUsedOptions.DataValidation) && HasDataValidation)
            return true;

        if (options.HasFlag(XLCellsUsedOptions.ConditionalFormats) && IsInsideConditionalFormat())
            return true;

        return options.HasFlag(XLCellsUsedOptions.Sparklines) && HasSparkline;
    }

    private bool IsInsideConditionalFormat()
    {
        foreach (var conditionalFormat in Worksheet.ConditionalFormats)
        {
            foreach (var range in conditionalFormat.Ranges)
            {
                if (range.Contains(this))
                    return true;
            }
        }

        return false;
    }

    private bool IsContentEmpty()
    {
        if (CellImage is not null)
            return false;

        if (HasFormula)
            return false;

        return SliceCellValue.Type switch
        {
            XLDataType.Blank => true,
            XLDataType.Text => SliceCellValue.GetText().Length == 0,
            _ => false
        };
    }

    private bool IsFormatEmpty()
    {
        if (StyleValue.IncludeQuotePrefix)
            return false;

        if (!StyleValue.Equals(Worksheet.StyleValue))
            return false;

        if (Worksheet.Internals.RowsCollection.TryGetValue(_point.Row, out var row) &&
            !row.StyleValue.Equals(Worksheet.StyleValue))
            return false;

        if (Worksheet.Internals.ColumnsCollection.TryGetValue(_point.Column, out var column) &&
            !column.StyleValue.Equals(Worksheet.StyleValue))
            return false;

        return true;
    }

    public IXLColumn WorksheetColumn()
    {
        return Worksheet.Column(_point.Column);
    }

    public IXLRow WorksheetRow()
    {
        return Worksheet.Row(_point.Row);
    }

    public IXLCell CopyTo(IXLCell target)
    {
        ((XLCell)target).CopyFrom(this, XLCellCopyOptions.All);
        return target;
    }

    public IXLCell CopyTo(string target)
    {
        return CopyTo(XLCellCopyHelper.GetTargetCell(target, Worksheet));
    }

    public IXLCell CopyFrom(IXLCell otherCell)
    {
        return CopyFrom((XLCell)otherCell, XLCellCopyOptions.All);
    }

    public IXLCell CopyFrom(string otherCell)
    {
        return CopyFrom(XLCellCopyHelper.GetTargetCell(otherCell, Worksheet));
    }

    public IXLCell CopyFrom(IXLRangeBase rangeBase)
        => XLCellCopyHelper.CopyFromRange(this, rangeBase);

    public IXLCell CopyFrom(IXLCell otherCell, XLCellCopyOptions options)
    {
        CopyFromInternal((XLCell)otherCell, options);
        return this;
    }

    public IXLCell SetFormulaA1(string formula)
    {
        FormulaA1 = formula;
        return this;
    }

    public IXLCell SetDynamicFormulaA1(string formula)
    {
        if (IsInferiorMergedCell())
            return this;

        XLArrayFormulaPartGuard.EnsureNotPart(Worksheet, _point);
        var trimmed = formula.TrimFormulaEqual();
        if (!string.IsNullOrWhiteSpace(trimmed))
        {
            var fixedFunctionsFormula =
                FormulaText.AddFuturePrefixes(trimmed, Worksheet.Name, SheetPoint, Worksheet.DefinedNameTest);
            Formula = XLCellFormula.DynamicArrayA1(fixedFunctionsFormula);
        }
        else
        {
            Formula = null;
        }

        InvalidateFormula();
        return this;
    }

    public IXLCell SetFormulaR1C1(string formula)
    {
        FormulaR1C1 = formula;
        return this;
    }

    public bool HasSparkline => Sparkline != null;

    /// <summary> The sparkline assigned to the cell </summary>
    public IXLSparkline? Sparkline => Worksheet.SparklineGroups.GetSparkline(this);

    public bool HasCellImage => CellImage is not null;

    public IXLCell SetCellImage(Stream imageStream, XLPictureFormat format, string altText = "")
    {
        Worksheet.Workbook.ThrowIfCellImagesCannotBeWritten();
        XLArrayFormulaPartGuard.EnsureNotPart(Worksheet, _point);
        var store = Worksheet.Workbook.InCellImages;
        var imageIndex = store.Add(imageStream, format);
        CellImage = new XLCellImage(imageIndex, altText);
        SliceCellValue = Blank.Value;
        FormulaA1 = string.Empty;
        return this;
    }

    public void RemoveCellImage()
    {
        if (CellImage is null)
            return;

        CellImage = null;

        // An image cell holds #VALUE!, as Excel writes it. It is not a value of the cell's own,
        // and with the image gone it would show.
        SliceCellValue = Blank.Value;
    }

    public IXLDataValidation GetDataValidation()
    {
        return FindDataValidation() ?? CreateDataValidation();
    }

    public bool HasDataValidation => FindDataValidation() != null;

    /// <summary>
    /// Get the data validation rule containing the current cell.
    /// </summary>
    /// <returns>The data validation rule applying to the current cell or null if there is no such rule.</returns>
    private IXLDataValidation? FindDataValidation()
    {
        Worksheet.DataValidations.TryGet(new XLRangeAddress(Address, Address), out var dataValidation);
        return dataValidation;
    }

    public IXLDataValidation CreateDataValidation()
    {
        var validation = new XLDataValidation(AsRange());
        Worksheet.DataValidations.Add(validation);
        return validation;
    }

    public void Select()
    {
        AsRange().Select();
    }

    public IXLConditionalFormat AddConditionalFormat()
    {
        return AsRange().AddConditionalFormat();
    }

    public bool Active
    {
        get => Worksheet.ActiveCell == SheetPoint;
        set
        {
            if (value)
                Worksheet.ActiveCell = SheetPoint;
            else if (Active)
                Worksheet.ActiveCell = null;
        }
    }

    public IXLCell SetActive(bool value = true)
    {
        Active = value;
        return this;
    }

    public IXLCell Focus()
    {
        Worksheet.FocusCell(this);
        return this;
    }

    public bool HasHyperlink => Worksheet.Hyperlinks.TryGet(SheetPoint, out _);

    /// <inheritdoc />
    public bool ShowPhonetic
    {
        get => _cellsCollection.MiscSlice[_point].HasPhonetic;
        set
        {
            ref readonly var original = ref _cellsCollection.MiscSlice.RefAt(_point);
            if (original.HasPhonetic != value)
            {
                var modified = original;
                modified.HasPhonetic = value;
                _cellsCollection.MiscSlice.Set(_point, in modified);
            }
        }
    }

    #endregion IXLCell Members

    #region IXLStylized Members

    void IXLStylized.ModifyStyle(Func<XLStyleKey, XLStyleKey> modification)
    {
        // XLCell cannot have children, so the base method may be optimized
        var styleKey = modification(StyleValue.Key);
        StyleValue = XLStyleValue.FromKey(ref styleKey);
    }

    /// <summary>
    /// Direct style value setter used by XLStyle typed modify methods to bypass closure allocation.
    /// </summary>
    internal void SetStyleValue(XLStyleValue value)
    {
        StyleValue = value;
    }

    protected override IEnumerable<XLStylizedBase> Children
    {
        get { yield break; }
    }

    public override IXLRanges RangesUsed
    {
        get
        {
            var retVal = new XLRanges { AsRange() };
            return retVal;
        }
    }

    #endregion IXLStylized Members

    /// <summary>
    /// Materialize the cell's currently inherited style into explicit storage,
    /// so it is preserved when the parent row/column/worksheet style changes.
    /// </summary>
    internal void MaterializeStyle()
    {
        StyleValue = GetInheritedStyle();
    }

    private XLStyleValue GetInheritedStyle() => Worksheet.GetStyleValue(SheetPoint);

    public XLRange AsRange()
    {
        return Worksheet.Range(Address, Address);
    }

    #region Styles

    private XLStyleValue GetStyleForRead()
    {
        return StyleValue;
    }

    private void SetStyle(IXLStyle styleToUse)
    {
        Style = styleToUse;
    }

    public bool IsDefaultWorksheetStyle()
    {
        return StyleValue == Worksheet.StyleValue;
    }

    /// <summary>
    /// Does the cell store a format other than the worksheet's? Unlike <see cref="IsFormatEmpty"/>,
    /// a format the cell only inherits from its row or column does not count.
    /// </summary>
    internal bool HasOwnFormat()
    {
        var ownStyle = _cellsCollection.StyleSlice[_point];
        return ownStyle is not null && (ownStyle.IncludeQuotePrefix || !ownStyle.Equals(Worksheet.StyleValue));
    }

    #endregion Styles

    public void DeleteComment()
    {
        Clear(XLClearOptions.Comments);
    }

    public void DeleteSparkline()
    {
        Clear(XLClearOptions.Sparklines);
    }

    private string GetFormat()
    {
        var style = GetStyleForRead();
        if (!string.IsNullOrWhiteSpace(style.NumberFormat.Format)) return style.NumberFormat.Format;
        var formatCodes = XLPredefinedFormat.FormatCodes;
        return formatCodes.TryGetValue(style.NumberFormat.NumberFormatId, out var format) ? format : string.Empty;
    }

    private void ClearMerged()
        => XLCellCopyHelper.ClearMerged(this);

    /// <summary>
    /// Converts <paramref name="value"/> from A1 to R1C1 relative to this cell, for a caller that
    /// decides what a refused formula means.
    /// </summary>
    internal bool TryGetFormulaR1C1(string value, out string formulaR1C1, out FormulaRefusal refusal)
        => XLCellFormula.TryGetFormula(value, FormulaConversionType.A1ToR1C1, _point, out formulaR1C1, out refusal);

    /// <summary>
    /// Converts <paramref name="value"/> from R1C1 to A1 relative to this cell, for a caller that
    /// decides what a refused formula means.
    /// </summary>
    internal bool TryGetFormulaA1(string value, out string formulaA1, out FormulaRefusal refusal)
        => XLCellFormula.TryGetFormula(value, FormulaConversionType.R1C1ToA1, _point, out formulaA1, out refusal);

    internal void CopyValuesFrom(XLCell source)
        => XLCellCopyHelper.CopyValues(this, source);

    internal IXLCell CopyFromInternal(XLCell otherCell, XLCellCopyOptions options)
        => XLCellCopyHelper.CopyFromInternal(this, otherCell, options);

    internal void CopyDataValidation(XLCell otherCell, IXLDataValidation otherDv)
        => XLCellCopyHelper.CopyDataValidation(this, otherCell, otherDv);

    internal void ShiftFormulaRows(XLRange shiftedRange, int rowsShifted, HashSet<XLCellFormula> processedArrayFormulas)
    {
        var formula = Formula;
        if (formula is null)
            return;

        if (formula.Type == FormulaType.Normal)
        {
            ShiftNormalFormulaRows(formula, shiftedRange, rowsShifted);
            return;
        }

        // Array / data-table formulas share a single XLCellFormula instance across every cell
        // of their range. Process that instance exactly once — both the reference shift and the
        // range relocation are position-independent — and never rebuild it as normal per-cell
        // formulas, which would split a single spilled dynamic array (e.g. =UNIQUE(...)) into N
        // implicit-intersection =@UNIQUE(...) cells.
        if (!processedArrayFormulas.Add(formula))
            return;

        ShiftArrayFormulaRows(formula, shiftedRange, rowsShifted);
    }

    private void ShiftNormalFormulaRows(XLCellFormula formula, XLRange shiftedRange, int rowsShifted)
    {
        // A formula whose furthest reference stops above the shifted region cannot be rewritten
        // by this shift. A cached extent says so without a parse. Without one, the shifter measures
        // the extent in the same walk, and the same test is applied to that measurement, so the
        // formula is parsed once (#1487). Dynamic arrays are excluded: their spill footprint is
        // relocated below even when the formula text is untouched, and so is an array's stored
        // Range further down.
        var shiftStart = shiftedRange.RangeAddress.FirstAddress.RowNumber;
        if (!formula.IsDynamicArray && formula.StopsAboveRow(shiftStart))
            return;

        var shiftedNormal = XLCellFormulaShifter.ShiftFormulaRows(
            formula.A1, Worksheet, shiftedRange, rowsShifted, out var extent);
        formula.RememberExtent(extent);

        if (formula.IsDynamicArray)
        {
            ShiftDynamicArrayFormula(formula, shiftedNormal, ReferenceEquals(Worksheet, shiftedRange.Worksheet),
                () => ShiftArrayRangeRows(formula.Range, shiftedRange, rowsShifted));
            return;
        }

        var rewritten = !string.Equals(shiftedNormal, formula.A1, StringComparison.Ordinal);
        Debug.Assert(!rewritten || extent.MaxRow >= shiftStart, "The shifter rewrote a reference its extent did not report.");
        if (extent.MaxRow >= shiftStart && rewritten)
        {
            FormulaA1 = shiftedNormal;
            Formula?.SeedShiftedExtentFrom(formula, shiftStart, rowsShifted, shiftRows: true);
        }
    }

    private void ShiftArrayFormulaRows(XLCellFormula formula, XLRange shiftedRange, int rowsShifted)
    {
        var shifted = XLCellFormulaShifter.ShiftFormulaRows(formula.A1, Worksheet, shiftedRange, rowsShifted);
        var edited = formula.UpdateShiftedA1(shifted);

        // When the array's own cells are relocated by a same-sheet row insert/delete, the
        // physical cell move shifts the cells but not the formula's stored Range, leaving the
        // master cell unidentifiable on save. Keep the Range in sync with the moved cells.
        if (ReferenceEquals(Worksheet, shiftedRange.Worksheet))
        {
            var newRange = ShiftArrayRangeRows(formula.Range, shiftedRange, rowsShifted);
            edited |= MoveFormulaRange(formula, newRange);
        }

        if (edited)
            _cellsCollection.FormulaSlice.RecordInPlaceEdit();
    }

    internal void ShiftFormulaColumns(XLRange shiftedRange, int columnsShifted, HashSet<XLCellFormula> processedArrayFormulas)
    {
        var formula = Formula;
        if (formula is null)
            return;

        if (formula.Type == FormulaType.Normal)
        {
            ShiftNormalFormulaColumns(formula, shiftedRange, columnsShifted);
            return;
        }

        if (!processedArrayFormulas.Add(formula))
            return;

        ShiftArrayFormulaColumns(formula, shiftedRange, columnsShifted);
    }

    private void ShiftNormalFormulaColumns(XLCellFormula formula, XLRange shiftedRange, int columnsShifted)
    {
        // See ShiftNormalFormulaRows for why this filter is sound and why dynamic arrays opt out.
        var shiftStart = shiftedRange.RangeAddress.FirstAddress.ColumnNumber;
        if (!formula.IsDynamicArray && formula.StopsLeftOfColumn(shiftStart))
            return;

        var shiftedNormal = XLCellFormulaShifter.ShiftFormulaColumns(
            formula.A1, Worksheet, shiftedRange, columnsShifted, out var extent);
        formula.RememberExtent(extent);

        if (formula.IsDynamicArray)
        {
            ShiftDynamicArrayFormula(formula, shiftedNormal, ReferenceEquals(Worksheet, shiftedRange.Worksheet),
                () => ShiftArrayRangeColumns(formula.Range, shiftedRange, columnsShifted));
            return;
        }

        var rewritten = !string.Equals(shiftedNormal, formula.A1, StringComparison.Ordinal);
        Debug.Assert(!rewritten || extent.MaxColumn >= shiftStart, "The shifter rewrote a reference its extent did not report.");
        if (extent.MaxColumn >= shiftStart && rewritten)
        {
            FormulaA1 = shiftedNormal;
            Formula?.SeedShiftedExtentFrom(formula, shiftStart, columnsShifted, shiftRows: false);
        }
    }

    private void ShiftArrayFormulaColumns(XLCellFormula formula, XLRange shiftedRange, int columnsShifted)
    {
        var shifted = XLCellFormulaShifter.ShiftFormulaColumns(formula.A1, Worksheet, shiftedRange, columnsShifted);
        var edited = formula.UpdateShiftedA1(shifted);

        if (ReferenceEquals(Worksheet, shiftedRange.Worksheet))
        {
            var newRange = ShiftArrayRangeColumns(formula.Range, shiftedRange, columnsShifted);
            edited |= MoveFormulaRange(formula, newRange);
        }

        if (edited)
            _cellsCollection.FormulaSlice.RecordInPlaceEdit();
    }

    /// <summary>
    /// Applies a shift to a dynamic-array formula in place: updates the shifted formula text on
    /// the existing instance and relocates its spill footprint. Recreating it through the plain
    /// <see cref="FormulaA1"/> or <see cref="SetDynamicFormulaA1"/> setters would rebuild the
    /// formula and reset its <see cref="XLCellFormula.Range"/> — a later re-spill would then see
    /// the (already-moved) spilled values as a <c>#SPILL!</c> collision, and the plain setter
    /// would also drop the dynamic-array flag (losing the <c>cm</c> metadata on save).
    /// </summary>
    private void ShiftDynamicArrayFormula(XLCellFormula formula, string shiftedA1, bool sameSheet, Func<Area> shiftRange)
    {
        var edited = formula.UpdateShiftedA1(shiftedA1);

        // Only a same-sheet insert/delete physically relocates the anchor and its spilled cells,
        // so the stored footprint must move with them. One that was never calculated has none: its
        // range is the default area, A1:A1, which a move would turn into the range of another cell.
        if (sameSheet && formula.Range.FirstPoint == _point)
            edited |= MoveFormulaRange(formula, shiftRange());

        if (edited)
            _cellsCollection.FormulaSlice.RecordInPlaceEdit();
    }

    /// <summary>
    /// Sets the <see cref="XLCellFormula.Range"/> of a formula in place.
    /// </summary>
    /// <returns>Whether the range changed.</returns>
    private static bool MoveFormulaRange(XLCellFormula formula, Area newRange)
    {
        if (newRange == formula.Range)
            return false;

        formula.Range = newRange;
        return true;
    }

    /// <summary>
    /// Relocates an array/data-table formula range when a same-sheet row insert/delete moves the
    /// array's cells as a whole, mirroring the physical cell move. The range is relocated only
    /// when the array sits entirely within the shifted columns AND entirely inside the region the
    /// shift actually moves; if the operation cuts through the array (Excel does not allow editing
    /// part of an array) the range is left unchanged rather than producing a torn or out-of-bounds
    /// range — e.g. deleting rows that overlap the array must not push its top below row 1.
    /// </summary>
    private static Area ShiftArrayRangeRows(Area arrayRange, XLRange shiftedRange, int rowsShifted)
    {
        var addr = shiftedRange.RangeAddress;
        var firstColumn = addr.FirstAddress.ColumnNumber;
        var lastColumn = addr.LastAddress.ColumnNumber;

        if (arrayRange.LeftColumn < firstColumn || arrayRange.RightColumn > lastColumn)
            return arrayRange;

        // Rows at or below this threshold are physically relocated by the shift: the insertion row
        // for an insert (rowsShifted > 0), or the first row after the deleted band for a delete
        // (rowsShifted < 0). Requiring the whole array to start at/below it also guarantees the
        // shifted coordinates stay >= 1 (for a delete, TopRow > lastRow implies TopRow - count >= firstRow).
        var movedRegionTop = rowsShifted >= 0
            ? addr.FirstAddress.RowNumber
            : addr.LastAddress.RowNumber + 1;

        if (arrayRange.TopRow < movedRegionTop)
            return arrayRange;

        return new Area(
            new Point(arrayRange.FirstPoint.Row + rowsShifted, arrayRange.FirstPoint.Column),
            new Point(arrayRange.LastPoint.Row + rowsShifted, arrayRange.LastPoint.Column));
    }

    /// <summary>
    /// Column-shift counterpart of <see cref="ShiftArrayRangeRows"/>.
    /// </summary>
    private static Area ShiftArrayRangeColumns(Area arrayRange, XLRange shiftedRange, int columnsShifted)
    {
        var addr = shiftedRange.RangeAddress;
        var firstRow = addr.FirstAddress.RowNumber;
        var lastRow = addr.LastAddress.RowNumber;

        if (arrayRange.TopRow < firstRow || arrayRange.BottomRow > lastRow)
            return arrayRange;

        var movedRegionLeft = columnsShifted >= 0
            ? addr.FirstAddress.ColumnNumber
            : addr.LastAddress.ColumnNumber + 1;

        if (arrayRange.LeftColumn < movedRegionLeft)
            return arrayRange;

        return new Area(
            new Point(arrayRange.FirstPoint.Row, arrayRange.FirstPoint.Column + columnsShifted),
            new Point(arrayRange.LastPoint.Row, arrayRange.LastPoint.Column + columnsShifted));
    }

    private XLCell CellShift(int rowsToShift, int columnsToShift)
    {
        return Worksheet.Cell(_point.Row + rowsToShift, _point.Column + columnsToShift);
    }

    #region XLCell Above

    IXLCell IXLCell.CellAbove()
    {
        return CellAbove();
    }

    IXLCell IXLCell.CellAbove(int step)
    {
        return CellAbove(step);
    }

    public XLCell CellAbove()
    {
        return CellAbove(1);
    }

    public XLCell CellAbove(int step)
    {
        return CellShift(step * -1, 0);
    }

    #endregion XLCell Above

    #region XLCell Below

    IXLCell IXLCell.CellBelow()
    {
        return CellBelow();
    }

    IXLCell IXLCell.CellBelow(int step)
    {
        return CellBelow(step);
    }

    public XLCell CellBelow()
    {
        return CellBelow(1);
    }

    public XLCell CellBelow(int step)
    {
        return CellShift(step, 0);
    }

    #endregion XLCell Below

    #region XLCell Left

    IXLCell IXLCell.CellLeft()
    {
        return CellLeft();
    }

    IXLCell IXLCell.CellLeft(int step)
    {
        return CellLeft(step);
    }

    public XLCell CellLeft()
    {
        return CellLeft(1);
    }

    public XLCell CellLeft(int step)
    {
        return CellShift(0, step * -1);
    }

    #endregion XLCell Left

    #region XLCell Right

    IXLCell IXLCell.CellRight()
    {
        return CellRight();
    }

    IXLCell IXLCell.CellRight(int step)
    {
        return CellRight(step);
    }

    public XLCell CellRight()
    {
        return CellRight(1);
    }

    public XLCell CellRight(int step)
    {
        return CellShift(0, step);
    }

    #endregion XLCell Right

    public bool HasFormula => Formula is not null;

    public bool HasArrayFormula => Formula?.Type == FormulaType.Array;

    public IXLRangeAddress? FormulaReference
    {
        get
        {
            if (Formula is null)
                return null;

            // A default area is A1:A1. Only a normal formula uses it for "no range": array and data
            // table formulas always have a range.
            var range = Formula.Range;
            if (range == default && Formula.Type == FormulaType.Normal)
                return null;

            return XLRangeAddress.FromSheetRange(Worksheet, range);
        }
        set
        {
            if (Formula is null)
            {
                if (IsInferiorMergedCell())
                    return;

                throw new ArgumentException("Cell doesn't contain a formula.");
            }

            if (value is not null && value.Worksheet is not null && Worksheet != value.Worksheet)
                throw new ArgumentException("The reference worksheet must be same as worksheet of the cell or null.");

            var newRange = value is null ? default : Area.FromRangeAddress(value);

            // default is the real range A1:A1, so it cannot mean "no range" for an array or data
            // table. Moving the anchor would orphan the master cell, which the save identifies by it.
            if (Formula.Type != FormulaType.Normal && (value is null || newRange.FirstPoint != Formula.Range.FirstPoint))
                throw new ArgumentException(
                    $"The reference of an array or data table formula must start at its first cell {Formula.Range.FirstPoint}.",
                    nameof(value));

            if (MoveFormulaRange(Formula, newRange))
                _cellsCollection.FormulaSlice.RecordInPlaceEdit();
        }
    }

    public IXLRange CurrentRegion
        => Worksheet.Range(XLCellRegionHelper.FindCurrentRegion(Worksheet, _point.Row, _point.Column));

    internal bool IsInferiorMergedCell()
    {
        return IsMerged() && !Address.Equals(MergedRange()!.RangeAddress.FirstAddress);
    }

    internal bool IsSuperiorMergedCell()
    {
        return IsMerged() && Address.Equals(MergedRange()!.RangeAddress.FirstAddress);
    }

    internal void GetGlyphBoxes(IXLFontEngine engine, Dpi dpi, List<GlyphBox> output, List<GlyphBreak>? breaks = null)
        => XLCellGlyphHelper.GetGlyphBoxes(this, engine, dpi, output, breaks);

    public override int GetHashCode()
    {
        unchecked
        {
            return (SheetPoint.GetHashCode() * 397) ^ Worksheet.GetHashCode();
        }
    }

    public override bool Equals(object? obj)
    {
        return obj is XLCell cell && cell.Worksheet == Worksheet && cell.SheetPoint == SheetPoint;
    }

}
