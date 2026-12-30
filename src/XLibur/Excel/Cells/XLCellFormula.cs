using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Diagnostics.CodeAnalysis;
using XLibur.Excel.CalcEngine;
using XLibur.Excel.CalcEngine.Visitors;
using XLibur.Excel.Coordinates;

namespace XLibur.Excel;

internal enum FormulaType : byte
{
    Normal,
    Array,
    DataTable,
    Shared // Not used
}

internal enum FormulaConversionType
{
    A1ToR1C1,
    R1C1ToA1
}

/// <summary>
/// A representation of a cell formula, not the formula itself (i.e. the tree).
/// </summary>
[DebuggerDisplay("Cell:{Range} - Type: {Type} - Formula: {A1}")]
internal sealed class XLCellFormula
{
    private const string RefError = "#REF!";

    /// <summary>
    /// This is only a placeholder, so the data table formula looks like array formula for saving code.
    /// First argument is replaced by value from current row, second is replaced by value from current column.
    /// </summary>
    private const string DataTableFormulaFormat = "{{TABLE({0},{1}}}";

    private FormulaFlags _flags;

    /// <summary>
    /// Is this formula's cached value up to date? Defaults to <see langword="false"/> (dirty), so
    /// a freshly constructed formula is dirty until it is evaluated.
    /// </summary>
    private bool _isClean;

    /// <summary>
    /// The id of the last <see cref="DependencyTree.MarkDirty"/> walk that enqueued this formula,
    /// or <c>0</c> if none has. Distinct from <see cref="_isClean"/>: this tracks whether the
    /// current walk has already visited the formula, regardless of whether it is dirty for some
    /// other reason (see <see cref="TryVisit"/>). Walk ids are process-wide and never reused, so
    /// a stamp stays meaningful across a dependency tree rebuild, which this formula outlives.
    /// </summary>
    private long _visitedByWalk;

    /// <summary>
    /// Set by a <see cref="DependencyTree.MarkDirty"/> walk that marks this formula dirty because its
    /// precedents are unknown, and cleared by <see cref="MarkClean"/>. See
    /// <see cref="DependentsMarkedDirty"/>.
    /// </summary>
    private bool _dependentsMarkedDirty;

    /// <summary>
    /// Lazily allocated holder for fields used only by Array/DataTable formulas
    /// (Range, Input1, Input2). Null for Normal formulas — saves ~32 bytes per
    /// instance on the dominant case where most cells in a workbook are non-array.
    /// </summary>
    private FormulaExtra? _extra;

    /// <summary>
    /// The cached <see cref="FormulaExtent.MaxRow"/> behind <see cref="StopsAboveRow"/>; <c>0</c> means "not computed yet"
    /// (no reference can have row 0, so it is unambiguous as a sentinel).
    /// </summary>
    private int _maxShiftableRow;

    /// <summary>
    /// The cached <see cref="FormulaExtent.MaxColumn"/> behind <see cref="StopsLeftOfColumn"/>. See <see cref="_maxShiftableRow"/>.
    /// </summary>
    private int _maxShiftableColumn;

    /// <summary>
    /// The shared formula that the loader read this formula from, or <c>null</c>. Every formula of one
    /// shared formula holds the same object, so the dependency tree and evaluation parse its R1C1 text
    /// once, not the A1 text of each cell (#513, #686). See <see cref="TryGetShared"/>.
    /// </summary>
    private SharedFormulaGroup? _shared;

    /// <summary>
    /// The cell that the loader put this formula in. <see cref="_shared"/> is the R1C1 text of
    /// <see cref="A1"/> only at this cell.
    /// </summary>
    private Point _sharedAnchor;

    /// <summary>
    /// The tree of <see cref="A1"/>, parsed by the first evaluation. See <see cref="GetAst"/>.
    /// </summary>
    private Formula? _ast;

    /// <summary>
    /// Is this formula clean, i.e. is its cached value up to date?
    /// </summary>
    internal bool IsClean() => _isClean;

    /// <summary>
    /// Is this formula dirty, i.e. potentially out of date due to changes to precedent cells?
    /// </summary>
    internal bool IsDirty() => !_isClean;

    /// <summary>
    /// Mark this formula as freshly evaluated.
    /// </summary>
    internal void MarkClean()
    {
        _isClean = true;
        _dependentsMarkedDirty = false;
    }

    /// <summary>
    /// Mark this formula as dirty. Used when the formula text itself changed (rename, shift, a
    /// range move) and dependency-tree based dirty propagation needs to flag a single formula.
    /// </summary>
    internal void MarkExplicitlyDirty() => _isClean = false;

    /// <summary>
    /// Has this formula stayed dirty since a <see cref="DependencyTree.MarkDirty"/> walk marked it,
    /// together with everything that depends on it, because its precedents are unknown?
    /// </summary>
    /// <remarks>
    /// While it has, a later walk has nothing to mark and skips it. A formula that reads this one
    /// cannot become clean in the meantime: evaluating it fails on this formula, and a recalculation
    /// leaves it dirty with this one. Only a walk sets this, so a formula that is dirty for any other
    /// reason, such as a load without a cached value or <c>InvalidateFormula</c>, still has its
    /// dependents marked by the next walk.
    /// </remarks>
    internal bool DependentsMarkedDirty => _dependentsMarkedDirty;

    /// <summary>
    /// Mark this formula dirty for a walk that marks everything that depends on it too. See
    /// <see cref="DependentsMarkedDirty"/>.
    /// </summary>
    internal void MarkDirtyWithDependents()
    {
        _isClean = false;
        _dependentsMarkedDirty = true;
    }

    /// <summary>
    /// Records that <paramref name="walkId"/>'s <see cref="DependencyTree.MarkDirty"/> walk has
    /// enqueued this formula, so it can be skipped if the same walk reaches it again (a diamond
    /// shape, or a cycle). Returns <c>false</c> when this walk already visited it; <c>true</c> the
    /// first time, including when the formula is already dirty for an unrelated reason.
    /// </summary>
    internal bool TryVisit(long walkId)
    {
        if (_visitedByWalk == walkId)
            return false;

        _visitedByWalk = walkId;
        return true;
    }

    /// <summary>
    /// Formula in A1 notation. Doesn't start with <c>=</c> sign.
    /// </summary>
    internal string A1 { get; private set; }

    internal FormulaType Type { get; private init; }

    /// <summary>
    /// Range for array and data table formulas, otherwise default value.
    /// </summary>
    /// <remarks>Doesn't contain sheet, so it doesn't have to deal with
    /// sheet renames and moving formula around.</remarks>
    internal Area Range
    {
        get => _extra?.Range ?? default;
        set => (_extra ??= new FormulaExtra()).Range = value;
    }

    /// <summary>
    /// True, if 1D data table formula is the row (the displayed formula in Excel is missing the second argument <c>{=TABLE(A1;)}</c>).
    /// False the 1D data table is a column. (the displayed formula in Excel is missing the first argument <c>{=TABLE(;A1)}</c>)
    /// This property is meaningless, if called for non-data-table formula.
    /// </summary>
    /// <remarks>
    /// <para>
    /// If data table is in row (i.e. the value returns <c>true</c>) that means it calculates values in a row,
    /// it takes formula from a cell from a column one less than its range and replaces the input cell with value
    /// at the intersection of current cell column and the top row of the range. When data table is a column, it works
    /// pretty much same, except axis are reversed.
    /// </para>
    /// <para>
    /// Just because data table is 1D doesn't mean its range has to be. It can be rectangular even for 1D
    /// data table. It just means that data table is applied separately to each row/column (depending on whether
    /// the data table is row or column).
    /// </para>
    /// </remarks>
    internal bool IsRowDataTable => _flags.HasFlag(FormulaFlags.Is1DRow);

    /// <summary>
    /// True, if data table is 2D and uses both inputs. Input1 is replaced by
    /// value from current row, input2 is replaced by a value from current column.
    /// This property is meaningless, if called for non-data-table formula.
    /// </summary>
    internal bool Is2DDataTable => _flags.HasFlag(FormulaFlags.Is2D);

    /// <summary>
    /// Returns a cell that data table formula uses as a variable to replace with values
    /// for the actual table. Used for 1D data table formula as a single input (row or column)
    /// and as row for 2D data table. Must be present, even if input marked as deleted.
    /// This property is meaningless, if called for non-data-table formula.
    /// </summary>
    internal Point Input1
    {
        get => _extra?.Input1 ?? default;
        init => (_extra ??= new FormulaExtra()).Input1 = value;
    }

    /// <summary>
    /// Returns a cell that 2D data table formula uses as a variable to replace with values
    /// for the actual table. The value is taken from the top of range of the current column.
    /// Must be present for 2D, even if input marked as deleted.
    /// This property is meaningless, if called for non-data-table formula.
    /// </summary>
    internal Point Input2
    {
        get => _extra?.Input2 ?? default;
        init => (_extra ??= new FormulaExtra()).Input2 = value;
    }

    /// <summary>
    /// Returns true, if data table formula has its input1 deleted.
    /// This property is meaningless, if called for non-data-table formula.
    /// </summary>
    internal bool Input1Deleted => _flags.HasFlag(FormulaFlags.Input1Deleted);

    /// <summary>
    /// Returns true, if data table formula has its input1 deleted.
    /// This property is meaningless, if called for non-data-table formula.
    /// </summary>
    internal bool Input2Deleted => _flags.HasFlag(FormulaFlags.Input2Deleted);

    private XLCellFormula(string a1)
    {
        A1 = a1;
    }

    /// <summary>
    /// Get stored formula in R1C1 notation. Returned formula doesn't contain equal sign.
    /// </summary>
    public string GetFormulaR1C1(Point cellAddress)
    {
        return GetFormula(A1, FormulaConversionType.A1ToR1C1, cellAddress);
    }

    /// <exception cref="ExpressionParseException">The parser refused the formula.</exception>
    internal static string GetFormula(string strValue, FormulaConversionType conversionType, Point cellAddress)
    {
        // Reading FormulaR1C1 is a public edge: a refused formula reaches the caller as
        // ExpressionParseException. A copy keeps a refused formula's text instead (GetCopiedA1).
        if (!TryGetFormula(strValue, conversionType, cellAddress, out var converted, out var refusal))
            throw refusal.ToException();

        return converted;
    }

    /// <summary>
    /// The text of a formula copied from the cell <paramref name="origin"/> to the cell
    /// <paramref name="destination"/>: each relative reference moves by the offset between them.
    /// </summary>
    /// <remarks>
    /// A refused formula is copied exactly as it is (ADR 0002, #508). Its references are unknown, so
    /// there is nothing to move, and guessing at them would invent meaning. The copy holds the same
    /// refused text, so reading it fails as reading the original does.
    /// </remarks>
    /// <param name="text">The formula text in A1 notation. Leading whitespace and a leading <c>=</c> are kept.</param>
    /// <param name="origin">The cell the formula is copied from.</param>
    /// <param name="destination">The cell the formula is copied to.</param>
    internal static string GetCopiedA1(string text, Point origin, Point destination)
    {
        if (!TryGetFormula(text, FormulaConversionType.A1ToR1C1, origin, out var r1c1, out _)
            || !TryGetFormula(r1c1, FormulaConversionType.R1C1ToA1, destination, out var a1, out _))
            return text;

        return a1;
    }

    /// <summary>
    /// The A1 text of this formula copied from the cell <paramref name="origin"/> to the cell
    /// <paramref name="destination"/>, as a copy of the cell's value writes it into a normal formula.
    /// </summary>
    /// <remarks>
    /// <para>
    /// Only a normal formula whose text the parser refuses is copied exactly as it is (#508). Every
    /// other type is converted as a copy converted it before #508, which throws on text the parser
    /// refuses.
    /// </para>
    /// <para>
    /// That matters for a data table. Its <see cref="A1"/> is only a placeholder, such as
    /// <c>{TABLE(A1,B1}</c>, which the parser always refuses. XLibur has no model of what a copy of a
    /// data table becomes, so the copy still fails (pre-existing, D78 / #508), instead of writing the
    /// placeholder into a normal formula, which Excel reports as unreadable content. An array formula
    /// the parser reads is copied into each cell as a normal formula, as before.
    /// </para>
    /// </remarks>
    /// <exception cref="ExpressionParseException">
    /// The formula is not a normal formula, and the parser refuses its text.
    /// </exception>
    internal string GetCopiedA1(Point origin, Point destination)
    {
        if (Type == FormulaType.Normal)
            return GetCopiedA1(A1, origin, destination);

        var r1c1 = GetFormula(A1, FormulaConversionType.A1ToR1C1, origin);
        return GetFormula(r1c1, FormulaConversionType.R1C1ToA1, destination);
    }

    /// <summary>
    /// Converts <paramref name="strValue"/> between A1 and R1C1 for a caller that decides what a
    /// refused formula means to it.
    /// </summary>
    /// <param name="strValue">The formula text. Leading whitespace and a leading <c>=</c> are kept.</param>
    /// <param name="conversionType">Which way to convert.</param>
    /// <param name="cellAddress">The cell that relative references are relative to.</param>
    /// <param name="converted">The converted text, or <paramref name="strValue"/> when refused.</param>
    /// <param name="refusal">Why the parser refused the text, when it did.</param>
    /// <returns><c>false</c> when the parser refused the text.</returns>
    internal static bool TryGetFormula(string strValue, FormulaConversionType conversionType, Point cellAddress,
        out string converted, out FormulaRefusal refusal)
    {
        refusal = default;
        if (string.IsNullOrWhiteSpace(strValue))
        {
            converted = string.Empty;
            return true;
        }

        // Users and some producers might prefix formula with '=', but that is not a valid
        // formula. Keep the leading whitespace and the '=' as they are and convert the rest;
        // the parser keeps the whitespace around the formula it is given.
        var bodyStart = strValue.Length - strValue.AsSpan().TrimStart().Length;
        if (strValue[bodyStart] == '=')
            bodyStart++;

        var formula = strValue[bodyStart..];
        var to = conversionType switch
        {
            FormulaConversionType.A1ToR1C1 => FormulaNotation.R1C1,
            FormulaConversionType.R1C1ToA1 => FormulaNotation.A1,
            _ => throw new NotSupportedException()
        };

        if (!FormulaText.TryConvert(formula, cellAddress, to, out var body, out refusal))
        {
            converted = strValue;
            return false;
        }

        converted = bodyStart == 0 ? body : strValue[..bodyStart] + body;
        return true;
    }

    /// <summary>
    /// Is this a dynamic array formula? Dynamic array formulas use the modern
    /// Excel 365+ calculation engine without implicit intersection (no <c>@</c>
    /// prefix). Requires cell metadata <c>XLDAPR</c> in the saved file.
    /// </summary>
    internal bool IsDynamicArray { get; private init; }

    /// <summary>
    /// For a dynamic-array formula that showed <c>#SPILL!</c> until the cells in its way were cleared.
    /// <see cref="Range"/> is then the area the formula is expected to fill, and it did not fill it yet.
    /// </summary>
    internal bool IsFootprintUnfilled
    {
        get => _flags.HasFlag(FormulaFlags.UnfilledFootprint);
        set => _flags = value ? _flags | FormulaFlags.UnfilledFootprint : _flags & ~FormulaFlags.UnfilledFootprint;
    }

    /// <summary>
    /// Is this an array formula whose range has more than one cell? Its cells can't change one at a time.
    /// </summary>
    internal bool IsMultiCellArray => Type == FormulaType.Array && Range.FirstPoint != Range.LastPoint;

    /// <summary>
    /// A factory method to create a normal A1 formula. Doesn't affect recalculation version.
    /// </summary>
    /// <param name="formulaA1">Formula in A1 form. Shouldn't start with <c>=</c>.</param>
    internal static XLCellFormula NormalA1(string formulaA1)
    {
        return new XLCellFormula(formulaA1)
        {
            Type = FormulaType.Normal,
            _flags = FormulaFlags.None
        };
    }

    /// <summary>
    /// A factory method to create a dynamic array formula. The formula will be
    /// evaluated using the Excel 365+ dynamic array engine (no implicit intersection).
    /// </summary>
    /// <param name="formulaA1">Formula in A1 form. Shouldn't start with <c>=</c>.</param>
    internal static XLCellFormula DynamicArrayA1(string formulaA1)
    {
        return new XLCellFormula(formulaA1)
        {
            Type = FormulaType.Normal,
            _flags = FormulaFlags.None,
            IsDynamicArray = true
        };
    }

    /// <summary>
    /// A factory method to create an array formula. Doesn't affect recalculation version.
    /// </summary>
    /// <param name="arrayFormulaA1">Isn't wrapped in <c>{}</c> and doesn't start with <c>=</c>.</param>
    /// <param name="range">A range of cells that are calculated through the array formula.</param>
    /// <param name="aca">A flag for always calculate array.</param>
    internal static XLCellFormula Array(string arrayFormulaA1, Area range, bool aca)
    {
        return new XLCellFormula(arrayFormulaA1)
        {
            Type = FormulaType.Array,
            _flags = aca ? FormulaFlags.AlwaysCalculateArray : FormulaFlags.None,
            Range = range
        };
    }

    /// <summary>
    /// A factory method to create a cell formula for 1D data table formula. Doesn't affect recalculation version.
    /// </summary>
    /// <param name="range">Range of the data table formula. Even 1D table can have rectangular range.</param>
    /// <param name="input1Address">Address of the input cell that will be replaced in the data table. If input deleted, ignored and value can be anything.</param>
    /// <param name="input1Deleted">Was the original address deleted?</param>
    /// <param name="isRowDataTable">Is data table in row (<c>true</c>) or columns (<c>false</c>)?</param>
    internal static XLCellFormula DataTable1D(
        Area range,
        Point input1Address,
        bool input1Deleted,
        bool isRowDataTable)
    {
        string rowInput;
        string colInput;
        if (isRowDataTable)
        {
            colInput = string.Empty;
            rowInput = input1Deleted ? RefError : input1Address.ToString();
        }
        else
        {
            colInput = input1Deleted ? RefError : input1Address.ToString();
            rowInput = string.Empty;
        }

        var formula = string.Format(DataTableFormulaFormat, rowInput, colInput);
        return new XLCellFormula(formula)
        {
            Range = range,
            Type = FormulaType.DataTable,
            Input1 = input1Address,
            _flags =
                (isRowDataTable ? FormulaFlags.Is1DRow : FormulaFlags.None) |
                (input1Deleted ? FormulaFlags.Input1Deleted : FormulaFlags.None)
        };
    }

    /// <summary>
    /// A factory method to create a 2D data table formula. Doesn't affect recalculation version.
    /// </summary>
    /// <param name="range">Range of the formula.</param>
    /// <param name="input1Address">Address of the input cell that will be replaced in the data table. If input deleted, ignored and value can be anything.</param>
    /// <param name="input1Deleted">Was the original address deleted?</param>
    /// <param name="input2Address">Address of the input cell that will be replaced in the data table. If input deleted, ignored and value can be anything.</param>
    /// <param name="input2Deleted">Was the original address deleted?</param>
    internal static XLCellFormula DataTable2D(
        Area range,
        Point input1Address,
        bool input1Deleted,
        Point input2Address,
        bool input2Deleted)
    {
        var colInput = input1Deleted ? RefError : input1Address.ToString();
        var rowInput = input2Deleted ? RefError : input2Address.ToString();
        var formula = string.Format(DataTableFormulaFormat, rowInput, colInput);
        return new XLCellFormula(formula)
        {
            Range = range,
            Type = FormulaType.DataTable,
            Input1 = input1Address,
            Input2 = input2Address,
            _flags = FormulaFlags.Is2D |
                     (input1Deleted ? FormulaFlags.Input1Deleted : FormulaFlags.None) |
                     (input2Deleted ? FormulaFlags.Input2Deleted : FormulaFlags.None)
        };
    }

    /// <summary>
    /// An enum to efficiently store various flags for formulas (bool takes up 1-4 bytes due to alignment).
    /// Note that each type of formula uses different flags.
    /// </summary>
    [Flags]
    private enum FormulaFlags : byte
    {
        None = 0,

        /// <summary>
        /// For Array formula. Not fully clear from documentation, but seems to be some kind of dirty flag.
        /// Current excel just writes <c>ca="1"</c> to each cell of array formula for cases described in the DOC.
        /// </summary>
        AlwaysCalculateArray = 1,

        /// <summary>
        /// For data table formula. Flag whether the data table is 2D and has two inputs.
        /// </summary>
        Is2D = 2,

        /// <summary>
        /// For data table formula. If the set, the data table is in row, not column. It uses input1 in both case, but the position
        /// is interpreted differently.
        /// </summary>
        Is1DRow = 4,

        /// <summary>
        /// For data table formula. When the input 1 cell has been deleted (not content, but the row or a column where cell was),
        /// this flag is set.
        /// </summary>
        Input1Deleted = 8,

        /// <summary>
        /// For data table formula. When the input 2 cell has been deleted (not content, but the row or a column where cell was),
        /// this flag is set.
        /// </summary>
        Input2Deleted = 16,

        /// <summary>For a dynamic-array formula. See <see cref="IsFootprintUnfilled"/>.</summary>
        UnfilledFootprint = 32,
    }

    /// <summary>
    /// Whether the cached <see cref="FormulaExtent"/> shows that no shiftable reference reaches
    /// <paramref name="row"/>, so a row shift starting there cannot rewrite this formula.
    /// </summary>
    /// <remarks>
    /// Only a cached extent answers <c>true</c>. The shift pass asks this of every formula in the
    /// workbook on every structural edit, and the answer only changes when <see cref="A1"/> does. A
    /// formula with nothing cached goes to the shifter, which measures the extent in the walk that
    /// collects its edits (see <see cref="RememberExtent"/>), so the formula is parsed once, not once
    /// for the extent and again for the shift (#1487).
    /// </remarks>
    internal bool StopsAboveRow(int row) => _maxShiftableRow != 0 && _maxShiftableRow < row;

    /// <summary>
    /// The column counterpart of <see cref="StopsAboveRow"/>.
    /// </summary>
    internal bool StopsLeftOfColumn(int column) => _maxShiftableColumn != 0 && _maxShiftableColumn < column;

    /// <summary>
    /// Caches the extent of <see cref="A1"/> that the shifter measured. A zero bound, from a formula with
    /// no shiftable reference or one the shifter did not walk, leaves the cache as it was.
    /// </summary>
    internal void RememberExtent(FormulaExtent extent)
    {
        if (extent.MaxRow != 0)
            _maxShiftableRow = extent.MaxRow;

        if (extent.MaxColumn != 0)
            _maxShiftableColumn = extent.MaxColumn;
    }

    /// <summary>
    /// The tree of <see cref="A1"/>, kept as <see cref="GetAst"/> keeps it, so that the dependency tree
    /// and evaluation parse the formula once between them (#1482).
    /// </summary>
    /// <param name="engine">The engine of the workbook this formula is in.</param>
    /// <param name="ast">The tree, when the parser accepted the formula.</param>
    /// <returns><c>false</c> when the parser refused the formula. A refusal keeps nothing.</returns>
    public bool TryGetAst(XLCalcEngine engine, [NotNullWhen(true)] out Formula? ast)
    {
        if (_ast is null && engine.TryParse(A1, out var parsed))
            _ast = parsed;

        ast = _ast;
        return ast is not null;
    }

    /// <summary>
    /// The tree that evaluation walks for this formula in the cell at <paramref name="point"/>. The
    /// first call parses it, unless <see cref="TryGetAst"/> has already, and later calls return the
    /// same tree, so a recalculation does not parse the formula again.
    /// </summary>
    /// <remarks>
    /// <para>
    /// A cell of a shared formula that has not changed or moved since the load evaluates the one R1C1
    /// tree of its group (<see cref="SharedFormulaGroup"/>, #686). That tree is never kept in this
    /// formula: it is right only at the cell the loader put the formula in, and a row inserted above
    /// moves the formula without changing its A1 text. A formula that at least two other cells hold,
    /// filled down, gets such a group here (<see cref="TryShare"/>, #1558). Any other formula evaluates
    /// the tree of its <see cref="A1"/> text.
    /// </para>
    /// <para>
    /// The tree used to be kept in the engine's <see cref="ExpressionCache"/>, a weak table keyed by
    /// the text. The text lives as long as this formula, so the table kept every tree alive anyway,
    /// and added its own entry and a lookup on every evaluation (#686). Here the tree lives exactly as
    /// long as the text it was parsed from: <see cref="InvalidateExtent"/> drops it wherever
    /// <see cref="A1"/> changes.
    /// </para>
    /// <para>
    /// A refused formula keeps nothing, so each evaluation parses it again and fails again. The tree
    /// belongs to the engine that parsed it, which is why the workbook's engine must be replaced before
    /// any formula is evaluated (see <c>XLWorkbook.CalcEngine</c>).
    /// </para>
    /// </remarks>
    /// <param name="engine">The engine of the workbook this formula is in.</param>
    /// <param name="point">The cell this formula is evaluated in.</param>
    /// <exception cref="ExpressionParseException">The parser refused the formula.</exception>
    internal Formula GetAst(XLCalcEngine engine, Point point)
    {
        if (TryGetShared(point, out var group))
        {
            if (group.TryGetAst(engine, out var sharedAst))
                return sharedAst;
        }
        else if (_ast is null && TryShare(engine, point, out group) && group.TryGetAst(engine, out var foundAst))
        {
            return foundAst;
        }

        return _ast ??= engine.Parse(A1);
    }

    /// <summary>
    /// Look for other cells that hold this formula, filled down or right, and keep the group they share
    /// (<see cref="FilledDownFormulas"/>, #1558). The first two of the cells find none.
    /// </summary>
    /// <param name="engine">The engine of the workbook this formula is in.</param>
    /// <param name="point">The cell this formula is in.</param>
    /// <param name="group">The group, which holds for <paramref name="point"/> as one from a file does.</param>
    internal bool TryShare(XLCalcEngine engine, Point point, [NotNullWhen(true)] out SharedFormulaGroup? group)
    {
        // An array formula is evaluated for its range, not for one cell.
        group = null;
        if (Type != FormulaType.Normal || IsDynamicArray || !engine.FilledDown.TryFind(A1, point, out group))
            return false;

        SetShared(group, point);
        return true;
    }

    /// <summary>
    /// Whether <see cref="GetAst"/> or <see cref="TryGetAst"/> has kept a tree of <see cref="A1"/> that
    /// is still current.
    /// </summary>
    internal bool HasAst => _ast is not null;

    /// <summary>
    /// Keep the shared formula that the loader read this formula from, or that <see cref="TryShare"/> found.
    /// </summary>
    /// <param name="group">The shared formula. All cells of it get the same object.</param>
    /// <param name="anchor">The cell that this formula is in.</param>
    internal void SetShared(SharedFormulaGroup group, Point anchor)
    {
        _shared = group;
        _sharedAnchor = anchor;
    }

    /// <summary>
    /// Get the shared formula that <see cref="SetShared"/> kept, if it still holds for the cell at
    /// <paramref name="point"/>.
    /// </summary>
    /// <remarks>
    /// R1C1 text depends on the A1 text and on the cell. The shared formula is dropped when <see cref="A1"/>
    /// changes, and it is given only for the cell that the loader used. A row inserted above moves the
    /// formula <c>A1</c> down one row: its A1 text stays the same, but its R1C1 text changes.
    /// </remarks>
    internal bool TryGetShared(Point point, [NotNullWhen(true)] out SharedFormulaGroup? group)
    {
        group = _shared;
        return group is not null && _sharedAnchor == point;
    }

    public override string ToString()
    {
        return A1;
    }

    /// <summary>
    /// Replaces the stored A1 formula text in place and marks the formula dirty, keeping
    /// the formula's <see cref="Type"/>, <see cref="Range"/> and <see cref="IsDynamicArray"/>
    /// intact. Used when a row/column shift rewrites cell references inside an array or
    /// data-table formula, which share a single instance across every cell of their range
    /// and therefore must not be rebuilt as normal per-cell formulas.
    /// </summary>
    /// <returns>Whether the text changed.</returns>
    internal bool UpdateShiftedA1(string newA1)
    {
        if (string.Equals(newA1, A1, StringComparison.Ordinal))
            return false;

        A1 = newA1;
        InvalidateExtent();
        MarkExplicitlyDirty();
        return true;
    }

    public void RenameSheet(Point origin, string oldSheetName, string newSheetName)
        => RewriteSheet(origin, newSheetName, SheetRewrite.Rename(oldSheetName, newSheetName));

    /// <summary>
    /// Rewrites every reference to a renamed or deleted sheet the way <paramref name="rewrite"/> says.
    /// On a delete that is what Excel does, so that a sheet added later under the same name is not
    /// bound to this formula (see <see cref="SheetRewrite"/>).
    /// </summary>
    /// <param name="origin">The cell the formula is in.</param>
    /// <param name="formulaSheetName">The sheet the parser reads the formula as being on.</param>
    /// <param name="rewrite">What the rename or the delete does to formula text.</param>
    /// <returns>Whether the text changed.</returns>
    internal bool RewriteSheet(Point origin, string formulaSheetName, SheetRewrite rewrite)
    {
        var a1 = A1;

        // A refused formula is left exactly as it is (ADR 0002). Its references are unknown, so there is
        // nothing to re-point. Throwing would leave the rename or the delete half done, with some
        // holders changed and others not.
        if (!rewrite.TryRewrite(a1, formulaSheetName, origin, out var res))
            return false;

        if (res == a1)
            return false;

        A1 = res;
        InvalidateExtent();
        MarkExplicitlyDirty();
        return true;
    }

    /// <summary>
    /// Drops the cached extent (see <see cref="RememberExtent"/>), the shared
    /// formula that the loader kept (see <see cref="TryGetShared"/>) and the parsed tree (see
    /// <see cref="GetAst"/>). Must be called from every place that assigns <see cref="A1"/> after
    /// construction.
    /// </summary>
    private void InvalidateExtent()
    {
        _maxShiftableRow = 0;
        _maxShiftableColumn = 0;
        _shared = null;
        _ast = null;
    }

    /// <summary>
    /// The batch counterpart of <see cref="SeedShiftedExtentFrom(XLCellFormula,int,int,bool)"/>. The
    /// bound is the furthest row a reference reaches, so it maps like the bottom edge of one.
    /// </summary>
    internal void SeedShiftedExtentFrom(XLCellFormula source, XLRowDeletionMap map)
    {
        if (source._maxShiftableRow == 0)
            return;

        _maxShiftableRow = Math.Clamp(map.MapLast(source._maxShiftableRow), 1, XLHelper.MaxRowNumber);
    }

    /// <summary>
    /// Seeds this formula's cached extent from the formula it was shifted out of, instead of
    /// re-deriving it by parsing text that was just parsed by the shifter.
    /// </summary>
    /// <remarks>
    /// A shift moves every reference it touches by the same rule, so the predecessor's bound moved by
    /// that rule bounds the successor. The result is only ever an over-estimate — a reference clamped
    /// onto the edge of a deleted block lands below it — and over-estimating is the safe direction:
    /// the filter that reads this skips a formula only when the bound falls short of the shift, so a
    /// bound that is too large costs a parse and never a missed rewrite.
    /// <para>
    /// Carrying the bound rather than recomputing it is what keeps the filter from being a pessimism
    /// on sheets where formulas really do move: without it every rewritten formula pays a fresh parse
    /// on the next shift, which is the parse the filter exists to avoid.
    /// </para>
    /// </remarks>
    /// <param name="source">The formula this one replaces.</param>
    /// <param name="shiftStart">First row (or column) of the shifted region.</param>
    /// <param name="shift">Signed shift; negative for a deletion.</param>
    /// <param name="shiftRows"><c>true</c> for a row shift, <c>false</c> for a column shift.</param>
    internal void SeedShiftedExtentFrom(XLCellFormula source, int shiftStart, int shift, bool shiftRows)
    {
        var sourceBound = shiftRows ? source._maxShiftableRow : source._maxShiftableColumn;

        // Nothing cached on the source means nothing to carry: leave this formula to compute its own
        // bound on first use.
        if (sourceBound == 0)
            return;

        int bound;
        if (sourceBound < shiftStart)
        {
            bound = sourceBound;
        }
        else if (shift >= 0)
        {
            bound = sourceBound + shift;
        }
        else
        {
            // A reference that survives moves up by the deleted count; one swallowed by the deletion
            // collapses onto the row above it. Neither can exceed this.
            bound = Math.Max(sourceBound + shift, shiftStart - 1);
        }

        var max = shiftRows ? XLHelper.MaxRowNumber : XLHelper.MaxColumnNumber;
        bound = Math.Clamp(bound, 1, max);

        if (shiftRows)
            _maxShiftableRow = bound;
        else
            _maxShiftableColumn = bound;
    }

    internal XLCellFormula GetMovedTo(Point origin, Point destination)
    {
        // A refused formula moves with its text exactly as it is, as a copy keeps it (#508).
        var movedA1 = GetCopiedA1(A1, origin, destination);
        XLCellFormula targetFormula;
        if (Type == FormulaType.Array)
        {
            targetFormula = Array(movedA1, Range.At(destination), _flags.HasFlag(FormulaFlags.AlwaysCalculateArray));
        }
        else if (Type != FormulaType.Normal)
        {
            throw new InvalidOperationException("Can't move a data table formula.");
        }
        else if (IsDynamicArray)
        {
            targetFormula = DynamicArrayA1(movedA1);

            // The spilled values move along, and they are in the way of a formula that does not own them.
            if (Range.FirstPoint == origin)
            {
                targetFormula.Range = Range.At(destination);
                targetFormula.IsFootprintUnfilled = IsFootprintUnfilled;
            }
        }
        else
        {
            targetFormula = NormalA1(movedA1);
        }

        targetFormula.MarkExplicitlyDirty();
        return targetFormula;
    }

    /// <summary>
    /// Holds fields used only by Array and DataTable formulas. Lazily allocated
    /// so Normal formulas (the dominant case) avoid the per-instance overhead.
    /// </summary>
    private sealed class FormulaExtra
    {
        public Area Range;
        public Point Input1;
        public Point Input2;
    }
}
