using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading;
using XLibur.Parser;
using XLibur.Excel.CalcEngine.Exceptions;
using XLibur.Excel.CalcEngine.Functions;
using XLibur.Excel.CalcEngine.Visitors;
using XLibur.Excel.Coordinates;

namespace XLibur.Excel.CalcEngine;

internal sealed class CalcContext : IStructuredReferenceScope
{
    // Not readonly: the engine reuses one context for each top-level evaluation (#686). See Reuse.
    private bool _recursive;
    private XLWorkbook? _workbook;
    private XLWorksheet? _worksheet;

    // A point, not an IXLAddress: XLAddress is a struct, so holding it as the interface boxed it on
    // every evaluation, and most formulas never ask where they are (#686). A missing cell is
    // NoCell rather than a Point? or a flag: either would make every context eight bytes larger.
    private Point _formulaPoint;

    // Read from the workbook once for an evaluation, because the conversions ask for it per value.
    private DateSystem _dateSystem;

    // Row 0, column 0: a point no sheet has, so it is never the cell of a formula.
    private static readonly Point NoCell = new(0, 0);

    /// <summary>
    /// Per-evaluation cache for <see cref="GetCellValue"/>'s recursive branch. Lazily
    /// allocated on the first store. Caching is gated on the <c>_recursive</c> flag (set for
    /// <c>worksheet.Evaluate("...")</c>-style entry points) because that branch is the only
    /// one where a miss does real work — it allocates an <see cref="XLCell"/> and triggers a
    /// downstream formula recompute. The non-recursive path is already a couple of slice
    /// indexer reads, so caching there adds Dictionary overhead with no return on the
    /// canonical eval workloads (verified: ~150 MB allocation regression and no time
    /// improvement on <c>LoadAndReadAllCells</c> when the cache covered every read).
    /// </summary>
    private Dictionary<SheetPoint, ScalarValue>? _recursiveCellValueCache;

    /// <summary>
    /// How many dirty formulas this context has evaluated recursively. An evaluation can spill a
    /// dynamic array into cells that were empty, so a sparse walk that sees it change knows its
    /// view of the used cells may be stale.
    /// </summary>
    private int _recursiveEvaluations;

    public CalcContext(XLCalcEngine calcEngine, CultureInfo culture, XLCell cell)
        : this(calcEngine, culture, cell.Worksheet.Workbook, cell.Worksheet, cell.SheetPoint)
    {
    }

    public CalcContext(XLCalcEngine calcEngine, CultureInfo culture, XLWorkbook? workbook, XLWorksheet? worksheet,
        Point? formulaPoint, bool recursive = false)
    {
        CalcEngine = calcEngine;
        _workbook = workbook;
        _dateSystem = DateSystem.Of(workbook);
        _worksheet = worksheet;
        _formulaPoint = formulaPoint ?? NoCell;
        _recursive = recursive;
        Culture = culture;
    }

    /// <summary>
    /// Makes a context the engine keeps ready for another top-level evaluation of a normal formula,
    /// as if it had just been built for it. The engine reuses one context this way instead of
    /// allocating one for every formula it calculates (#686).
    /// </summary>
    /// <remarks>
    /// Everything an evaluation can change is set again here: the cell and its sheet and workbook,
    /// the date system of that workbook,
    /// the recursive choice, the sheet a recalculation is limited to, both intersection flags, the
    /// <c>LET</c> scope and <c>LAMBDA</c> depth, the cells remembered by a recursive read and the count of recursive
    /// evaluations. What stays is
    /// what never changes for an engine: the engine and its culture. A context made for a defined
    /// name is never reused, so its name and caller are not reset.
    /// </remarks>
    internal void Reuse(XLWorkbook? workbook, XLWorksheet? worksheet, Point? formulaPoint, bool recursive,
        uint? recalculateSheetId, ArrayReduction reduction, bool demandDriven = false)
    {
        _workbook = workbook;
        _dateSystem = DateSystem.Of(workbook);
        _worksheet = worksheet;
        _formulaPoint = formulaPoint ?? NoCell;
        _recursive = recursive;
        DemandDriven = demandDriven;
        RecalculateSheetId = recalculateSheetId;
        IsArrayCalculation = false;
        StartAt(reduction);
        LetScope = null;
        LambdaDepth = 0;
        IsInHelperLambda = false;
        IsInNamedLambda = false;
        _recursiveCellValueCache = null;
        _recursiveEvaluations = 0;
    }

    /// <summary>
    /// Drops what the last evaluation read, once it is over, so a context the engine keeps for the
    /// next one does not keep a sheet or remembered values alive in between.
    /// </summary>
    internal void Release()
    {
        _workbook = null;
        _worksheet = null;
        _recursiveCellValueCache = null;
    }

    // LEGACY: Remove once legacy functions are migrated
    internal XLCalcEngine CalcEngine => field ?? throw new MissingContextException();

    /// <summary>
    /// Worksheet of the cell the formula is calculating.
    /// </summary>
    public XLWorkbook Workbook => _workbook ?? throw new MissingContextException();

    /// <summary>
    /// Worksheet of the cell the formula is calculating.
    /// </summary>
    public XLWorksheet Worksheet => _worksheet ?? throw new MissingContextException();

    /// <summary>
    /// Is the formula calculated on a sheet? <see cref="XLWorkbook.Evaluate"/> gives it none. Code
    /// that can do without the sheet asks this first; code that cannot reads <see cref="Worksheet"/>,
    /// which reports the missing context.
    /// </summary>
    internal bool HasWorksheet => _worksheet is not null;

    /// <summary>
    /// Is the formula calculated in a workbook? <see cref="XLWorkbook.EvaluateExpr"/> gives it none.
    /// </summary>
    internal bool HasWorkbook => _workbook is not null;

    /// <summary>
    /// The context a defined name's formula is evaluated in, when the formula this context is
    /// calculating refers to the name.
    /// </summary>
    /// <remarks>
    /// <para>
    /// It keeps this context's sheet and cell (D60), and its choice to calculate a dirty precedent
    /// first, so the engine's pending signal cannot escape a public <c>Evaluate</c> through a name.
    /// Either may be missing: <see cref="XLWorkbook.Evaluate"/> has neither, and the name then fails
    /// only if its own formula asks for one (#491).
    /// It also keeps the sheet a sheet-only recalculation is limited to, so the name reads another
    /// sheet's cells as they stand, exactly as the same formula typed into the cell does. Without it,
    /// a name reading a dirty cell on another sheet asked the chain for a cell the pass then skipped,
    /// and the pass never ended.
    /// </para>
    /// <para>
    /// The rest starts afresh, as it always has: the name is not an array formula because its caller
    /// is, and <see cref="IntersectOperands"/> is off,
    /// so an operator at the top of the name's formula keeps its range operand whole. That is what
    /// Excel does: the owner checked it on 2026-09-14, and a name holding <c>Sheet1!$A$1:$A$3+10</c>
    /// read in row 2 gives 11, with Excel adding <c>@</c>. <c>EvaluationOutcomeTests</c> pins it.
    /// </para>
    /// <para>
    /// A name met again while it is still being evaluated is a circular reference: with the same
    /// sheet and cell, its formula would lead back to itself for ever, and the stack would overflow.
    /// The names being evaluated are the chain of contexts this method built, so the check follows
    /// one formula's names only. A cell a name reads is calculated in a context of its own, and may
    /// use the same name for its own cell without that being a cycle.
    /// </para>
    /// </remarks>
    /// <param name="nameFormula">The formula of the name the formula of this context refers to.</param>
    /// <exception cref="XLCircularReferenceException">
    /// The name is already being evaluated, further out in this chain.
    /// </exception>
    internal CalcContext ForDefinedName(string nameFormula)
    {
        for (var outer = this; outer is not null; outer = outer.NameCaller)
        {
            if (string.Equals(outer.NameFormula, nameFormula, StringComparison.Ordinal))
                throw new XLCircularReferenceException($"A defined name whose formula is '{nameFormula}' depends on its own value.");
        }

        return new(CalcEngine, Culture, Workbook, _worksheet, _formulaPoint, _recursive)
        {
            RecalculateSheetId = RecalculateSheetId,
            DemandDriven = DemandDriven,
            NameFormula = nameFormula,
            NameCaller = this,
            LambdaDepth = LambdaDepth,
            IsInHelperLambda = IsInHelperLambda,
            IsInNamedLambda = IsInNamedLambda,
        };
    }

    /// <summary>
    /// The formula of the defined name this context evaluates, or <c>null</c> if it evaluates
    /// something else.
    /// </summary>
    private string? NameFormula { get; init; }

    /// <summary>Whether this context evaluates the formula of a defined name.</summary>
    internal bool IsDefinedName => NameFormula is not null;

    /// <summary>
    /// The context whose formula refers to the name this context evaluates, or <c>null</c> if this
    /// context evaluates no name.
    /// </summary>
    private CalcContext? NameCaller { get; init; }

    /// <summary>
    /// A culture used for comparisons and conversions (e.g. text to number).
    /// </summary>
    public CultureInfo Culture { get; }

    /// <summary>
    /// Excel 2016 and earlier doesn't support dynamic array formulas (it used an array formulas instead). As a consequence,
    /// all arguments for scalar functions where passed through implicit intersection before calling the function.
    /// </summary>
    public static bool UseImplicitIntersection => true;

    /// <summary>
    /// Should functions be calculated per item of multi-values argument in the scalar parameters.
    /// </summary>
    public bool IsArrayCalculation { get; set; }

    /// <summary>
    /// Is the formula a dynamic array formula, whose result spills, and not an array formula
    /// entered over a range? Both are an <see cref="IsArrayCalculation"/>.
    /// </summary>
    public bool IsDynamicArrayCalculation { get; init; }

    /// <summary>
    /// <para>
    /// Should a reference operand of an operator be passed through implicit intersection before the
    /// operator sees it? Excel does this for a legacy formula: <c>=A1+B1:B3</c> in <c>C3</c> is
    /// stored as <c>=A1+@B1:B3</c> and answers <c>42 + B3</c>, not <c>42 + B1</c> (D38).
    /// </para>
    /// <para>
    /// This is the per-position flag the formula-level <see cref="IsArrayCalculation"/> cannot be.
    /// <see cref="CalculationVisitor"/> owns it: it is set once for the whole formula, and again
    /// for each argument of a function, from the <see cref="ArgumentContext"/> of its parameter.
    /// </para>
    /// </summary>
    internal bool IntersectOperands { get; set; }

    /// <summary>
    /// Should an array constant be reduced to its top-left element where it is written? Excel does
    /// this for a legacy formula: <c>=SUMPRODUCT(INDEX(A1:B3,{2,3},1))</c> is stored as
    /// <c>INDEX(A1:B3,@{2,3},1)</c>. <see cref="CalculationVisitor"/> owns it, as it owns
    /// <see cref="IntersectOperands"/>, from <see cref="ParameterContext.Constants"/>.
    /// </summary>
    internal bool IntersectConstants { get; set; }

    /// <summary>
    /// Should a function that can return a reference take the top-left element of an array constant
    /// in a parameter with <see cref="ArgumentContext.AsRange"/>? Excel does this where it would
    /// reduce the array of the call around the function: <c>=N(INDIRECT({"A1";"B2"}))</c> is stored
    /// as <c>N(INDIRECT(@{"A1";"B2"}))</c>, and <c>=SUM(N(INDIRECT({"A1";"B2"})))</c> keeps the
    /// constant and adds both cells. <see cref="CalculationVisitor"/> owns it, as it owns
    /// <see cref="IntersectOperands"/>.
    /// </summary>
    internal bool IntersectReferenceConstants { get; set; }

    /// <summary>
    /// How the formula reduces an array. Unless it is <see cref="ArrayReduction.None"/>,
    /// <see cref="IntersectOperands"/>, <see cref="IntersectConstants"/> and
    /// <see cref="IntersectReferenceConstants"/> are set at the root of the formula, and an argument
    /// with <see cref="ArgumentContext.Value"/> goes back to that.
    /// </summary>
    internal ArrayReduction Reduction
    {
        get => _reduction;
        init => StartAt(value);
    }

    private ArrayReduction _reduction;

    private void StartAt(ArrayReduction reduction)
    {
        _reduction = reduction;
        IntersectOperands = IntersectConstants = IntersectReferenceConstants = reduction != ArrayReduction.None;
    }

    /// <summary>
    /// The range of the array formula being calculated, on the sheet of the formula. An array formula
    /// that is not dynamic has one.
    /// </summary>
    internal Area? ArrayFormulaRange { get; init; }

    /// <summary>
    /// The cell an array formula is evaluated for with <see cref="ArrayReduction.Element"/>, as its
    /// row and column in the range of the formula, from 0.
    /// </summary>
    internal (int Row, int Column) ElementPosition { get; set; }

    /// <summary>
    /// Whether an array formula over several cells is evaluated once for all its cells. It reduces
    /// nothing then, and notes where it would (<see cref="ReducedArray"/>), which finds whether it
    /// has to be evaluated for each cell instead (<see cref="KeepsReferencePerCell"/>).
    /// </summary>
    internal bool IsEvaluatedWhole { get; set; }

    /// <summary>
    /// Whether an array formula over several cells is evaluated for one of its cells, as it keeps a
    /// reference for each cell (<see cref="KeepsReferencePerCell"/>). The body of a <c>LAMBDA</c> it calls
    /// is evaluated for that cell too.
    /// </summary>
    internal bool IsEvaluatedForEachCell { get; set; }

    /// <summary>
    /// Whether the cell an array formula <see cref="IsEvaluatedForEachCell"/> for reduces the array of
    /// values of a <c>LET</c>, where a normal formula writes the <c>@</c> before the <c>LET</c>. The
    /// cell shows <c>#VALUE!</c> then, whatever reads the <c>LET</c> (#1454). So does a cell with an IS function
    /// that reads the array of a lifted call as one value (#1222).
    /// <see cref="CalculationVisitor"/> sets it.
    /// </summary>
    internal bool ReducesLetArray { get; set; }

    /// <summary>
    /// Whether the place being evaluated takes a reference: an argument for a parameter that does, or
    /// an operand of an operator of references. <see cref="CalculationVisitor"/> owns it.
    /// </summary>
    internal bool TakesReference { get; set; }

    /// <summary>
    /// Whether the place being evaluated takes a reference only to read the value of each cell, as
    /// the argument of <c>ISERROR</c> does (<see cref="FunctionDefinition.ValueTakesReference"/>).
    /// <see cref="CalculationVisitor"/> owns it.
    /// </summary>
    internal bool TakesReferenceAsValue { get; set; }

    /// <summary>
    /// Whether the place being evaluated reads the value of one cell: an operand of an operator, or an
    /// argument of <c>ABS</c>, <c>N</c> or <c>ISERROR</c>. A range for each element of an array is no value
    /// there. <c>IFERROR</c> reads an element of the array instead. <see cref="CalculationVisitor"/> owns it (#1222).
    /// </summary>
    internal bool TakesCellValue { get; set; }

    /// <summary>
    /// Whether the place being evaluated is in an argument of a function that tells what kind of value it is
    /// given, <c>ERROR.TYPE</c> or an IS function. <see cref="CalculationVisitor"/> owns it (#1222).
    /// </summary>
    internal bool IsInValueTest { get; set; }

    /// <summary>
    /// Whether the place being evaluated is an argument of a function, rather than the root of the
    /// formula or an operand of an operator. <see cref="CalculationVisitor"/> owns it.
    /// </summary>
    internal bool IsArgument { get; set; }

    /// <summary>
    /// Whether the argument being evaluated reduces the array a call that can return a reference gives
    /// to one element, as its parameter reads one value: Excel writes <c>=ISNA(@IF(@{1;1},A3:A4))</c>,
    /// and <c>=N(IF({1;1},A3:A4))</c> with no <c>@</c>. <see cref="CalculationVisitor"/> owns it.
    /// </summary>
    internal bool ArgumentReducesCall { get; set; }

    /// <summary>
    /// Whether an array, or a range of more than one cell, was reduced to one element since this was
    /// last set to false. <see cref="CalculationVisitor"/> reads it around the arguments of a call.
    /// An array of one element counts: <c>{=SUM(INDEX(A1:A3,{2}),VLOOKUP({2;3},A1:B3,2,0))}</c> over
    /// K1:K3 is evaluated for each cell, and with <c>INDEX(A1:A3,2)</c> it is not.
    /// </summary>
    internal bool ReducedArray { get; set; }

    /// <summary>
    /// Whether the formula has a call that can return a reference, with an array reduced in its
    /// arguments, in a place that takes a reference. Excel evaluates an array formula over several
    /// cells that has one for each cell, as it keeps no array of references there:
    /// <c>{=SUM(INDEX(A1:B3,{1;2},0))}</c> over K1:K3 adds row 1 for K1 and row 2 for K2. An IS
    /// function lifted over an array or a range has it evaluated for each cell too:
    /// <c>{=ISNA(A3:A4)}</c> over K1:K3 is TRUE in K3, which reads <c>#N/A</c> (#1414).
    /// </summary>
    internal bool KeepsReferencePerCell { get; set; }

    /// <summary>
    /// The element of an array at <see cref="ElementPosition"/>, as the cell of an array formula
    /// shows it: an array of one row or one column gives each row or column the same, and a cell
    /// outside the array is <c>#N/A</c>. An element of an array of references is the reference. A
    /// formula that <see cref="IsEvaluatedWhole"/> keeps the array. A slice <c>INDEX</c> gives does not
    /// repeat along a dimension it took whole (<see cref="IndexSlice.ElementAt"/>).
    /// </summary>
    internal AnyValue ElementOf(Array array)
    {
        ReducedArray = true;
        if (IsEvaluatedWhole)
            return array;

        var (row, column) = ElementPosition;
        return array is IndexSlice slice
            ? slice.ElementAt(row, column)
            : ArrayOfReferences.GetBroadcastElement(array, row, column);
    }

    /// <summary>
    /// The cell of an area at <see cref="ElementPosition"/>, as <see cref="ElementOf(Array)"/> gives
    /// the element of an array.
    /// </summary>
    internal AnyValue ElementOf(XLRangeAddress area) => ElementOf(area, XLError.NoValueAvailable);

    private AnyValue ElementOf(XLRangeAddress area, XLError outside)
    {
        var first = area.FirstAddress;
        var height = area.LastAddress.RowNumber - first.RowNumber + 1;
        var width = area.LastAddress.ColumnNumber - first.ColumnNumber + 1;
        var row = height == 1 ? 0 : ElementPosition.Row;
        var column = width == 1 ? 0 : ElementPosition.Column;
        if (row >= height || column >= width)
            return outside;

        var cell = new Point(first.RowNumber + row, first.ColumnNumber + column);
        return new Reference(XLRangeAddress.FromSheetRange(area.Sheet, new Area(cell, cell)));
    }

    /// <summary>
    /// The element at <see cref="ElementPosition"/> of a range or an array, as the evaluation for one cell
    /// of an array formula intersects it: one that does not reach the position is <paramref name="outside"/>.
    /// A reference of many areas is <c>#VALUE!</c>. A missing or blank value is 0, as an array holds no
    /// blank: <c>{=ISNUMBER(IF({1;1},,A3:A4))}</c> is TRUE, and <c>{=ISBLANK(IF({1},IFERROR(A5,0)))}</c> is
    /// FALSE for an empty A5. Any other value is itself.
    /// </summary>
    internal AnyValue IntersectionOf(AnyValue value, XLError outside)
    {
        if (value.IsBlank)
            return 0;

        if (value.TryPickArray(out var array))
        {
            var row = array!.Height == 1 ? 0 : ElementPosition.Row;
            var column = array.Width == 1 ? 0 : ElementPosition.Column;
            return row < array.Height && column < array.Width
                ? ArrayOfReferences.GetBroadcastElement(array, row, column)
                : outside;
        }

        if (!value.TryPickReference(out var reference, out _))
            return value;

        return reference!.AreaCount == 1 ? ElementOf(reference[0], outside) : XLError.IncompatibleValue;
    }

    /// <summary>
    /// The rows of the sheet <c>ROW()</c> gives, or with <paramref name="columns"/> the columns
    /// <c>COLUMN()</c> gives: the one of the cell of the formula, and for an array formula over
    /// several cells those of its range. Evaluated for one of its cells, such a formula gives the
    /// ones up to that cell, as Excel does: over K1:K3,
    /// <c>{=SUM(SUM(INDEX(A1:A3,{1;2;3}))+ROW())}</c> is 2, 7 and 15.
    /// </summary>
    internal (int First, int Count) FormulaLines(bool columns)
    {
        if (ArrayFormulaRange is not { } range)
            return (columns ? FormulaSheetPoint.Column : FormulaSheetPoint.Row, 1);

        var position = columns ? ElementPosition.Column : ElementPosition.Row;
        var count = columns ? range.Width : range.Height;
        var first = columns ? range.LeftColumn : range.TopRow;
        return (first, IsEvaluatedWhole ? count : position + 1);
    }

    /// <summary>
    /// The names the <c>LET</c> calls around the node being evaluated have bound, or <c>null</c>
    /// outside any. <see cref="CalculationVisitor"/> owns it. A defined name and another cell are
    /// evaluated in contexts of their own, so a <c>LET</c> name never reaches their formulas.
    /// </summary>
    internal LetScope<AnyValue>? LetScope { get; set; }

    /// <summary>
    /// How many calls of a <c>LAMBDA</c> are being evaluated, one inside another, so a function that
    /// calls itself for ever stops. <see cref="CalculationVisitor"/> owns it.
    /// </summary>
    internal int LambdaDepth { get; set; }

    /// <summary>
    /// Whether the body of a <c>LAMBDA</c> that <c>BYROW</c>, <c>MAP</c> or another such function calls is
    /// being evaluated. A function passed by its name, <c>BYROW(t,SUM)</c>, has no body.
    /// <see cref="XLCalcEngine.Invoke"/> owns it.
    /// </summary>
    internal bool IsInHelperLambda { get; set; }

    /// <summary>
    /// Whether the body being evaluated is of a <c>LAMBDA</c> a defined name holds
    /// (<see cref="LambdaFunction.IsInDefinedName"/>). <see cref="CalculationVisitor.Invoke"/> owns it.
    /// </summary>
    internal bool IsInNamedLambda { get; set; }

    /// <summary>
    /// Whether a function that reads the cells of an array of references reads the top-left cell of
    /// each range, rather than the cell the formula reduces the range to. With A1:B1 and A1:B2 in the
    /// array <c>t</c>, <c>=SUM(t)</c> in K1 is <c>#VALUE!</c>, but in the body of a <c>LAMBDA</c> a normal
    /// formula does not intersect these ranges, as it does a range written there:
    /// <c>=LAMBDA(x,SUM(x))(t)</c> adds A1 twice. An array formula over
    /// K1:K2 reads A1 and then A2 there, but not in a <c>LAMBDA</c> that <c>BYROW</c>, <c>MAP</c> or
    /// another such function calls, where <c>{=SUM(MAP({1},LAMBDA(r,SUM(t))))}</c> adds A1 twice in each
    /// cell (#1480).
    /// </summary>
    internal bool ReadsTopLeftCells
        => Reduction == ArrayReduction.None || IsInHelperLambda || (Reduction == ArrayReduction.Intersection && LambdaDepth > 0);

    /// <summary>
    /// The mode of a cell read (spec 04, #841). When a formula reads a cell whose own formula is
    /// dirty, the engine calculates that formula first, on the spot, and the read returns its result.
    /// Otherwise the read throws <see cref="GettingDataException"/> and the calculation chain
    /// calculates the precedent first, which is the mode of a full <c>Recalculate</c>. The engine
    /// keeps the stack of formulas being calculated, which is how it finds a cycle.
    /// </summary>
    internal bool DemandDriven { get; set; }

    /// <summary>
    /// Sheet that is being recalculated. If set, formula can read dirty
    /// values from other sheets, but not from this sheetId.
    /// </summary>
    public uint? RecalculateSheetId { get; set; }

    /// <summary>
    /// Row and column of the cell whose formula is calculated.
    /// </summary>
    /// <exception cref="MissingContextException">The formula is evaluated without a cell.</exception>
    internal Point FormulaSheetPoint => _formulaPoint != NoCell ? _formulaPoint : throw new MissingContextException();

    internal bool HasFormulaCell => _formulaPoint != NoCell;

    /// <inheritdoc />
    /// <remarks>
    /// Both this and <see cref="IStructuredReferenceScope.Worksheet"/> throw
    /// <see cref="MissingContextException"/> when the expression has no anchoring cell. That is
    /// deliberate and pre-existing: the resolver reads them only for the forms that genuinely
    /// need a formula location, so <c>Table1[Amount]</c> still resolves from a bare
    /// <c>Evaluate</c> call while <c>[@Amount]</c> cannot.
    /// </remarks>
    Point IStructuredReferenceScope.FormulaPoint => FormulaSheetPoint;

    /// <summary>
    /// The date system of the workbook the formula is in: the 1900 one or the 1904 one. A formula
    /// calculated without a workbook uses the 1900 date system.
    /// </summary>
    internal DateSystem DateSystem => _dateSystem;

    /// <summary>
    /// An upper limit (exclusive) of used calendar system.
    /// </summary>
    internal double DateSystemUpperLimit => _dateSystem.UpperLimit;

    private CancellationToken CancellationToken { get; init; } = CancellationToken.None;

    /// <summary>
    /// A helper method to check is user canceled the calculation in function loops.
    /// </summary>
    internal void ThrowIfCancelled()
    {
        CancellationToken.ThrowIfCancellationRequested();
    }

    internal ScalarValue GetCellValue(XLWorksheet? sheet, int rowNumber, int columnNumber)
    {
        sheet ??= Worksheet;
        var valueSlice = sheet.Internals.CellsCollection.ValueSlice;
        var point = new Point(rowNumber, columnNumber);
        var formula = sheet.Internals.CellsCollection.FormulaSlice.Get(point);

        if (formula is null)
            return GetFormulaLessCellValue(sheet, valueSlice, point);

        // Used when only one sheet should be recalculated, leaving other sheets with their data.
        if (formula.IsClean() || IsOutsideRecalculatedSheet(sheet))
            return valueSlice.GetFormulaValue(point, _dateSystem);

        // A special branch for functions out of cells (e.g. worksheet.Evaluate("A1+A1*B1")).
        // These are not part of the calculation chain, so reordering a chain for them doesn't
        // make sense — instead the dirty formula is evaluated recursively.
        if (_recursive)
            return GetRecursiveCellValue(sheet, point);

        if (DemandDriven)
        {
            // Only a spill can write into cells the sparse walk of a caller has not met yet, and it
            // can happen at any depth of the precedents just calculated.
            var spills = CalcEngine.SpillCount;
            CalcEngine.EvaluateDirtyPrecedent(sheet, point, formula);
            if (CalcEngine.SpillCount != spills)
                _recursiveEvaluations++;

            return valueSlice.GetFormulaValue(point, _dateSystem);
        }

        throw new GettingDataException(new SheetPoint(sheet.SheetId, new Point(rowNumber, columnNumber)));
    }

    /// <summary>
    /// Whether <paramref name="sheet"/> is left with its data because only another sheet is being recalculated.
    /// </summary>
    private bool IsOutsideRecalculatedSheet(XLWorksheet sheet)
        => RecalculateSheetId is not null && sheet.SheetId != RecalculateSheetId.Value;

    /// <summary>
    /// A formula-less cell may still be a spilled cell of a dynamic array. If its owning anchor is
    /// dirty, the stored value is stale — force the anchor to evaluate first.
    /// </summary>
    private ScalarValue GetFormulaLessCellValue(XLWorksheet sheet, ValueSlice valueSlice, Point point)
    {
        CalcEngine.EnsureSpillOwners();
        if (!CalcEngine.HasSpillOwners ||
            !CalcEngine.TryGetDirtySpillOwner(sheet.SheetId, point, out var spillAnchor))
            return valueSlice.GetFormulaValue(point, _dateSystem);

        CalculateSpill(sheet, spillAnchor);
        return valueSlice.GetFormulaValue(point, _dateSystem);
    }

    /// <summary>
    /// Calculates a dirty dynamic array, so that it spills its current values into the cells this
    /// formula reads.
    /// </summary>
    private void CalculateSpill(XLWorksheet sheet, Point anchor)
    {
        if (IsOutsideRecalculatedSheet(sheet))
            return;

        if (!_recursive && !DemandDriven)
            throw new GettingDataException(new SheetPoint(sheet.SheetId, anchor));

        _ = GetCellValue(sheet, anchor.Row, anchor.Column);
    }

    /// <summary>
    /// Walks the used cells of an area, after each dirty dynamic array that spills into the area from
    /// outside it. The walk does not meet an empty cell, and such an array can have one to fill.
    /// </summary>
    private UsedPointsWalk WalkUsedPoints(XLWorksheet sheet, Area area)
    {
        CalcEngine.EnsureSpillOwners();
        if (CalcEngine.HasSpillOwners)
        {
            var index = 0;
            while (CalcEngine.TryGetNextDirtySpillInto(sheet.SheetId, area, ref index, out var anchor))
                CalculateSpill(sheet, anchor);
        }

        return new UsedPointsWalk(sheet, area);
    }

    /// <summary>
    /// Evaluates a dirty formula recursively. Caching here saves a downstream formula recompute when
    /// the same cell appears more than once in the expression, not just a slice read.
    /// </summary>
    private ScalarValue GetRecursiveCellValue(XLWorksheet sheet, Point point)
    {
        var bookPoint = new SheetPoint(sheet.SheetId, point);
        if (_recursiveCellValueCache is { } cache && cache.TryGetValue(bookPoint, out var cached))
            return cached;

        _recursiveEvaluations++;
        var cell = sheet.GetCell(point);
        var value = ScalarValue.FromCell(cell?.Value ?? Blank.Value, _dateSystem);
        (_recursiveCellValueCache ??= new Dictionary<SheetPoint, ScalarValue>()).Add(bookPoint, value);
        return value;
    }

    /// <summary>
    /// This method goes over slices and returns a value for each non-blank cell. Because it is using
    /// slice iterators, it scales with number of cells, not a size of area in reference (i.e., it works
    /// fine even if reference is <c>A1:XFD1048576</c>). It also works for 3D references.
    /// </summary>
    /// <remarks>
    /// This is the one way the calc engine reads the values of a reference. Areas are read in
    /// their order in the reference and each area in row-major order (left to right, then top to
    /// bottom), the order functions such as NPV, IRR and MIRR depend on. A cell covered by two
    /// overlapping areas is read once for each. The values come from
    /// <see cref="EnumerateNonBlankValues"/>; a caller that only loops over them should use that
    /// instead, because this iterator is one more heap object per call.
    /// </remarks>
    internal IEnumerable<ScalarValue> GetNonBlankValues(Reference reference)
    {
        var values = EnumerateNonBlankValues(reference);
        while (values.MoveNext())
            yield return values.Current;
    }

    /// <summary>
    /// This method should be used mostly for range arguments. If a value is scalar,
    /// return a single value enumerable.
    /// </summary>
    internal IEnumerable<ScalarValue> GetNonBlankValues(AnyValue value)
    {
        if (value.TryPickScalar(out var scalar, out var collection))
        {
            if (scalar.IsBlank)
                return [];

            return new ScalarArray(scalar, 1, 1);
        }

        if (collection.TryPickT0(out var array, out var reference))
            return array.Where(x => !x.IsBlank);

        return GetNonBlankValues(reference);
    }

    /// <summary>
    /// The values of <see cref="GetNonBlankValues(Reference)"/>, as a struct enumerator that
    /// allocates nothing. The tally functions (SUM, COUNT, AVERAGE and the like) read every
    /// reference argument through it, so an evaluation of <c>SUM(D1:H1)</c> does not allocate an
    /// iterator (#686).
    /// </summary>
    internal NonBlankValueEnumerator EnumerateNonBlankValues(Reference reference) => new(this, reference);

    /// <summary>
    /// See <see cref="EnumerateNonBlankValues"/>. It is a mutable struct: keep it in a local and
    /// call <see cref="MoveNext"/> on that local, or pass it by <c>ref</c> or as a type argument.
    /// A copy moves on its own.
    /// </summary>
    internal struct NonBlankValueEnumerator : IEnumerator<ScalarValue>
    {
        private readonly CalcContext _ctx;
        private readonly Reference _reference;
        private int _nextArea;

        // The sheet of the area being walked, null before the first area.
        private XLWorksheet? _sheet;
        private UsedPointsWalk _walk;

        internal NonBlankValueEnumerator(CalcContext ctx, Reference reference)
        {
            _ctx = ctx;
            _reference = reference;
        }

        public ScalarValue Current { get; private set; }

        readonly object IEnumerator.Current => Current;

        public bool MoveNext()
        {
            while (true)
            {
                if (_sheet is not null)
                {
                    while (_walk.MoveNext(_ctx._recursiveEvaluations))
                    {
                        var point = _walk.Current;
                        var scalarValue = _ctx.GetCellValue(_sheet, point.Row, point.Column);
                        if (!scalarValue.IsBlank)
                        {
                            Current = scalarValue;
                            return true;
                        }
                    }
                }

                if (_nextArea == _reference.AreaCount)
                    return false;

                var area = _reference[_nextArea++];
                _sheet = area.Sheet ?? _ctx.Worksheet;
                _walk = _ctx.WalkUsedPoints(_sheet, Area.FromRangeAddress(area));
            }
        }

        readonly void IEnumerator.Reset() => throw new NotSupportedException();

        public readonly void Dispose()
        {
        }
    }

    /// <summary>
    /// The points of the cells of one area of a sheet that hold a value or a formula, in
    /// row-major order. This is the sparse walk every reader of a reference shares. It is a
    /// struct so that a reader's own iterator holds it, rather than each reader stacking a
    /// second iterator object on every call.
    /// </summary>
    /// <remarks>
    /// The slice enumerator only sees the cells that were used when it was built. When dirty
    /// formulas are evaluated recursively (<c>worksheet.Evaluate</c>), reading a cell can evaluate
    /// a dirty formula on the spot: the cell's own, or the dynamic-array anchor that owns a spilled
    /// cell, wherever that anchor is. A spill may then write cells later in the area that were
    /// empty a moment ago. So when anything was evaluated while the caller had a point — the
    /// caller reads the point's value before it asks for the next one — the walk starts again over
    /// the rest of the area: the remainder of the row, then the rows below. That sees the new
    /// cells and still visits each cell once, in order. A caller may skip a point without reading
    /// it (a filtered-out cell), but it must still read a dynamic-array anchor it skips, or that
    /// anchor's spill is never written and never walked. On the calculation
    /// chain nothing is evaluated mid-walk: reading a dirty cell throws, the chain evaluates it
    /// first and the whole formula is read again. The caller passes the context's count of
    /// recursive evaluations to each <see cref="MoveNext"/>; a change since the last point is
    /// what triggers the restart.
    /// <para>
    /// Every walk starts point by point, checking each cell as it is reached. Because each cell
    /// is checked only when the walk reaches it, a cell a spill wrote a moment ago is seen without
    /// a restart. An area of at most <see cref="PointByPointMaxCells"/> cells is walked point by
    /// point to its end (#686): the slice enumerators cost about 216 bytes to build, which for
    /// <c>SUM(D1:H1)</c> is paid to visit five cells. A larger area stays point by point while its
    /// cells are used, because a point check is cheaper than a step of the slice enumerators
    /// (#1484). After <see cref="MaxEmptyRun"/> empty cells in a row, the rest of the area is
    /// walked sparse, so <c>SUM(A:A)</c> still scales with the used cells. The points and their
    /// order are the same either way.
    /// </para>
    /// </remarks>
    private struct UsedPointsWalk
    {
        /// <summary>
        /// The largest area, in cells, that is walked point by point to its end.
        /// </summary>
        private const int PointByPointMaxCells = 64;

        /// <summary>
        /// The empty cells in a row after which a larger area is walked sparse. It bounds the point
        /// checks wasted on a sparse area to a few per used cell.
        /// </summary>
        private const int MaxEmptyRun = 16;

        private readonly XLCellsCollection _cells;
        private readonly bool _wholeAreaByPoint;
        private bool _pointByPoint;
        private int _emptyRun;

        // The last point walked point by point. The sparse walk after it skips up to it.
        private Point _skipThrough;

        // What is left to read after a restart, the next piece on top. Only a restart allocates it.
        private Stack<Area>? _pending;
        private Area _current;
        private XLCellsCollection.SlicesEnumerator _enumerator;
        private bool _hasPoint;
        private int _evaluationsBefore;

        public UsedPointsWalk(XLWorksheet sheet, Area area)
        {
            _cells = sheet.Internals.CellsCollection;
            _current = area;

            // The product of a whole sheet's sides does not fit in an int.
            _wholeAreaByPoint = (long)area.Width * area.Height <= PointByPointMaxCells;
            _pointByPoint = true;

            // Not yet checked: _hasPoint is false.
            Current = area.FirstPoint;
        }

        public Point Current { get; private set; }

        public bool MoveNext(int recursiveEvaluations)
        {
            if (_pointByPoint && MoveNextPoint())
                return true;

            // MoveNextPoint clears it where the rest of the area is to be walked sparse.
            if (_pointByPoint)
                return false;

            var restart = _hasPoint && recursiveEvaluations != _evaluationsBefore;
            if (restart)
                PushRestAfter(Current);

            while (true)
            {
                if (!restart && _enumerator.MoveNext())
                {
                    if (_enumerator.Current <= _skipThrough)
                        continue;

                    Current = _enumerator.Current;
                    _evaluationsBefore = recursiveEvaluations;
                    _hasPoint = true;
                    return true;
                }

                restart = false;
                if (_pending is null || _pending.Count == 0)
                {
                    _hasPoint = false;
                    return false;
                }

                _current = _pending.Pop();
                _enumerator = _cells.ForValuesAndFormulas(_current);
            }
        }

        /// <summary>Leaves what the walk has not reached after <paramref name="point"/> to new enumerators.</summary>
        private void PushRestAfter(Point point)
        {
            _pending ??= new Stack<Area>();
            if (point.Row < _current.BottomRow)
                _pending.Push(new Area(new Point(point.Row + 1, _current.LeftColumn), _current.LastPoint));

            if (point.Column < _current.RightColumn)
                _pending.Push(new Area(new Point(point.Row, point.Column + 1), new Point(point.Row, _current.RightColumn)));
        }

        /// <summary>
        /// The next point, in row-major order, whose cell holds a value or a formula, the same
        /// cells <see cref="XLCellsCollection.ForValuesAndFormulas"/> enumerates.
        /// <see cref="Current"/> is the cursor: the point last returned, or before the first
        /// call, the area's first point, not checked yet. It returns false with
        /// <see cref="_pointByPoint"/> cleared when a run of empty cells ends, and the rest of the
        /// area after it is left to the sparse walk.
        /// </summary>
        private bool MoveNextPoint()
        {
            var point = Current;
            var check = !_hasPoint;
            while (true)
            {
                if (check)
                {
                    if (_cells.ValueSlice.IsUsed(point) || _cells.FormulaSlice.IsUsed(point))
                    {
                        Current = point;
                        _hasPoint = true;
                        _emptyRun = 0;
                        return true;
                    }

                    if (++_emptyRun >= MaxEmptyRun && !_wholeAreaByPoint && point != _current.LastPoint)
                    {
                        _pointByPoint = false;
                        GoSparseAfter(point);
                        return false;
                    }
                }

                if (point == _current.LastPoint)
                {
                    // Stay at the end, so that a further call returns false too.
                    Current = point;
                    _hasPoint = true;
                    return false;
                }

                point = point.Column < _current.RightColumn
                    ? new Point(point.Row, point.Column + 1)
                    : new Point(point.Row + 1, _current.LeftColumn);
                check = true;
            }
        }

        /// <summary>
        /// Walks the rest of the area after <paramref name="point"/> sparse. The enumerator starts
        /// at the beginning of the point's row and skips the points up to it, so the rest of the
        /// row and the rows below take one enumerator and no stack.
        /// </summary>
        private void GoSparseAfter(Point point)
        {
            _current = new Area(new Point(point.Row, _current.LeftColumn), _current.LastPoint);
            _skipThrough = point;
            _hasPoint = false;
            _enumerator = _cells.ForValuesAndFormulas(_current);
        }
    }

    /// <summary>
    /// The points of <paramref name="areaReference"/> whose values satisfy <paramref name="criteria"/>,
    /// in row-major order, as a struct enumerator that allocates nothing.
    /// </summary>
    internal CriteriaPointEnumerator EnumerateCriteriaPoints(XLRangeAddress areaReference, Criteria criteria)
        => new(this, areaReference, criteria);

    /// <summary>
    /// See <see cref="EnumerateCriteriaPoints"/>. It is a mutable struct: keep it in a local or an
    /// array element and call <see cref="MoveNext"/> on that, not on a copy.
    /// </summary>
    internal struct CriteriaPointEnumerator
    {
        private readonly CalcContext _ctx;
        private readonly XLWorksheet _sheet;
        private readonly Criteria _criteria;
        private readonly Area _area;

        // A criterion that can match a blank cell checks every cell of the area. One that can't
        // walks only the used cells, which is what keeps SUMIF(A:A, "5", B:B) cheap.
        private readonly bool _everyCell;
        private UsedPointsWalk _walk;
        private bool _started;

        internal CriteriaPointEnumerator(CalcContext ctx, XLRangeAddress areaReference, Criteria criteria)
        {
            _ctx = ctx;
            _sheet = areaReference.Sheet ?? ctx.Worksheet;
            _criteria = criteria;
            _area = Area.FromRangeAddress(areaReference);
            _everyCell = criteria.CanBlankValueMatch;
            if (!_everyCell)
                _walk = ctx.WalkUsedPoints(_sheet, _area);
        }

        /// <summary>The first point of the area, the origin of the offsets of its points.</summary>
        internal readonly Point Origin => _area.FirstPoint;

        public Point Current { get; private set; }

        public bool MoveNext()
            => _everyCell ? MoveNextOfEveryCell() : MoveNextOfUsedCells();

        private bool MoveNextOfEveryCell()
        {
            var point = Current;
            if (!_started)
            {
                _started = true;
                point = _area.FirstPoint;
            }
            else if (!TryAdvance(ref point))
            {
                return false;
            }

            while (true)
            {
                if (_criteria.Match(_ctx.GetCellValue(_sheet, point.Row, point.Column)))
                {
                    Current = point;
                    return true;
                }

                if (!TryAdvance(ref point))
                {
                    Current = point;
                    return false;
                }
            }
        }

        private readonly bool TryAdvance(ref Point point)
        {
            if (point.Column < _area.RightColumn)
            {
                point = new Point(point.Row, point.Column + 1);
                return true;
            }

            if (point.Row < _area.BottomRow)
            {
                point = new Point(point.Row + 1, _area.LeftColumn);
                return true;
            }

            return false;
        }

        private bool MoveNextOfUsedCells()
        {
            while (_walk.MoveNext(_ctx._recursiveEvaluations))
            {
                var point = _walk.Current;
                if (_criteria.Match(_ctx.GetCellValue(_sheet, point.Row, point.Column)))
                {
                    Current = point;
                    return true;
                }
            }

            return false;
        }
    }

    /// <summary>
    /// Values of a reference, skipping blanks and any cell whose own formula calls one of
    /// <paramref name="functions"/> — which is how SUBTOTAL and AGGREGATE avoid counting a nested
    /// subtotal twice. AGGREGATE has to skip both function names, so more than one may be given.
    /// </summary>
    internal IEnumerable<ScalarValue> GetFilteredNonBlankValues(Reference reference, string[] functions,
        bool skipHiddenRows = false)
    {
        // Allocate one per call, because visitor holds info whether function was found in a formula.
        var visitor = new FunctionVisitor(functions);
        foreach (var area in reference)
        {
            var sheet = area.Sheet ?? Worksheet;
            var range = Area.FromRangeAddress(area);
            var hiddenRowTracker = new HiddenRowTracker(sheet);

            var walk = WalkUsedPoints(sheet, range);
            while (walk.MoveNext(_recursiveEvaluations))
            {
                var point = walk.Current;
                var formula = sheet.Internals.CellsCollection.FormulaSlice.Get(point);
                if (IsFilteredOut(formula, point, skipHiddenRows, ref hiddenRowTracker, visitor))
                {
                    // A dynamic-array anchor that is left out still owns the cells it spills into,
                    // and those count. Read it, so a dirty anchor is evaluated first and spills:
                    // recursively (the walk then restarts), or on the calculation chain, which
                    // evaluates it and reads the whole formula again.
                    if (formula is { IsDynamicArray: true })
                        _ = GetCellValue(sheet, point.Row, point.Column);

                    continue;
                }

                var scalarValue = GetCellValue(sheet, point.Row, point.Column);
                if (!scalarValue.IsBlank)
                    yield return scalarValue;
            }
        }
    }

    /// <summary>
    /// The nesting check that <see cref="GetFilteredNonBlankValues"/> applies to each cell, for one
    /// formula on its own: would a SUBTOTAL or AGGREGATE over a cell holding
    /// <paramref name="formulaA1"/> skip that cell?
    /// </summary>
    internal static bool IsSkippedByNestingCheck(string formulaA1, string[] functions)
        => CallsFunction(XLCellFormula.NormalA1(formulaA1), new FunctionVisitor(functions));

    /// <summary>
    /// Whether a cell is left out of <see cref="GetFilteredNonBlankValues"/>: its row is hidden and hidden
    /// rows are skipped, or its own formula calls one of the filtered functions.
    /// </summary>
    private static bool IsFilteredOut(XLCellFormula? formula, Point point, bool skipHiddenRows,
        ref HiddenRowTracker hiddenRowTracker, FunctionVisitor visitor)
    {
        if (skipHiddenRows && hiddenRowTracker.IsHidden(point.Row))
            return true;

        return CallsFunction(formula, visitor);
    }

    private static bool CallsFunction(XLCellFormula? formula, FunctionVisitor visitor)
    {
        if (formula is null)
            return false;

        if (!visitor.MightBeCalledBy(formula.A1))
            return false;

        // A refused formula does not call SUBTOTAL as far as anyone can tell, so its cell counts; the
        // text is not searched for the name instead. The parse may have stopped after it saw a call,
        // so the flag is cleared on this path too.
        if (!FormulaText.TryWalk(formula.A1, visitor, visitor, FormulaNotation.A1, out _, out _))
        {
            visitor.Clear();
            return false;
        }

        if (!visitor.Found)
            return false;

        // To reuse same visitor without allocation, clear the found flag.
        visitor.Clear();
        return true;
    }

    /// <summary>
    /// Tracks whether the current row is hidden, caching the result per row to avoid repeated lookups.
    /// </summary>
    private struct HiddenRowTracker(XLWorksheet sheet)
    {
        private int _currentRow;
        private bool _isHidden = true;

        internal bool IsHidden(int row)
        {
            if (_currentRow != row)
            {
                _currentRow = row;
                _isHidden = sheet.Internals.RowsCollection.TryGetValue(row, out var r)
                    ? r.IsHidden
                    : sheet.IsRowHiddenByDefault(row);
            }

            return _isHidden;
        }
    }

    internal IEnumerable<ScalarValue> GetAllValues(AnyValue value)
    {
        if (value.TryPickScalar(out var scalar, out var collection))
            return new ScalarArray(scalar, 1, 1);

        if (collection.TryPickT0(out var array, out var reference))
            return array;

        return GetAllCellValues(reference);
    }

    private IEnumerable<ScalarValue> GetAllCellValues(Reference reference)
    {
        foreach (var area in reference)
        {
            var sheet = area.Sheet;
            foreach (var point in Area.FromRangeAddress(area))
            {
                yield return GetCellValue(sheet, point.Row, point.Column);
            }
        }
    }

    private sealed class FunctionVisitor : CollectVisitor<FunctionVisitor>
    {
        private readonly string[] _functionNames;

        public FunctionVisitor(string[] functionNames)
        {
            _functionNames = functionNames;
        }

        public bool Found { get; private set; }

        public void Clear() => Found = false;

        /// <summary>
        /// A cheap substring test that rules out most formulas before the parser is involved. A
        /// false positive only costs a parse; a false negative would be wrong, so this must stay
        /// at least as permissive as <see cref="FunctionSpan"/>.
        /// </summary>
        public bool MightBeCalledBy(string formula)
        {
            foreach (var name in _functionNames)
            {
                if (formula.Contains(name, StringComparison.OrdinalIgnoreCase))
                    return true;
            }

            return false;
        }

        public override object? FunctionSpan(FunctionVisitor context, SymbolRange range, ReadOnlySpan<char> functionName,
            ReadOnlySpan<object?> arguments)
        {
            var bareName = StripNameSpace(functionName);
            foreach (var name in _functionNames)
                Found = Found || bareName.Equals(name.AsSpan(), StringComparison.OrdinalIgnoreCase);

            return null;
        }

        /// <summary>
        /// Drop the namespace a post-2007 function is stored under. AGGREGATE is one of them, so a
        /// cell holding it reads back as <c>_xlfn.AGGREGATE(…)</c> and would not match its own name.
        /// </summary>
        private static ReadOnlySpan<char> StripNameSpace(ReadOnlySpan<char> functionName)
        {
            const string futureNameSpace = "_xlfn.";
            const string worksheetNameSpace = "_xlws.";

            if (functionName.StartsWith(futureNameSpace, StringComparison.OrdinalIgnoreCase))
                functionName = functionName[futureNameSpace.Length..];

            if (functionName.StartsWith(worksheetNameSpace, StringComparison.OrdinalIgnoreCase))
                functionName = functionName[worksheetNameSpace.Length..];

            return functionName;
        }
    }
}
