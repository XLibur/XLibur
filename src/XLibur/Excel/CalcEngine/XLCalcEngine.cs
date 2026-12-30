using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Runtime.ExceptionServices;
using System.Threading;
using XLibur.Excel.CalcEngine.Exceptions;
using XLibur.Excel.CalcEngine.Functions;
using XLibur.Excel.Coordinates;
using XLibur.Excel.Tables;

namespace XLibur.Excel.CalcEngine;

/// <summary>
/// CalcEngine parses strings and returns Expression objects that can
/// be evaluated.
/// </summary>
/// <remarks>
/// <para>This class has three extensibility points:</para>
/// <para>Use the <b>RegisterFunction</b> method to define custom functions.</para>
/// </remarks>
internal sealed class XLCalcEngine : ISheetListener, IWorkbookListener
{
    private readonly CultureInfo _culture;
    private readonly ExpressionCache _cache;               // cache with parsed expressions
    private readonly FormulaParser _parser;
    private readonly CalculationVisitor _visitor;

    /// <summary>
    /// The context the next top-level evaluation of a normal formula reuses, instead of allocating
    /// one per formula (#686). It is null while an evaluation holds it, so an evaluation nested in
    /// that one, such as a dirty cell read recursively, builds a context of its own. It is taken
    /// with <see cref="Interlocked.Exchange{T}(ref T, T)"/>: two threads must never share one.
    /// </summary>
    /// <remarks>
    /// A context can be reused because nothing built on it outlives its evaluation: the lazy arrays
    /// that capture it must not (see <see cref="BinaryArray"/>), and this path returns a single
    /// value. Array formulas, which return an array, and defined names build their own contexts.
    /// </remarks>
    private CalcContext? _spareContext;

    private DependencyTree? _dependencyTree;
    private XLCalculationChain? _chain;

    /// <summary>
    /// The indexes of the columns that exact lookups search, during <see cref="Recalculate"/>. Outside
    /// one it is <c>null</c>: a read that calculates a few formulas would keep the indexes, and the
    /// memory they take, for searches that may never come.
    /// </summary>
    internal ColumnIndexCache? ColumnIndexes { get; private set; }

    /// <summary>
    /// Set when a formula is clean while the engine has no dependency tree: a load left it with the
    /// cached value Excel saved (<see cref="EndLoad"/>), or <see cref="TryEvaluateSingleCell"/>
    /// calculated it on its own. A clean formula keeps its value until an edit marks it dirty, and
    /// only the tree knows which formulas an edit reaches, so the next
    /// <see cref="MarkDirty(XLWorksheet, Area)"/> builds it. While every formula is dirty an edit has
    /// nothing to mark, so no tree is built.
    /// </summary>
    private bool _needsDependencyTree;

    /// <summary>Whether the workbook may have a dynamic-array formula. It is never cleared.</summary>
    private bool _mayHoldDynamicArray;

    /// <summary>
    /// Set when a dynamic-array formula may have become dirty since <see cref="SettleSpills"/>. Its size
    /// is not known until it is calculated, and so neither is which cells it fills, and which clean
    /// formulas read them (#1574).
    /// </summary>
    private bool _hasUnsettledSpills;

    /// <summary>Set when <see cref="SettleSpills"/> or a pass left a dynamic-array formula dirty.</summary>
    private bool _hasFailedSpills;

    /// <summary>
    /// Set during <see cref="Recalculate"/> and <see cref="SettleSpills"/>, which calculate every
    /// dynamic-array formula themselves.
    /// </summary>
    private bool _isCalculatingSpills;

    /// <summary>
    /// The cells that the dynamic-array formula calculated last fills, if some of them are new. Taken by
    /// <see cref="TakeGrownSpill"/> once the formula is clean.
    /// </summary>
    private SheetArea? _grownSpill;

    /// <summary>How many times a dynamic-array formula has filled a cell it did not fill before.</summary>
    private int _spillGrowths;

    /// <summary>
    /// Set while a workbook loads. The loader writes some cells through the setters an edit uses, as
    /// it does for rich text, but a load is not an edit: every formula it loads is as Excel left it.
    /// So while it is set, nothing is marked dirty and no dependency tree is built (#504). A tree
    /// built in the middle of a load would lack every formula loaded after it.
    /// </summary>
    private bool _loading;

    /// <summary>
    /// The spill footprint of every dynamic-array formula, one entry per formula (a rectangle,
    /// not one entry per spilled cell). Spilled cells are formula-less, so this lets a read of one
    /// (during recalc) find the owning anchor and force it to evaluate first — see
    /// <see cref="TryGetDirtySpillOwner"/>. Rebuilt when the dependency tree is (re)built and kept
    /// in sync by <see cref="SpillDynamicArray"/>. Empty for workbooks without dynamic arrays.
    /// </summary>
    private readonly List<SpillFootprint> _spillOwners = new();

    /// <summary>
    /// A dynamic array's spill footprint (including the anchor at <see cref="Range"/>'s first
    /// point) together with the owning formula.
    /// </summary>
    private readonly struct SpillFootprint(uint sheetId, Area range, XLCellFormula owner)
    {
        internal readonly uint SheetId = sheetId;
        internal readonly Area Range = range;
        internal readonly XLCellFormula Owner = owner;

        /// <summary>
        /// The cells whose edit can change what the formula spills. It is <see cref="Range"/>, except
        /// for a formula that shows <c>#SPILL!</c>. That one has only its anchor, and this is the area
        /// that its result needs.
        /// </summary>
        internal Area Watched { get; init; } = range;

        /// <summary>The formula shows <c>#SPILL!</c>, or will when it is calculated.</summary>
        internal bool IsBlocked => Range != Watched;

        /// <summary>
        /// The formula shows <c>#SPILL!</c>, and the size of its result is not known, as after a load.
        /// <see cref="Watched"/> is then every cell its result could need.
        /// </summary>
        internal bool IsWatchedGuessed { get; init; }

        /// <summary>
        /// An edit marked the formulas that read <see cref="Watched"/> dirty, and the owner was not
        /// calculated since. A loop of edits then marks them once.
        /// </summary>
        internal bool HasMarkedDependents { get; init; }
    }

    /// <summary>
    /// Whether any dynamic-array formula currently has a spill footprint. Used to keep the
    /// spill-owner lookup out of the hot cell-read path for the common no-dynamic-array case.
    /// </summary>
    internal bool HasSpillOwners => _spillOwners.Count > 0;

    /// <summary>
    /// Builds <see cref="_spillOwners"/> again if a purge or a load dropped it (see
    /// <see cref="_spillOwnersStale"/>). It walks every formula, once, so a caller asks for it where it
    /// is about to consult the footprints, not on a path that does not need them.
    /// </summary>
    internal void EnsureSpillOwners()
    {
        if (_spillOwnersStale && Workbook is not null)
            RebuildSpillOwners(Workbook);
    }

    /// <summary>
    /// Set when <see cref="Purge"/> or <see cref="EndLoad"/> dropped <see cref="_spillOwners"/>, with
    /// no tree to rebuild them from. A read that calculates on demand never builds the tree, so it asks
    /// for the footprints again when it first needs them, or it would read a stale spilled cell.
    /// </summary>
    private bool _spillOwnersStale;

    public XLCalcEngine(CultureInfo culture)
        : this(culture, FunctionTable)
    {
    }

    /// <summary>
    /// An engine that parses and evaluates against <paramref name="functions"/> instead of the
    /// built-in function table.
    /// </summary>
    /// <remarks>
    /// A test seam. A test can register a function that fails the way a defect in XLibur would,
    /// which is the only way to make a defect happen on purpose: every function in the real table
    /// is meant to have no such failure left in it.
    /// </remarks>
    internal XLCalcEngine(CultureInfo culture, FunctionRegistry functions)
    {
        _culture = culture;
        _cache = new ExpressionCache(this);
        Functions = functions;
        _parser = new FormulaParser(functions);
        _visitor = new CalculationVisitor(functions);
        _dependencyTree = null;
        _chain = null;
    }

    /// <summary>
    /// The function table this engine parses and evaluates against. Exposed so XLibur.Report can
    /// offer the same functions inside template expressions as the formula engine offers inside
    /// cells, without keeping a second list of what exists.
    /// </summary>
    internal FunctionRegistry Functions { get; }

    /// <summary>
    /// The workbook whose formulas this engine tracks, so that a sheet delete can mark every one of
    /// them dirty. <c>null</c> for the engine that evaluates expressions outside any workbook, which
    /// hears of no sheet.
    /// </summary>
    internal XLWorkbook? Workbook { get; set; }

    /// <summary>
    /// Parses a string into an <see cref="Formula"/>.
    /// </summary>
    /// <param name="expression">String to parse.</param>
    /// <returns>A formula that can be evaluated.</returns>
    public Formula Parse(string expression)
    {
        return _parser.GetAst(expression, isA1: true);
    }

    /// <summary>
    /// Parses a string into a <see cref="Formula"/>, as <see cref="Parse"/> does, but answers
    /// <c>false</c> instead of throwing when the parser refuses it.
    /// </summary>
    internal bool TryParse(string expression, [NotNullWhen(true)] out Formula? formula)
    {
        return _parser.TryGetAst(expression, isA1: true, out formula, out _);
    }

    /// <summary>
    /// Parses R1C1 text, as <see cref="TryParse"/> parses A1 text. A relative reference in the result
    /// resolves against the cell that it is resolved for, so one result serves every cell of a shared
    /// formula.
    /// </summary>
    internal bool TryParseR1C1(string expression, [NotNullWhen(true)] out Formula? formula)
    {
        return _parser.TryGetAst(expression, isA1: false, out formula, out _);
    }

    /// <summary>
    /// Parses A1 text into a tree with the references that R1C1 text has, so the result serves every cell
    /// that holds the formula, as the result of <see cref="TryParseR1C1"/> does.
    /// </summary>
    /// <param name="expression">The A1 text of the formula in the cell <paramref name="origin"/>.</param>
    /// <param name="origin">The cell that relative references are relative to.</param>
    /// <param name="formula">The tree, when the parser accepted the text.</param>
    internal bool TryParseRelative(string expression, Point origin, [NotNullWhen(true)] out Formula? formula)
    {
        return _parser.TryGetRelativeAst(expression, origin, out formula);
    }

    /// <summary>The formulas this engine read last. See <see cref="XLCellFormula.TryShare"/>.</summary>
    internal FilledDownFormulas FilledDown { get; } = new();

    /// <summary>Whether cells are being read from a file. See <see cref="_loading"/>.</summary>
    internal bool IsLoading => _loading;

    /// <summary>A workbook starts to load. See <see cref="_loading"/>.</summary>
    internal void BeginLoad() => _loading = true;

    /// <summary>
    /// A sheet's cells are read from the file after the workbook has loaded. As in the load, a cell
    /// the read writes is not an edit. Disposing the result puts <see cref="_loading"/> back as it
    /// was: the read can also run inside the load.
    /// </summary>
    /// <remarks>
    /// It ends without what <see cref="EndLoad"/> does. Such a sheet holds no formula, so the read
    /// adds none to the tree or the chain and leaves none clean.
    /// </remarks>
    internal CellReadScope BeginCellRead()
    {
        var scope = new CellReadScope(this, _loading);
        _loading = true;
        return scope;
    }

    internal readonly struct CellReadScope(XLCalcEngine engine, bool wasLoading) : IDisposable
    {
        public void Dispose() => engine._loading = wasLoading;
    }

    /// <summary>
    /// A workbook has loaded. If the load left any formula clean, with the cached value Excel saved,
    /// the next edit builds the dependency tree to find the formulas it reaches.
    /// </summary>
    /// <remarks>
    /// The cached value is what a read returns until a cell the formula reads changes. The loader used
    /// to mark such a formula clean without telling the engine. Until a formula had been calculated,
    /// an edit then built no tree and marked nothing dirty, and every formula that read the edited
    /// cell kept the value from the file (#504). Anything built from the workbook during the load is
    /// dropped, because it lacks every formula loaded after it.
    /// </remarks>
    internal void EndLoad(XLWorkbook workbook)
    {
        _loading = false;
        _dependencyTree = null;
        _chain = null;
        _spillOwners.Clear();
        _spillOwnersStale = true;
        _needsDependencyTree = AnyFormulaClean(workbook);
        _hasUnsettledSpills = _mayHoldDynamicArray;
    }

    /// <summary>
    /// Whether any formula in <paramref name="workbook"/> is clean. Stops at the first one, which in
    /// a file Excel saved is nearly always the first formula it meets.
    /// </summary>
    private static bool AnyFormulaClean(XLWorkbook workbook)
    {
        foreach (var sheet in workbook.WorksheetsInternal)
        {
            // Cells left for later hold no formula, and asking would read them now.
            if (sheet.Internals.CellsCollection.IsPending)
                continue;

            using var enumerator = sheet.Internals.CellsCollection.FormulaSlice.GetForwardEnumerator(Area.Full);
            while (enumerator.MoveNext())
            {
                if (enumerator.Current.IsClean())
                    return true;
            }
        }

        return false;
    }

    // The three methods below update the dependency tree and the calculation chain each on its own.
    // An edit builds the tree without the chain (MarkDirty), which after a load is the usual state.
    // A formula set after that must be in the tree, or an edit of a cell it reads never reaches it,
    // and a formula taken out must leave it. Before, both were updated only when both existed.

    /// <summary>
    /// Add an array formula to the calc engine to manage dirty tracking and evaluation.
    /// </summary>
    internal void AddArrayFormula(Area range, XLCellFormula arrayFormula, XLWorksheet sheet)
    {
        _dependencyTree?.AddFormula(new SheetArea(sheet.Name, range), arrayFormula, sheet.Workbook);
        _chain?.AppendArea(sheet.SheetId, range);
    }

    /// <summary>
    /// Add a formula to the calc engine to manage dirty tracking and evaluation.
    /// </summary>
    internal void AddNormalFormula(SheetPoint point, string sheetName, XLCellFormula formula, XLWorkbook workbook)
    {
        // A dynamic array that a sort moved has its spilled cells already.
        var area = formula.IsDynamicArray ? StoredFootprint(formula, point.Point) : new Area(point.Point);
        _dependencyTree?.AddFormula(new SheetArea(sheetName, area), formula, workbook);
        _chain?.AddLast(point);

        // Known from the start, so that it is calculated before a read of a cell it could fill.
        if (formula.IsDynamicArray)
        {
            _spillOwners.Add(new SpillFootprint(point.SheetId, area, formula));
            _hasUnsettledSpills = true;
        }
    }

    /// <summary>
    /// Remove formula from dependency tree (=precedents won't mark
    /// it as dirty) and remove <paramref name="point"/> from the chain.
    /// Note that even if formula is used by many cells (e.g. array formula),
    /// it is fully removed from dependency tree, but each cells referencing
    /// the formula must be removed individually from calc chain.
    /// </summary>
    internal void RemoveFormula(SheetPoint point, XLCellFormula formula)
    {
        _dependencyTree?.RemoveFormula(formula);
        _chain?.Remove(point);

        // A formula that reads a cell of the footprint asks for the owner to be calculated first, which
        // is not possible for one that is gone.
        if (formula.IsDynamicArray)
            RemoveSpillFootprint(formula);
    }

    internal void OnAddedSheet(XLWorksheet sheet)
    {
        Purge(sheet.Workbook.WorksheetsInternal);
    }

    /// <summary>
    /// A formula reads and makes date serials in the date system of its workbook, so every
    /// calculated value is out of date once the date system changes (#1245).
    /// </summary>
    internal void OnDateSystemChanged(XLWorkbook workbook)
    {
        Purge(workbook.WorksheetsInternal);
    }

    /// <summary>
    /// Every cell of <paramref name="sheet"/> was emptied at once, not through the setters an edit
    /// uses, as deleting all of a sheet's rows or columns does. The sheet's formulas are gone and
    /// every formula that read the sheet is out of date, so the engine starts again, as it does after
    /// a row or column insert or delete (#504).
    /// </summary>
    internal void OnAllCellsCleared(XLWorksheet sheet)
    {
        Purge(sheet.Workbook.WorksheetsInternal);
    }

    /// <summary>
    /// A formula that read the deleted sheet must be calculated again, so the dependency tree is
    /// dropped and every formula in the workbook is marked dirty. Before a delete had one door this
    /// was <c>OnDeletingSheet</c>, and only <c>IXLWorksheet.Delete()</c> called it (D53).
    /// </summary>
    void IWorkbookListener.OnSheetDeleting(string sheetName)
    {
        if (Workbook is not null)
            Purge(Workbook.WorksheetsInternal);
    }

    public void OnInsertAreaAndShiftDown(in SheetEdit edit)
    {
        Purge(edit.Sheet.Workbook.WorksheetsInternal);
    }

    public void OnInsertAreaAndShiftRight(in SheetEdit edit)
    {
        Purge(edit.Sheet.Workbook.WorksheetsInternal);
    }

    public void OnDeleteAreaAndShiftLeft(in SheetEdit edit)
    {
        Purge(edit.Sheet.Workbook.WorksheetsInternal);
    }

    public void OnDeleteAreaAndShiftUp(in SheetEdit edit)
    {
        Purge(edit.Sheet.Workbook.WorksheetsInternal);
    }

    /// <summary>
    /// Non-zero while a caller is applying many structural edits that should cost one purge between
    /// them, not one each.
    /// </summary>
    private int _purgeSuspensions;

    /// <summary>Whether a purge was asked for while suspended and still owes its work.</summary>
    private bool _purgeDeferred;

    /// <summary>
    /// Coalesces the purges of a run of structural edits into one.
    /// </summary>
    /// <remarks>
    /// A purge throws away the dependency tree and marks every formula in the workbook dirty, so it
    /// costs a walk of every formula slice. That is the right price once, but a caller deleting a
    /// scattered set of rows a run at a time pays it per run, and the walk allocates nothing — which
    /// makes it the kind of quadratic that hides from an allocation profile. Purging is idempotent
    /// and order-independent, so deferring to a single purge at the end is equivalent.
    /// </remarks>
    internal PurgeSuspension SuspendPurge(XLWorkbook workbook) => new(this, workbook);

    internal readonly struct PurgeSuspension : IDisposable
    {
        private readonly XLCalcEngine _engine;
        private readonly XLWorkbook _workbook;

        internal PurgeSuspension(XLCalcEngine engine, XLWorkbook workbook)
        {
            _engine = engine;
            _workbook = workbook;
            engine._purgeSuspensions++;
        }

        public void Dispose()
        {
            if (--_engine._purgeSuspensions > 0)
                return;

            if (!_engine._purgeDeferred)
                return;

            _engine._purgeDeferred = false;
            _engine.Purge(_workbook.WorksheetsInternal);
        }
    }

    private void Purge(XLWorksheets sheets)
    {
        // A load is not an edit (see _loading), and EndLoad drops whatever was built meanwhile.
        if (_loading)
            return;

        _dependencyTree = null;
        _chain = null;
        _needsDependencyTree = false;
        _spillOwners.Clear();
        _spillOwnersStale = true;
        _hasUnsettledSpills = true;

        if (_purgeSuspensions > 0)
        {
            // The tree and chain are dropped either way — they are cheap to discard and must not be
            // trusted mid-edit. Only the formula walk waits.
            _purgeDeferred = true;
            return;
        }

        // Mark everything as dirty, because there can be stale values
        foreach (var sheet in sheets)
        {
            sheet.Internals.CellsCollection.FormulaSlice.MarkDirty(Area.Full);
        }
    }

    /// <summary>
    /// The caller wrote the cell at <paramref name="point"/>. See <see cref="OnCellsWritten"/>.
    /// </summary>
    internal void MarkDirty(XLWorksheet sheet, Point point) => OnCellsWritten(sheet, new Area(point, point));

    /// <summary>
    /// Marks dirty what depends on the cells of <paramref name="area"/>. The caller did not write each of
    /// them, so a spilled cell in the area can still hold its part of the result.
    /// </summary>
    internal void MarkDirty(XLWorksheet sheet, Area area)
    {
        // A cell a load writes is not an edit (see _loading): it marks nothing dirty and builds no tree.
        if (_loading)
            return;

        _hasUnsettledSpills = true;

        if (_dependencyTree is null && _needsDependencyTree)
            BuildDependencyTree(sheet.Workbook);

        if (_dependencyTree is not null)
        {
            var bookArea = new SheetArea(sheet.Name, area);
            _dependencyTree.MarkDirty(bookArea);
        }
    }

    /// <summary>
    /// The caller wrote every cell of <paramref name="area"/>, so what they hold now is not a part of
    /// the result of a dynamic array. What depends on the cells is marked dirty.
    /// </summary>
    internal void OnCellsWritten(XLWorksheet sheet, Area area)
    {
        MarkDirty(sheet, area);
        if (!_loading && sheet.Internals.CellsCollection.FormulaSlice.MayHoldDynamicArray)
            OnSpilledCellsEdited(sheet, area);
    }

    /// <summary>
    /// The caller changed the cells of <paramref name="area"/>. A value or a formula in a spilled cell
    /// stays there and blocks the spill, as in Excel: the formula loses its spilled cells and is
    /// calculated again, which gives <c>#SPILL!</c>. A spilled cell that was emptied gets its value back,
    /// and a formula that was blocked spills again when nothing is in its way (#1567).
    /// </summary>
    private void OnSpilledCellsEdited(XLWorksheet sheet, Area area)
    {
        EnsureSpillOwners();
        var cells = sheet.Internals.CellsCollection;
        for (var i = 0; i < _spillOwners.Count; i++)
        {
            var spill = _spillOwners[i];
            if (spill.SheetId != sheet.SheetId || spill.Watched.Intersect(area) is not { } edited)
                continue;

            // An edit of the anchor changes the formula, not what is in the way of its result. The owner
            // is not at the anchor when it was replaced, or while an insert or a delete moves the cells.
            var anchor = spill.Range.FirstPoint;
            if (edited == new Area(anchor) || !ReferenceEquals(cells.FormulaSlice.Get(anchor), spill.Owner))
                continue;

            // One more cell in the way changes nothing. An area can have empty cells too.
            var hasBlocker = HasBlocker(cells, edited, anchor);
            if (hasBlocker && spill.IsBlocked && edited.FirstPoint == edited.LastPoint)
                continue;

            var range = hasBlocker
                ? TakeAwaySpilledCells(cells, spill, area)
                : GiveBackSpilledCells(cells, spill);
            _spillOwners[i] = MarkSpillDirty(sheet, spill, range);
        }
    }

    /// <summary>
    /// Empties the cells a formula spilled into, because a cell of <paramref name="edited"/> is in the way
    /// now. What the edit wrote stays.
    /// </summary>
    /// <returns>The footprint left, which is the anchor.</returns>
    private static Area TakeAwaySpilledCells(XLCellsCollection cells, in SpillFootprint spill, Area edited)
    {
        if (spill.IsBlocked)
            return spill.Range;

        var anchor = spill.Range.FirstPoint;
        ClearSpillFootprint(FilledFootprint(spill.Owner, anchor), edited, cells.ValueSlice);
        cells.ValueSlice.SetCellValue(anchor, XLError.SpillRange);
        spill.Owner.IsFootprintUnfilled = false;
        return new Area(anchor);
    }

    /// <summary>
    /// The footprint of a formula after a cell it watches was emptied. A blocked formula gets the area it
    /// needs when nothing is in the way. Its cells are then all empty, and as the footprint of a dirty
    /// formula, they make a formula that reads one of them calculate the owner first. Another formula can
    /// fill them before that.
    /// </summary>
    private static Area GiveBackSpilledCells(XLCellsCollection cells, in SpillFootprint spill)
    {
        if (!spill.IsBlocked || spill.IsWatchedGuessed || HasBlocker(cells, spill.Watched, spill.Range.FirstPoint))
            return spill.Range;

        spill.Owner.IsFootprintUnfilled = true;
        return spill.Watched;
    }

    /// <summary>
    /// Marks a dynamic-array formula dirty with what reads the cells it watches, and gives it the
    /// footprint <paramref name="range"/>.
    /// </summary>
    private SpillFootprint MarkSpillDirty(XLWorksheet sheet, in SpillFootprint spill, Area range)
    {
        if (_dependencyTree is not null)
        {
            if (!spill.HasMarkedDependents || !spill.Owner.IsDirty())
                _dependencyTree.MarkDirty(new SheetArea(sheet.Name, spill.Watched));

            if (range != spill.Range)
                _dependencyTree.UpdateSpillFootprint(new SheetArea(sheet.Name, range), spill.Owner, sheet.Workbook);
        }

        spill.Owner.Range = range;
        spill.Owner.MarkExplicitlyDirty();
        return new SpillFootprint(spill.SheetId, range, spill.Owner)
        {
            Watched = spill.Watched,
            IsWatchedGuessed = spill.IsWatchedGuessed,
            HasMarkedDependents = true,
        };
    }

    /// <summary>
    /// A dynamic-array formula was taken out of the cell <paramref name="anchor"/>. The cells it spilled
    /// into are emptied. Their values were in the way of a new formula in the cell (#1575).
    /// </summary>
    internal void EmptySpilledCells(XLWorksheet sheet, Point anchor, XLCellFormula formula)
    {
        var footprint = FilledFootprint(formula, anchor);
        if (_loading || footprint == new Area(anchor))
            return;

        ClearSpillFootprint(footprint, new Area(anchor), sheet.Internals.CellsCollection.ValueSlice);

        // The formulas that read the cells, and one that the cells were in the way of.
        OnCellsWritten(sheet, footprint);
    }

    /// <summary>
    /// An insert or a delete is about to move cells. The spilled cells of each dynamic-array formula that
    /// it goes through are emptied first. A spilled value that moved out of the range used to stay as if
    /// it had been typed in, and the formula wrote over a value of the user that moved into it (#1576).
    /// </summary>
    /// <remarks>
    /// The caller has every formula calculated again, as each insert or delete does (see
    /// <see cref="Purge"/>). The formula then spills from its new place, or shows <c>#SPILL!</c>.
    /// </remarks>
    /// <param name="sheet">The sheet whose cells move.</param>
    /// <param name="range">The inserted or deleted cells.</param>
    /// <param name="shiftsRows">The cells after <paramref name="range"/> move down or up, not right or left.</param>
    /// <param name="deletes">The cells of <paramref name="range"/> are deleted, not pushed along.</param>
    internal void EmptySplitSpills(XLWorksheet sheet, Area range, bool shiftsRows, bool deletes)
    {
        var cells = sheet.Internals.CellsCollection;
        if (_loading || !cells.FormulaSlice.MayHoldDynamicArray)
            return;

        EnsureSpillOwners();
        for (var i = 0; i < _spillOwners.Count; i++)
        {
            var spill = _spillOwners[i];
            if (spill.SheetId != sheet.SheetId || !XLArrayFormulaSplitGuard.IsSplit(spill.Range, range, shiftsRows, deletes))
                continue;

            var anchor = spill.Range.FirstPoint;
            var anchorRange = new Area(anchor);
            ClearSpillFootprint(FilledFootprint(spill.Owner, anchor), anchorRange, cells.ValueSlice);
            spill.Owner.Range = anchorRange;
            spill.Owner.IsFootprintUnfilled = false;
            _spillOwners[i] = new SpillFootprint(spill.SheetId, anchorRange, spill.Owner);
        }
    }

    /// <summary>
    /// The cells that each dynamic array fills with a part in <paramref name="area"/>, its anchor included.
    /// Every dirty one is calculated first, as its size is not known before.
    /// </summary>
    internal List<Area> GetSpillsInto(XLWorksheet sheet, Area area)
    {
        var spills = new List<Area>();
        if (!sheet.Internals.CellsCollection.FormulaSlice.MayHoldDynamicArray)
            return spills;

        SettleSpills();
        EnsureSpillOwners();
        foreach (var spill in _spillOwners)
        {
            if (spill.SheetId == sheet.SheetId && spill.Range.Intersects(area))
                spills.Add(spill.Range);
        }

        return spills;
    }

    /// <summary>
    /// A sort moved the cells of <paramref name="area"/>, each spill in it whole. What depends on the cells
    /// is marked dirty, and so is a formula that shows <c>#SPILL!</c>, as the cell in its way can be gone.
    /// </summary>
    internal void OnCellsSorted(XLWorksheet sheet, Area area)
    {
        MarkDirty(sheet, area);
        if (_loading || !sheet.Internals.CellsCollection.FormulaSlice.MayHoldDynamicArray)
            return;

        EnsureSpillOwners();
        for (var i = 0; i < _spillOwners.Count; i++)
        {
            var spill = _spillOwners[i];
            if (spill.SheetId == sheet.SheetId && spill.IsBlocked && spill.Watched.Intersects(area))
                _spillOwners[i] = MarkSpillDirty(sheet, spill, spill.Range);
        }
    }

    /// <summary>
    /// The cells that hold the last result of a dynamic-array formula. A value in another cell of its
    /// footprint is not its own.
    /// </summary>
    private static Area FilledFootprint(XLCellFormula formula, Point anchor)
        => formula.IsFootprintUnfilled ? new Area(anchor) : StoredFootprint(formula, anchor);

    /// <summary>
    /// The range of a dynamic-array formula. It is the anchor for one that was never calculated and has
    /// no range, and for one with a range that starts at another cell, as a file or a caller can give it.
    /// </summary>
    private static Area StoredFootprint(XLCellFormula formula, Point anchor)
        => formula.Range.FirstPoint == anchor ? formula.Range : new Area(anchor);

    /// <summary>
    /// Whether a cell of <paramref name="area"/> other than <paramref name="anchor"/> holds a formula or
    /// a value.
    /// </summary>
    private static bool HasBlocker(XLCellsCollection cells, Area area, Point anchor)
    {
        var used = cells.ForValuesAndFormulas(area);
        while (used.MoveNext())
        {
            if (BlocksSpill(used.Current, anchor, ownedRange: new Area(anchor), cells.ValueSlice, cells.FormulaSlice))
                return true;
        }

        return false;
    }

    /// <summary>
    /// Whether the value of a cell is a part of the result of a dynamic-array formula in another cell.
    /// </summary>
    internal bool IsSpilledCell(XLWorksheet sheet, Point point)
    {
        if (!sheet.Internals.CellsCollection.FormulaSlice.MayHoldDynamicArray)
            return false;

        EnsureSpillOwners();
        foreach (var spill in _spillOwners)
        {
            if (spill.SheetId == sheet.SheetId && spill.Range.Contains(point) && spill.Range.FirstPoint != point)
                return ReferenceEquals(sheet.Internals.CellsCollection.FormulaSlice.Get(spill.Range.FirstPoint), spill.Owner);
        }

        return false;
    }

    [MemberNotNull(nameof(_dependencyTree))]
    private void BuildDependencyTree(XLWorkbook workbook, bool tracksNames = false)
    {
        _dependencyTree = DependencyTree.CreateFrom(workbook, tracksNames);
        RebuildSpillOwners(workbook);
    }

    /// <summary>
    /// The caller added or deleted defined names, or gave one a new formula. The formulas that use one
    /// of them are marked dirty, with whatever depends on them, and the dependency tree follows the
    /// cells the names refer to now (#1561).
    /// </summary>
    /// <remarks>
    /// A name whose formula XLibur rewrites, because its sheet was renamed or its cells moved, does not
    /// come here. It still refers to the same cells, and the engine hears of the rename or the move
    /// itself.
    /// </remarks>
    /// <param name="names">The texts of the names. The workbook has the change already.</param>
    internal void OnDefinedNamesChanged(params IReadOnlyCollection<string> names) => OnNamesChanged(names);

    /// <summary>
    /// The caller added, deleted, renamed or resized a table, or changed its columns or its header row.
    /// The formulas with a structured reference to it are marked dirty, with whatever depends on them,
    /// and the dependency tree follows the cells the references cover now (#1564).
    /// </summary>
    /// <remarks>
    /// A row or column inserted or deleted in the table does not have to come here. The engine hears of
    /// that itself.
    /// </remarks>
    /// <param name="table">The table. The workbook has the change already.</param>
    /// <param name="name">The name the change is of: for a rename, the old one and the new one in turn.</param>
    internal void OnTableChanged(XLTable table, string name)
    {
        if (!HasFormulaToMark)
            return;

        // The first formula that reads such a table writes its header cells, or fails. That must not
        // happen while the tree is being updated, so the engine starts again.
        if (HasHeaderToRewrite(table))
        {
            Purge(table.Worksheet.Workbook.WorksheetsInternal);
            return;
        }

        OnNamesChanged([name, DependencyTree.TableAroundFormulaKey(table.Worksheet.Name)]);
    }

    /// <summary>
    /// Whether a change can reach a clean formula. As in <see cref="MarkDirty(XLWorksheet, Area)"/>, a
    /// load is not an edit, and without a clean formula there is nothing to mark.
    /// </summary>
    private bool HasFormulaToMark =>
        !_loading && Workbook is not null && (_dependencyTree is not null || _needsDependencyTree);

    private void OnNamesChanged(IReadOnlyCollection<string> names)
    {
        if (!HasFormulaToMark)
            return;

        _hasUnsettledSpills = true;

        // The first change builds a tree that tracks names, which has the new precedents. The changes
        // after it update that tree, so a loop that changes many names builds one tree.
        var isCurrent = false;
        if (_dependencyTree is not { TracksNames: true })
        {
            BuildDependencyTree(Workbook!, tracksNames: true);
            isCurrent = true;
        }

        _dependencyTree.OnNamesChanged(names, Workbook!, isCurrent);
    }

    /// <summary>
    /// Calculates the formula of a dirty cell on demand (spec 04, #841): the formula, and the dirty
    /// formulas it reads, each calculated when the formula first reads it. Neither the dependency
    /// tree nor the calculation chain is built, and no formula the cell does not depend on is touched.
    /// </summary>
    /// <returns>
    /// <c>true</c> if the cell was calculated on demand, <c>false</c> if a full recalculation was used
    /// instead (see <see cref="IsDemandFallback"/>).
    /// </returns>
    /// <remarks>
    /// <para>
    /// <paramref name="entry"/> is the public entry point the evaluation is for. A fallback to full
    /// recalculation reads its row of <see cref="EvaluationPolicy"/>.
    /// </para>
    /// <para>
    /// An expected failure of a precedent (a cycle, an unsupported feature, a refused formula) is not
    /// handled here: it propagates to the caller as the exception it was raised as, whatever
    /// <paramref name="entry"/> is, and a caller whose row of <see cref="EvaluationPolicy"/> tolerates
    /// it catches it. It leaves the precedent dirty and stops every formula on the way back to the
    /// cell that was asked for, which stays dirty. That is what the pass of a full recalculation
    /// leaves, and what the <paramref name="entry"/>'s row then reports for that cell. Only a failure
    /// that a full recalculation can answer (see <see cref="IsDemandFallback"/>) is not seen by the caller.
    /// </para>
    /// <para>
    /// While a <see cref="RememberFailures"/> scope is open, each failing formula is calculated once.
    /// </para>
    /// </remarks>
    internal bool TryEvaluateSingleCell(XLCellFormula formula, Point point, XLWorksheet sheet,
        EvaluationEntryPoint entry = EvaluationEntryPoint.CellValue)
    {
        var topLevel = _demandStack is not { Count: > 0 };

        try
        {
            EvaluateOnDemand(formula, point, sheet);
            return true;
        }
        catch (Exception ex) when (topLevel && IsDemandFallback(ex))
        {
            RecalculateForCell(sheet.Workbook, new SheetPoint(sheet.SheetId, point), entry);
            return false;
        }
    }

    /// <summary>
    /// The deepest chain of dirty formulas calculated one inside another before the engine gives up on
    /// demand evaluation and runs a full recalculation, which does not nest.
    /// </summary>
    private const int MaxDemandDepth = 10_000;

    /// <summary>
    /// The cells being calculated on demand, outermost first. <c>null</c> until the first demand
    /// evaluation, so an engine that never calculates a formula holds nothing.
    /// </summary>
    private List<(XLCellFormula Formula, SheetPoint Cell)>? _demandStack;

    /// <summary>
    /// The formulas on <see cref="_demandStack"/>. A formula met while it is on it reads its own value:
    /// a cycle. The formula is the key, not the point, because the cells of an array formula share one.
    /// </summary>
    private HashSet<XLCellFormula>? _demandActive;

    /// <summary>
    /// The failure of each formula that failed with an expected failure while a
    /// <see cref="RememberFailures"/> scope was open, or <c>null</c>.
    /// </summary>
    private Dictionary<XLCellFormula, Exception>? _demandFailures;

    private int _failureScopes;

    /// <summary>
    /// Opens a scope in which a formula that fails on demand with a cycle, an unsupported feature or
    /// a refused formula fails again at once when it is read again, instead of being walked again.
    /// Without it, a chain of formulas behind one failing formula costs each of them a walk of the
    /// whole chain behind it, which is quadratic. The caller must not edit the workbook in the scope:
    /// a save does not.
    /// </summary>
    internal FailureMemo RememberFailures()
    {
        _failureScopes++;
        return new FailureMemo(this);
    }

    internal readonly struct FailureMemo : IDisposable
    {
        private readonly XLCalcEngine _engine;

        internal FailureMemo(XLCalcEngine engine) => _engine = engine;

        public void Dispose()
        {
            if (--_engine._failureScopes == 0)
                _engine._demandFailures = null;
        }
    }

    /// <summary>
    /// Records <paramref name="exception"/> against <paramref name="formula"/> if a scope is open and
    /// the failure is an expected one. It is the filter of a catch that does not catch: it always
    /// answers <c>false</c>, so the exception goes on with its stack as it was raised.
    /// </summary>
    private bool RememberFailure(XLCellFormula formula, Exception exception)
    {
        if (_failureScopes > 0 && EvaluationFailure.IsExpected(EvaluationFailure.Classify(exception)))
        {
            (_demandFailures ??= new Dictionary<XLCellFormula, Exception>(ReferenceEqualityComparer.Instance))
                [formula] = exception;
        }

        return false;
    }

    /// <summary>
    /// How many formulas demand evaluation has calculated. Read by tests that check a read calculates
    /// the formulas it depends on and no others.
    /// </summary>
    internal long DemandEvaluationCount { get; private set; }

    /// <summary>
    /// How many dynamic-array formulas have been spilled. A caller walking the cells of a range sees
    /// it change when a formula it calculated on demand may have written cells it has not met yet.
    /// </summary>
    internal int SpillCount { get; private set; }

    /// <summary>Whether the engine holds a dependency tree. Read by tests.</summary>
    internal bool HasDependencyTree => _dependencyTree is not null;

    /// <summary>
    /// Has a table a header that is not a text, which <see cref="XLTable.FieldNames"/> rewrites as
    /// one, or the same header twice, which it refuses?
    /// </summary>
    private static bool AnyTableHeaderToRewrite(XLWorkbook workbook)
    {
        foreach (var sheet in workbook.WorksheetsInternal)
        {
            foreach (var table in sheet.Tables.Cast<XLTable>())
            {
                if (HasHeaderToRewrite(table))
                    return true;
            }
        }

        return false;
    }

    /// <inheritdoc cref="AnyTableHeaderToRewrite"/>
    private static bool HasHeaderToRewrite(XLTable table)
    {
        // A table whose cells were all deleted has no area.
        if (!table.ShowHeaderRow || !table.RangeAddress.IsValid)
            return false;

        var values = table.Worksheet.Internals.CellsCollection.ValueSlice;
        var area = table.Area;
        var names = new HashSet<string>(XLHelper.NameComparer);
        for (var column = area.LeftColumn; column <= area.RightColumn; column++)
        {
            var header = values.GetCellValue(new Point(area.TopRow, column));
            if (!header.IsText || header.GetText() is not { Length: > 0 } name || !names.Add(name))
                return true;
        }

        return false;
    }

    /// <summary>Whether the engine holds a calculation chain. Read by tests.</summary>
    internal bool HasCalculationChain => _chain is not null;

    /// <summary>
    /// Whether a failure of demand evaluation is one that a full recalculation can still answer: the
    /// formulas are nested too deep to calculate one inside another, or a formula needs the chain
    /// (a data table). A <see cref="GettingDataException"/> is not one: demand evaluation never
    /// raises the chain's signal, so one that reaches here is not caught, and fails loudly.
    /// </summary>
    private static bool IsDemandFallback(Exception exception)
        => exception is DemandFallbackException or InsufficientExecutionStackException;

    /// <summary>
    /// Raised inside demand evaluation to give it up for a full recalculation. It never leaves
    /// <see cref="TryEvaluateSingleCell"/>.
    /// </summary>
    /// <remarks>
    /// S3871 asks that a thrown exception be public. The engine is internal, so the type is not part
    /// of the library's API whatever its modifier says, and Sonar still reports a nested public one.
    /// </remarks>
#pragma warning disable S3871
    private sealed class DemandFallbackException : Exception;
#pragma warning restore S3871

    /// <summary>
    /// Calculates a dirty precedent that a formula being calculated on demand has just read, so the
    /// read can return its value. For a cell inside the range of an array formula, the whole array.
    /// </summary>
    internal void EvaluateDirtyPrecedent(XLWorksheet sheet, Point point, XLCellFormula formula)
        => EvaluateOnDemand(formula, point, sheet);

    /// <summary>
    /// The cell a cycle is reported at: of the cells on <see cref="_demandStack"/> from the first
    /// calculation of <paramref name="metAgain"/> up, the first by sheet, row and column. It does not
    /// depend on which cell of the cycle the read started at.
    /// </summary>
    private SheetPoint FirstCellOfCycle(XLCellFormula metAgain)
    {
        var start = _demandStack!.FindIndex(entry => ReferenceEquals(entry.Formula, metAgain));
        var first = _demandStack[start].Cell;
        for (var i = start + 1; i < _demandStack.Count; i++)
        {
            var cell = _demandStack[i].Cell;
            if (cell.SheetId < first.SheetId
                || (cell.SheetId == first.SheetId
                    && (cell.Point.Row, cell.Point.Column).CompareTo((first.Point.Row, first.Point.Column)) < 0))
            {
                first = cell;
            }
        }

        return first;
    }

    private void EvaluateOnDemand(XLCellFormula formula, Point point, XLWorksheet sheet)
    {
        // A data table needs the chain.
        if (formula.Type == FormulaType.DataTable)
            throw new DemandFallbackException();

        if (_demandFailures is not null && _demandFailures.TryGetValue(formula, out var failure))
            throw failure;

        _demandStack ??= [];
        _demandActive ??= new HashSet<XLCellFormula>(ReferenceEqualityComparer.Instance);

        var cell = new SheetPoint(sheet.SheetId, point);
        if (!_demandActive.Add(formula))
        {
            throw new XLCircularReferenceException(CycleMessage(sheet.Workbook, FirstCellOfCycle(formula)));
        }

        try
        {
            if (_demandStack.Count >= MaxDemandDepth)
                throw new DemandFallbackException();

            // The stack of the thread is what nests: the limit above is about runaway work.
            RuntimeHelpers.EnsureSufficientExecutionStack();

            _demandStack.Add((formula, cell));
            try
            {
                DemandEvaluationCount++;
                var grownSpill = ApplyOnDemand(formula, point, sheet);
                formula.MarkClean();
                OnSpillGrown(grownSpill, sheet.Workbook);

                // A clean formula keeps its value until an edit reaches it, and only the tree knows
                // which formulas an edit reaches (see _needsDependencyTree).
                _needsDependencyTree = true;
            }
            catch (Exception ex) when (RememberFailure(formula, ex))
            {
                throw; // Never reached: the filter answers false.
            }
            finally
            {
                _demandStack.RemoveAt(_demandStack.Count - 1);
            }
        }
        finally
        {
            _demandActive.Remove(formula);
        }
    }

    /// <summary>
    /// Calculates a formula, again if a dynamic array filled new cells meanwhile: the formula can have
    /// read one of them before that, when it was still empty.
    /// </summary>
    /// <returns>The cells the formula fills, if it is a dynamic array that fills new ones.</returns>
    private SheetArea? ApplyOnDemand(XLCellFormula formula, Point point, XLWorksheet sheet)
    {
        SheetArea? grownSpill = null;
        var retries = MaxSpillRounds;
        var isCalculated = false;
        try
        {
            int growths;
            do
            {
                growths = _spillGrowths;
                ApplyFormula(formula, point, sheet, sheet.Internals.CellsCollection.ValueSlice,
                    recalculateSheetId: null, demandDriven: true);
                grownSpill = TakeGrownSpill() ?? grownSpill;
            } while (growths != _spillGrowths && retries-- > 0);

            isCalculated = true;
        }
        finally
        {
            // The cells are filled, also when a later try fails.
            if (!isCalculated)
                OnSpillGrown(grownSpill, sheet.Workbook);
        }

        return grownSpill;
    }

    /// <summary>
    /// How often to calculate again because dynamic arrays filled new cells. Each array can wait for the
    /// size of another, so one round for each of them is enough, unless they never settle.
    /// </summary>
    private int MaxSpillRounds => _spillOwners.Count;

    private SheetArea? TakeGrownSpill()
    {
        var grown = _grownSpill;
        _grownSpill = null;
        return grown;
    }

    /// <summary>
    /// A dynamic array filled cells it did not fill before. A formula that read one of them while it was
    /// empty is clean, so what reads the cells is marked dirty (#1574). Called when the array is clean, so
    /// that one that depends on its own cells is dirty again, and its cycle is found.
    /// </summary>
    private void OnSpillGrown(SheetArea? grownSpill, XLWorkbook workbook)
    {
        if (grownSpill is not { } area)
            return;

        _spillGrowths++;

        // An index can have been made from the cells while they were empty.
        if (ColumnIndexes is not null)
            ColumnIndexes = new ColumnIndexCache();

        // No tree and no need of one: no formula is clean, so none has read the cells.
        if (_dependencyTree is null && !_needsDependencyTree)
            return;

        _dependencyTree ??= DependencyTree.CreateFrom(workbook);
        _dependencyTree.MarkDirty(area);
        _hasUnsettledSpills = true;
    }

    /// <summary>A dynamic-array formula was put into the workbook, also by a load.</summary>
    internal void OnDynamicArrayAdded() => _mayHoldDynamicArray = true;

    /// <summary>A dynamic-array formula was marked dirty on its own.</summary>
    internal void OnDynamicArrayInvalidated() => _hasUnsettledSpills = true;

    /// <summary>
    /// Calculates every dirty dynamic array before a cell is read. Only then is it known which cells the
    /// arrays fill, and which clean formulas have to be calculated again because of that (#1574). Cheap
    /// when nothing was edited since the last read, or the workbook has no dynamic array.
    /// </summary>
    /// <remarks>
    /// An array whose failure a recalculation leaves dirty (<see cref="EvaluationPolicy"/>) does not fail
    /// the read, which may not depend on it. It fails a read of its own cells
    /// (<see cref="EvaluateFailedSpillOwner"/>). A defect fails the read, as it fails a recalculation.
    /// </remarks>
    internal void SettleSpills()
    {
        if (!_hasUnsettledSpills || !_mayHoldDynamicArray || _loading || _isCalculatingSpills
            || Workbook is null || _demandStack is { Count: > 0 })
            return;

        EnsureSpillOwners();
        HashSet<XLCellFormula>? failed = null;
        var rounds = MaxSpillRounds;
        var isSettled = false;
        _isCalculatingSpills = true;
        try
        {
            do
            {
                _hasUnsettledSpills = false;
                for (var i = 0; i < _spillOwners.Count; i++)
                {
                    var spill = _spillOwners[i];
                    if (spill.Owner.IsDirty() && failed?.Contains(spill.Owner) != true && !TrySettleSpill(spill, Workbook))
                        (failed ??= new HashSet<XLCellFormula>(ReferenceEqualityComparer.Instance)).Add(spill.Owner);
                }
            } while (_hasUnsettledSpills && rounds-- > 0);

            isSettled = true;
        }
        finally
        {
            _isCalculatingSpills = false;
            _hasUnsettledSpills = !isSettled;
        }

        _hasFailedSpills = failed is not null;
    }

    private bool TrySettleSpill(in SpillFootprint spill, XLWorkbook workbook)
    {
        // A sheet that was deleted still takes a formula from a caller that kept it.
        var sheetId = spill.SheetId;
        var sheet = workbook.WorksheetsInternal.FirstOrDefault<XLWorksheet>(s => s.SheetId == sheetId);
        if (sheet is null)
            return false;

        try
        {
            TryEvaluateSingleCell(spill.Owner, spill.Range.FirstPoint, sheet);
            return true;
        }
        catch (Exception ex) when (EvaluationPolicy.For(EvaluationEntryPoint.Recalculation, ex) == EvaluationOutcome.LeaveDirty)
        {
            return false;
        }
    }

    /// <summary>
    /// Calculates the dynamic array that <paramref name="point"/> is a spilled cell of, if
    /// <see cref="SettleSpills"/> could not. A read of the cell then fails as a read of the formula does.
    /// </summary>
    internal void EvaluateFailedSpillOwner(XLWorksheet sheet, Point point)
    {
        if (_hasFailedSpills && TryGetDirtySpillOwner(sheet.SheetId, point, out var anchor))
            sheet.EvaluateIfDirty(anchor);
    }

    /// <summary>
    /// How many calculation passes this engine has run. Read by tests that check a caller runs no
    /// more passes than it needs.
    /// </summary>
    internal int PassCount { get; private set; }

    /// <summary>
    /// Why a calculation pass gave up on a cell.
    /// </summary>
    /// <param name="Cell">The cell that stopped the pass: where the chain found a cycle, or whose formula failed.</param>
    /// <param name="Failure">That cell's failure, or <c>null</c> for a cycle, which the chain finds without one.</param>
    internal readonly record struct StoppedBy(SheetPoint Cell, Exception? Failure);

    /// <summary>
    /// Recalculate a workbook or a sheet.
    /// </summary>
    /// <returns>
    /// The cells the pass left dirty, each mapped to what stopped it, or <c>null</c> when it left none.
    /// </returns>
    /// <remarks>
    /// A cycle never stops the pass, whatever the entry point: its cells are left dirty, together
    /// with every formula that depends on them, and the rest of the workbook is calculated (Q23,
    /// #492). Whether that reaches the caller is up to the caller: a cell read throws only for its
    /// own cell (<see cref="RecalculateForCell"/>). Any other failure is <paramref name="entry"/>'s
    /// row of <see cref="EvaluationPolicy"/>: a cell it leaves dirty is skipped in the same way, and
    /// anything else throws.
    /// </remarks>
    internal IReadOnlyDictionary<SheetPoint, StoppedBy>? Recalculate(XLWorkbook wb, uint? recalculateSheetId,
        EvaluationEntryPoint entry = EvaluationEntryPoint.CellValue)
    {
        PassCount++;

        // Lazy, so initialize chain from wb, if it is empty. The pass only needs the chain: which
        // formulas an edit reaches is not its question, so the tree waits for the edit that asks
        // (see _needsDependencyTree). A tree that an edit built without the chain is dropped, not
        // kept: keeping it is safe only if every path that adds a formula keeps the tree complete,
        // and that is not shown (#504 review).
        if (_chain is null)
        {
            _chain = XLCalculationChain.CreateFrom(wb);
            _dependencyTree = null;
            RebuildSpillOwners(wb);
        }

        // The first formula that reads such a table writes its header cells, which makes the formulas
        // that read them dirty. Building the tree reads the tables, so that happens before the pass
        // and not to formulas the pass has already calculated.
        if (_dependencyTree is null && AnyTableHeaderToRewrite(wb))
            _dependencyTree = DependencyTree.CreateFrom(wb);

        _needsDependencyTree = true;

        var sheetIdMap = wb.WorksheetsInternal
            .ToDictionary<XLWorksheet, uint, (XLWorksheet Sheet, ValueSlice ValueSlice, FormulaSlice FormulaSlice)>(
                sheet => sheet.SheetId,
                sheet => (sheet, sheet.Internals.CellsCollection.ValueSlice, sheet.Internals.CellsCollection.FormulaSlice));

        // The cells this pass has given up on, and the formulas that depend on them, each mapped to
        // what stopped it: the cell where a cycle was found, or a cell whose failure the policy
        // leaves dirty, with that failure. Allocated only when there is one.
        Dictionary<SheetPoint, StoppedBy>? leftDirty;

        ColumnIndexes = new ColumnIndexCache();
        var wasCalculatingSpills = _isCalculatingSpills;
        _isCalculatingSpills = true;
        try
        {
            // A dynamic array that fills new cells marks the formulas dirty that read them before that.
            // Another round calculates those, and only those.
            var rounds = MaxSpillRounds;
            int growths;
            do
            {
                growths = _spillGrowths;
                leftDirty = null;
                _chain.Reset();

                // Each outer loop moves chain one cell ahead.
                while (_chain.MoveAhead())
                {
                    RecalculateCurrentCell(_chain, sheetIdMap, recalculateSheetId, entry, ref leftDirty);
                }
            } while (growths != _spillGrowths && rounds-- > 0);
        }
        finally
        {
            _isCalculatingSpills = wasCalculatingSpills;

            // Super important to clean up the chain for next recalculation.
            // Chain contains shared data and not cleaning it would cause hard
            // to diagnose issues. That holds when a cell throws, too: a caller can catch the
            // exception and read again (XLibur.Report does, for a circular reference), and a pass
            // that carried on from where this one stopped could start at a link no longer in the
            // chain.
            _chain.Reset();
            ColumnIndexes = null;
        }

        if (recalculateSheetId is null)
        {
            _hasUnsettledSpills = false;
            _hasFailedSpills = leftDirty is not null;
        }

        return leftDirty;
    }

    /// <summary>
    /// The full recalculation a read of <paramref name="cell"/> falls back to, when the cell's
    /// formula could not be calculated on its own.
    /// </summary>
    /// <remarks>
    /// The pass is a recalculation, whatever <paramref name="entry"/> is: it leaves the cell of every
    /// expected failure dirty (a cycle, an unsupported feature, a refused formula), with the formulas
    /// that depend on it, and calculates the rest. So a failure the cell does not depend on no longer
    /// stops the read (#492 for a cycle). Only when <paramref name="cell"/> is itself left dirty does
    /// <paramref name="entry"/>'s row apply to it: a read throws the failure that stopped it, and for a
    /// cycle names the cell where the cycle was found. A defect stops this pass as it stops any other.
    /// </remarks>
    private void RecalculateForCell(XLWorkbook wb, SheetPoint cell, EvaluationEntryPoint entry)
    {
        var leftDirty = Recalculate(wb, null, EvaluationEntryPoint.Recalculation);
        if (leftDirty is null || !leftDirty.TryGetValue(cell, out var stoppedBy))
            return;

        if (stoppedBy.Failure is null)
        {
            if (EvaluationPolicy.For(entry, EvaluationFailureKind.Cycle) == EvaluationOutcome.Throw)
                throw new XLCircularReferenceException(CycleMessage(wb, stoppedBy.Cell));

            return;
        }

        // The failure as it was raised, with the stack it was raised on.
        if (EvaluationPolicy.For(entry, stoppedBy.Failure) == EvaluationOutcome.Throw)
            ExceptionDispatchInfo.Throw(stoppedBy.Failure);
    }

    private static string CycleMessage(XLWorkbook wb, SheetPoint cycleCell)
    {
        var sheetName = wb.WorksheetsInternal.First<XLWorksheet>(sheet => sheet.SheetId == cycleCell.SheetId).Name;
        return $"Formula in a cell '${sheetName}'!${cycleCell.Point} is part of a cycle.";
    }

    private void RecalculateCurrentCell(
        XLCalculationChain chain,
        Dictionary<uint, (XLWorksheet Sheet, ValueSlice ValueSlice, FormulaSlice FormulaSlice)> sheetIdMap,
        uint? recalculateSheetId,
        EvaluationEntryPoint entry,
        ref Dictionary<SheetPoint, StoppedBy>? leftDirty)
    {
        while (true)
        {
            var current = chain.Current;
            if (IsOutsideRecalculatedSheet(current.SheetId, recalculateSheetId))
                break;

            var sheetInfo = GetChainSheet(sheetIdMap, current);
            if (chain.IsCurrentInCycle)
            {
                // The chain has found the cycle at this cell, which is left dirty. The rest of the
                // cycle, and whatever depends on it, ask for a cell already left dirty and are
                // skipped in turn, each recorded against this cell.
                LeaveDirty(ref leftDirty, current, failure: null);
                break;
            }

            var cellFormula = GetChainFormula(sheetInfo.Sheet, sheetInfo.FormulaSlice, current);
            if (cellFormula.IsClean())
                break;

            if (TryCalculateCurrentFormula(chain, cellFormula, current, sheetInfo.Sheet, sheetInfo.ValueSlice,
                    recalculateSheetId, entry, ref leftDirty))
                break;
        }
    }

    /// <summary>
    /// Whether the recalculation is limited to one sheet and the cell lies on another.
    /// </summary>
    private static bool IsOutsideRecalculatedSheet(uint sheetId, uint? recalculateSheetId)
        => recalculateSheetId is not null && sheetId != recalculateSheetId.Value;

    private static (XLWorksheet Sheet, ValueSlice ValueSlice, FormulaSlice FormulaSlice) GetChainSheet(
        Dictionary<uint, (XLWorksheet Sheet, ValueSlice ValueSlice, FormulaSlice FormulaSlice)> sheetIdMap,
        SheetPoint current)
    {
        if (!sheetIdMap.TryGetValue(current.SheetId, out var sheetInfo))
            throw new InvalidOperationException($"Unable to find sheet with sheetId {current.SheetId} for a point ${current.Point}.");

        return sheetInfo;
    }

    private static XLCellFormula GetChainFormula(XLWorksheet sheet, FormulaSlice formulaSlice, SheetPoint current)
    {
        var cellFormula = formulaSlice.Get(current.Point);
        if (cellFormula is null)
            throw new InvalidOperationException($"Calculation chain contains a '${sheet.Name}'!${current.Point}, but the cell doesn't contain formula.");

        return cellFormula;
    }

    /// <summary>
    /// Calculates the chain's current cell, or leaves it dirty.
    /// </summary>
    /// <returns><c>true</c> when the cell is done with, calculated or left dirty. <c>false</c> when
    /// the chain has moved a precedent to the front, which has to be calculated first.</returns>
#pragma warning disable S107 // One parameter per piece of chain-step state; a parameter object is not worth adding for one private call site
    private bool TryCalculateCurrentFormula(
        XLCalculationChain chain,
        XLCellFormula cellFormula,
        SheetPoint current,
        XLWorksheet sheet,
        ValueSlice valueSlice,
        uint? recalculateSheetId,
        EvaluationEntryPoint entry,
        ref Dictionary<SheetPoint, StoppedBy>? leftDirty)
#pragma warning restore S107
    {
        try
        {
            ApplyFormula(cellFormula, current.Point, sheet, valueSlice, recalculateSheetId);
            cellFormula.MarkClean();
            OnSpillGrown(TakeGrownSpill(), sheet.Workbook);
            return true;
        }
        catch (GettingDataException ex)
        {
            // A precedent this pass has given up on cannot be calculated, so neither can this.
            // Never moved to the front again, which is what keeps the pass finite.
            if (leftDirty is not null && leftDirty.TryGetValue(ex.Point, out var stoppedBy))
            {
                leftDirty[current] = stoppedBy;
                return true;
            }

            chain.MoveToCurrent(ex.Point);
            return false;
        }
        catch (Exception ex) when (EvaluationPolicy.For(entry, ex) == EvaluationOutcome.LeaveDirty)
        {
            // Kept with its failure, so a read of this cell, or of one behind it, raises it
            // (RecalculateForCell).
            LeaveDirty(ref leftDirty, current, ex);
            return true;
        }
    }

    private static void LeaveDirty(ref Dictionary<SheetPoint, StoppedBy>? leftDirty, SheetPoint cell, Exception? failure)
    {
        leftDirty ??= new Dictionary<SheetPoint, StoppedBy>();
        leftDirty[cell] = new StoppedBy(cell, failure);
    }

    private void ApplyFormula(XLCellFormula formula, Point appliedPoint, XLWorksheet sheet, ValueSlice valueSlice,
        uint? recalculateSheetId, bool demandDriven = false)
    {
        if (formula.IsDynamicArray)
        {
            // The formula lives only in the anchor cell (spilled cells are formula-less),
            // so the applied point is always the anchor.
            SpillDynamicArray(formula, appliedPoint, sheet, recalculateSheetId, demandDriven);
        }
        else if (formula.Type == FormulaType.Normal)
        {
            var single = EvaluateFormula(
                formula.GetAst(this, appliedPoint),
                sheet.Workbook,
                sheet,
                appliedPoint,
                recursive: false,
                recalculateSheetId: recalculateSheetId,
                demandDriven: demandDriven);
            valueSlice.SetFormulaResult(appliedPoint, single.ToCellValue());
        }
        else if (formula.Type == FormulaType.Array)
        {
            // The point can be any point in an array, so we can't use it.
            var range = formula.Range;
            var leftTopCorner = range.FirstPoint;
            var masterCell = sheet.Cell(leftTopCorner.Row, leftTopCorner.Column);
            var ast = formula.GetAst(this, leftTopCorner);
            var ctx = new CalcContext(this, _culture, masterCell)
            {
                IsArrayCalculation = true,
                Reduction = ArrayReduction.Element,
                ArrayFormulaRange = range,
                IsEvaluatedWhole = range.Height > 1 || range.Width > 1,
                RecalculateSheetId = recalculateSheetId,
                DemandDriven = demandDriven,
            };

            // The array from formula can be smaller or larger than the
            // range of cells it should fit into. Broadcast it to the size.
            var array = EvaluateArrayFormula(ast, ctx);
            var result = ctx.KeepsReferencePerCell
                ? EvaluateForEachCell(ast, ctx, range)
                : ValuesShown(array, range, ctx);

            // Copy value to the value slice
            for (var rowIdx = 0; rowIdx < result.Height; ++rowIdx)
            {
                for (var colIdx = 0; colIdx < result.Width; ++colIdx)
                {
                    var cellValue = result[rowIdx, colIdx];
                    var row = range.FirstPoint.Row + rowIdx;
                    var column = range.FirstPoint.Column + colIdx;
                    valueSlice.SetFormulaResult(new Point(row, column), cellValue.ToCellValue());
                }
            }
        }
        else
        {
            throw new UnsupportedFeatureException($"Evaluation of formula type '{formula.Type}' is not supported.");
        }
    }

    /// <summary>
    /// Evaluates a normal formula.
    /// </summary>
    /// <param name="expression">Expression to evaluate.</param>
    /// <param name="wb">Workbook where is formula being evaluated.</param>
    /// <param name="ws">Worksheet where is formula being evaluated.</param>
    /// <param name="address">Address of formula.</param>
    /// <param name="recursive">Should the data necessary for this formula (not deeper ones)
    /// be calculated recursively? Used only for non-cell calculations.</param>
    /// <param name="recalculateSheetId">
    /// If set, calculation  will allow dirty reads from other sheets than the passed one.
    /// </param>
    /// <returns>The value of the expression.</returns>
    /// <remarks>
    /// <para>
    /// If you are going to evaluate the same expression several times,
    /// it is more efficient to parse it only once using the <see cref="Parse"/>
    /// method and then using the Expression.Evaluate method to evaluate
    /// the parsed expression.
    /// </para>
    /// <para>
    /// This overload is the funnel for every "evaluate this string" entry point —
    /// <see cref="XLWorkbook.Evaluate"/>, <see cref="XLWorkbook.EvaluateExpr"/>,
    /// <c>XLWorkbook.EvaluateExprCurrent</c> and <see cref="XLWorksheet.Evaluate"/> — all of which
    /// may be called with no <paramref name="address"/>, and two of which with no
    /// <paramref name="ws"/> either. That is why the missing-context translation below lives here
    /// rather than at each caller. The text is parsed through <see cref="ExpressionCache"/>, because
    /// it belongs to no cell that could keep the tree. A cell's formula keeps its own
    /// (<see cref="XLCellFormula.GetAst"/>).
    /// </para>
    /// </remarks>
    /// <exception cref="XLNoWorksheetContextException">
    /// The expression needed to know where it was being evaluated, and was given no
    /// <paramref name="address"/> (or no <paramref name="ws"/>) to answer from.
    /// </exception>
    internal ScalarValue EvaluateFormula(string expression, XLWorkbook? wb = null, XLWorksheet? ws = null, Point? address = null, bool recursive = false, uint? recalculateSheetId = null)
    {
        SettleSpills();
        return EvaluateFormula(_cache[expression], wb, ws, address, recursive, recalculateSheetId);
    }

    /// <summary>
    /// Evaluates a normal formula that is already parsed. The recalculation paths pass the tree a
    /// cell's formula keeps, and always pass a real workbook, sheet and address, so they cannot
    /// reach the missing-context translation.
    /// </summary>
    private ScalarValue EvaluateFormula(Formula formula, XLWorkbook? wb, XLWorksheet? ws, Point? address, bool recursive,
        uint? recalculateSheetId, bool demandDriven = false)
    {
        var ctx = Interlocked.Exchange(ref _spareContext, null)
                  ?? new CalcContext(this, _culture, workbook: null, worksheet: null, formulaPoint: null);

        // D38. This overload is the legacy (non-array, non-spilling) formula path, so an
        // operator's reference operand intersects here — but only when there is a cell to
        // intersect against. Without an address there is no row and no column, which is why
        // `worksheet.Evaluate("MIN(A1:A2-B1)")` keeps array semantics while the same formula
        // in a cell does not. EvaluateArrayFormula builds its context separately and leaves
        // this false, so array and dynamic-array formulas are unaffected.
        ctx.Reuse(wb, ws, address, recursive, recalculateSheetId,
            CalcContext.UseImplicitIntersection && address is not null ? ArrayReduction.Intersection : ArrayReduction.None, demandDriven);

        try
        {
            // MissingContextException is internal, so letting it out of a public Evaluate hands the
            // caller an exception they cannot name, let alone catch. Found by fuzzing (D37).
            // EvaluationPolicy raises it as the public type, and is the one place that is written.
            //
            // The whole body is translated, not just the evaluation. The first version of the D37 fix
            // wrapped only EvaluateFormula, and the fuzzer found the gap in seven minutes:
            // ToCellContentValue reduces a multi-area reference by implicit intersection, which needs
            // the formula address just as much, so `V1,VBL1` still threw the internal type.
            return EvaluationPolicy.RaiseMissingContextAsPublic(
                (Engine: this, Formula: formula, Context: ctx),
                static s => s.Engine.EvaluateAndReduce(s.Formula, s.Context),
                static s => $"'{s.Formula.Text}' needs to know the cell it is being evaluated in, and was evaluated without one. "
                            + $"Use it in a cell formula, or pass a formula address to {nameof(IXLWorksheet)}.{nameof(IXLWorksheet.Evaluate)}.");
        }
        finally
        {
            ctx.Release();
            _spareContext = ctx;
        }
    }

    /// <summary>
    /// Evaluates the formula of a cell. A function left as its result is <c>#CALC!</c>, and calls of
    /// a <c>LAMBDA</c> that went too deep are <c>#NUM!</c>, as in Excel.
    /// </summary>
    private AnyValue EvaluateFormula(Formula formula, CalcContext ctx)
    {
        try
        {
            var result = _visitor.VisitRoot(ctx, formula.AstRoot);
            return result.IsLambda ? XLError.Calc : result;
        }
        catch (LambdaDepthException)
        {
            return XLError.NumberInvalid;
        }
    }

    /// <summary>
    /// Evaluate <paramref name="formula"/> in <paramref name="ctx"/> and reduce the result to
    /// the single value a cell would hold.
    /// </summary>
    /// <remarks>
    /// Split out so the missing-context translation in the caller covers every step that can read
    /// <see cref="CalcContext.FormulaSheetPoint"/>, rather than only the first one.
    /// </remarks>
    private ScalarValue EvaluateAndReduce(Formula formula, CalcContext ctx)
    {
        var result = EvaluateFormula(formula, ctx);

        if (CalcContext.UseImplicitIntersection)
        {
            result = result.Match(
                () => AnyValue.Blank,
                logical => logical,
                number => number,
                text => text,
                error => error,
                array => array[0, 0].ToAnyValue(),
                reference => reference);
        }

        return ToCellContentValue(result, ctx);
    }

    private Array EvaluateArrayFormula(Formula formula, CalcContext ctx)
    {
        var result = EvaluateFormula(formula, ctx);
        if (result.TryPickSingleOrMultiValue(out var single, out var multi, ctx))
            return new ScalarArray(single, 1, 1);

        return multi!;
    }

    /// <summary>
    /// The values of an array formula over several cells that keeps a reference for each cell
    /// (<see cref="CalcContext.KeepsReferencePerCell"/>). Excel evaluates it once for each cell, as
    /// it does an array formula in one cell, and the cell shows the element at its own position of
    /// what that gives, or <c>#VALUE!</c> where it reduces the array of values of a <c>LET</c>
    /// (<see cref="CalcContext.ReducesLetArray"/>).
    /// </summary>
    private ConstArray EvaluateForEachCell(Formula formula, CalcContext ctx, Area range)
    {
        ctx.IsEvaluatedWhole = false;
        ctx.IsEvaluatedForEachCell = range.Height > 1 || range.Width > 1;
        var values = new ScalarValue[range.Height, range.Width];
        for (var row = 0; row < range.Height; ++row)
        {
            for (var column = 0; column < range.Width; ++column)
            {
                ctx.ElementPosition = (row, column);
                ctx.ReducesLetArray = false;
                var array = EvaluateArrayFormula(formula, ctx);
                values[row, column] = ctx.ReducesLetArray
                    ? XLError.IncompatibleValue
                    : ValueShownAt(array, row, column, range, ctx);
            }
        }

        return new ConstArray(values);
    }

    /// <summary>
    /// The values an array formula shows of the array it gives: the array broadcast to the range, as
    /// <c>{=INDEX({1;2;3},2)}</c> over K1:L3 is 2 in every cell. A slice of references <c>INDEX</c>
    /// gives is no array a cell can hold, and each cell shows <see cref="ValueShownAt"/> of it.
    /// </summary>
    private static Array ValuesShown(Array result, Area range, CalcContext ctx)
    {
        if (result is not IndexSlice || !ArrayOfReferences.HoldsReference(IndexSlice.Unwrapped(result)))
            return result.Broadcast(range.Height, range.Width);

        var values = new ScalarValue[range.Height, range.Width];
        for (var row = 0; row < range.Height; ++row)
        {
            for (var column = 0; column < range.Width; ++column)
                values[row, column] = ValueShownAt(result, row, column, range, ctx);
        }

        return new ConstArray(values);
    }

    /// <summary>
    /// The value the cell of an array formula at a position shows of the array the formula gives. Of a
    /// slice <c>INDEX</c> gives, it is the cell at that position of the element at that position
    /// (<see cref="IndexSlice.ElementAt"/>), and a range of one row or one column repeats: over K1:M4,
    /// <c>{=INDEX(TAKE(A1:B3,N(IF(1,{1;2}))),0,1)}</c> is the slice <c>{A1:B1;A1:B2}</c>, and shows
    /// 1, 10 and <c>#N/A</c> in K1:M1 and 2, 20 and <c>#N/A</c> in K2:M2.
    /// </summary>
    private static ScalarValue ValueShownAt(Array result, int row, int column, Area range, CalcContext ctx)
    {
        if (result is not IndexSlice slice)
            return result.Broadcast(range.Height, range.Width)[row, column];

        return slice.ElementAt(row, column).TryPickSingleOrMultiValue(out var value, out var cells, ctx)
            ? value
            : cells!.Broadcast(row + 1, column + 1)[row, column];
    }

    /// <summary>
    /// Evaluates a dynamic-array formula and spills its result across the anchor's
    /// footprint. Only the anchor holds the <see cref="XLCellFormula"/>; the remaining
    /// footprint cells receive values only. The computed footprint is stored back on
    /// <see cref="XLCellFormula.Range"/> so a later evaluation can clear a stale region.
    /// </summary>
    /// <remarks>
    /// The spill is blocked — the anchor gets <see cref="XLError.SpillRange"/> (<c>#SPILL!</c>)
    /// and nothing is written to the footprint — when the result would run past the sheet
    /// edge, or when any footprint cell (other than the anchor, and other than a cell owned by
    /// this formula's previous footprint) already holds a formula or a non-blank value.
    /// </remarks>
    private void SpillDynamicArray(XLCellFormula formula, Point anchor, XLWorksheet sheet, uint? recalculateSheetId,
        bool demandDriven = false)
    {
        var cells = sheet.Internals.CellsCollection;
        var valueSlice = cells.ValueSlice;
        var formulaSlice = cells.FormulaSlice;

        var masterCell = sheet.Cell(anchor.Row, anchor.Column);
        var array = EvaluateArrayFormula(formula.GetAst(this, anchor), new CalcContext(this, _culture, masterCell)
        {
            IsArrayCalculation = true,
            IsDynamicArrayCalculation = true,
            RecalculateSheetId = recalculateSheetId,
            DemandDriven = demandDriven,
        });
        if (demandDriven)
        {
            // A reference (or an array wrapping one) reads its cells lazily, and a read can calculate a dirty precedent that
            // spills into the footprint checked below. Read it all first, so that spill has landed
            // when the collision check runs, as it had in a full pass.
            var elements = new List<ScalarValue>(array.Width * array.Height);
            for (var row = 0; row < array.Height; ++row)
            {
                for (var column = 0; column < array.Width; ++column)
                    elements.Add(array[row, column]);
            }

            array = new LiteralArray(array.Height, array.Width, elements);
        }

        SpillCount++;

        var lastRow = anchor.Row + array.Height - 1;
        var lastColumn = anchor.Column + array.Width - 1;

        var previousRange = formula.Range;
        var filledRange = FilledFootprint(formula, anchor);
        var anchorRange = new Area(anchor);

        // The cells the result needs, which an edit has to clear when one of them blocks the spill.
        var neededRange = new Area(anchor, new Point(
            Math.Min(lastRow, XLHelper.MaxRowNumber), Math.Min(lastColumn, XLHelper.MaxColumnNumber)));

        Area newFootprint;
        var outOfBounds = lastRow > XLHelper.MaxRowNumber || lastColumn > XLHelper.MaxColumnNumber;
        if (outOfBounds || HasSpillCollision(anchor, lastRow, lastColumn, filledRange, valueSlice, formulaSlice))
        {
            ClearSpillFootprint(filledRange, anchorRange, valueSlice);
            valueSlice.SetCellValue(anchor, XLError.SpillRange);
            newFootprint = anchorRange;
        }
        else
        {
            newFootprint = neededRange;

            // Erase any cell of the previous footprint that the new one no longer covers
            // (the array shrank or moved) before writing the fresh result.
            ClearSpillFootprint(filledRange, newFootprint, valueSlice);
            WriteSpilledValues(array, anchor, valueSlice);
        }

        formula.Range = newFootprint;
        formula.IsFootprintUnfilled = false;

        // Keep the spill-owner lookup in sync so a read of any spilled cell can force this
        // anchor to evaluate first during recalc.
        SetSpillFootprint(new SpillFootprint(sheet.SheetId, newFootprint, formula) { Watched = neededRange });

        if (newFootprint != anchorRange && filledRange.Intersect(newFootprint) != newFootprint)
            _grownSpill = new SheetArea(sheet.Name, newFootprint);

        // Keep the dependency tree's area for this formula in sync with the footprint, so a
        // later change to the array's precedents invalidates dependents of every spilled cell
        // (not just the anchor). Only needed once the tree exists and the footprint changed.
        if (_dependencyTree is not null && newFootprint != previousRange)
        {
            var formulaArea = new SheetArea(sheet.Name, newFootprint);
            _dependencyTree.UpdateSpillFootprint(formulaArea, formula, sheet.Workbook);
        }
    }

    /// <summary>
    /// Writes every element of the array into the cell at the same offset from the anchor.
    /// </summary>
    private static void WriteSpilledValues(Array array, Point anchor, ValueSlice valueSlice)
    {
        for (var rowOffset = 0; rowOffset < array.Height; ++rowOffset)
        {
            for (var colOffset = 0; colOffset < array.Width; ++colOffset)
            {
                var point = new Point(anchor.Row + rowOffset, anchor.Column + colOffset);

                // inline: a spilled cell holds a formula result, so its text belongs in the
                // cell's own <v>, not in the shared string table.
                valueSlice.SetCellValue(point, array[rowOffset, colOffset].ToCellValue(), inline: true);
            }
        }
    }

    /// <summary>
    /// Rebuilds <see cref="_spillOwners"/> from every dynamic-array formula's current footprint.
    /// Called whenever the dependency tree is (re)built so the lookup reflects spills produced in
    /// earlier sessions/recalcs or restored from a loaded file.
    /// </summary>
    private void RebuildSpillOwners(XLWorkbook wb)
    {
        _spillOwnersStale = false;
        _spillOwners.Clear();
        foreach (var sheet in wb.WorksheetsInternal)
        {
            // Cells left for later hold no formula, and asking would read them now.
            if (sheet.Internals.CellsCollection.IsPending)
                continue;

            using var enumerator = sheet.Internals.CellsCollection.FormulaSlice.GetForwardEnumerator(Area.Full);
            while (enumerator.MoveNext())
            {
                var formula = enumerator.Current;
                if (formula.IsDynamicArray)
                    _spillOwners.Add(FootprintOf(sheet, enumerator.Point, formula));
            }
        }
    }

    /// <summary>
    /// The footprint of a formula that this engine has no record of the last spill of.
    /// </summary>
    private static SpillFootprint FootprintOf(XLWorksheet sheet, Point anchor, XLCellFormula formula)
    {
        var range = StoredFootprint(formula, anchor);
        var footprint = new SpillFootprint(sheet.SheetId, range, formula);

        // A blocked formula has only its anchor. One with more cells spilled an array of errors.
        if (range != new Area(anchor) ||
            sheet.Internals.CellsCollection.ValueSlice.GetCellValue(anchor) != XLError.SpillRange)
            return footprint;

        return footprint with
        {
            Watched = new Area(anchor, Area.Full.LastPoint),
            IsWatchedGuessed = true,
        };
    }

    /// <summary>
    /// Records a dynamic-array formula's current spill footprint, replacing any prior footprint
    /// for the same formula (footprints never overlap, so one rectangle per formula is enough).
    /// </summary>
    private void SetSpillFootprint(SpillFootprint footprint)
    {
        for (var i = 0; i < _spillOwners.Count; i++)
        {
            if (ReferenceEquals(_spillOwners[i].Owner, footprint.Owner))
            {
                _spillOwners[i] = footprint;
                return;
            }
        }

        _spillOwners.Add(footprint);
    }

    private void RemoveSpillFootprint(XLCellFormula formula)
    {
        for (var i = _spillOwners.Count - 1; i >= 0; i--)
        {
            if (ReferenceEquals(_spillOwners[i].Owner, formula))
                _spillOwners.RemoveAt(i);
        }
    }

    /// <summary>
    /// If <paramref name="point"/> is a spilled (non-anchor) cell of a dynamic array whose anchor
    /// is dirty, returns the anchor point so the caller can force the anchor to evaluate first.
    /// The anchor cell itself holds a formula, so it never reaches this lookup.
    /// </summary>
    internal bool TryGetDirtySpillOwner(uint sheetId, Point point, out Point anchor)
    {
        foreach (var footprint in _spillOwners)
        {
            if (footprint.SheetId == sheetId && footprint.Range.Contains(point) && footprint.Owner.IsDirty())
            {
                anchor = footprint.Range.FirstPoint;
                return true;
            }
        }

        anchor = default;
        return false;
    }

    /// <summary>
    /// The next dynamic array that is dirty and spills into <paramref name="area"/> from an anchor
    /// outside it, from <paramref name="index"/> on.
    /// </summary>
    /// <remarks>
    /// A walk of the used cells of the area does not meet a cell that such a spill has still to fill.
    /// It does meet an anchor inside the area, before the cells it spills into.
    /// </remarks>
    internal bool TryGetNextDirtySpillInto(uint sheetId, Area area, ref int index, out Point anchor)
    {
        while (index < _spillOwners.Count)
        {
            var footprint = _spillOwners[index++];
            anchor = footprint.Range.FirstPoint;
            if (footprint.SheetId == sheetId && footprint.Range.Intersects(area) && !area.Contains(anchor)
                && footprint.Owner.IsDirty())
                return true;
        }

        anchor = default;
        return false;
    }

    /// <summary>
    /// Returns <c>true</c> if any cell of the prospective footprint blocks the spill.
    /// The anchor itself and any cell within <paramref name="ownedRange"/> (this formula's
    /// previous footprint, which will be overwritten) never block; any other cell holding a
    /// formula or a non-blank value does.
    /// </summary>
    private static bool HasSpillCollision(Point anchor, int lastRow, int lastColumn, Area ownedRange, ValueSlice valueSlice, FormulaSlice formulaSlice)
    {
        for (var row = anchor.Row; row <= lastRow; ++row)
        {
            for (var column = anchor.Column; column <= lastColumn; ++column)
            {
                if (BlocksSpill(new Point(row, column), anchor, ownedRange, valueSlice, formulaSlice))
                    return true;
            }
        }

        return false;
    }

    /// <summary>
    /// Whether a cell of the prospective footprint blocks the spill. See <see cref="HasSpillCollision"/>.
    /// </summary>
    private static bool BlocksSpill(Point point, Point anchor, Area ownedRange, ValueSlice valueSlice, FormulaSlice formulaSlice)
    {
        if (point == anchor || ownedRange.Contains(point))
            return false;

        return formulaSlice.Get(point) is not null || !valueSlice.GetCellValue(point).IsBlank;
    }

    /// <summary>
    /// Blanks every cell of <paramref name="previousRange"/> that falls outside
    /// <paramref name="keepRange"/>. Used to erase a stale footprint when a dynamic array
    /// shrinks, moves, or collapses to a <c>#SPILL!</c> anchor.
    /// </summary>
    private static void ClearSpillFootprint(Area previousRange, Area keepRange, ValueSlice valueSlice)
    {
        // Area is a readonly struct whose enumerator is a struct too; Where would box both.
#pragma warning disable S3267
        foreach (var point in previousRange)
        {
            if (!keepRange.Contains(point))
                valueSlice.SetCellValue(point, Blank.Value);
        }
#pragma warning restore S3267
    }

    /// <summary>
    /// Evaluates the formula of a defined name that the formula <paramref name="caller"/> is
    /// calculating refers to.
    /// </summary>
    /// <remarks>
    /// The name is evaluated for the cell that uses it (D60): a name holding <c>ROW()</c> answers
    /// with that cell's row, as Excel does, instead of failing for want of a cell. See
    /// <see cref="CalcContext.ForDefinedName"/> for what else the name's context inherits, and for how
    /// a name that depends on its own value is stopped.
    /// </remarks>
    internal AnyValue EvaluateName(string nameFormula, CalcContext caller)
    {
        // A name keeps a LAMBDA it refers to: it is a function the caller can call.
        var ctx = caller.ForDefinedName(nameFormula);
        return _cache[nameFormula].AstRoot.Accept(ctx, _visitor);
    }

    /// <summary>
    /// The parsed formula of a defined name, from the cache <see cref="EvaluateName"/> reads, or null
    /// where the parser refuses it.
    /// </summary>
    internal ValueNode? ParseName(string nameFormula) => _cache.TryGet(nameFormula, out var formula) ? formula.AstRoot : null;

    /// <summary>
    /// Calls <paramref name="lambda"/> with <paramref name="arguments"/>, for a function that takes a
    /// <c>LAMBDA</c>, such as <c>MAP</c>. A null argument is one left out.
    /// </summary>
    internal AnyValue Invoke(CalcContext ctx, LambdaFunction lambda, AnyValue?[] arguments)
    {
        var outer = ctx.IsInHelperLambda;
        ctx.IsInHelperLambda = outer || lambda.Function is null;
        try
        {
            return _visitor.Invoke(ctx, lambda, arguments);
        }
        finally
        {
            ctx.IsInHelperLambda = outer;
        }
    }

    /// <summary>
    /// The function table, built once for the process and shared by every engine.
    /// </summary>
    /// <remarks>
    /// The table is the same ~400 entries whatever the culture — a <see cref="FunctionDefinition"/>
    /// takes its culture from the <see cref="CalcContext"/> it is called with, not from the engine
    /// that holds it — so building one per engine only bought a private copy of a constant. Sharing
    /// it is safe for exactly as long as it stays read-only after this returns: nothing calls
    /// <see cref="FunctionRegistry.RegisterFunction"/> outside the registrations below, and a
    /// per-engine function would have to go somewhere other than here.
    /// </remarks>
    private static readonly FunctionRegistry FunctionTable = new(RegisterBuiltInFunctions);

    /// <summary>
    /// Parses with the built-in functions and no workbook, for a check of formula text alone. The
    /// parser keeps no state between calls, so one is shared.
    /// </summary>
    private static readonly FormulaParser BuiltInParser = new(FunctionTable);

    /// <summary>
    /// Whether the engine would take <paramref name="text"/>: the same parse a cell's formula gets, so
    /// the parser's refusals and a factory's (a wrong number of arguments) are both found.
    /// </summary>
    /// <param name="text">The formula text in A1 notation. A leading <c>=</c> is allowed.</param>
    /// <param name="refusal">Why the text was refused, when it was.</param>
    internal static bool TryParseWithBuiltInFunctions(string text, out FormulaRefusal refusal)
        => BuiltInParser.TryGetAst(text, isA1: true, out _, out refusal);

    private static void RegisterBuiltInFunctions(FunctionRegistry fr)
    {
        // register built-in functions (and constants)
        Engineering.Register(fr);
        Information.Register(fr);
        Logical.Register(fr);
        Lookup.Register(fr);
        MathTrig.Register(fr);
        Text.Register(fr);
        Statistical.Register(fr);
        Distributions.Register(fr);
        Regression.Register(fr);
        DateAndTime.Register(fr);
        Financial.Register(fr);
        Bonds.Register(fr);
        OddBonds.Register(fr);
        FrenchDepreciation.Register(fr);
        DynamicArray.Register(fr);
        LambdaHelpers.Register(fr);
    }

    /// <summary>
    /// Convert any kind of formula value to value returned as a content of a cell.
    /// <list type="bullet">
    ///    <item><c>bool</c> - represents a logical value.</item>
    ///    <item><c>double</c> - represents a number and also date/time as serial date-time.</item>
    ///    <item><c>string</c> - represents a text value.</item>
    ///    <item><see cref="XLError" /> - represents a formula calculation error.</item>
    /// </list>
    /// </summary>
    private static ScalarValue ToCellContentValue(AnyValue value, CalcContext ctx)
        => value.ReduceToScalar(ctx);

    /// <summary>
    /// A sheet was renamed. Every formula is marked dirty, as after a structural edit, when a formula
    /// or a defined name could give a different result: its text names the new name, which it read
    /// as a missing sheet until now, or calls <c>INDIRECT</c>, which finds a sheet by a name in a
    /// text. Otherwise no result changes, so the cached values stay clean, and a save can keep the
    /// cells of a sheet with formulas (#720).
    /// </summary>
    /// <remarks>
    /// A formula that names the old name reads the same cells once the holders after the engine
    /// have rewritten its text. The rewrite marks that formula dirty and counts as an edit of its
    /// sheet (<see cref="FormulaSlice.RecordInPlaceEdit"/>), so that sheet is written by a save.
    /// Calculated again, the formula can still get a new result, as a volatile one such as
    /// <c>RAND()</c> does, so whatever reads it is marked dirty too, once every holder has rewritten
    /// its text (<see cref="OnSheetRenameApplied"/>). Formulas that read none of them stay clean.
    /// <para>
    /// The dependency tree holds sheet names, so it is dropped either way, and built again from the
    /// rewritten text when something is marked dirty. Until #720 the tree was dropped and every
    /// formula marked dirty on every rename. The calculation chain and the spill footprints hold
    /// sheet ids, which a rename does not change.
    /// </para>
    /// </remarks>
    void IWorkbookListener.OnSheetRenamed(string oldSheetName, string newSheetName)
    {
        _renamedFormulaAreas = null;
        if (Workbook is null || _loading)
            return;

        // No tree and no need of one: no formula is clean, so there is nothing to mark dirty.
        if (_dependencyTree is null && !_needsDependencyTree)
            return;

        var renamedFormulaAreas = new List<(XLWorksheet Sheet, Area Area)>();
        if (AnyTextMayReadSheet(Workbook, newSheetName, oldSheetName, renamedFormulaAreas))
        {
            Purge(Workbook.WorksheetsInternal);
            return;
        }

        _needsDependencyTree = true;
        _hasUnsettledSpills = true;
        _dependencyTree = null;
        if (renamedFormulaAreas.Count > 0)
            _renamedFormulaAreas = renamedFormulaAreas;
    }

    /// <summary>
    /// The areas of the formulas whose text named a sheet being renamed, which the holders after the
    /// engine rewrite. Set by <see cref="IWorkbookListener.OnSheetRenamed"/> and taken by
    /// <see cref="OnSheetRenameApplied"/>.
    /// </summary>
    private List<(XLWorksheet Sheet, Area Area)>? _renamedFormulaAreas;

    /// <summary>
    /// Every holder has heard of a sheet rename and rewritten its text. Marks dirty the formulas that
    /// read a formula the rename rewrote, through the dependency tree as an edit of that formula's
    /// cells would. The tree is built from the rewritten text, so a formula that reads a rewritten
    /// one through a defined name, which the rename rewrote too, or through a spilled cell is found.
    /// </summary>
    internal void OnSheetRenameApplied()
    {
        var renamedFormulaAreas = _renamedFormulaAreas;
        _renamedFormulaAreas = null;
        if (renamedFormulaAreas is null)
            return;

        foreach (var (sheet, area) in renamedFormulaAreas)
            MarkDirty(sheet, area);
    }

    /// <summary>
    /// Does the text of a formula or a defined name in <paramref name="workbook"/> contain
    /// <paramref name="sheetName"/>, as written bare or quoted, or call <c>INDIRECT</c>? Matching
    /// text is enough: a name that only matches inside another word costs a purge that was not
    /// needed, never a missed one.
    /// </summary>
    /// <param name="workbook">The workbook to search.</param>
    /// <param name="sheetName">The new name of the renamed sheet.</param>
    /// <param name="oldSheetName">The old name of the renamed sheet.</param>
    /// <param name="renamedFormulaAreas">
    /// Takes the area of each formula whose text contains <paramref name="oldSheetName"/>, as the
    /// dependency tree registers it. Matching text here costs a walk that was not needed, never a
    /// missed one. Complete only when the method returns <c>false</c>.
    /// </param>
    private static bool AnyTextMayReadSheet(XLWorkbook workbook, string sheetName, string oldSheetName,
        List<(XLWorksheet Sheet, Area Area)> renamedFormulaAreas)
    {
        string[] needles = [.. SheetNameNeedles(sheetName), "INDIRECT"];
        var oldNeedles = SheetNameNeedles(oldSheetName);

        foreach (var definedName in workbook.DefinedNamesInternal)
        {
            if (ContainsAny(definedName.RefersTo, needles))
                return true;
        }

        foreach (var sheet in workbook.WorksheetsInternal)
        {
            foreach (var definedName in sheet.DefinedNames)
            {
                if (ContainsAny(definedName.RefersTo, needles))
                    return true;
            }

            if (AnyFormulaMayReadSheet(sheet, needles, oldNeedles, renamedFormulaAreas))
                return true;
        }

        return false;
    }

    /// <summary>
    /// The formula part of <see cref="AnyTextMayReadSheet"/> for one <paramref name="sheet"/>: does the
    /// text of one of its formulas contain one of <paramref name="needles"/>? Adds the area of each
    /// formula whose text contains one of <paramref name="oldNeedles"/> to
    /// <paramref name="renamedFormulaAreas"/>.
    /// </summary>
    private static bool AnyFormulaMayReadSheet(XLWorksheet sheet, string[] needles, string[] oldNeedles,
        List<(XLWorksheet Sheet, Area Area)> renamedFormulaAreas)
    {
        using var enumerator = sheet.Internals.CellsCollection.FormulaSlice.GetForwardEnumerator(Area.Full);
        while (enumerator.MoveNext())
        {
            var formula = enumerator.Current;
            if (ContainsAny(formula.A1, needles))
                return true;

            if (ContainsAny(formula.A1, oldNeedles)
                && DependencyTree.TryGetFormulaArea(formula, enumerator.Point, out var area))
            {
                renamedFormulaAreas.Add((sheet, area));
            }
        }

        return false;
    }

    /// <summary>A sheet name as formula text writes it: bare, or quoted with its quotes doubled.</summary>
    private static string[] SheetNameNeedles(string sheetName)
    {
        var quoted = sheetName.Replace("'", "''", StringComparison.Ordinal);
        return quoted == sheetName ? [sheetName] : [sheetName, quoted];
    }

    private static bool ContainsAny(string text, string[] needles)
    {
        foreach (var needle in needles)
        {
            if (text.Contains(needle, StringComparison.OrdinalIgnoreCase))
                return true;
        }

        return false;
    }
}

internal delegate AnyValue CalcEngineFunction(CalcContext ctx, Span<AnyValue> arg);
