using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using XLibur.Parser;
using XLibur.Excel.Coordinates;

namespace XLibur.Excel.CalcEngine;

/// <summary>
/// Base class for all AST nodes. All AST nodes must be observably immutable: a node may
/// memoise something it derives from its own state (see <see cref="ReferenceNode"/>), but
/// nothing a visitor can see may change after construction.
/// </summary>
// S1694 suggests an interface, since Accept is the only member. The AST is deliberately a closed
// class hierarchy: an interface could be implemented by a struct, which would box on every visit,
// and ValueNode extends this to share that closure with its own subclasses.
#pragma warning disable S1694
internal abstract class AstNode
{
    /// <summary>
    /// Method to accept a visitor (=call a method of a visitor with the correct type of the node).
    /// </summary>
    public abstract TResult Accept<TContext, TResult>(TContext context, IFormulaVisitor<TContext, TResult> visitor);
}

/// <summary>
/// A base class for all AST nodes that can be evaluated to produce a value.
/// </summary>
internal abstract class ValueNode : AstNode;

/// <summary>
/// AST node that contains a blank, logical, number, text or an error value.
/// </summary>
internal sealed class ScalarNode : ValueNode
{
    public ScalarNode(ScalarValue value)
    {
        Value = value;
    }

    public ScalarValue Value { get; }

    public override TResult Accept<TContext, TResult>(TContext context, IFormulaVisitor<TContext, TResult> visitor) => visitor.Visit(context, this);
}

/// <summary>
/// AST node that contains a constant array. Array is at least 1x1.
/// </summary>
internal sealed class ArrayNode : ValueNode
{
    public ArrayNode(Array value)
    {
        Value = value;
    }

    public Array Value { get; }

    public override TResult Accept<TContext, TResult>(TContext context, IFormulaVisitor<TContext, TResult> visitor) => visitor.Visit(context, this);
}

internal enum UnaryOp
{
    Add,
    Subtract,
    Percentage,
    SpillRange,
    ImplicitIntersection
}

/// <summary>
/// Unary expression, e.g. +123
/// </summary>
internal sealed class UnaryNode : ValueNode
{
    public UnaryNode(UnaryOp operation, ValueNode expr)
    {
        Operation = operation;
        Expression = expr;
    }

    public UnaryOp Operation { get; }

    public ValueNode Expression { get; }

    public override TResult Accept<TContext, TResult>(TContext context, IFormulaVisitor<TContext, TResult> visitor) => visitor.Visit(context, this);
}

internal enum BinaryOp
{
    // Text operators
    Concat,
    // Arithmetic
    Add,
    Sub,
    Mult,
    Div,
    Exp,
    // Comparison operators
    Lt,
    Lte,
    Eq,
    Neq,
    Gte,
    Gt,
    // References operators
    Range,
    Union,
    Intersection
}

/// <summary>
/// Binary expression, e.g. 1+2
/// </summary>
internal sealed class BinaryNode : ValueNode
{
    public BinaryNode(BinaryOp operation, ValueNode exprLeft, ValueNode exprRight)
    {
        Operation = operation;
        LeftExpression = exprLeft;
        RightExpression = exprRight;
    }

    public BinaryOp Operation { get; }

    public ValueNode LeftExpression { get; }

    public ValueNode RightExpression { get; }

    public bool IsParenthesized { get; init; }

    public override TResult Accept<TContext, TResult>(TContext context, IFormulaVisitor<TContext, TResult> visitor) => visitor.Visit(context, this);
}

/// <summary>
/// A function call, e.g. <c>SIN(0.5)</c>.
/// </summary>
internal sealed class FunctionNode : ValueNode
{
    public FunctionNode(string name, IReadOnlyList<ValueNode> parms) : this(null, name, parms)
    {
    }

    public FunctionNode(PrefixNode? prefix, string name, IReadOnlyList<ValueNode> parms)
    {
        Prefix = prefix;
        Name = name;
        Parameters = parms;
    }

    public PrefixNode? Prefix { get; }

    /// <summary>
    /// Name of the function.
    /// </summary>
    public string Name { get; }

    /// <summary>
    /// AST nodes for arguments of the function.
    /// </summary>
    public IReadOnlyList<ValueNode> Parameters { get; }

    public bool IsParenthesized { get; init; }

    public override TResult Accept<TContext, TResult>(TContext context, IFormulaVisitor<TContext, TResult> visitor) => visitor.Visit(context, this);
}

/// <summary>
/// An placeholder node for AST nodes that are not yet supported in XLibur.
/// </summary>
internal sealed class NotSupportedNode : ValueNode
{
    /// <param name="featureName">What is not supported, for the error evaluation reports.</param>
    public NotSupportedNode(string featureName)
    {
        FeatureName = featureName;
    }

    public string FeatureName { get; }

    public override TResult Accept<TContext, TResult>(TContext context, IFormulaVisitor<TContext, TResult> visitor) => visitor.Visit(context, this);
}

/// <summary>
/// A call of the value of an expression, such as <c>LAMBDA(x,x*2)(3)</c> or <c>f(3)(4)</c>: the target
/// is evaluated, and the function it gives is called with the arguments (#847).
/// </summary>
internal sealed class CallNode : ValueNode
{
    public CallNode(ValueNode target, IReadOnlyList<ValueNode> arguments)
    {
        Target = target;
        Arguments = arguments;
    }

    /// <summary>The expression whose value is called.</summary>
    public ValueNode Target { get; }

    public IReadOnlyList<ValueNode> Arguments { get; }

    public override TResult Accept<TContext, TResult>(TContext context, IFormulaVisitor<TContext, TResult> visitor) => visitor.Visit(context, this);
}

/// <summary>
/// AST node for an reference to an external file in a formula.
/// </summary>
internal sealed class FileNode : AstNode
{
    /// <summary>
    /// If the file is references indirectly, numeric identifier of a file.
    /// </summary>
    public int? Numeric { get; }

    /// <summary>
    /// If a file is referenced directly, a path to the file on the disc/UNC/web link, .
    /// </summary>
    public string? Path { get; }

    public FileNode(string path)
    {
        Path = path;
    }

    public FileNode(int numeric)
    {
        Numeric = numeric;
    }

    /// <summary>
    /// Is this the workbook the formula is in? Book index <c>0</c> is Excel's own notation for it:
    /// when a sheet is deleted, Excel writes a reference to a name that outlives the sheet as
    /// <c>[0]!Name</c> (the <c>scoped-delete-*</c> fixture). Any other index is an external workbook,
    /// which XLibur does not read.
    /// </summary>
    internal bool IsThisWorkbook => Numeric == 0;

    public override TResult Accept<TContext, TResult>(TContext context, IFormulaVisitor<TContext, TResult> visitor) => visitor.Visit(context, this);
}

/// <summary>
/// AST node for prefix of a reference in a formula. Prefix is a specification where to look for a reference.
/// <list type="bullet">
/// <item>Prefix specifies a <c>Sheet</c> - used for references in the local workbook.</item>
/// <item>Prefix specifies a <c>FirstSheet</c> and a <c>LastSheet</c> - 3D reference, references uses all sheets between first and last.</item>
/// <item>Prefix specifies a <c>File</c>, no sheet is specified - used for named ranges in external file.</item>
/// <item>Prefix specifies a <c>File</c> and a <c>Sheet</c> - references looks for its address in the sheet of the file.</item>
/// </list>
/// </summary>
internal sealed class PrefixNode : AstNode
{
    public PrefixNode(FileNode? file, string? sheet, string? firstSheet, string? lastSheet)
    {
        File = file;
        Sheet = sheet;
        FirstSheet = firstSheet;
        LastSheet = lastSheet;
    }

    /// <summary>
    /// If prefix references data from another file, can be empty.
    /// </summary>
    public FileNode? File { get; }

    /// <summary>
    /// Name of the sheet, without ! or escaped quotes. Can be null in some cases e.g. reference to a named range in an another file).
    /// </summary>
    public string? Sheet { get; }

    /// <summary>
    /// If the prefix is for 3D reference, the name of the first sheet. Empty otherwise.
    /// </summary>
    public string? FirstSheet { get; }

    /// <summary>
    /// If the prefix is for 3D reference, the name of the last sheet. Empty otherwise.
    /// </summary>
    public string? LastSheet { get; }

    public override TResult Accept<TContext, TResult>(TContext context, IFormulaVisitor<TContext, TResult> visitor) => visitor.Visit(context, this);

    /// <summary>
    /// Does the prefix point into another workbook? A book prefix of <c>[0]</c> names this workbook
    /// (see <see cref="FileNode.IsThisWorkbook"/>), so a prefix with it resolves here.
    /// </summary>
    internal bool IsInOtherWorkbook => File is { IsThisWorkbook: false };

    /// <summary>
    /// Is this <c>[0]!</c>, the prefix of a workbook-scoped name of this workbook, with no sheet?
    /// </summary>
    internal bool IsThisWorkbookScope => File is { IsThisWorkbook: true } && Sheet is null
                                         && FirstSheet is null && LastSheet is null;

    internal OneOf<IXLWorksheet, XLError> GetWorksheet(XLWorkbook wb)
    {
        if (IsInOtherWorkbook)
            return XLError.CellReference;

        if (FirstSheet is not null || LastSheet is not null)
            return XLError.CellReference;

        if (!wb.TryGetWorksheet(Sheet!, out XLWorksheet? worksheet))
            return XLError.CellReference;

        return OneOf<IXLWorksheet, XLError>.FromT0(worksheet);
    }
}

/// <summary>
/// AST node for a reference of an area in some sheet.
/// </summary>
internal sealed class ReferenceNode : ValueNode
{
    /// <summary>
    /// Resolved reference for the sheet-less form. The address does not depend on anything
    /// outside the node, so once built it is valid for the node's lifetime.
    /// </summary>
    private Reference? _sheetlessReference;

    /// <summary>
    /// Resolved reference for the prefixed form, together with the sheet it was resolved
    /// against, kept in one object so the pair is replaced as a unit.
    /// </summary>
    private SheetReference? _sheetReference;

    // Neither memo is synchronized. Evaluation is single-threaded — XLWorkbook is not
    // thread-safe — so this is not a claim about concurrent readers. It is worth noting that
    // both fields tolerate a lost update anyway, because neither is trusted on its own: the
    // sheet-less reference is immutable and every writer produces an equal one, and the
    // prefixed reference is only used after ReferenceEquals confirms it was resolved against
    // the sheet being asked about, so any other value is recomputed rather than misapplied.

    /// <summary>
    /// An R1C1 reference with a relative axis, such as <c>R[-1]C</c>. It reads a different area in
    /// each cell it is evaluated for, so it is resolved on every evaluation and never memoized.
    /// </summary>
    private readonly bool _isRelativeR1C1;

    public ReferenceNode(PrefixNode? prefix, ReferenceArea referenceArea, bool isA1, bool isArea)
    {
        Prefix = prefix;
        ReferenceArea = referenceArea;
        IsA1 = isA1;
        IsArea = isArea;
        _isRelativeR1C1 = !isA1 && (IsRelative(referenceArea.First) || IsRelative(referenceArea.Second));

        static bool IsRelative(RowCol end)
            => end.RowType == ReferenceAxisType.Relative || end.ColumnType == ReferenceAxisType.Relative;
    }

    /// <summary>
    /// An optional prefix for reference item.
    /// </summary>
    public PrefixNode? Prefix { get; }

    /// <summary>
    /// An address of a reference that corresponds to <see cref="Type"/>. Always without a sheet (that is in the prefix).
    /// </summary>
    /// <remarks>
    /// Built on first read. Evaluation reads <see cref="ReferenceArea"/>, not this text, so building
    /// it for every parsed reference cost about 150 bytes per formula that nothing used (#686).
    /// </remarks>
    public string Address => field ??= IsA1 ? ReferenceArea.GetDisplayStringA1() : ReferenceArea.GetDisplayStringR1C1();

    /// <summary>
    /// An area from a parser.
    /// </summary>
    public ReferenceArea ReferenceArea { get; }

    /// <summary>
    /// Is the reference in A1 style? If <c>false</c>, then it is R1C1.
    /// </summary>
    public bool IsA1 { get; }

    /// <summary>
    /// Whether the reference is written with two corners, as <c>A5:A5</c> is and <c>A5</c> is not. Excel
    /// tells them apart where it decides to write an <c>@</c>, which <see cref="ReferenceArea"/> cannot:
    /// <c>=ISBLANK(IF({1},A5:A5))</c> is TRUE for an empty A5, and <c>=ISBLANK(IF({1},A5))</c> is FALSE.
    /// </summary>
    public bool IsArea { get; }

    public override TResult Accept<TContext, TResult>(TContext context, IFormulaVisitor<TContext, TResult> visitor) => visitor.Visit(context, this);

    public AnyValue GetReference(CalcContext ctx)
    {
        if (_isRelativeR1C1)
            return GetRelativeReference(ctx);

        if (Prefix is null)
            return _sheetlessReference ??= new Reference(BuildAddress(null));

        if (!Prefix.GetWorksheet(ctx.Workbook).TryPickT0(out var ws, out var err))
            return err;

        // A cell's formula keeps its AST (XLCellFormula.GetAst), an array formula's one AST serves
        // every cell of its range, and a shared formula's one R1C1 AST every cell of the group (a
        // relative R1C1 reference never gets here). Recalculation re-resolves every reference, so the
        // same node is resolved many times and almost always against the same sheet. Keyed on the
        // resolved sheet rather than cached outright: a rename or a delete-and-re-add changes
        // which sheet the prefix resolves to, and that must not serve the previous address.
        var sheet = (XLWorksheet)ws;
        var cached = _sheetReference;
        if (cached is not null && ReferenceEquals(cached.Sheet, sheet))
            return cached.Reference;

        var reference = new Reference(BuildAddress(sheet));
        _sheetReference = new SheetReference(sheet, reference);
        return reference;
    }

    /// <summary>
    /// Resolve an R1C1 reference with a relative axis for the cell being evaluated. A shared formula
    /// is evaluated from one R1C1 tree for every cell of it (#686).
    /// </summary>
    /// <remarks>
    /// Each cell of a shared formula also has A1 text, which the loader wrote from the same R1C1 text.
    /// This gives what that text gives. A reference that the cell moves off the sheet is written there
    /// as <c>#REF!</c>, with no sheet, so it is the error here whatever the prefix names.
    /// </remarks>
    private AnyValue GetRelativeReference(CalcContext ctx)
    {
        var cell = ctx.FormulaSheetPoint;
        var first = ReferenceArea.First;
        var second = ReferenceArea.Second;
        if (!A1Template.TryMoveRow(first.RowType, first.RowValue, cell.Row, out var row1) ||
            !A1Template.TryMoveColumn(first.ColumnType, first.ColumnValue, cell.Column, out var col1) ||
            !A1Template.TryMoveRow(second.RowType, second.RowValue, cell.Row, out var row2) ||
            !A1Template.TryMoveColumn(second.ColumnType, second.ColumnValue, cell.Column, out var col2))
            return XLError.CellReference;

        XLWorksheet? sheet = null;
        if (Prefix is not null)
        {
            if (!Prefix.GetWorksheet(ctx.Workbook).TryPickT0(out var ws, out var err))
                return err;

            sheet = (XLWorksheet)ws;
        }

        return new Reference(ToAddress(sheet,
            Axis(first.RowType, row1, XLHelper.MinRowNumber),
            Axis(first.ColumnType, col1, XLHelper.MinColumnNumber),
            Axis(second.RowType, row2, XLHelper.MaxRowNumber),
            Axis(second.ColumnType, col2, XLHelper.MaxColumnNumber)));
    }

    /// <summary>
    /// Build the range address from the <see cref="ReferenceArea"/> the parser produced,
    /// rather than by re-parsing <see cref="Address"/> — which the constructor generated from
    /// that same area, so parsing it only recovers what is already known.
    /// </summary>
    /// <remarks>
    /// Every axis here is a position: an A1 axis, or an absolute R1C1 one. An R1C1 reference with a
    /// relative axis is an offset from the cell, and <see cref="GetRelativeReference"/> resolves it.
    /// </remarks>
    private XLRangeAddress BuildAddress(XLWorksheet? sheet)
    {
        var first = ReferenceArea.First;
        var second = ReferenceArea.Second;

        // An axis of type None means the other axis carries the reference (A:B has no row,
        // 1:5 has no column), so the missing axis spans the whole sheet.
        return ToAddress(sheet,
            Axis(first.RowType, first.RowValue, XLHelper.MinRowNumber),
            Axis(first.ColumnType, first.ColumnValue, XLHelper.MinColumnNumber),
            Axis(second.RowType, second.RowValue, XLHelper.MaxRowNumber),
            Axis(second.ColumnType, second.ColumnValue, XLHelper.MaxColumnNumber));
    }

    private static XLRangeAddress ToAddress(XLWorksheet? sheet,
        (int Position, bool Fixed) firstRow, (int Position, bool Fixed) firstColumn,
        (int Position, bool Fixed) secondRow, (int Position, bool Fixed) secondColumn)
    {
        var (row1, fixedRow1) = firstRow;
        var (col1, fixedCol1) = firstColumn;
        var (row2, fixedRow2) = secondRow;
        var (col2, fixedCol2) = secondColumn;

        // The endpoints need not be the top-left and bottom-right corners (D4:A1, D1:A4), but
        // Reference requires a normalized address. Each axis is ordered independently, with
        // the fixed flag travelling with the coordinate it belongs to.
        if (row1 > row2)
        {
            (row1, row2) = (row2, row1);
            (fixedRow1, fixedRow2) = (fixedRow2, fixedRow1);
        }

        if (col1 > col2)
        {
            (col1, col2) = (col2, col1);
            (fixedCol1, fixedCol2) = (fixedCol2, fixedCol1);
        }

        return new XLRangeAddress(
            new XLAddress(sheet, row1, col1, fixedRow1, fixedCol1),
            new XLAddress(sheet, row2, col2, fixedRow2, fixedCol2));
    }

    private static (int Position, bool Fixed) Axis(ReferenceAxisType axisType, int value, int absent) => axisType switch
    {
        ReferenceAxisType.Absolute => (value, true),
        ReferenceAxisType.Relative => (value, false),
        ReferenceAxisType.None => (absent, false),
        _ => throw new NotSupportedException($"Unknown reference axis type {axisType}."),
    };

    private sealed record SheetReference(XLWorksheet Sheet, Reference Reference);
}

/// <summary>
/// A name node in the formula. Name can refers to a generic formula, in most cases a reference, but it can be any kind of calculation (e.g. <c>A1+7</c>).
/// </summary>
internal sealed class NameNode : ValueNode
{
    public NameNode(PrefixNode? prefix, string name)
    {
        Prefix = prefix;
        Name = name;
    }

    /// <summary>
    /// An optional prefix for reference item.
    /// </summary>
    public PrefixNode? Prefix { get; }

    public string Name { get; }

    public override TResult Accept<TContext, TResult>(TContext context, IFormulaVisitor<TContext, TResult> visitor) => visitor.Visit(context, this);

    public AnyValue GetValue(CalcContext context)
    {
        // The formula's sheet is asked for only where the lookup needs it. IXLWorkbook.Evaluate has
        // none, and a name found without one answers there unless its own formula needs the sheet
        // or the cell, in which case reading that is what reports it (#491).
        var workbook = context.Workbook;

        // [0]!Name is this workbook's workbook-scoped name, whatever sheet the formula is on. A name
        // it does not find reads #REF!, as a name behind any book prefix did before.
        if (Prefix is { IsThisWorkbookScope: true })
        {
            return workbook.DefinedNamesInternal.TryGetScopedValue(Name, out var bookName)
                ? context.CalcEngine.EvaluateName(bookName.RefersTo, context)
                : XLError.CellReference;
        }

        IXLWorksheet worksheet;
        if (Prefix is not null)
        {
            if (!Prefix.GetWorksheet(workbook).TryPickT0(out var ws, out var err))
                return err;

            worksheet = ws;
        }
        else if (!context.HasWorksheet && workbook.DefinedNamesInternal.TryGetScopedValue(Name, out var bookName))
        {
            // A sheet-scoped name shadows the workbook's only on its own sheet. With no sheet,
            // nothing shadows, so an unqualified name is the workbook's.
            return context.CalcEngine.EvaluateName(bookName.RefersTo, context);
        }
        else
        {
            // The sheet's own name first, then the workbook's. A name that only a sheet defines
            // cannot be found without one, and Worksheet reports that the formula has none.
            worksheet = context.Worksheet;
        }

        if (!TryGetNameRange(worksheet, out var definedName))
            return XLError.NameNotRecognized;

        // A defined name holds formula text, which has no leading '='. Passing the name's own string
        // also lets every use of the name share one parse: the engine caches parses by string identity.
        return context.CalcEngine.EvaluateName(definedName.RefersTo, context);
    }

    internal bool TryGetNameRange(IXLWorksheet ws, [NotNullWhen(true)] out IXLDefinedName? definedName)
    {
        if (ws.DefinedNames.TryGetValue(Name, out var sheetDefinedName))
        {
            definedName = sheetDefinedName;
            return true;
        }

        if (ws.Workbook.DefinedNamesInternal.TryGetValue(Name, out var bookDefinedName))
        {
            definedName = bookDefinedName;
            return true;
        }

        definedName = null;
        return false;
    }
}

internal sealed class StructuredReferenceNode : ValueNode
{
    public StructuredReferenceNode(PrefixNode? prefix, string? table, StructuredReferenceArea area, string? firstColumn, string? lastColumn)
    {
        Prefix = prefix;
        Table = table;
        Area = area;
        FirstColumn = firstColumn;
        LastColumn = lastColumn;
    }

    /// <summary>
    /// Can be empty if no prefix available.
    /// </summary>
    public PrefixNode? Prefix { get; }

    /// <summary>
    /// Table of the reference. It can be empty, if formula using the reference is within
    /// the table itself (e.g. total formulas).
    /// </summary>
    public string? Table { get; }

    /// <summary>
    /// Area of the table that is considered for the range of cell of reference.
    /// </summary>
    public StructuredReferenceArea Area { get; }

    /// <summary>
    /// First column of column range. If the reference refers to the whole table,
    /// the value is null.
    /// </summary>
    public string? FirstColumn { get; }

    /// <summary>
    /// Last column of column range. If structured reference refers only to one column,
    /// it is same as <see cref="FirstColumn"/>. If the reference refers to the whole table,
    /// the value is null.
    /// </summary>
    public string? LastColumn { get; }

    public override TResult Accept<TContext, TResult>(TContext context, IFormulaVisitor<TContext, TResult> visitor) => visitor.Visit(context, this);
}
