using System.Diagnostics.CodeAnalysis;
using XLibur.Excel.Coordinates;

namespace XLibur.Excel.CalcEngine;

/// <summary>
/// One formula that several cells hold, and the tree parsed once for all of them. It is a shared formula
/// from a file, or a formula that <see cref="FilledDownFormulas"/> found in more than one cell.
/// </summary>
/// <remarks>
/// <para>
/// Excel saves a formula filled down a column as one shared formula. The loader gives each of its
/// cells A1 text of its own, and this object, which the cell keeps until its formula changes or moves
/// (<see cref="XLCellFormula.TryGetShared"/>). Evaluation and the dependency tree read the cell through
/// the one tree here, instead of parsing the A1 text of each cell (#513, #686). A relative reference
/// in the tree resolves against the cell it is evaluated for.
/// </para>
/// <para>
/// The tree lives as long as some cell still keeps this object. It belongs to the engine that parsed
/// it, like the tree a cell keeps of its own text (<see cref="XLCellFormula.GetAst"/>).
/// </para>
/// </remarks>
internal sealed class SharedFormulaGroup
{
    private readonly string _text;

    /// <summary>
    /// The cell that <see cref="_text"/> is the A1 text of, or <c>null</c> when it is the R1C1 text of
    /// every cell.
    /// </summary>
    private readonly Point? _origin;

    private Formula? _ast;
    private bool _parsed;

    /// <summary>A shared formula of a file.</summary>
    /// <param name="r1c1">The R1C1 text of the formula.</param>
    internal SharedFormulaGroup(string r1c1)
        : this(r1c1, null)
    {
    }

    private SharedFormulaGroup(string text, Point? origin)
    {
        _text = text;
        _origin = origin;
    }

    /// <summary>
    /// A formula that several cells hold, found by <see cref="FilledDownFormulas"/>.
    /// </summary>
    /// <remarks>
    /// The A1 text is read, not converted to R1C1 first. A name such as the <c>r</c> of
    /// <c>LET(r,1,r+A1)</c> is a reference in R1C1.
    /// </remarks>
    /// <param name="a1">The A1 text of the formula in one of the cells.</param>
    /// <param name="origin">That cell.</param>
    internal static SharedFormulaGroup OfFilledDown(string a1, Point origin) => new(a1, origin);

    /// <summary>
    /// Whether the file stored the cells as one shared formula. A save writes only those back as one
    /// (ADR 0003).
    /// </summary>
    internal bool IsFromFile => _origin is null;

    /// <summary>
    /// Get the tree of the formula. The first call parses it, and later calls give the same tree.
    /// </summary>
    /// <remarks>
    /// When the parser refuses the text, each cell reads its own A1 text instead, so that a refusal is
    /// always the one the A1 text gets. The parser also refuses a cell called as a function, which reads
    /// a different cell in each cell of the formula.
    /// </remarks>
    /// <param name="engine">The engine of the workbook the formula is in.</param>
    /// <param name="ast">The tree, when the parser accepted the text.</param>
    /// <returns><c>false</c> when the parser refused the text.</returns>
    internal bool TryGetAst(XLCalcEngine engine, [NotNullWhen(true)] out Formula? ast)
    {
        if (!_parsed)
        {
            _ = _origin is { } origin
                ? engine.TryParseRelative(_text, origin, out _ast)
                : engine.TryParseR1C1(_text, out _ast); // A refusal leaves _ast null, which is what is checked below
            _parsed = true;
        }

        ast = _ast;
        return ast is not null;
    }
}
