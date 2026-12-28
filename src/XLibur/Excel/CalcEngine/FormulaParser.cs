using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using XLibur.Parser;
using XLibur.Excel.Coordinates;
using XLibur.Extensions;

namespace XLibur.Excel.CalcEngine;

internal sealed class FormulaParser
{
    private readonly AstFactory _nodeFactoryA1;
    private readonly AstFactory _nodeFactoryR1C1;

    public FormulaParser(FunctionRegistry functionRegistry)
    {
        _nodeFactoryA1 = new AstFactory(functionRegistry, true);
        _nodeFactoryR1C1 = new AstFactory(functionRegistry, false);
    }

    /// <summary>
    /// Parse a formula into an abstract syntax tree.
    /// </summary>
    /// <param name="formula">The formula text. A leading <c>=</c> is allowed.</param>
    /// <param name="isA1">Whether the text is in A1 notation rather than R1C1.</param>
    /// <exception cref="ExpressionParseException">The parser refused the formula.</exception>
    public Formula GetAst(string formula, bool isA1)
    {
        // Evaluation is a public edge: a refused formula reaches the caller as ExpressionParseException.
        if (!TryGetAst(formula, isA1, out var ast, out var refusal))
            throw refusal.ToException();

        return ast;
    }

    /// <summary>
    /// Parse a formula into an abstract syntax tree, and return the parser's refusal as a value.
    /// </summary>
    /// <param name="formula">The formula text. A leading <c>=</c> is allowed.</param>
    /// <param name="isA1">Whether the text is in A1 notation rather than R1C1.</param>
    /// <param name="ast">The tree, when the parser accepted the formula.</param>
    /// <param name="refusal">Why the parser refused the formula, when it did.</param>
    /// <returns><c>false</c> when the parser refused the formula.</returns>
    public bool TryGetAst(string formula, bool isA1, [NotNullWhen(true)] out Formula? ast, out FormulaRefusal refusal)
    {
        return isA1
            ? TryGetAst(formula, _nodeFactoryA1, FormulaNotation.A1, out ast, out refusal)
            : TryGetAst(formula, _nodeFactoryR1C1, FormulaNotation.R1C1, out ast, out refusal);
    }

    /// <summary>
    /// Parse a formula in A1 notation into the tree that its R1C1 text has: each relative reference is an
    /// offset from the cell the tree is evaluated for.
    /// </summary>
    /// <param name="formula">The A1 text of the formula in the cell <paramref name="origin"/>.</param>
    /// <param name="origin">The cell the formula is in.</param>
    /// <param name="ast">The tree, when the parser accepted the formula.</param>
    /// <returns><c>false</c> when the parser refused the formula, or it calls a cell as a function.</returns>
    public bool TryGetRelativeAst(string formula, Point origin, [NotNullWhen(true)] out Formula? ast)
        => TryGetAst(formula, _nodeFactoryR1C1.RelativeTo(origin), FormulaNotation.A1, out ast, out _);

    private static bool TryGetAst(string formula, AstFactory factory, FormulaNotation notation,
        [NotNullWhen(true)] out Formula? ast, out FormulaRefusal refusal)
    {
        formula = FormulaText.WithoutLeadingEquals(formula);
        if (!FormulaText.TryWalk(formula, formula, factory, notation, out var root, out refusal))
        {
            ast = null;
            return false;
        }

        ast = new Formula(formula, root);
        return true;
    }

    /// <summary>
    /// Look up a function as the parser does for a function node. A name with the future-function
    /// prefix that is not found is looked up again without it, and the number of arguments is checked.
    /// <see cref="PrecedentsFactory"/> uses it too, so both factories refuse the same formulas.
    /// </summary>
    /// <param name="registry">The functions.</param>
    /// <param name="functionName">The name as written. It becomes the name without the prefix when the prefix was removed.</param>
    /// <param name="argumentCount">The number of arguments in the formula.</param>
    /// <returns><c>false</c> when there is no such function. It evaluates to <c>#NAME?</c>.</returns>
    /// <exception cref="ExpressionParseException">
    /// The function takes a different number of arguments. Thrown while the parser reads the text, so
    /// <see cref="FormulaText"/> returns it as a refusal, as it returns the parser's own (#543).
    /// </exception>
    internal static bool ResolveFunction(FunctionRegistry registry, ref string functionName, int argumentCount)
    {
        var foundFunction = registry.TryGetFunc(functionName, out var minParams, out var maxParams);

        // Functions are registered without the future-function prefix, so a prefixed name is looked
        // up again without it, whatever case the prefix is written in.
        if (!foundFunction && FormulaText.TryStripFuturePrefix(functionName, out var bareName))
        {
            functionName = bareName.ToString();
            foundFunction = registry.TryGetFunc(functionName, out minParams, out maxParams);
        }

        if (!foundFunction)
            return false;

        if (minParams != -1 && argumentCount < minParams)
            throw new ExpressionParseException(
                $"Too few parameters for function '{functionName}'. Expected a minimum of {minParams} and a maximum of {maxParams}.");

        if (maxParams != -1 && argumentCount > maxParams)
            throw new ExpressionParseException(
                $"Too many parameters for function '{functionName}'.Expected a minimum of {minParams} and a maximum of {maxParams}.");

        return true;
    }

    /// <summary>
    /// Whether a call is of <c>SINGLE</c>, the function a file stores for the operator <c>@</c>: Excel writes
    /// <c>=SUM(@SEQUENCE(3))</c> as <c>SUM(_xlfn.SINGLE(_xlfn.SEQUENCE(3)))</c>, and reads <c>SINGLE</c>
    /// typed without its prefix the same way (#1330).
    /// </summary>
    /// <exception cref="ExpressionParseException">The call does not have one argument. Excel refuses it.</exception>
    internal static bool IsImplicitIntersection(ReadOnlySpan<char> functionName, int argumentCount)
    {
        FormulaText.TryStripFuturePrefix(functionName, out var bareName);
        if (!bareName.Equals(ImplicitIntersectionFunction, StringComparison.OrdinalIgnoreCase))
            return false;

        if (argumentCount != 1)
            throw new ExpressionParseException($"Function '{ImplicitIntersectionFunction}' takes one argument.");

        return true;
    }

    private const string ImplicitIntersectionFunction = "SINGLE";

    /// <summary>
    /// Whether a call by <paramref name="functionName"/>, as a function node holds it, calls what a name
    /// stands for: a <c>LET</c> name, a parameter, or a defined name that refers to a <c>LAMBDA</c>. It
    /// does unless the name is a function, one XLibur has or one of Excel's that it does not, which is
    /// <c>#NAME?</c> (#847).
    /// </summary>
    internal static bool IsCallOfName(FunctionRegistry registry, string functionName) =>
        !registry.TryGetFunc(functionName, out _) && !ExcelFunctionNames.IsBuiltIn(functionName);

    internal static BinaryOp ToBinaryOp(BinaryOperation operation) => operation switch
    {
        BinaryOperation.Concat => BinaryOp.Concat,
        BinaryOperation.GreaterOrEqualThan => BinaryOp.Gte,
        BinaryOperation.LessOrEqualThan => BinaryOp.Lte,
        BinaryOperation.LessThan => BinaryOp.Lt,
        BinaryOperation.GreaterThan => BinaryOp.Gt,
        BinaryOperation.NotEqual => BinaryOp.Neq,
        BinaryOperation.Equal => BinaryOp.Eq,
        BinaryOperation.Addition => BinaryOp.Add,
        BinaryOperation.Subtraction => BinaryOp.Sub,
        BinaryOperation.Multiplication => BinaryOp.Mult,
        BinaryOperation.Division => BinaryOp.Div,
        BinaryOperation.Power => BinaryOp.Exp,
        BinaryOperation.Union => BinaryOp.Union,
        BinaryOperation.Intersection => BinaryOp.Intersection,
        BinaryOperation.Range => BinaryOp.Range,
        _ => throw new NotSupportedException($"'{operation}' is not a binary operation.")
    };

    internal static UnaryOp ToUnaryOp(UnaryOperation operation) => operation switch
    {
        UnaryOperation.Plus => UnaryOp.Add,
        UnaryOperation.Minus => UnaryOp.Subtract,
        UnaryOperation.Percent => UnaryOp.Percentage,
        UnaryOperation.ImplicitIntersection => UnaryOp.ImplicitIntersection,
        UnaryOperation.SpillRange => UnaryOp.SpillRange,
        _ => throw new NotSupportedException($"'{operation}' is not a unary operation.")
    };

    /// <summary>
    /// The value of a number literal as Excel reads it: digits after the 15th significant digit are
    /// dropped, not rounded. <c>ROUND(0.49999999999999994,0)</c> is 0 in Excel because the literal is
    /// read as 0.499999999999999, where the nearest double to the full text would round to 1.
    /// </summary>
    /// <param name="formula">The text the range points into.</param>
    /// <param name="range">Where the literal is in <paramref name="formula"/>.</param>
    /// <param name="value">The value the parser read from the full text.</param>
    internal static double LiteralNumber(string formula, SymbolRange range, double value)
    {
        if (range.Start < 0 || range.End > formula.Length)
            return value;

        var text = formula.AsSpan(range.Start, range.Length);
        if (text.Length <= MaxSignificantDigits)
            return value;

        Span<char> truncated = text.Length <= 64 ? stackalloc char[text.Length] : new char[text.Length];
        text.CopyTo(truncated);
        if (!ZeroDigitsPastSignificant(truncated))
            return value;

        // Only text that reads as the parser's value is the literal; anything else keeps the value.
        const NumberStyles style = NumberStyles.Float;
        var culture = CultureInfo.InvariantCulture;
        if (!double.TryParse(text, style, culture, out var whole) || !whole.Equals(value) ||
            !double.TryParse(truncated, style, culture, out var result))
            return value;

        return result;
    }

    /// <summary>
    /// Sets each mantissa digit after the 15th significant one to 0. Is any digit changed?
    /// </summary>
    private static bool ZeroDigitsPastSignificant(Span<char> number)
    {
        var significant = 0;
        var changed = false;
        for (var i = 0; i < number.Length; i++)
        {
            var c = number[i];
            if (c is 'e' or 'E')
                break;

            if (c is < '0' or > '9' || (significant == 0 && c == '0'))
                continue;

            significant++;
            if (significant > MaxSignificantDigits && c != '0')
            {
                number[i] = '0';
                changed = true;
            }
        }

        return changed;
    }

    private const int MaxSignificantDigits = 15;

    /// <summary>
    /// Factory to create an abstract syntax tree for a formula.
    /// </summary>
    private sealed class AstFactory : IAstFactory<ScalarValue, ValueNode, string>
    {
        private readonly FunctionRegistry _functionRegistry;

        /// <summary>Whether the references of the tree are in A1 notation rather than R1C1.</summary>
        private readonly bool _isA1;
        private readonly RecentNodes _recent;

        /// <summary>
        /// The cell that A1 references are turned into R1C1 for, or <c>null</c> to keep each reference as
        /// the text has it.
        /// </summary>
        private readonly Point? _origin;

        internal AstFactory(FunctionRegistry functionRegistry, bool isA1)
            : this(functionRegistry, isA1, new RecentNodes(), null)
        {
        }

        private AstFactory(FunctionRegistry functionRegistry, bool isA1, RecentNodes recent, Point? origin)
        {
            _functionRegistry = functionRegistry;
            _isA1 = isA1;
            _recent = recent;
            _origin = origin;
        }

        /// <summary>
        /// This factory of R1C1 trees, for the A1 text of the cell at <paramref name="origin"/>.
        /// </summary>
        internal AstFactory RelativeTo(Point origin) => new(_functionRegistry, _isA1, _recent, origin);

        private ReferenceArea InTree(ReferenceArea reference)
            => _origin is { } origin
                ? new ReferenceArea(
                    reference.First.ToR1C1(origin.Row, origin.Column),
                    reference.Second.ToR1C1(origin.Row, origin.Column))
                : reference;

        public ScalarValue LogicalValue(string context, SymbolRange range, bool value) => value;

        public ScalarValue NumberValue(string context, SymbolRange range, double value) =>
            LiteralNumber(context, range, value);

        public ScalarValue TextValue(string context, SymbolRange range, string text) => text;

        public ScalarValue ErrorValue(string context, SymbolRange range, ReadOnlySpan<char> error)
        {
            return GetErrorValue(error);
        }

        public ValueNode ArrayNode(string context, SymbolRange range, int rows, int columns,
            IReadOnlyList<ScalarValue> elements)
        {
            var array = new LiteralArray(rows, columns, elements);
            return new ArrayNode(array);
        }

        public ValueNode BlankNode(string context, SymbolRange range)
        {
            return RecentNodes.Blank;
        }

        public ValueNode LogicalNode(string context, SymbolRange range, bool value)
        {
            return value ? RecentNodes.True : RecentNodes.False;
        }

        public ValueNode ErrorNode(string context, SymbolRange range, ReadOnlySpan<char> error)
        {
            return new ScalarNode(GetErrorValue(error));
        }

        public ValueNode SheetErrorNode(string context, SymbolRange range, int? workbookIndex, string sheet,
            ReadOnlySpan<char> error)
        {
            // The sheet only matters to a rename; Sheet1!#REF! evaluates to #REF! all the same.
            return new ScalarNode(GetErrorValue(error));
        }

        public ValueNode NumberNode(string context, SymbolRange range, double value)
        {
            return _recent.Number(LiteralNumber(context, range, value));
        }

        public ValueNode TextNode(string context, SymbolRange range, string text)
        {
            return new ScalarNode(text);
        }

        public ValueNode Reference(string context, SymbolRange range, ReferenceArea reference)
        {
            return _recent.Reference(null, InTree(reference), _isA1, IsArea(context, range));
        }

        public ValueNode SheetReference(string context, SymbolRange range, string sheet, ReferenceArea reference)
        {
            return _recent.Reference(sheet, InTree(reference), _isA1, IsArea(context, range));
        }

        /// <summary>
        /// Whether the text of a reference has two corners, after the sheet or sheets it names.
        /// </summary>
        private static bool IsArea(string context, SymbolRange range)
        {
            var text = context.AsSpan(range.Start, range.Length);
            return text[(text.LastIndexOf('!') + 1)..].Contains(':');
        }

        public ValueNode BangReference(string context, SymbolRange range, ReferenceArea reference)
        {
            // `!A1` means "on the sheet the formula is evaluated for", which is what a reference
            // without a sheet already gets: evaluation falls back to the context's sheet, and a
            // defined name is evaluated in the context of the cell that uses it.
            return new ReferenceNode(null, InTree(reference), _isA1, IsArea(context, range));
        }

        public ValueNode Reference3D(string context, SymbolRange range, string firstSheet, string lastSheet,
            ReferenceArea reference)
        {
            var prefixNode = new PrefixNode(null, null, firstSheet, lastSheet);
            return new ReferenceNode(prefixNode, InTree(reference), _isA1, IsArea(context, range));
        }

        public ValueNode ExternalSheetReference(string context, SymbolRange range, int workbookIndex, string sheet,
            ReferenceArea reference)
        {
            var fileNode = new FileNode(workbookIndex);
            var prefixNode = new PrefixNode(fileNode, sheet, null, null);
            return new ReferenceNode(prefixNode, InTree(reference), _isA1, IsArea(context, range));
        }

        public ValueNode ExternalReference3D(string context, SymbolRange range, int workbookIndex, string firstSheet,
            string lastSheet, ReferenceArea reference)
        {
            var fileNode = new FileNode(workbookIndex);
            var prefixNode = new PrefixNode(fileNode, null, firstSheet, lastSheet);
            return new ReferenceNode(prefixNode, InTree(reference), _isA1, IsArea(context, range));
        }

        public ValueNode Function(string context, SymbolRange range, ReadOnlySpan<char> functionName,
            IReadOnlyList<ValueNode> arguments)
        {
            return IsImplicitIntersection(functionName, arguments.Count)
                ? new UnaryNode(UnaryOp.ImplicitIntersection, arguments[0])
                : GetFunctionNode(null, _functionRegistry.GetName(functionName), arguments);
        }

        public ValueNode Function(string context, SymbolRange range, string sheetName, ReadOnlySpan<char> functionName,
            IReadOnlyList<ValueNode> args)
        {
            var prefixNode = new PrefixNode(null, sheetName, null, null);
            return GetFunctionNode(prefixNode, _functionRegistry.GetName(functionName), args);
        }

        public ValueNode ExternalFunction(string context, SymbolRange range, int workbookIndex, string sheetName,
            ReadOnlySpan<char> functionName, IReadOnlyList<ValueNode> arguments)
        {
            var prefixNode = new PrefixNode(new FileNode(workbookIndex), sheetName, null, null);
            return GetFunctionNode(prefixNode, _functionRegistry.GetName(functionName), arguments);
        }

        public ValueNode ExternalFunction(string context, SymbolRange range, int workbookIndex, ReadOnlySpan<char> functionName,
            IReadOnlyList<ValueNode> arguments)
        {
            var prefixNode = new PrefixNode(new FileNode(workbookIndex), null, null, null);
            return GetFunctionNode(prefixNode, _functionRegistry.GetName(functionName), arguments);
        }

        public ValueNode CellFunction(string context, SymbolRange range, RowCol cell,
            IReadOnlyList<ValueNode> arguments)
        {
            // R1C1 text is parsed only to evaluate a shared formula from one tree for all its cells
            // (#686). A cell called as a function is #REF! in the tree, but the A1 text of each cell
            // names a different cell, and the one named LOG10 is that function. So the text is refused,
            // and each cell reads its own A1 text, as A1Template does for the same reason.
            if (!_isA1)
                throw new ExpressionParseException("A cell called as a function in R1C1 text reads differently in each cell.");

            // Grammar technically allows evaluating a function from a different cell. The intended
            // usage is likely for lambda functions. Excel (as of 2022) doesn't do that, so use preference
            // as LOG10. Parser doesn't know about names of functions, so names such as LOG10 will always end up
            // here.
            var functionName = context.Substring(range.Start, context.IndexOf('(', range.Start) - range.Start);
            if (_functionRegistry.TryGetFunc(functionName, out _, out _))
                return new FunctionNode(functionName, arguments);

            // Nonexistent function is evaluated to #NAME?, but cell function should be evaluated to #REF!
            return new ScalarNode(XLError.CellReference);
        }

        public ValueNode StructureReference(string context, SymbolRange range, StructuredReferenceArea area,
            string? firstColumn, string? lastColumn)
        {
            return new StructuredReferenceNode(null, null, area, firstColumn, lastColumn);
        }

        public ValueNode StructureReference(string context, SymbolRange range, string table, StructuredReferenceArea area,
            string? firstColumn, string? lastColumn)
        {
            return new StructuredReferenceNode(null, table, area, firstColumn, lastColumn);
        }

        public ValueNode ExternalStructureReference(string context, SymbolRange range, int workbookIndex, string table,
            StructuredReferenceArea area, string? firstColumn, string? lastColumn)
        {
            return new StructuredReferenceNode(new PrefixNode(new FileNode(workbookIndex), null, null, null), table,
                area, firstColumn, lastColumn);
        }

        public ValueNode Name(string context, SymbolRange range, string name)
        {
            return new NameNode(null, name);
        }

        public ValueNode SheetName(string context, SymbolRange range, string sheet, string name)
        {
            var prefixNode = new PrefixNode(null, sheet, null, null);
            return new NameNode(prefixNode, name);
        }

        public ValueNode BangName(string context, SymbolRange range, string name)
        {
            // `!Total` means the name as seen from the sheet the formula is evaluated for: that
            // sheet's own `Total` if it has one, otherwise the workbook's. A name without a prefix
            // already resolves that way, against the sheet of the cell using the defined name.
            return new NameNode(null, name);
        }

        public ValueNode ExternalName(string context, SymbolRange range, int workbookIndex, string name)
        {
            var prefixNode = new PrefixNode(new FileNode(workbookIndex), null, null, null);
            return new NameNode(prefixNode, name);
        }

        public ValueNode ExpressionCall(string context, SymbolRange range, ValueNode target,
            IReadOnlyList<ValueNode> arguments)
        {
            // A call of the value of an expression, such as LAMBDA(x,x*2)(3). Before parser 5.1.0 such
            // text did not parse at all.
            return new CallNode(target, arguments);
        }

        public ValueNode ExternalSheetName(string context, SymbolRange range, int workbookIndex, string sheet, string name)
        {
            var prefixNode = new PrefixNode(new FileNode(workbookIndex), sheet, null, null);
            return new NameNode(prefixNode, name);
        }

        public ValueNode ExternalDynamicDataExchange(string context, SymbolRange range, int workbookIndex, string item)
        {
            return new NotSupportedNode("dynamic data exchange");
        }

        public ValueNode DynamicDataExchange(string context, SymbolRange range, string application, string topic,
            string item)
        {
            return new NotSupportedNode("dynamic data exchange");
        }

        public ValueNode BinaryNode(string context, SymbolRange range, BinaryOperation operation, ValueNode leftNode,
            ValueNode rightNode)
        {
            return new BinaryNode(ToBinaryOp(operation), leftNode, rightNode);
        }

        public ValueNode Unary(string context, SymbolRange range, UnaryOperation operation, ValueNode node)
        {
            return new UnaryNode(ToUnaryOp(operation), node);
        }

        public ValueNode Nested(string context, SymbolRange range, ValueNode node)
        {
            return node switch
            {
                BinaryNode binary => new BinaryNode(binary.Operation, binary.LeftExpression, binary.RightExpression) { IsParenthesized = true },
                FunctionNode call => new FunctionNode(call.Prefix, call.Name, call.Parameters) { IsParenthesized = true },
                _ => node,
            };
        }

        private FunctionNode GetFunctionNode(PrefixNode? prefixNode, string functionName,
            IReadOnlyList<ValueNode> argumentNodes)
        {
            // Even if we haven't found anything, don't crash. Missing function will be evaluated to `#NAME?`
            return ResolveFunction(_functionRegistry, ref functionName, argumentNodes.Count)
                ? new FunctionNode(prefixNode, functionName, argumentNodes)
                : new FunctionNode(functionName, argumentNodes);
        }

        private static XLError GetErrorValue(ReadOnlySpan<char> error) => XLErrorParser.ParseFormulaError(error);
    }
}
