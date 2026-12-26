using System;
using XLibur.Excel.Coordinates;

namespace XLibur.Excel.CalcEngine.Functions;

/// <summary>
/// The value an exact lookup looks for: the exact <c>VLOOKUP</c> and <c>HLOOKUP</c>, and
/// <c>MATCH</c> with match type 0. A lookup reads every cell up to its match on every call, so
/// <see cref="FindFirst"/> takes a cell of a reference from the value slice in place, without
/// building a value for it (#1485).
/// </summary>
internal readonly struct ExactMatch
{
    private readonly Kind _kind;
    private readonly double _number;
    private readonly bool _logical;
    private readonly string? _text;
    private readonly Wildcard _pattern;

    private ExactMatch(Kind kind, double number = 0, bool logical = false, string? text = null)
    {
        _kind = kind;
        _number = number;
        _logical = logical;
        _text = text;
        _pattern = kind == Kind.Pattern ? new Wildcard(text!) : default;
    }

    /// <summary>
    /// The exact <c>VLOOKUP</c> and <c>HLOOKUP</c>: a value equal to the lookup value, which is a
    /// number, a text or a logical, with text compared case-insensitively. A text with wildcard
    /// syntax matches a text as a wildcard.
    /// </summary>
    internal static ExactMatch ForTable(ScalarValue lookupValue, bool isWildcard)
    {
        if (lookupValue.TryPickText(out var text, out _))
            return new ExactMatch(isWildcard ? Kind.Pattern : Kind.Text, text: text);

        return lookupValue.IsLogical
            ? new ExactMatch(Kind.Logical, logical: lookupValue.GetLogical())
            : new ExactMatch(Kind.Number, number: lookupValue.GetNumber());
    }

    /// <summary>
    /// <c>MATCH</c> with match type 0, when the <paramref name="criteria"/> of its target is the
    /// target itself: a number, a logical, or a text with no comparison operator that does not
    /// parse to another type. Such a target matches a value of its type equal to it, and a text
    /// target always matches as a wildcard. Otherwise false, and only the criteria can match.
    /// </summary>
    internal static bool TryForMatch(ScalarValue target, Criteria criteria, out ExactMatch match)
    {
        match = default;
        if (!criteria.TryGetPlainOperand(out var operand) || !operand.HaveSameType(target))
            return false;

        if (target.TryPickText(out var text, out _))
            match = new ExactMatch(Kind.Pattern, text: text);
        else if (target.IsLogical)
            match = new ExactMatch(Kind.Logical, logical: target.GetLogical());
        else if (target.IsNumber)
            match = new ExactMatch(Kind.Number, number: target.GetNumber());
        else
            return false;

        return true;
    }

    /// <summary>
    /// The index of the first element of the first row (<paramref name="horizontal"/>) or the first
    /// column of <paramref name="array"/> that matches, or -1.
    /// </summary>
    internal int FindFirst(Array array, bool horizontal)
    {
        var length = horizontal ? array.Width : array.Height;
        if (array is ReferenceArray reference)
            return FindFirstCell(reference, horizontal, length);

        for (var index = 0; index < length; index++)
        {
            if (Matches(horizontal ? array[0, index] : array[index, 0]))
                return index;
        }

        return -1;
    }

    private int FindFirstCell(ReferenceArray reference, bool horizontal, int length)
    {
        if (horizontal || reference.ColumnIndexes is not { } indexes || !reference.TryGetStoredCells(out var cells, out var origin))
            return SearchCells(reference, horizontal, length);

        var column = new Area(origin, new Point(origin.Row + length - 1, origin.Column));
        if (TryFindIndexed(indexes, cells, column, reference.DateSystem, out var indexed))
            return indexed;

        var found = SearchCells(reference, horizontal, length);
        indexes.RecordSearch(cells, column, found < 0 ? length : found + 1);
        return found;
    }

    private bool TryFindIndexed(ColumnIndexCache indexes, XLCellsCollection cells, Area column, DateSystem dateSystem, out int index)
    {
        index = -1;
        return _kind switch
        {
            Kind.Number => indexes.TryFindNumber(cells, column, dateSystem, _number, out index),
            Kind.Text => indexes.TryFindText(cells, column, dateSystem, _text!, out index),

            // A pattern without wildcard syntax matches the text equal to it.
            Kind.Pattern when _text!.Length <= Wildcard.MaxLength && !_text.AsSpan().ContainsAny('*', '?', '~')
                => indexes.TryFindText(cells, column, dateSystem, _text, out index),
            _ => false,
        };
    }

    private int SearchCells(ReferenceArray reference, bool horizontal, int length)
    {
        var hasStoredCells = reference.TryGetStoredCells(out var cells, out var origin);
        var formulas = cells?.FormulaSlice;
        var values = cells?.ValueSlice;
        var dateSystem = reference.DateSystem;
        for (var index = 0; index < length; index++)
        {
            var (y, x) = horizontal ? (0, index) : (index, 0);
            var point = new Point(origin.Row + y, origin.Column + x);
            if (hasStoredCells && formulas!.Get(point) is null)
            {
                if (MatchesStored(values!, point, dateSystem))
                    return index;

                continue;
            }

            if (Matches(reference[y, x]))
                return index;

            // Reading a formula can calculate it, and a calculated spill makes the stored values of
            // its footprint stale, so check the spills again.
            hasStoredCells = hasStoredCells && reference.TryGetStoredCells(out _, out _);
        }

        return -1;
    }

    private bool MatchesStored(ValueSlice values, Point point, DateSystem dateSystem)
    {
        return _kind switch
        {
            Kind.Number => values.TryGetFormulaNumber(point, dateSystem, out var number) && number.CompareTo(_number) == 0,
            Kind.Text => values.TryGetFormulaText(point, out var text) && string.Equals(text, _text, StringComparison.OrdinalIgnoreCase),
            Kind.Pattern => values.TryGetFormulaText(point, out var text) && _pattern.Matches(text),
            _ => Matches(values.GetFormulaValue(point, dateSystem)),
        };
    }

    private bool Matches(ScalarValue value)
    {
        return _kind switch
        {
            Kind.Number => value.IsNumber && value.GetNumber().CompareTo(_number) == 0,
            Kind.Text => value.TryPickText(out var text, out _) && string.Equals(text, _text, StringComparison.OrdinalIgnoreCase),
            Kind.Pattern => value.TryPickText(out var text, out _) && _pattern.Matches(text),
            _ => value.IsLogical && value.GetLogical() == _logical,
        };
    }

    private enum Kind
    {
        Number,
        Logical,

        /// <summary>A text equal to the target, case-insensitively.</summary>
        Text,

        /// <summary>A text the target matches as a wildcard.</summary>
        Pattern,
    }
}
