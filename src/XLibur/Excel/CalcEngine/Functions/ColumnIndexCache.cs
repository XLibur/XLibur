using System;
using System.Collections.Generic;
using System.Text;
using XLibur.Excel.Coordinates;

namespace XLibur.Excel.CalcEngine.Functions;

/// <summary>
/// The first row of each text and each number of the columns that exact lookups search during one
/// recalculation. A lookup on every row of a sheet searches the same column again and again, and each
/// search reads every cell up to its match.
/// </summary>
/// <remarks>
/// A column is indexed only once the searches of it have read several times its length, so a column
/// searched a few times costs nothing more. A write to the sheet, or a formula set in it, makes its
/// indexes and counts out of date. A column that holds a formula is never indexed, because reading
/// the formula can calculate it.
/// </remarks>
internal sealed class ColumnIndexCache
{
    /// <summary>The number of columns kept. The oldest one gives way to a new one.</summary>
    private const int MaxColumns = 16;

    /// <summary>
    /// Adding a cell to an index costs about as much as this many cells of a search.
    /// </summary>
    private const int SearchedLengthsBeforeIndexing = 8;

    /// <summary>The one character that is not ASCII and has an ASCII upper case, which is <c>S</c>.</summary>
    private const char LongS = '\u017F';

    private readonly List<Column> _columns = new(MaxColumns);

    private int _oldest;

    /// <summary>
    /// Finds the first cell of a column that holds <paramref name="text"/>, without regard to case.
    /// </summary>
    /// <returns><c>false</c> if the column has no index, and has to be searched.</returns>
    internal bool TryFindText(XLCellsCollection cells, Area area, DateSystem dateSystem, string text, out int index)
    {
        // A wildcard search compares one upper-case character at a time, and the index whole texts. The
        // two agree when the lookup text is ASCII and the column holds no LongS.
        if (Ascii.IsValid(text) && GetIndexed(cells, area, dateSystem) is { } column)
        {
            index = column.Texts!.GetValueOrDefault(text, -1);
            return true;
        }

        index = -1;
        return false;
    }

    /// <summary>
    /// Finds the first cell of a column that holds <paramref name="number"/>.
    /// </summary>
    /// <returns><c>false</c> if the column has no index, and has to be searched.</returns>
    internal bool TryFindNumber(XLCellsCollection cells, Area area, DateSystem dateSystem, double number, out int index)
    {
        if (GetIndexed(cells, area, dateSystem) is { } column)
        {
            index = column.Numbers!.GetValueOrDefault(number, -1);
            return true;
        }

        index = -1;
        return false;
    }

    /// <summary>
    /// Counts the cells a search of a column without an index has read.
    /// </summary>
    internal void RecordSearch(XLCellsCollection cells, Area area, int cellsRead)
    {
        if (Find(cells, area) is { } column)
            column.CellsRead += cellsRead;
    }

    private Column? GetIndexed(XLCellsCollection cells, Area area, DateSystem dateSystem)
    {
        var valueVersion = cells.ValueSlice.Version;
        var formulaVersion = cells.FormulaSlice.Version;
        var column = Find(cells, area);
        if (column is null)
        {
            column = new Column(cells, area);
            if (_columns.Count < MaxColumns)
                _columns.Add(column);
            else
                _columns[_oldest++ % MaxColumns] = column;
        }

        if (column.ValueVersion != valueVersion || column.FormulaVersion != formulaVersion)
            column.StartAgain(valueVersion, formulaVersion);

        if (column.Texts is null && !column.CannotBeIndexed
            && column.CellsRead > (long)SearchedLengthsBeforeIndexing * area.Height)
            column.Build(dateSystem);

        return column.Texts is null ? null : column;
    }

    private Column? Find(XLCellsCollection cells, Area area)
    {
        foreach (var column in _columns)
        {
            if (ReferenceEquals(column.Cells, cells) && column.Area == area)
                return column;
        }

        return null;
    }

    private sealed class Column(XLCellsCollection cells, Area area)
    {
        internal readonly XLCellsCollection Cells = cells;

        internal readonly Area Area = area;

        internal int ValueVersion;

        internal int FormulaVersion;

        internal long CellsRead;

        internal bool CannotBeIndexed;

        internal Dictionary<string, int>? Texts;

        internal Dictionary<double, int>? Numbers;

        internal void StartAgain(int valueVersion, int formulaVersion)
        {
            ValueVersion = valueVersion;
            FormulaVersion = formulaVersion;
            CellsRead = 0;
            CannotBeIndexed = false;
            Texts = null;
            Numbers = null;
        }

        internal void Build(DateSystem dateSystem)
        {
            using (var formulas = Cells.FormulaSlice.GetForwardEnumerator(Area))
            {
                if (formulas.MoveNext())
                {
                    CannotBeIndexed = true;
                    return;
                }
            }

            var values = Cells.ValueSlice;
            var texts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            var numbers = new Dictionary<double, int>();
            var top = Area.TopRow;
            using var used = values.GetForwardEnumerator(Area);
            while (used.MoveNext())
            {
                var point = used.Point;
                if (values.TryGetFormulaText(point, out var text))
                {
                    if (text.Contains(LongS))
                    {
                        CannotBeIndexed = true;
                        return;
                    }

                    texts.TryAdd(text, point.Row - top);
                }
                else if (values.TryGetFormulaNumber(point, dateSystem, out var number))
                    numbers.TryAdd(number, point.Row - top);
            }

            Texts = texts;
            Numbers = numbers;
        }
    }
}
