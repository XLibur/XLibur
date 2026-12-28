using System;
using System.Diagnostics.CodeAnalysis;
using System.Threading;
using XLibur.Excel.Coordinates;
using XLibur.Parser;

namespace XLibur.Excel.CalcEngine;

/// <summary>
/// The formulas an engine read last, so that a formula filled down a column, which has other A1 text in
/// each cell, is parsed once for all its cells (#1558).
/// </summary>
/// <remarks>
/// <para>
/// A file that Excel saved says which cells hold one shared formula, and the loader gives those cells a
/// <see cref="SharedFormulaGroup"/>. Many other writers store the whole text in every cell, and a row
/// inserted above gives each cell new text. Those cells have no group, and this finds one for them. It
/// compares a key of each formula, its text with each reference written as its offset from the cell
/// (<see cref="FormulaKey"/>), which costs about a fifth of a parse to a tree.
/// </para>
/// <para>
/// The first two cells of a formula get no group, and read their own A1 text as before. The third makes
/// the group. A tree for a group costs more than one for a cell, so two cells would lose by sharing it.
/// </para>
/// <para>
/// A formula that finds no group has paid for its key and gains nothing. So when few formulas of a
/// <see cref="Window"/> find one, the next formulas are not looked up, and more of them each time that
/// happens.
/// </para>
/// <para>
/// There is a fixed number of slots, two for each hash, and a new formula takes the slot of the one that
/// was read less recently. So this never grows with the workbook. One slot would not do: cells are read
/// row by row, and two columns with the same hash would take it from each other in every row.
/// </para>
/// </remarks>
internal sealed class FilledDownFormulas
{
    private const int SlotBits = 9;
    private const int SlotCount = 1 << SlotBits;

    /// <summary>
    /// The longest formula that gets a key. It limits what the slots can hold, and few formulas are longer.
    /// </summary>
    private const int MaxFormulaLength = 1024;

    /// <summary>The number of lookups after which it is decided whether they were worth their cost.</summary>
    private const int Window = 1024;

    /// <summary>The fewest groups that a window must find. A key costs about a third of what a group saves.</summary>
    private const int EnoughFound = Window / 3;

    /// <summary>The number of formulas to skip after the first window that found few groups.</summary>
    private const int MinSkip = 4 * Window;

    /// <summary>The most formulas to skip before the next window.</summary>
    private const int MaxSkip = 32 * Window;

    private int _lookups;
    private int _found;
    private int _toSkip;
    private int _lastSkip;

    private Slot[]? _slots;
    private char[] _key = [];

    /// <summary>1 while a thread is in <see cref="TryFind"/>. Another thread then finds nothing, and parses.</summary>
    private int _busy;

    /// <summary>
    /// Find the group of the formula <paramref name="a1"/> in the cell at <paramref name="point"/>.
    /// </summary>
    /// <param name="a1">The text of a formula of one cell. An array formula has no group.</param>
    /// <param name="point">The cell the formula is in.</param>
    /// <param name="group">The group, which all cells with the same formula get.</param>
    /// <returns><c>false</c> when fewer than two other cells with the formula were seen of late.</returns>
    internal bool TryFind(string a1, Point point, [NotNullWhen(true)] out SharedFormulaGroup? group)
    {
        group = null;

        // Two threads can both count one formula, which only moves the next window.
        if (_toSkip > 0)
        {
            _toSkip--;
            return false;
        }

        if (a1.Length > MaxFormulaLength || Interlocked.Exchange(ref _busy, 1) != 0)
            return false;

        try
        {
            group = Find(a1, point);
            CountLookup(group is not null);
            return group is not null;
        }
        finally
        {
            Volatile.Write(ref _busy, 0);
        }
    }

    private void CountLookup(bool found)
    {
        if (found)
            _found++;

        if (++_lookups < Window)
            return;

        _lastSkip = _found >= EnoughFound ? 0 : Math.Clamp(_lastSkip * 2, MinSkip, MaxSkip);
        _toSkip = _lastSkip;
        _lookups = 0;
        _found = 0;
    }

    private SharedFormulaGroup? Find(string a1, Point point)
    {
        // The parser gets a text in which some characters are hidden, and the key would not tell the
        // hidden one from the same character in another formula.
        if (!FormulaText.IsParsedAsWritten(a1))
            return null;

        var maxLength = FormulaKey.GetMaxLength(a1.Length);
        if (_key.Length < maxLength)
            _key = new char[Math.Max(maxLength, 256)];

        if (!FormulaKey.TryWriteA1(a1, point.Row, point.Column, _key, out var length))
            return null;

        var key = _key.AsSpan(0, length);
        var hash = string.GetHashCode(key);
        var slots = _slots ??= new Slot[SlotCount];
        var index = (int)((uint)hash >> (32 - SlotBits)) & ~1;
        ref var recent = ref slots[index];
        ref var older = ref slots[index + 1];
        if (!recent.Holds(key, hash))
        {
            (recent, older) = (older, recent);
            if (!recent.Holds(key, hash))
            {
                recent.Take(key, hash);
                return null;
            }
        }

        if (recent.Group is null && recent.IsSeenTwice)
            recent.Group = SharedFormulaGroup.OfFilledDown(a1, point);

        recent.IsSeenTwice = true;
        return recent.Group;
    }

    private struct Slot
    {
        private char[]? _key;
        private int _length;
        private int _hash;

        /// <summary>Whether a second cell with the formula has been seen.</summary>
        internal bool IsSeenTwice { get; set; }

        /// <summary>The group, or <c>null</c> until the third cell with the formula.</summary>
        internal SharedFormulaGroup? Group { get; set; }

        internal readonly bool Holds(ReadOnlySpan<char> key, int hash)
            => _hash == hash && _key is not null && key.SequenceEqual(_key.AsSpan(0, _length));

        internal void Take(ReadOnlySpan<char> key, int hash)
        {
            if (_key is null || _key.Length < key.Length)
                _key = new char[key.Length];

            key.CopyTo(_key);
            _length = key.Length;
            _hash = hash;
            IsSeenTwice = false;
            Group = null;
        }
    }
}
