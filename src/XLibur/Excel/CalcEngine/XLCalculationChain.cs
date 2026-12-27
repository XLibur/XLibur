using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using XLibur.Excel.Coordinates;

namespace XLibur.Excel.CalcEngine;

/// <summary>
/// <para>
/// A calculation chain of formulas. Contains all formulas in the workbook.
/// </para>
/// <para>
/// Calculation chain is an ordering of all cells that have value calculated
/// by a formula (note that one formula can determine value of multiple cells,
/// e.g. array). Formulas are calculated in specified order and if currently
/// processed formula needs data from a cell whose value is dirty (i.e. it
/// is determined by a not-yet-calculated formula), the current formula is
/// stopped and the required formula is placed before the current one and starts
/// to be processed. Once it is done, the original formula is starts to be processed
/// again. It might have encounter another not-yet-calculated formula or it
/// will finish and the calculation chain moves to the next one.
/// </para>
/// <para>
/// Chain can be traversed through <see cref="Current"/>, <see cref="MoveAhead"/>,
/// <see cref="MoveToCurrent"/> and <see cref="Reset"/>, but only one traversal
/// can go on at the same time due to shared info about cycle detection.
/// </para>
/// </summary>
internal sealed class XLCalculationChain
{
    /// <summary>
    /// No link: the head and tail of an empty chain, and the current link outside a traversal.
    /// </summary>
    private const int None = -1;

    /// <summary>
    /// <para>
    /// Doubly circular linked list containing all points with value
    /// calculated by a formula. The chain is "looped", so a link in it always
    /// has a previous and a next one. Links refer to each other by their index here,
    /// so a traversal that finds every formula in order never looks up a point.
    /// </para>
    /// <para>
    /// There is always exactly one loop, no cycles. The formulas might
    /// cause cycles due to dependencies, but that is manifested by
    /// constantly switching the links in a loop.</para>
    /// </summary>
    private Link[] _links = [];

    /// <summary>
    /// The number of slots of <see cref="_links"/> ever used, removed links included.
    /// </summary>
    private int _used;

    /// <summary>
    /// The first slot of <see cref="_links"/> freed by a removal, or <see cref="None"/>. A free slot
    /// holds the index of the next one in <see cref="Link.Next"/>.
    /// </summary>
    private int _free = None;

    /// <summary>
    /// The slot of each point in the chain. It is <c>null</c> until a point has to be found, because
    /// a chain whose formulas are already in calculation order never needs it.
    /// </summary>
    private Dictionary<SheetPoint, int>? _slots;

    private int _head = None;

    private int _tail = None;

    private int _current = None;

    /// <summary>
    /// 1 based position of <see cref="_current"/>, if there is a traversal
    /// in progress (0 otherwise).
    /// </summary>
    private int _currentPosition;

    /// <summary>
    /// The address of a current of the chain.
    /// </summary>
    internal SheetPoint Current => _current != None
        ? _links[_current].Point
        : throw new InvalidOperationException("Enumerator not at a link.");

    /// <summary>
    /// Is there a cycle in the chain? Detected when a link has appeared
    /// as a current more than once and the current hasn't moved in the
    /// meantime.
    /// </summary>
    internal bool IsCurrentInCycle { get; private set; }

    /// <summary>
    /// Create a new chain filled with all formulas from the workbook.
    /// </summary>
    internal static XLCalculationChain CreateFrom(XLWorkbook wb)
    {
        var formulas = 0;
        foreach (var sheet in wb.WorksheetsInternal)
            formulas += sheet.Internals.CellsCollection.FormulaSlice.UsedCount;

        var chain = new XLCalculationChain { _links = new Link[formulas] };
        foreach (var sheet in wb.WorksheetsInternal)
        {
            // A cell is met once, so its point needs no check for one already in the chain.
            var formulaSlice = sheet.Internals.CellsCollection.FormulaSlice;
            using var e = formulaSlice.GetForwardEnumerator(Area.Full);
            while (e.MoveNext())
                chain.Append(new SheetPoint(sheet.SheetId, e.Point));
        }

        return chain;
    }

    /// <summary>
    /// Append formula at the end of the chain.
    /// </summary>
    /// <exception cref="ArgumentException">If chain already contains the point.</exception>
    internal void AddLast(SheetPoint point)
    {
        var slots = GetSlots();
        ThrowIfInChain(slots, point);
        slots.Add(point, Append(point));
    }

    /// <summary>
    /// Add all cells from the area to the end of the chain.
    /// </summary>
    /// <exception cref="ArgumentException">If chain already contains a cell from the area.</exception>
    internal void AppendArea(uint sheetId, Area range)
    {
        for (var row = range.TopRow; row <= range.BottomRow; ++row)
        {
            for (var col = range.LeftColumn; col <= range.RightColumn; ++col)
            {
                AddLast(new SheetPoint(sheetId, new Point(row, col)));
            }
        }
    }

    private int Append(SheetPoint point)
    {
        var slot = TakeSlot(point, 0);
        if (_head == None)
        {
            _links[slot].Previous = _links[slot].Next = slot;
            _head = _tail = slot;
            return slot;
        }

        LinkAfter(_tail, slot);
        _tail = slot;
        return slot;
    }

    /// <summary>
    /// Put the link in <paramref name="slot"/> between <paramref name="anchor"/> and the one after it.
    /// Don't update head or tail.
    /// </summary>
    private void LinkAfter(int anchor, int slot)
    {
        var next = _links[anchor].Next;
        _links[slot].Previous = anchor;
        _links[slot].Next = next;
        _links[anchor].Next = slot;
        _links[next].Previous = slot;
    }

    /// <summary>
    /// Take the link in <paramref name="slot"/> out of the loop, which has at least one other link.
    /// </summary>
    private void Unlink(int slot)
    {
        ref readonly var link = ref _links[slot];
        if (slot == _head)
            _head = link.Next;

        if (slot == _tail)
            _tail = link.Previous;

        _links[link.Previous].Next = link.Next;
        _links[link.Next].Previous = link.Previous;
    }

    private int TakeSlot(SheetPoint point, int lastPosition)
    {
        int slot;
        if (_free != None)
        {
            slot = _free;
            _free = _links[slot].Next;
        }
        else
        {
            if (_used == _links.Length)
                System.Array.Resize(ref _links, Math.Max(16, _links.Length * 2));

            slot = _used++;
        }

        _links[slot] = new Link { Point = point, LastPosition = lastPosition };
        return slot;
    }

    private Dictionary<SheetPoint, int> GetSlots()
    {
        if (_slots is not null)
            return _slots;

        var slots = new Dictionary<SheetPoint, int>();
        if (_head != None)
        {
            slots.EnsureCapacity(_used);
            var slot = _head;
            do
            {
                slots.Add(_links[slot].Point, slot);
                slot = _links[slot].Next;
            } while (slot != _head);
        }

        return _slots = slots;
    }

    /// <summary>
    /// Checked before a link is made, so that a point the chain already has leaves it as it was.
    /// </summary>
    private static void ThrowIfInChain(Dictionary<SheetPoint, int> slots, SheetPoint point)
    {
        if (slots.ContainsKey(point))
            throw new ArgumentException($"Book point {point} is already in the chain.", nameof(point));
    }

    private int GetSlot(SheetPoint point)
        => GetSlots().TryGetValue(point, out var slot) ? slot : throw PointNotInChain(point);

    /// <summary>
    /// Add a link for <paramref name="point"/> after the link for
    /// <paramref name="anchor"/>.
    /// </summary>
    /// <param name="anchor">
    /// The anchor point after which will be the new point added.
    /// </param>
    /// <param name="point">Point to add to the chain.</param>
    /// <param name="lastPosition">The last position of the point in the chain.</param>
    internal void AddAfter(SheetPoint anchor, SheetPoint point, int lastPosition)
    {
        var anchorSlot = GetSlot(anchor);
        var slots = GetSlots();
        ThrowIfInChain(slots, point);
        var slot = TakeSlot(point, lastPosition);
        slots.Add(point, slot);
        LinkAfter(anchorSlot, slot);
        if (anchorSlot == _tail)
            _tail = slot;
    }

    /// <summary>
    /// Remove point from the chain.
    /// </summary>
    /// <param name="point">Link to remove.</param>
    /// <returns>Last position of the removed link.</returns>
    /// <exception cref="InvalidOperationException">Point is not a part of the chain.</exception>
    internal int Remove(SheetPoint point)
    {
        var slot = GetSlot(point);
        var lastPosition = _links[slot].LastPosition;

        // Point is in the chain and there is exactly one link -> clear all.
        if (_links[slot].Next == slot)
        {
            Clear();
            return lastPosition;
        }

        Unlink(slot);
        _links[slot] = new Link { Next = _free };
        _free = slot;
        _slots!.Remove(point);
        return lastPosition;
    }

    /// <summary>
    /// Clear whole chain.
    /// </summary>
    internal void Clear()
    {
        _links = [];
        _used = 0;
        _free = None;
        _slots = null;
        _head = _tail = _current = None;
    }

    /// <summary>
    /// Enumerate all links in the chain.
    /// </summary>
    internal IEnumerable<(SheetPoint Point, int LastPosition)> GetLinks()
    {
        if (_head == None)
            yield break;

        var slot = _head;
        do
        {
            yield return new ValueTuple<SheetPoint, int>(_links[slot].Point, _links[slot].LastPosition);
            slot = _links[slot].Next;
        } while (slot != _head);
    }

    internal void Reset()
    {
        // A traversal can end with the flag set, when it finds a cycle at its last link. Left set,
        // the next traversal takes its first link for part of a cycle.
        IsCurrentInCycle = false;

        if (_current == None)
            return;

        for (var slot = _current; _links[slot].LastPosition != 0; slot = _links[slot].Next)
            _links[slot].LastPosition = 0;

        _current = None;
        _currentPosition = 0;
    }

    /// <summary>
    /// Mark current link as complete and move ahead to the next link.
    /// </summary>
    /// <returns>
    /// <c>true</c> if the enumerator moved ahead, <c>false</c> if
    /// there are no more links and chain has looped completely.
    /// </returns>
    internal bool MoveAhead()
    {
        // First move
        if (_current == None)
        {
            var isChainEmpty = _head == None;
            if (isChainEmpty)
                return false;

            // A new traversal's first link has not been current yet, so it cannot be in a cycle.
            IsCurrentInCycle = false;
            _current = _head;
            _currentPosition = 1;
            return true;
        }

        // Subsequent move
        // Clear up the last position, the current point is being moved to done
        // and clearing will ensure next traversal won't be affected.
        ref var currentLink = ref _links[_current];
        currentLink.LastPosition = 0;

        var next = currentLink.Next;
        Debug.Assert(_links[next].Previous == _current);
        if (next == _head)
        {
            // Whole chain has been calculated.
            return false;
        }

        // Since we moved, the new last position is greater than all others
        // and thus can't be in the cycle.
        IsCurrentInCycle = false;
        _current = next;
        _currentPosition++;
        return true;
    }

    /// <summary>
    /// Move the <paramref name="pointToMove"/> before the current point
    /// as the new current to be calculated.
    /// </summary>
    /// <param name="pointToMove">
    /// The point of a chain to moved to the current. Should always be in
    /// the chain after the current.
    /// </param>
    internal void MoveToCurrent(SheetPoint pointToMove)
    {
        if (_current == None)
            throw new InvalidOperationException("Enumerator not at a link.");

        // If we are not moving anything, unlinking and linking doesn't
        // change chain, plus we avoid problems with moving in a
        // single/double link chain.
        var slot = GetSlot(pointToMove);
        if (slot == _current)
        {
            // But it basically means that currentPoint depends on pointToMove
            // thus cell depends on itself and that is a cycle.
            IsCurrentInCycle = true;
            return;
        }

        // The link keeps its slot, so the point is found where it was. If head is also current,
        // moving before the current means moving before head.
        Unlink(slot);
        LinkAfter(_links[_current].Previous, slot);
        if (_head == _current)
            _head = slot;

        _links[_current].LastPosition = _currentPosition;
        IsCurrentInCycle = _currentPosition == _links[slot].LastPosition;
        _current = slot;
    }

    private InvalidOperationException PointNotInChain(SheetPoint point)
    {
        var exception = new InvalidOperationException($"Book point {point} is not in the chain.");
        exception.Data.Add("Chain", string.Join(", ", GetLinks().Select(link => link.Point)));
        return exception;
    }

    private struct Link
    {
        internal SheetPoint Point;

        /// <summary>The slot of the link before this one in <see cref="_links"/>.</summary>
        internal int Previous;

        /// <summary>The slot of the link after this one in <see cref="_links"/>.</summary>
        internal int Next;

        /// <summary>
        /// <para>
        /// What was the 1-based position of the link in the chain the last
        /// time the link has been current. Only used when link is pushed
        /// to the back, otherwise it's <c>0</c>.
        /// </para>
        /// <para>
        /// The last position of a link is only updated when
        /// <list type="bullet">
        /// <item>
        /// Link is moved from current to the back - that means link
        /// will be moved to current again at some point in the future
        /// and if chain hasn't processed even one link in the meantime,
        /// there is a cycle.
        /// </item>
        /// <item>
        /// Link is marked as done and current moves past it. The last
        /// position should be cleared as not to confuse next traversal.
        /// </item>
        /// <item>
        /// Chain traversal is reset - links in front of current may still
        /// have set their last position, because other links have been
        /// moved to the current as a supporting links.
        /// </item>
        /// </list>
        /// </para>
        /// </summary>
        /// <remarks>Used for cycle detection.</remarks>
        internal int LastPosition;
    }
}
