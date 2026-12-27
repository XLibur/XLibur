using System;
using XLibur.Parser;

namespace XLibur.Excel.CalcEngine;

/// <summary>
/// The number and reference nodes a parser made last. Formulas copied down a column repeat the same
/// constants and lookup tables, and the formulas of a row read the same cells, so they share one node
/// and the address it has resolved.
/// </summary>
/// <remarks>
/// A node can be shared because nothing a visitor sees of it changes. Threads that share a parser can
/// lose each other's writes to a slot, which costs one more node and nothing else.
/// </remarks>
internal sealed class RecentNodes
{
    internal static readonly ScalarNode Blank = new(ScalarValue.Blank);
    internal static readonly ScalarNode True = new(true);
    internal static readonly ScalarNode False = new(false);

    private const int SlotBits = 6;
    private const int Slots = 1 << SlotBits;

    private ReferenceNode?[]? _references;
    private ScalarNode?[]? _numbers;

    internal ScalarNode Number(double value)
    {
        // The bits, not the value: 0 and -0 are equal numbers.
        var bits = BitConverter.DoubleToInt64Bits(value);
        ref var slot = ref (_numbers ??= new ScalarNode?[Slots])[(int)((ulong)bits * 0x9E3779B97F4A7C15 >> (64 - SlotBits))];
        var recent = slot;
        if (recent is not null && recent.Value.TryPickNumber(out var number) && BitConverter.DoubleToInt64Bits(number) == bits)
            return recent;

        return slot = new ScalarNode(value);
    }

    /// <param name="sheet">The sheet the reference names, or <c>null</c> when it names none.</param>
    /// <param name="area">The area of the reference.</param>
    /// <param name="isA1">See <see cref="ReferenceNode.IsA1"/>.</param>
    /// <param name="isArea">See <see cref="ReferenceNode.IsArea"/>.</param>
    internal ReferenceNode Reference(string? sheet, ReferenceArea area, bool isA1, bool isArea)
    {
        ref var slot = ref (_references ??= new ReferenceNode?[Slots])[SlotOf(area)];
        var recent = slot;
        if (recent is not null && recent.ReferenceArea == area && recent.IsA1 == isA1 && recent.IsArea == isArea
            && recent.Prefix?.Sheet == sheet)
            return recent;

        var prefix = sheet is null ? null : new PrefixNode(null, sheet, null, null);
        return slot = new ReferenceNode(prefix, area, isA1, isArea);
    }

    /// <summary>The cells of a row that are near each other get different slots.</summary>
    private static int SlotOf(ReferenceArea area)
        => (area.First.RowValue + area.First.ColumnValue + 7 * (area.Second.RowValue - area.First.RowValue)
            + 13 * (area.Second.ColumnValue - area.First.ColumnValue)) & (Slots - 1);
}
