using System;
using System.Buffers.Binary;
using System.Runtime.InteropServices;
using XLibur.Excel.Coordinates;

namespace XLibur.Excel.IO.Binary;

/// <summary>
/// Reads the fields of one record in order. A field past the end of the record is refused with a
/// <see cref="PartStructureException"/> that names the part.
/// </summary>
internal ref struct BinaryRecord(ReadOnlySpan<byte> data, string partName)
{
    private const uint NullLength = 0xFFFFFFFF;

    private ReadOnlySpan<byte> _rest = data;

    internal readonly int Remaining => _rest.Length;

    internal readonly string PartName => partName;

    internal byte Byte() => Bytes(1)[0];

    internal ushort UInt16() => BinaryPrimitives.ReadUInt16LittleEndian(Bytes(2));

    internal short Int16() => BinaryPrimitives.ReadInt16LittleEndian(Bytes(2));

    internal uint UInt32() => BinaryPrimitives.ReadUInt32LittleEndian(Bytes(4));

    internal int Int32() => BinaryPrimitives.ReadInt32LittleEndian(Bytes(4));

    internal double Double()
    {
        var value = BinaryPrimitives.ReadDoubleLittleEndian(Bytes(8));
        return double.IsFinite(value) ? value : throw Malformed("it holds a number that is not finite");
    }

    /// <summary>A GUID as the XML writes one, in braces.</summary>
    internal string Guid() => new System.Guid(Bytes(16)).ToString("B").ToUpperInvariant();

    internal bool Boolean32() => UInt32() != 0;

    /// <summary>An <c>RkNumber</c>: 30 bits of an integer or of a double, over 100 when a flag says so.</summary>
    internal double RkNumber()
    {
        var raw = Int32();
        var value = (raw & 2) != 0
            ? raw >> 2
            : BitConverter.Int64BitsToDouble((long)(raw & ~3) << 32);
        if (!double.IsFinite(value))
            throw Malformed("it holds a number that is not finite");

        return (raw & 1) != 0 ? value / 100 : value;
    }

    internal string Text() => NullableText() ?? throw Malformed("it has no text where the format requires one");

    internal string? NullableText()
    {
        var length = UInt32();
        return length == NullLength ? null : Characters(length);
    }

    internal string ShortText() => Characters(UInt16());

    internal ReadOnlySpan<byte> Bytes(uint count)
    {
        if (count > (uint)_rest.Length)
            throw Malformed("a record is shorter than its fields");

        var bytes = _rest[..(int)count];
        _rest = _rest[(int)count..];
        return bytes;
    }

    /// <summary>A range, <c>UncheckedRfX</c>: its first and last row, then its first and last column.</summary>
    internal Area Range()
    {
        var firstRow = UInt32();
        var lastRow = UInt32();
        var firstColumn = UInt32();
        var lastColumn = UInt32();
        if (firstRow > lastRow || firstColumn > lastColumn)
            throw Malformed("it holds a range that ends before it starts");

        return new Area(CellAt(firstRow, firstColumn), CellAt(lastRow, lastColumn));
    }

    /// <summary>The ranges of an <c>UncheckedSqRfX</c>.</summary>
    internal Area[] Ranges()
    {
        var ranges = new Area[Count(itemLength: 16)];
        for (var i = 0; i < ranges.Length; i++)
            ranges[i] = Range();

        return ranges;
    }

    /// <summary>A row and a column.</summary>
    internal Point Cell()
    {
        var row = UInt32();
        return CellAt(row, UInt32());
    }

    internal readonly Point CellAt(uint row, uint column) =>
        row < XLHelper.MaxRowNumber && column < XLHelper.MaxColumnNumber
            ? new Point((int)row + 1, (int)column + 1)
            : throw Malformed("it names a cell outside the sheet");

    /// <summary>A count of the items that follow, refused when the record cannot hold that many.</summary>
    internal int Count(int itemLength)
    {
        var count = UInt32();
        return count <= (uint)(_rest.Length / itemLength)
            ? (int)count
            : throw Malformed("a record is shorter than its fields");
    }

    internal readonly PartStructureException Malformed(string problem) =>
        PartStructureException.MalformedBinaryPart(partName, problem);

    private string Characters(uint length)
    {
        if (length > (uint)_rest.Length / 2)
            throw Malformed("a record is shorter than its fields");

        var bytes = Bytes(length * 2);
        if (BitConverter.IsLittleEndian)
            return new string(MemoryMarshal.Cast<byte, char>(bytes));

        var characters = new char[length];
        for (var i = 0; i < characters.Length; i++)
            characters[i] = (char)BinaryPrimitives.ReadUInt16LittleEndian(bytes[(i * 2)..]);

        return new string(characters);
    }
}
