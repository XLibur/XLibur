using System;
using System.Buffers.Binary;

namespace XLibur.Excel.IO.Packaging;

/// <summary>
/// The CRC-32 a zip entry carries, computed a block at a time so the blocks of a part can be
/// hashed on different threads and their checksums joined afterwards.
/// </summary>
internal static class ZipCrc32
{
    private const uint Polynomial = 0xEDB88320u;

    private const int Slices = 8;

    private static readonly uint[] Table = BuildTable();

    internal static uint Compute(ReadOnlySpan<byte> data) => Append(0, data);

    /// <summary>The checksum of the bytes <paramref name="crc"/> covers, followed by <paramref name="data"/>.</summary>
    internal static uint Append(uint crc, ReadOnlySpan<byte> data)
    {
        var table = Table;
        crc = ~crc;
        while (data.Length >= Slices)
        {
            var low = BinaryPrimitives.ReadUInt32LittleEndian(data) ^ crc;
            var high = BinaryPrimitives.ReadUInt32LittleEndian(data[4..]);
            crc = table[7 * 256 + (int)(low & 0xFF)]
                  ^ table[6 * 256 + (int)((low >> 8) & 0xFF)]
                  ^ table[5 * 256 + (int)((low >> 16) & 0xFF)]
                  ^ table[4 * 256 + (int)(low >> 24)]
                  ^ table[3 * 256 + (int)(high & 0xFF)]
                  ^ table[2 * 256 + (int)((high >> 8) & 0xFF)]
                  ^ table[256 + (int)((high >> 16) & 0xFF)]
                  ^ table[(int)(high >> 24)];
            data = data[Slices..];
        }

        foreach (var value in data)
            crc = table[(int)((crc ^ value) & 0xFF)] ^ (crc >> 8);

        return ~crc;
    }

    /// <summary>
    /// The checksum of two runs of bytes joined, from the checksum of each and the length of the
    /// second: zlib's <c>crc32_combine</c>.
    /// </summary>
    internal static uint Combine(uint first, uint second, long secondLength)
    {
        if (secondLength <= 0)
            return first;

        // Each matrix advances a checksum over a run of zero bits; squaring one doubles the run.
        Span<uint> even = stackalloc uint[32];
        Span<uint> odd = stackalloc uint[32];
        odd[0] = Polynomial;
        var row = 1u;
        for (var bit = 1; bit < 32; bit++)
        {
            odd[bit] = row;
            row <<= 1;
        }

        Square(even, odd);
        Square(odd, even);

        var remaining = secondLength;
        while (true)
        {
            Square(even, odd);
            if ((remaining & 1) != 0)
                first = Multiply(even, first);

            remaining >>= 1;
            if (remaining == 0)
                break;

            Square(odd, even);
            if ((remaining & 1) != 0)
                first = Multiply(odd, first);

            remaining >>= 1;
            if (remaining == 0)
                break;
        }

        return first ^ second;
    }

    private static uint Multiply(ReadOnlySpan<uint> matrix, uint vector)
    {
        var sum = 0u;
        for (var bit = 0; vector != 0; vector >>= 1, bit++)
        {
            if ((vector & 1) != 0)
                sum ^= matrix[bit];
        }

        return sum;
    }

    private static void Square(Span<uint> square, ReadOnlySpan<uint> matrix)
    {
        for (var bit = 0; bit < 32; bit++)
            square[bit] = Multiply(matrix, matrix[bit]);
    }

    private static uint[] BuildTable()
    {
        var table = new uint[Slices * 256];
        for (var value = 0u; value < 256; value++)
        {
            var crc = value;
            for (var bit = 0; bit < 8; bit++)
                crc = (crc & 1) != 0 ? Polynomial ^ (crc >> 1) : crc >> 1;

            table[value] = crc;
        }

        for (var value = 0; value < 256; value++)
        {
            var crc = table[value];
            for (var slice = 1; slice < Slices; slice++)
            {
                crc = table[crc & 0xFF] ^ (crc >> 8);
                table[slice * 256 + value] = crc;
            }
        }

        return table;
    }
}
