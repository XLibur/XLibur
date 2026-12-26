using System;

namespace XLibur.Excel.IO.Packaging;

/// <summary>
/// Joins the CRC-32 checksums of the blocks of a zip entry, so the blocks can be hashed on
/// different threads. <see cref="System.IO.Hashing.Crc32"/> computes them, and cannot join two.
/// </summary>
internal static class ZipCrc32
{
    private const uint Polynomial = 0xEDB88320u;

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
}
