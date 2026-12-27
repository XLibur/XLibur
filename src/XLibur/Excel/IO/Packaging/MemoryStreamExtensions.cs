using System;
using System.IO;

namespace XLibur.Excel.IO.Packaging;

internal static class MemoryStreamExtensions
{
    /// <summary>
    /// Grows a caller's <see cref="MemoryStream"/> once to hold <paramref name="length"/> bytes. Written
    /// into as it is, it doubles its buffer from 256 bytes up to that size, and allocates about three
    /// times as much.
    /// </summary>
    internal static void Reserve(this MemoryStream memory, long length)
    {
        if (length <= memory.Capacity || length > int.MaxValue)
            return;

        try
        {
            memory.Capacity = (int)length;
        }
        catch (NotSupportedException)
        {
            // A stream over a fixed buffer cannot grow. The writes fail if the content does not fit.
        }
    }
}
