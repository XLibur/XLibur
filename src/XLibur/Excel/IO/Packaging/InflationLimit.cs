using System;
using System.IO;
using System.IO.Compression;

namespace XLibur.Excel.IO.Packaging;

/// <summary>
/// Refuses a package whose entries hold more than <see cref="LoadOptions.MaxUncompressedSize"/>
/// bytes once inflated, before anything inflates them.
/// </summary>
/// <remarks>
/// The sizes are those the archive's central directory declares. They bound what an open can
/// inflate: the zip reader stops an entry at its declared size, however much more its compressed
/// data would give. Every entry counts, whether or not a part relates to it, because a part can be
/// read more than once and a package opened through the SDK reads its parts ahead of any reader.
/// </remarks>
internal static class InflationLimit
{
    /// <param name="package">The package, at any position. Read from and put back where it was.</param>
    /// <param name="maxBytes">The most the entries may hold together.</param>
    internal static void Check(Stream package, long maxBytes)
    {
        var position = package.Position;
        try
        {
            using var archive = new ZipArchive(package, ZipArchiveMode.Read, leaveOpen: true);
            var exceeded = false;
            long total = 0;
            ZipArchiveEntry? largest = null;
            foreach (var entry in archive.Entries)
            {
                if (largest is null || entry.Length > largest.Length)
                    largest = entry;

                // Compared before it is added, so a declared size near long.MaxValue cannot wrap the sum.
                exceeded |= entry.Length > maxBytes - total;
                if (!exceeded)
                    total += entry.Length;
            }

            if (exceeded)
                throw PartStructureException.PackageTooLarge(maxBytes, largest!.FullName, largest.Length);
        }
        catch (Exception e) when (e is InvalidDataException or IOException or ArgumentException or NotSupportedException)
        {
            // Not an archive this can read: the open says what it is.
        }
        finally
        {
            package.Position = position;
        }
    }
}
