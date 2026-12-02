using System.IO;
using System.IO.Compression;
using System.Xml;

namespace XLibur.Excel.IO.Packaging;

/// <summary>
/// Refuses a part whose elements nest deeper than <see cref="MaxDepth"/>, before a reader that
/// recurses once for each level sees it.
/// </summary>
/// <remarks>
/// The OpenXML SDK loads an element by recursion, and writes one the same way. A part nested a
/// few hundred levels deep overflows the stack there, which no caller can catch: the process
/// ends. A package is untrusted input, so every part is checked where its bytes are handed over.
/// <list type="bullet">
/// <item>A package XLibur opens to read: <see cref="DepthGuardedPackage"/>, from the moment the
/// package is given to the SDK.</item>
/// <item>The package a save edits: <see cref="XLZipPackagePart"/>.</item>
/// <item>A package the SDK opens itself, which gives no stream to check: <see cref="CheckArchive(Stream)"/>,
/// before it is opened.</item>
/// </list>
/// <para>
/// The check costs a pass over the part, so a reader that does not recurse may take a part
/// unchecked (<see cref="TakeUnchecked"/>). Markup such a reader cuts out of the part and hands
/// to the SDK is checked on the way: <see cref="CheckedMarkup"/>.
/// </para>
/// </remarks>
internal static class PartDepthGuard
{
    /// <summary>
    /// The deepest an element may sit, counting the root of the part as 1.
    /// </summary>
    /// <remarks>
    /// A thread with a 256 KB stack overflows at about 300 levels, and 128 use about a quarter of
    /// it. The deepest part in 1,462 real workbooks nests 16 levels.
    /// </remarks>
    internal const int MaxDepth = 128;

    /// <summary>
    /// The length in bytes of the shortest part that nests deeper than <see cref="MaxDepth"/>. A
    /// shorter part needs no check.
    /// </summary>
    /// <remarks>
    /// An element around another takes a start tag and an end tag, seven bytes at the least in any
    /// encoding (<c>&lt;a&gt;&lt;/a&gt;</c>), and the innermost takes four (<c>&lt;a/&gt;</c>). The
    /// package relationships and the core properties are usually shorter. A save that writes only
    /// the core properties reads both, and a reader over each added 12 KB to it.
    /// </remarks>
    internal const int ShortestDeepPart = (7 * MaxDepth) + 4;

    /// <summary>
    /// Reads <paramref name="xml"/> to its end and throws <see cref="PartStructureException"/> when
    /// an element sits deeper than <see cref="MaxDepth"/>.
    /// </summary>
    /// <remarks>
    /// Markup the reader refuses ends the check without an error. The reader is no stricter than
    /// the SDK's, so whoever reads the part next stops at the same place, with its own error, and
    /// everything up to there is checked. That is also what happens to a part that is not XML.
    /// </remarks>
    /// <param name="xml">The part, from its start. Left open.</param>
    /// <param name="partName">The part as the package names it, such as <c>/xl/styles.xml</c>.</param>
    internal static void Check(Stream xml, string partName)
    {
        using var reader = PartXmlReader.Create(xml);
        try
        {
            while (reader.Read())
            {
                if (IsTooDeep(reader))
                    throw PartStructureException.PartTooDeep(partName, MaxDepth);
            }
        }
        catch (XmlException)
        {
            // Not this check's error to report.
        }
    }

    /// <summary>Is the reader on an element deeper than <see cref="MaxDepth"/>?</summary>
    internal static bool IsTooDeep(XmlReader reader) =>
        reader.Depth >= MaxDepth && reader.NodeType == XmlNodeType.Element;

    /// <summary>
    /// Lets the reader of <paramref name="part"/> have the part without the check. Only for a
    /// reader that does not recurse, and that hands no markup of the part to one that does unless
    /// it is <see cref="CheckedMarkup"/>.
    /// </summary>
    /// <remarks>
    /// Called by the two readers that split a worksheet part around its cells
    /// (<see cref="WorksheetPartBuffer"/> and <see cref="PartWithoutSheetDataReader"/>) and by
    /// <see cref="SharedStringReader"/>. The cells and the shared strings are most of the bytes of
    /// a workbook: a check of every part, cells included, cost a load 47%, and a check of the
    /// shared strings 6%.
    /// </remarks>
    /// <param name="part">The stream of a part, not yet read from.</param>
    /// <returns><paramref name="part"/>.</returns>
    internal static Stream TakeUnchecked(Stream part)
    {
        (part as DepthCheckedStream)?.SkipCheck();
        return part;
    }

    /// <summary>
    /// Checks every entry of the zip archive in <paramref name="package"/>, and leaves the stream
    /// where it was. For a package the SDK is about to open itself.
    /// </summary>
    internal static void CheckArchive(Stream package)
    {
        // A stream that cannot seek was read to its end by the open that came before this one.
        if (!package.CanSeek)
            return;

        var position = package.Position;
        try
        {
            using var archive = new ZipArchive(package, ZipArchiveMode.Read, leaveOpen: true);
            foreach (var entry in archive.Entries)
                CheckEntry(entry);
        }
        catch (InvalidDataException)
        {
            // Not a zip archive: the SDK says so when it opens it.
        }
        finally
        {
            package.Position = position;
        }
    }

    /// <summary>As <see cref="CheckArchive(Stream)"/>, for a package in a file.</summary>
    internal static void CheckArchive(string file)
    {
        using var stream = File.Open(file, FileMode.Open, FileAccess.Read, FileShare.Read);
        CheckArchive(stream);
    }

    private static void CheckEntry(ZipArchiveEntry entry)
    {
        try
        {
            using var stream = entry.Open();
            Check(stream, "/" + entry.FullName);
        }
        catch (InvalidDataException)
        {
            // An entry that cannot be inflated: whoever reads it gets the same error.
        }
    }
}
