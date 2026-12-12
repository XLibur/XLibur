using System;
using System.Collections.Generic;
using System.IO;
using System.Xml;
using DocumentFormat.OpenXml.Packaging;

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
/// <item>A package the SDK opens itself, which gives no stream to guard: <see cref="CheckAllParts"/>,
/// once it is open and before anything is read from it.</item>
/// </list>
/// <para>
/// The check costs a pass over the part, so the parts that only readers which do not recurse read
/// are left to those readers (<see cref="IsLeftToItsReader"/>), however the package was opened.
/// Markup such a reader hands to the SDK is checked on the way: <see cref="CheckedMarkup"/> for
/// what it cuts out of the part, <see cref="Check(OpenXmlPart)"/> for the whole of it.
/// </para>
/// </remarks>
internal static class PartDepthGuard
{
    /// <summary>
    /// The deepest an element may sit, counting the root of the part as 1.
    /// </summary>
    /// <remarks>
    /// A thread with a 256 KB stack overflows at about 274 levels on .NET 8 and about 300 on
    /// .NET 10, measured with a part that closes no element. The deepest part in 1,462 real
    /// workbooks nests 16 levels.
    /// </remarks>
    internal const int MaxDepth = 128;

    /// <summary>
    /// The length in bytes of the shortest part that nests deeper than <see cref="MaxDepth"/>. A
    /// shorter part needs no check.
    /// </summary>
    /// <remarks>
    /// A part nests deeper than <see cref="MaxDepth"/> only when one more element than that is
    /// open at once, and no element opens in fewer than three bytes in any encoding
    /// (<c>&lt;a&gt;</c>). End tags do not count: a reader that recurses goes down a level at each
    /// start tag, before it finds that the part ends without them.
    /// </remarks>
    internal const int ShortestDeepPart = 3 * (MaxDepth + 1);

    /// <summary>
    /// Reads <paramref name="xml"/> to its end and throws <see cref="PartStructureException"/> when
    /// an element sits deeper than <see cref="MaxDepth"/>.
    /// </summary>
    /// <param name="xml">The part, from its start. Left open.</param>
    /// <param name="partName">The part as the package names it, such as <c>/xl/styles.xml</c>.</param>
    internal static void Check(Stream xml, string partName) => DepthScanner.Check(xml, partName);

    /// <summary>
    /// What <see cref="Check(Stream, string)"/> does, with an <see cref="XmlReader"/>, which reads
    /// every encoding a part can be in.
    /// </summary>
    /// <remarks>
    /// Markup the reader refuses ends the check without an error. The reader is no stricter than
    /// the SDK's, so whoever reads the part next stops at the same place, with its own error, and
    /// everything up to there is checked. That is also what happens to a part that is not XML.
    /// </remarks>
    internal static void CheckWithReader(Stream xml, string partName)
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

    /// <summary>
    /// Checks the whole of <paramref name="part"/> now, whichever way its package was opened.
    /// </summary>
    internal static void Check(OpenXmlPart part)
    {
        using var stream = OpenRead(part);
        if (stream is DepthCheckedStream guarded)
        {
            guarded.CheckNow();
        }
        else if (stream.CanSeek)
        {
            if (stream.Length >= ShortestDeepPart)
                Check(stream, part.Uri.OriginalString);
        }
        else if (!EndsBeforeItCanBeDeep(stream))
        {
            using var again = OpenRead(part);
            Check(again, part.Uri.OriginalString);
        }
    }

    /// <summary>Is the reader on an element deeper than <see cref="MaxDepth"/>?</summary>
    internal static bool IsTooDeep(XmlReader reader) =>
        reader.Depth >= MaxDepth && reader.NodeType == XmlNodeType.Element;

    /// <summary>
    /// Is <paramref name="part"/> one that only readers which do not recurse read? No open checks
    /// such a part: its reader takes it with <see cref="OpenUnchecked"/>.
    /// </summary>
    /// <remarks>
    /// The cells of a worksheet and the shared strings are most of the bytes of a workbook: a check
    /// of every part, cells included, cost a load 47%, and a check of the shared strings 6%.
    /// <list type="bullet">
    /// <item>A worksheet is read by the load of its cells, which hands the SDK the markup around
    /// them as <see cref="CheckedMarkup"/>, or the whole part after <see cref="Check(OpenXmlPart)"/>.</item>
    /// <item>The shared strings are read by <see cref="SharedStringReader"/>, which builds nothing
    /// deeper than a run, its properties and one of them.</item>
    /// </list>
    /// </remarks>
    internal static bool IsLeftToItsReader(OpenXmlPart part) => part is WorksheetPart or SharedStringTablePart;

    /// <summary>
    /// Opens <paramref name="part"/> for its reader without the check. Only for a part that
    /// <see cref="IsLeftToItsReader"/>.
    /// </summary>
    internal static Stream OpenUnchecked(OpenXmlPart part)
    {
        if (!IsLeftToItsReader(part))
            throw new ArgumentException($"The part '{part.Uri}' is not one that is left unchecked.", nameof(part));

        var stream = OpenRead(part);
        (stream as DepthCheckedStream)?.SkipCheck();
        return stream;
    }

    /// <summary>
    /// Checks every part of <paramref name="document"/> that a reader can reach, but those that
    /// <see cref="IsLeftToItsReader"/>. For a package the SDK opened itself.
    /// </summary>
    /// <remarks>
    /// The parts are those the SDK reached by a relationship, so they are the ones a reader can
    /// ask it for, each of the type that decides who reads it. An entry of the archive that no
    /// part relates to is not opened, here or by any reader.
    /// </remarks>
    internal static void CheckAllParts(OpenXmlPackage document)
    {
        // Not by recursion: a package decides how long its chain of parts is.
        var seen = new HashSet<OpenXmlPart>();
        var containers = new Stack<OpenXmlPartContainer>();
        containers.Push(document);
        while (containers.TryPop(out var container))
        {
            foreach (var related in container.Parts)
            {
                var part = related.OpenXmlPart;
                if (!seen.Add(part))
                    continue;

                containers.Push(part);
                if (IsLeftToItsReader(part))
                    continue;

                try
                {
                    Check(part);
                }
                catch (InvalidDataException)
                {
                    // A part that cannot be inflated: whoever reads it gets the same error.
                }
            }
        }
    }

    /// <summary>
    /// Is the part shorter than <see cref="ShortestDeepPart"/>? Read to find out: the length a zip
    /// archive declares for an entry is not the length its stream runs to.
    /// </summary>
    /// <param name="part">A stream of the part, at its start. Read from.</param>
    internal static bool EndsBeforeItCanBeDeep(Stream part)
    {
        Span<byte> start = stackalloc byte[ShortestDeepPart];
        return part.ReadAtLeast(start, start.Length, throwOnEndOfStream: false) < start.Length;
    }

    private static Stream OpenRead(OpenXmlPart part) => part.GetStream(FileMode.Open, FileAccess.Read);
}
