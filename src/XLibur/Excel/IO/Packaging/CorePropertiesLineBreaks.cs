using System;
using System.IO;

namespace XLibur.Excel.IO.Packaging;

/// <summary>
/// Makes the line breaks of the core properties part the same on every OS, as
/// <see cref="PartXmlWriter"/> does for the parts XLibur writes (#1156).
/// </summary>
/// <remarks>
/// <see cref="System.IO.Packaging.Package"/> writes the part itself, when the package closes, with
/// an <see cref="System.Xml.XmlWriter"/> whose settings cannot be set. That writer replaces each line
/// break in a property's text with <see cref="Environment.NewLine"/>: CRLF on Windows, LF elsewhere.
/// It writes no indentation and puts a line break in an attribute as a character reference, so every
/// LF in the part is one it wrote for a line break in text. Each LF not after a CR is made CRLF here,
/// which is what the writer writes on Windows.
/// </remarks>
internal static class CorePropertiesLineBreaks
{
    internal const string ContentType = "application/vnd.openxmlformats-package.core-properties+xml";

    /// <summary>Rewrites each LF in <paramref name="part"/> not after a CR as CRLF.</summary>
    /// <param name="part">The part's content, readable, writable and seekable.</param>
    internal static void WriteAsCrlf(Stream part)
    {
        part.Position = 0;
        using var read = new MemoryStream();
        part.CopyTo(read);
        var bytes = read.GetBuffer().AsSpan(0, (int)read.Length);

        var lone = 0;
        for (var i = 0; i < bytes.Length; i++)
        {
            if (bytes[i] == (byte)'\n' && (i == 0 || bytes[i - 1] != (byte)'\r'))
                lone++;
        }

        if (lone == 0)
            return;

        var written = new byte[bytes.Length + lone];
        var at = 0;
        for (var i = 0; i < bytes.Length; i++)
        {
            if (bytes[i] == (byte)'\n' && (i == 0 || bytes[i - 1] != (byte)'\r'))
                written[at++] = (byte)'\r';

            written[at++] = bytes[i];
        }

        part.Position = 0;
        part.SetLength(0);
        part.Write(written);
    }
}
