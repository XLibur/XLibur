using System.IO;
using System.Xml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;

namespace XLibur.Excel.IO;

/// <summary>
/// Creates the <see cref="XmlWriter"/>s XLibur writes package parts with, so every hand-written
/// part gets the same encoding. The counterpart of <see cref="PartXmlReader"/>.
/// </summary>
/// <remarks>
/// Parts are written as UTF-8 without a byte order mark, which is what Excel writes. A settings
/// object built by hand with <c>Encoding.UTF8</c> silently adds a BOM, which is how the rich data
/// parts came to be the one exception.
/// </remarks>
internal static class PartXmlWriter
{
    /// <summary>
    /// A writer over <paramref name="part"/>, replacing any content it had. Disposing the writer
    /// closes the part stream.
    /// </summary>
    internal static XmlWriter Create(OpenXmlPart part) =>
        Create(part.GetStream(FileMode.Create), closeOutput: true);

    /// <summary>
    /// A writer over an arbitrary stream, such as a zip entry or an in-memory buffer.
    /// </summary>
    /// <param name="stream">The stream to write to.</param>
    /// <param name="closeOutput">Whether disposing the writer also closes <paramref name="stream"/>.</param>
    internal static XmlWriter Create(Stream stream, bool closeOutput) =>
        XmlWriter.Create(stream, new XmlWriterSettings
        {
            CloseOutput = closeOutput,
            // Deliberate, not defaulted (it is also the framework default): text written through
            // CellXmlWriter.WriteTextElement is escaped by the _xHHHH_ codec first. Anything else that
            // reaches the writer with a forbidden character fails loudly rather than corrupt a part.
            CheckCharacters = true,
            Encoding = XLHelper.NoBomUTF8,
            // NewLineHandling.Replace (the default) rewrites every line break in element text to
            // NewLineChars, which defaults to Environment.NewLine. Fixed to CRLF so the same workbook
            // saves to the same bytes on every OS (ClosedXML#2913). A line break in an attribute is
            // written as a character reference on every OS. A reader turns CRLF back into LF, so a
            // line break of any kind loads as LF, as it does from a part Excel wrote.
            NewLineChars = "\r\n",
        });

    /// <summary>
    /// Writes <paramref name="root"/> as the content of <paramref name="part"/>. The SDK would save it
    /// with a writer of its own, whose line breaks in text follow the OS (#1156).
    /// </summary>
    internal static void Save(OpenXmlPart part, OpenXmlPartRootElement root)
    {
        // A root still loaded would be saved again by the SDK over what is written here.
        if (part.IsRootElementLoaded)
            part.UnloadRootElement();

        ExcelNamespaceConvention.Apply(root);
        using var xml = Create(part);
        root.WriteTo(xml);
    }
}
