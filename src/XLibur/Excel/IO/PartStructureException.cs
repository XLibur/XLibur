using System;

namespace XLibur.Excel.IO;

/// <summary>
/// An exception thrown when a workbook's structure is not what loading requires. That covers
/// both a problem with the data inside an XML part and a problem with the parts of the package
/// themselves — a required part absent, or a relationship pointing at a part that is not there.
/// The exception messages are rather generic and not very helpful, but they
/// aren't supposed to be. If this exception is thrown, there is either
/// a problem with the producer of a workbook or XLibur. Both should do
/// investigation based on the file causing an error.
/// </summary>
public sealed class PartStructureException : Exception
{
    private PartStructureException(string message, string? detail = null)
        : base(detail is null ? message : message[..^1] + " (" + detail + ").")
    {
    }

    private PartStructureException(string message, Exception innerException)
        : base(message, innerException)
    {
    }

    /// <summary>
    /// Create a new exception with info that some element that should be present in a workbook
    /// is missing.
    /// </summary>
    /// <param name="missingElementDesc">optional info about what element is missing.</param>
    internal static Exception ExpectedElementNotFound(string? missingElementDesc = null)
    {
        return new PartStructureException("The structure of XML expected a certain kind of element, but it isn't there.", missingElementDesc);
    }

    internal static Exception IncorrectElementsCount()
    {
        return new PartStructureException("There is a problem with element structure in XML, the number of elements found is not what was expected.");
    }

    internal static Exception MissingAttribute()
    {
        return new PartStructureException("XML doesn't contain a required attribute.");
    }

    internal static Exception MissingAttribute(string attributeName)
    {
        return new PartStructureException($"XML doesn't contain a required attribute '{attributeName}'.");
    }

    /// <summary>
    /// Create a new exception for an element that omits an attribute the format requires.
    /// </summary>
    /// <param name="elementName">The element as it appears in the XML, such as <c>&lt;sheet&gt;</c>.</param>
    /// <param name="attributeName">The attribute that is missing.</param>
    /// <param name="position">Which occurrence of the element it was, counting from one.</param>
    internal static PartStructureException MissingAttribute(string elementName, string attributeName, int position)
    {
        return new PartStructureException(
            $"The {elementName} element at position {position} has no '{attributeName}' attribute, which the format requires.");
    }

    internal static Exception IncorrectAttributeFormat()
    {
        return new PartStructureException("The attribute has a value in an incorrect format.");
    }

    public static PartStructureException IncorrectElementFormat(string elementName)
    {
        return new PartStructureException($"The element '{elementName}' is missing required child elements or attributes required by the workbook constraints.");
    }

    internal static Exception IncorrectAttributeValue()
    {
        return new PartStructureException("The value of attribute doesn't make sense with the rest of data of a workbook (e.g. reference that doesn't exist).");
    }

    internal static Exception InvalidAttributeValue(string attributeValue)
    {
        return new PartStructureException($"The value of attribute '{attributeValue}' is not valid value for the attribute.");
    }

    public static PartStructureException RequiredElementIsMissing()
    {
        return new PartStructureException("The XML schema requires an element, but it is not present.");
    }

    /// <summary>
    /// Create a new exception for a package that does not contain a part that loading requires.
    /// Unlike the element-level factories, this one names the part: a caller handed a package
    /// with no workbook in it can do nothing useful with a generic message.
    /// </summary>
    /// <param name="partName">The package-relative name of the absent part, e.g. <c>/xl/workbook.xml</c>.</param>
    internal static PartStructureException MissingPart(string partName)
    {
        return new PartStructureException($"The package does not contain the required part '{partName}'.");
    }

    /// <summary>
    /// Create a new exception for a package whose relationships name a part that is not present.
    /// The underlying package reader signals this with an exception type of its own; this factory
    /// exists so that type does not escape XLibur's public surface.
    /// </summary>
    /// <param name="innerException">The exception raised by the package reader.</param>
    internal static PartStructureException ReferencedPartIsMissing(Exception innerException)
    {
        return new PartStructureException(
            "The package declares a relationship to a part that is not present in the package.",
            innerException);
    }

    /// <summary>
    /// Create a new exception for a sheet name a workbook is not allowed to contain.
    /// </summary>
    /// <param name="reason">Why the name is not legal, from the shared validation rules.</param>
    internal static PartStructureException InvalidSheetName(string reason)
    {
        return new PartStructureException($"The workbook declares a sheet with an invalid name. {reason}");
    }

    /// <summary>
    /// Create a new exception for a workbook that declares two sheets with the same id.
    /// </summary>
    /// <param name="sheetId">The id declared more than once.</param>
    internal static PartStructureException DuplicateSheetId(uint sheetId)
    {
        return new PartStructureException(
            $"The workbook declares more than one sheet with the id '{sheetId}'.");
    }

    /// <summary>
    /// Create a new exception for a workbook that declares two sheets with the same name.
    /// </summary>
    /// <param name="sheetName">The name declared more than once.</param>
    internal static PartStructureException DuplicateSheetName(string sheetName)
    {
        return new PartStructureException(
            $"The workbook declares more than one sheet named '{sheetName}'.");
    }

    /// <summary>
    /// Create a new exception for a numeric literal that no cell can hold. A literal such as
    /// <c>1e309</c> is well-formed XML and parses to infinity, which is outside the range a
    /// workbook represents.
    /// </summary>
    /// <param name="literal">The literal as it appeared in the file.</param>
    internal static PartStructureException CellValueOutOfRange(string literal)
    {
        return new PartStructureException(
            $"The cell value '{literal}' is outside the range of numbers a workbook can represent.");
    }

    /// <summary>
    /// Create a new exception for a cell whose reference, given or implied, is not a cell a sheet can hold.
    /// </summary>
    /// <param name="sheetName">The name of the sheet.</param>
    /// <param name="reference">The reference as the file gives it, or the implied position in R1C1 form.</param>
    internal static PartStructureException InvalidCellReference(string sheetName, string reference)
    {
        return new PartStructureException(
            $"The cell reference '{reference}' in sheet '{sheetName}' is not a cell a sheet can hold.");
    }

    /// <summary>
    /// Create a new exception for an inline string whose elements nest deeper than a load reads.
    /// </summary>
    /// <param name="cell">The cell, as <c>'Sheet'!A1</c>.</param>
    /// <param name="maxDepth">The deepest an element may sit below <c>&lt;is&gt;</c>.</param>
    internal static PartStructureException InlineStringTooDeep(string cell, int maxDepth)
    {
        return new PartStructureException(
            $"The inline string of cell {cell} nests elements more than {maxDepth} levels deep.");
    }

    /// <summary>
    /// Create a new exception for a cell whose <c>&lt;v&gt;</c> holds an element, where the format
    /// allows only text.
    /// </summary>
    /// <param name="cell">The cell, as <c>'Sheet'!A1</c>.</param>
    internal static PartStructureException ElementInCellValue(string cell)
    {
        return new PartStructureException(
            $"The value of cell {cell} contains an element, where the format allows only text.");
    }

    /// <summary>
    /// Create a new exception for a date cell (<c>t="d"</c>) whose value is not an ISO 8601 date a
    /// workbook can hold.
    /// </summary>
    /// <param name="cell">The cell, as <c>'Sheet'!A1</c>.</param>
    /// <param name="value">The value as it appeared in the file.</param>
    internal static PartStructureException InvalidCellDate(string cell, string value)
    {
        return new PartStructureException(
            $"The date '{value}' of cell {cell} is not an ISO 8601 date a workbook can hold.");
    }

    /// <summary>
    /// Create a new exception for the text of a cell, shared or inline, that breaks a rule of the
    /// format, such as a run without text or a phonetic run outside the text.
    /// </summary>
    /// <param name="cell">The cell, as <c>'Sheet'!A1</c>.</param>
    /// <param name="problem">What is wrong, as a sentence.</param>
    internal static PartStructureException MalformedCellText(string cell, string problem)
    {
        return new PartStructureException($"The text of cell {cell} is malformed. {problem}");
    }

    /// <summary>
    /// Create a new exception for a part whose elements nest deeper than a load reads.
    /// </summary>
    /// <param name="partName">The part as the package names it, such as <c>/xl/styles.xml</c>.</param>
    /// <param name="maxDepth">The deepest an element may sit, counting the root as 1.</param>
    internal static PartStructureException PartTooDeep(string partName, int maxDepth)
    {
        return new PartStructureException(
            $"The part '{partName}' nests elements more than {maxDepth} levels deep.");
    }

    /// <summary>
    /// Create a new exception for a package whose entries hold more bytes once inflated than a load
    /// may inflate.
    /// </summary>
    /// <param name="maxBytes">The limit, <see cref="LoadOptions.MaxUncompressedSize"/>.</param>
    /// <param name="largestEntry">The entry of the archive that holds the most.</param>
    /// <param name="largestEntryBytes">What that entry holds once inflated.</param>
    internal static PartStructureException PackageTooLarge(long maxBytes, string largestEntry, long largestEntryBytes)
    {
        return new PartStructureException(
            $"The package holds more than {maxBytes} bytes once inflated, the most LoadOptions.MaxUncompressedSize allows; " +
            $"its largest entry, '{largestEntry}', holds {largestEntryBytes}.");
    }

    /// <summary>
    /// Create a new exception for a relationships part the package reader cannot read.
    /// </summary>
    /// <param name="partName">The relationships part, such as <c>/_rels/.rels</c>.</param>
    /// <param name="innerException">The exception raised by the package reader.</param>
    internal static PartStructureException UnreadableRelationships(string partName, Exception innerException)
    {
        return new PartStructureException(
            $"The relationships part '{partName}' holds a relationship that is not valid: {innerException.Message}",
            innerException);
    }

    /// <summary>
    /// Create a new exception for a core properties part the package reader cannot read.
    /// </summary>
    /// <param name="partName">The core properties part, such as <c>/docProps/core.xml</c>.</param>
    /// <param name="innerException">The exception raised by the package reader.</param>
    internal static PartStructureException UnreadableCoreProperties(string partName, Exception innerException)
    {
        return new PartStructureException(
            $"The core properties part '{partName}' could not be read.",
            innerException);
    }

    /// <summary>
    /// Create a new exception for a part whose root element is not the one its type requires.
    /// </summary>
    /// <param name="partName">The part as the package names it, such as <c>/xl/workbook.xml</c>.</param>
    /// <param name="innerException">The exception raised by the SDK.</param>
    internal static PartStructureException UnexpectedRootElement(string partName, Exception innerException)
    {
        return new PartStructureException(
            $"The part '{partName}' has a root element that its type does not allow.",
            innerException);
    }

    /// <summary>
    /// Create a new exception for a package whose parts relate to one another in a chain longer
    /// than a load reads.
    /// </summary>
    /// <param name="maxLength">The most parts a chain of relationships may pass through.</param>
    internal static PartStructureException PartChainTooLong(int maxLength)
    {
        return new PartStructureException(
            $"The package relates its parts in a chain of more than {maxLength} parts.");
    }

    /// <summary>
    /// Create a new exception for a package that could not be opened as an OPC package at all —
    /// a malformed archive, or one whose content types are unusable.
    /// </summary>
    /// <param name="innerException">The exception raised by the package reader.</param>
    internal static PartStructureException PackageCannotBeOpened(Exception innerException)
    {
        return new PartStructureException(
            "The stream could not be opened as a spreadsheet package.",
            innerException);
    }

    /// <summary>
    /// Create a new exception for a part that is not well-formed XML.
    /// </summary>
    /// <param name="partName">The part as the package names it, such as <c>/xl/worksheets/sheet1.xml</c>.</param>
    /// <param name="byteOffset">Where in the part the problem is, counted in UTF-8 bytes.</param>
    /// <param name="problem">What is wrong, as a sentence.</param>
    internal static PartStructureException MalformedXml(string partName, long byteOffset, string problem)
    {
        return new PartStructureException($"The part '{partName}' is not well-formed XML at byte {byteOffset}. {problem}");
    }

    /// <summary>
    /// Create a new exception for a part whose bytes cannot be read: a damaged archive entry, or bytes
    /// that are not text in the encoding of the part.
    /// </summary>
    /// <param name="partName">The part as the package names it, such as <c>/xl/worksheets/sheet1.xml</c>.</param>
    /// <param name="byteOffset">How much of the part was read, counted in UTF-8 bytes.</param>
    /// <param name="innerException">The exception raised by the stream.</param>
    internal static PartStructureException UnreadablePart(string partName, long byteOffset, Exception innerException)
    {
        return new PartStructureException($"The part '{partName}' cannot be read past byte {byteOffset}.", innerException);
    }
}
