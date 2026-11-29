using System;
using System.IO;
using System.IO.Compression;
using DocumentFormat.OpenXml;
using XLibur.Excel.IO.Packaging;

namespace XLibur.Excel;

public partial class XLWorkbook
{
    /// <summary>
    /// The package the workbook was loaded from, while no caller has reached the model since the load:
    /// the package then still says everything the model says, apart from the document properties, so a
    /// save keeps every part of it but the core properties.
    /// </summary>
    /// <remarks>
    /// Null for a new workbook and for a load a save cannot keep (see <see cref="KeepLoadedPackage"/>),
    /// and null for good from the first touch. A save does not bring it back: a caller may hold a
    /// worksheet from before the save and edit through it afterwards. A read counts as a touch, so the
    /// proof needs no list of the members that change the model.
    /// </remarks>
    private UntouchedPackage? _untouchedPackage;

    private sealed class UntouchedPackage(SpreadsheetDocumentType documentType, DocumentProperties properties)
    {
        internal SpreadsheetDocumentType DocumentType { get; } = documentType;

        /// <summary>The document properties the package holds: as loaded, then as each save wrote them.</summary>
        internal DocumentProperties Properties { get; set; } = properties;
    }

    /// <summary>
    /// The values of <see cref="XLWorkbookProperties"/> a save writes: the core properties, and the
    /// company and manager, which go to the extended properties part.
    /// </summary>
    private readonly record struct DocumentProperties(
        string? Author,
        string? Title,
        string? Subject,
        string? Category,
        string? Keywords,
        string? Comments,
        string? Status,
        string? LastModifiedBy,
        DateTime Created,
        DateTimeKind CreatedKind,
        DateTime Modified,
        DateTimeKind ModifiedKind,
        string? Company,
        string? Manager)
    {
        internal static DocumentProperties Of(XLWorkbookProperties p) => new(
            p.Author, p.Title, p.Subject, p.Category, p.Keywords, p.Comments, p.Status, p.LastModifiedBy,
            p.Created, p.Created.Kind, p.Modified, p.Modified.Kind, p.Company, p.Manager);

        /// <summary>A save stamps a date that is not set with the time of the save, so it writes a new value each time.</summary>
        internal bool StampsDates => Created == DateTime.MinValue || Modified == DateTime.MinValue;
    }

    /// <summary>
    /// Whether a load keeps its package for the saves that follow. On, except in XLibur's own tests:
    /// most of them load a workbook and save it without reaching into it to see what a save writes
    /// from the model, and with this on such a save writes nothing.
    /// </summary>
    internal static bool KeepsUntouchedPackages { get; set; } = true;

    /// <summary>False once a caller has reached the model, and for a workbook whose package a save cannot keep.</summary>
    internal bool KeepsLoadedPackage => _untouchedPackage is not null;

    /// <summary>How many saves kept the loaded package and wrote at most its core properties.</summary>
    internal int UntouchedSaves { get; private set; }

    /// <summary>
    /// Every public member that reaches the model calls this, or <see cref="Touched{T}"/>, before it
    /// does. <c>XLWorkbookTouchTests</c> fails for a public member that does not.
    /// </summary>
    internal void TouchModel() => _untouchedPackage = null;

    private T Touched<T>(T value)
    {
        _untouchedPackage = null;
        return value;
    }

    /// <summary>
    /// Called when a load ends. The package is kept only when it was opened without the SDK's rewrite
    /// of malformed relationship targets, is not Strict, which a save converts, and is not the
    /// decrypted copy of an encrypted file.
    /// </summary>
    private void KeepLoadedPackage(SpreadsheetDocumentType documentType, bool isStrict)
    {
        if (KeepsUntouchedPackages && !isStrict && _encryptedFile is null && _encryptedStream is null)
            _untouchedPackage = new UntouchedPackage(documentType, DocumentProperties.Of(Properties));
    }

    /// <summary>
    /// Saves an untouched workbook into the copy of its package in <paramref name="stream"/> by writing
    /// only the core properties, when they changed. Returns false, having written nothing, when the
    /// save has to write the model.
    /// </summary>
    private bool TrySaveUntouchedPackage(Stream stream, SpreadsheetDocumentType? documentType, SaveOptions options)
    {
        if (_untouchedPackage is not { } loaded
            || (documentType is { } type && type != loaded.DocumentType)
            || !KeepsUntouchedParts(options))
            return false;

        var properties = DocumentProperties.Of(Properties);
        if (properties.Company != loaded.Properties.Company || properties.Manager != loaded.Properties.Manager)
            return false;

        // What a failed save of the model left behind describes parts this save does not write.
        _unkeptSave = null;

        if (properties != loaded.Properties || properties.StampsDates)
        {
            using var zip = new XLZipPackage(stream, options.CompressionLevel, keepPartsOnlyRead: true);
            SetPackageProperties(zip.PackageProperties);
        }

        UntouchedSaves++;
        return true;
    }

    /// <summary>
    /// True when no option asks for anything but the parts as the model says them. Every option but
    /// <see cref="SaveOptions.DiscardVbaProject"/>, which only a change of document type reads, has to
    /// be at its default: an option set to anything else asks the save to write.
    /// </summary>
    private static bool KeepsUntouchedParts(SaveOptions options) =>
        options is
        {
            CompressionLevel: CompressionLevel.Optimal,
            ConsolidateConditionalFormatRanges: true,
            ConsolidateDataValidationRanges: true,
            EvaluateFormulasBeforeSaving: false,
            FilterPrivacy: null,
            GenerateCalculationChain: true,
            RewriteUnchangedSheets: false,
            ValidatePackage: false,
            WriteSharedFormulas: true
        }
        && string.IsNullOrEmpty(options.Password);
}
