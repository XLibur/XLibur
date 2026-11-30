using System;
using System.IO;
using System.IO.Compression;
using DocumentFormat.OpenXml;
using XLibur.Excel.IO.Packaging;

namespace XLibur.Excel;

public partial class XLWorkbook
{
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
    /// Whether a save of a workbook nothing has read writes the package it was loaded from. On,
    /// except in XLibur's own tests: most of them load a workbook and save it without reaching into
    /// it to see what a save writes from the model, and with this on such a save writes nothing.
    /// </summary>
    internal static bool KeepsUntouchedPackages { get; set; } = true;

    internal int UntouchedSaves { get; private set; }

    /// <summary>
    /// The plan of a save, made before anything reads the workbook: the package to write as it was
    /// loaded, or null when the save has to write the model.
    /// </summary>
    /// <remarks>
    /// The package is kept while the workbook is unread (<see cref="DeferredGraph"/>): what nothing
    /// has read, nothing has changed, and a caller holds no sheet or cell to change later. So there
    /// is no list of the members that change the model. A save writes the model all the same when
    /// it changes the document type, when an option asks for more than the parts as they are, and
    /// when the company or the manager changed, which are in a part only the model is written to.
    /// </remarks>
    private LoadedPackage? PackageToKeep(SpreadsheetDocumentType? documentType, SaveOptions options)
    {
        if (!KeepsUntouchedPackages
            || _deferredGraph?.Package is not { } loaded
            || (documentType is { } type && type != loaded.DocumentType)
            || !KeepsUntouchedParts(options))
            return null;

        return Properties.Company == loaded.Properties.Company && Properties.Manager == loaded.Properties.Manager
            ? loaded
            : null;
    }

    /// <summary>
    /// Writes the package as it was loaded to <paramref name="destination"/>, and then the core
    /// properties when they are not the ones it was loaded with.
    /// </summary>
    /// <remarks>
    /// Always from the bytes the load kept, never from where the last save went: the caller may
    /// have closed that stream or written that file again, and the read still to come is of these
    /// bytes, so every save and that read start from one package.
    /// </remarks>
    private void WriteKeptPackage(LoadedPackage loaded, Stream destination, SaveOptions options)
    {
        destination.Write(loaded.Bytes);
        destination.Flush();

        var properties = DocumentProperties.Of(Properties);
        if (properties != loaded.Properties || properties.StampsDates)
        {
            using var zip = new XLZipPackage(destination, options.CompressionLevel, keepPartsOnlyRead: true);
            SetPackageProperties(zip.PackageProperties);
        }

        UntouchedSaves++;
    }

    /// <summary>As <see cref="WriteKeptPackage"/>, over what <paramref name="origin"/> holds.</summary>
    private void OverwriteWithKeptPackage(LoadedPackage loaded, Stream origin, SaveOptions options)
    {
        origin.Position = 0;
        origin.SetLength(0);
        WriteKeptPackage(loaded, origin, options);
    }

    /// <summary>
    /// As <see cref="WriteKeptPackage"/>, to a file. The package is written beside the temp files
    /// and copied onto <paramref name="file"/>, as <see cref="SaveCopyThenReplace"/> does and for
    /// its reasons.
    /// </summary>
    private void ReplaceWithKeptPackage(LoadedPackage loaded, string file, SaveOptions options)
    {
        var copy = Path.Combine(Path.GetTempPath(), Path.GetRandomFileName());
        try
        {
            using (var copyStream = File.Create(copy))
                WriteKeptPackage(loaded, copyStream, options);

            File.Copy(copy, file, overwrite: true);
        }
        finally
        {
            File.Delete(copy);
        }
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
