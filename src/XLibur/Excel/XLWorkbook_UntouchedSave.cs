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
        if (!LoadBehaviour.KeepsUntouchedPackages
            || _deferredGraph?.Package is not { } loaded
            || (documentType is { } type && type != loaded.DocumentType)
            || !KeepsUntouchedParts(options))
            return null;

        return Properties.Company == loaded.Properties.Company && Properties.Manager == loaded.Properties.Manager
            ? loaded
            : null;
    }

    /// <summary>
    /// Writes the kept package to <paramref name="destination"/>, with the core properties written
    /// again first when they are not the ones it holds. The package written is kept for the next
    /// save, so a save with no change of properties since writes its bytes and nothing else.
    /// </summary>
    /// <remarks>
    /// Always from bytes the workbook owns, never from where the last save went: the caller may
    /// have closed that stream or written that file again. The kept package differs from the one
    /// the read still to come starts from in the core properties alone, which that read leaves to
    /// <see cref="Properties"/>.
    /// </remarks>
    private void WriteKeptPackage(LoadedPackage loaded, Stream destination, SaveOptions options)
    {
        var properties = DocumentProperties.Of(Properties);
        var bytes = loaded.Bytes;
        if (properties != loaded.Properties || properties.StampsDates)
        {
            bytes = loaded.CorePropertiesEntry is { } entry && ZipEntrySplice.Find(bytes, entry) is { } splice
                ? splice.Replace(CorePropertiesPackage.Rewrite(splice.Read(), SetPackageProperties).Span)
                : WithCorePropertiesWrittenByPackage(bytes, options);
            KeepPackage(loaded with { Bytes = bytes, Properties = properties });
        }

        destination.Write(bytes.Span);
        destination.Flush();
        UntouchedSaves++;
    }

    /// <summary>
    /// As <see cref="ZipEntrySplice"/> writes them, for a package that has no core properties yet or
    /// that it does not take.
    /// </summary>
    private ReadOnlyMemory<byte> WithCorePropertiesWrittenByPackage(ReadOnlyMemory<byte> bytes, SaveOptions options)
    {
        // With room for the part to grow: a buffer of the exact length doubles, onto the large
        // object heap for any package over 42 KB.
        using var package = new MemoryStream(bytes.Length + 4096);
        package.Write(bytes.Span);
        using (var zip = new XLZipPackage(package, options.CompressionLevel, keepPartsOnlyRead: true))
            SetPackageProperties(zip.PackageProperties);

        return package.GetBuffer().AsMemory(0, (int)package.Length);
    }

    /// <summary>Keeps <paramref name="saved"/> for the next save, unless a read of the workbook let go of the package.</summary>
    private void KeepPackage(LoadedPackage saved)
    {
        var deferred = _deferredGraph!;
        lock (deferred)
        {
            if (deferred.Package is not null)
                deferred.Package = saved;
        }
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
    /// <see cref="SaveOptions.CompressionLevel"/> is not among them. It sets the level of the parts a
    /// save writes, and a kept package writes none but the core properties, so a level asks for
    /// nothing and an untouched workbook is copied as loaded at any level.
    /// </summary>
    private static bool KeepsUntouchedParts(SaveOptions options) =>
        options is
        {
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
