using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Packaging;
using System.Runtime.ExceptionServices;
using System.Threading;
using System.Xml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using XLibur.Excel.CalcEngine;
using XLibur.Excel.IO;
using static XLibur.Excel.XLProtectionAlgorithm;

namespace XLibur.Excel;

public partial class XLWorkbook
{
    /// <summary>
    /// Null from a load that left the workbook unread (<see cref="_deferredGraph"/>) until the first
    /// call of <see cref="Graph"/>, and null for good when that read fails.
    /// </summary>
    private SheetGraph? _graph;

    /// <summary>
    /// Everything the workbook holds besides its document properties. The one way to it, so a load
    /// can leave it unread until something asks for it, and a save knows that a workbook nothing
    /// asked for is still the package it was loaded from.
    /// </summary>
    private SheetGraph Graph => Volatile.Read(ref _graph) ?? LoadGraph();

    internal bool IsGraphLoaded => Volatile.Read(ref _graph) is not null;

    /// <summary>
    /// Whether a load leaves the workbook unread until something asks for it. Off, every load reads
    /// the workbook in the constructor.
    /// </summary>
    internal static bool DefersGraphLoad { get; set; } = true;

    /// <summary>
    /// The largest package a load copies to read the workbook from later. A larger one is read in
    /// the constructor, from the caller's stream or file.
    /// </summary>
    internal static long MaxDeferredPackageBytes { get; set; } = 64L * 1024 * 1024;

    /// <summary>
    /// Reads the workbook if a load left it unread, for a member that works on the workbook without
    /// first taking anything from it: an expression is evaluated against the workbook whether or
    /// not it names a cell.
    /// </summary>
    private void ReadWorkbook() => _ = Graph.Worksheets;

    /// <summary>The model of a new workbook, and what a load in the constructor reads into.</summary>
    private void StartEmptyGraph() => _graph = new SheetGraph(this);

    /// <summary>Set by a load that left the workbook unread, and kept for the life of the workbook.</summary>
    private DeferredGraph? _deferredGraph;

    /// <summary>
    /// The read of the workbook that a load left for later. It is in one of four states. Waiting:
    /// <see cref="Package"/> is kept and nothing has asked for the workbook. Reading: one thread is
    /// filling <see cref="UnderConstruction"/>, and its own calls of <see cref="Graph"/> get it.
    /// Read: the workbook has its graph and the package is gone. Failed: the read threw, or the
    /// workbook was disposed first. There is no graph then, and every call of <see cref="Graph"/>
    /// throws <see cref="Failure"/>, as a load in the constructor would have thrown it once.
    /// </summary>
    /// <remarks>The lock of the read is this object.</remarks>
    private sealed class DeferredGraph(LoadedPackage package, Package opened, CultureInfo culture)
    {
        /// <summary>The package as loaded, which a save writes while nothing has asked for the workbook.</summary>
        internal LoadedPackage? Package { get; set; } = package;

        /// <summary>The package opened over <see cref="Package"/>, for the read.</summary>
        internal Package? Opened { get; set; } = opened;

        /// <summary>The culture of the thread that loaded the workbook, which its calc engine works in.</summary>
        internal CultureInfo Culture { get; } = culture;

        internal SheetGraph? UnderConstruction { get; set; }

        /// <summary>The managed id of the thread that is reading, or 0.</summary>
        internal volatile int Reader;

        internal ExceptionDispatchInfo? Failure { get; set; }

        internal void Release()
        {
            Package = null;
            Opened?.Close();
            Opened = null;
        }
    }

    /// <summary>
    /// The bytes of the package a load left unread, the document type its workbook part states and
    /// the document properties it holds. A copy the workbook owns: the caller may close its stream,
    /// or write its file again, before anything reads the workbook.
    /// </summary>
    private sealed record LoadedPackage(byte[] Bytes, SpreadsheetDocumentType DocumentType, DocumentProperties Properties);

    /// <summary>
    /// Opens the package without reading the workbook, when the workbook can be read from a copy of
    /// it later with the result a read here would have. Returns false, having read nothing into the
    /// workbook, when the constructor has to read it. Every reason for that is in here.
    /// </summary>
    /// <remarks>
    /// What is wrong with the package itself is still refused here: something that is not a zip
    /// archive or not a package, a binary workbook, a missing workbook part, core properties that
    /// cannot be read. What is wrong inside another part is refused by the first call of
    /// <see cref="Graph"/>.
    /// </remarks>
    /// <param name="options">The options of the load.</param>
    /// <param name="stream">The package, or null when it is <paramref name="file"/>.</param>
    /// <param name="file">The file the package is in, opened as the SDK opens one to read it.</param>
    private bool TryDeferGraph(LoadOptions options, Stream? stream, string? file)
    {
        if (!DefersGraphLoad)
            return false;

        // LoadOptions.EagerLoad: the caller asked the constructor for the whole workbook.
        if (options.EagerLoad)
            return false;

        // The recalculation reads every sheet as soon as the load ends.
        if (options.RecalculateAllFormulas)
            return false;

        // A save of a workbook loaded from an encrypted file writes the model: it encrypts it again.
        if (_encryptedFile is not null || _encryptedStream is not null)
            return false;

        using var opened = stream is null ? File.Open(file!, FileMode.Open, FileAccess.Read, FileShare.Read) : null;
        var source = stream ?? opened!;

        // The copy is taken by seeking, and a package too large to copy is read where it is.
        if (!source.CanSeek || source.Length > MaxDeferredPackageBytes)
            return false;

        var bytes = new byte[source.Length];
        source.Position = 0;
        source.ReadExactly(bytes);

        // Null for a package the SDK has to open: it rewrites a malformed relationship target, or
        // throws what a caller gets for a file that is not a package.
        var package = ReadOnlyPackageOpener.TryOpen(new MemoryStream(bytes, writable: false), out var isStrict);
        if (package is null)
            return false;

        DeferredGraph? deferred = null;
        try
        {
            if (BinaryWorkbook.IsBinaryWorkbook(package))
                throw BinaryWorkbook.NotSupported();

            // A save converts a Strict package, so it is never the package as loaded. And a package
            // without one workbook part of a known type is the SDK's to refuse.
            if (isStrict || DocumentPropertiesReader.DocumentTypeOf(package) is not { } documentType)
                return false;

            // Read into properties of their own: a part this gives up on leaves none behind.
            var properties = new XLWorkbookProperties();
            DocumentPropertiesReader.ReadCoreProperties(package.PackageProperties, properties);
            if (!DocumentPropertiesReader.TryReadCompanyAndManager(package, properties))
                return false;

            Properties = properties;
            deferred = new DeferredGraph(
                new LoadedPackage(bytes, documentType, DocumentProperties.Of(properties)), package, CultureInfo.CurrentCulture);
            _deferredGraph = deferred;
            return true;
        }
        catch (Exception e) when (e is FormatException or IOException or InvalidDataException or ArgumentException
                                      or XmlException or InvalidOperationException)
        {
            // A part the SDK reads differently, or refuses: the constructor's read says which.
            return false;
        }
        finally
        {
            if (deferred is null)
                package.Close();
        }
    }

    /// <summary>
    /// Reads the workbook a load left unread, once. Returns the graph being filled to the thread
    /// that is reading, whose reads of the workbook are part of the load, and the graph as read to
    /// a thread that asked meanwhile.
    /// </summary>
    private SheetGraph LoadGraph()
    {
        var deferred = _deferredGraph ?? throw new InvalidOperationException("The workbook has no model.");
        if (deferred.Reader == Environment.CurrentManagedThreadId)
            return deferred.UnderConstruction!;

        lock (deferred)
        {
            if (_graph is { } read)
                return read;

            deferred.Failure?.Throw();

            var graph = new SheetGraph(this);
            deferred.UnderConstruction = graph;
            deferred.Reader = Environment.CurrentManagedThreadId;
            try
            {
                _calcEngine ??= new XLCalcEngine(deferred.Culture) { Workbook = this };
                var package = deferred.Opened!;
                LoadPackage(() => SpreadsheetDocument.Open(package), readsDocumentProperties: false);
                graph.SharedStringTable.TrimExcess();
            }
            catch (Exception e)
            {
                deferred.Failure = ExceptionDispatchInfo.Capture(e);
                throw;
            }
            finally
            {
                deferred.Reader = 0;
                deferred.UnderConstruction = null;
                deferred.Release();
            }

            Volatile.Write(ref _graph, graph);
            return graph;
        }
    }

    /// <summary>
    /// Returns the graph for a disposal to release, or null when the workbook was never read. It is
    /// then never read: a later call of <see cref="Graph"/> throws <see cref="ObjectDisposedException"/>.
    /// </summary>
    private SheetGraph? CloseGraph()
    {
        if (_deferredGraph is { } deferred)
        {
            lock (deferred)
            {
                if (_graph is null)
                {
                    deferred.Failure ??= ExceptionDispatchInfo.Capture(new ObjectDisposedException(nameof(XLWorkbook)));
                    deferred.Release();
                }
            }
        }

        return _graph;
    }

    /// <summary>
    /// The state every package part is read into and written from, apart from the core properties
    /// and the company and manager of the extended properties, which <see cref="Properties"/> holds.
    /// </summary>
    /// <remarks>
    /// The custom properties are in here although they have a part of their own: reading that part
    /// takes the SDK, which the rest of this is read with, and a workbook that has one is rare.
    /// </remarks>
    private sealed class SheetGraph(XLWorkbook workbook)
    {
        internal XLWorksheets Worksheets { get; } = new(workbook);

        internal List<UnsupportedSheet> UnsupportedSheets { get; } = [];

        internal XLDefinedNames DefinedNames { get; } = new(workbook);

        internal XLPivotCaches PivotCaches { get; } = new(workbook);

        internal XLCustomProperties CustomProperties { get; } = new(workbook);

        internal XLPersons Persons { get; } = new();

        internal SharedStringTable SharedStringTable { get; } = new();

        internal XLInCellImageStore InCellImages { get; } = new();

        internal bool KeepsLoadedRichData { get; set; }

        internal IReadOnlyDictionary<uint, ErrorRichValue> ErrorRichValues { get; set; } = new Dictionary<uint, ErrorRichValue>();

        internal XLIdManager ShapeIdManager { get; set; } = new();

        internal IXLTheme Theme { get; } = new XLTheme
        {
            Text1 = XLColor.FromHtml("#FF000000"),
            Background1 = XLColor.FromHtml("#FFFFFFFF"),
            Text2 = XLColor.FromHtml("#FF1F497D"),
            Background2 = XLColor.FromHtml("#FFEEECE1"),
            Accent1 = XLColor.FromHtml("#FF4F81BD"),
            Accent2 = XLColor.FromHtml("#FFC0504D"),
            Accent3 = XLColor.FromHtml("#FF9BBB59"),
            Accent4 = XLColor.FromHtml("#FF8064A2"),
            Accent5 = XLColor.FromHtml("#FF4BACC6"),
            Accent6 = XLColor.FromHtml("#FFF79646"),
            Hyperlink = XLColor.FromHtml("#FF0000FF"),
            FollowedHyperlink = XLColor.FromHtml("#FF800080")
        };

        internal IXLStyle Style { get; set; } = new XLStyle(null!, DefaultStyle);

        internal XLFont? FirstFont { get; set; }

        internal int? MaxDigitWidth { get; set; }

        internal double RowHeight { get; set; } = DefaultRowHeight;

        internal double? ColumnWidth { get; set; }

        internal IXLPageSetup PageOptions { get; set; } = DefaultPageOptions;

        internal IXLOutline Outline { get; set; } = DefaultOutline;

        internal XLCalculateMode CalculateMode { get; set; } = XLCalculateMode.Default;

        internal bool CalculationOnSave { get; set; }

        internal bool ForceFullCalculation { get; set; }

        internal bool FullCalculationOnLoad { get; set; }

        internal bool FullPrecision { get; set; }

        internal XLReferenceStyle ReferenceStyle { get; set; } = XLReferenceStyle.Default;

        internal bool Use1904DateSystem { get; set; }

        internal XLWorkbookProtection Protection { get; set; } = new(DefaultProtectionAlgorithm);

        internal IXLFileSharing FileSharing { get; } = new XLFileSharing();

        internal bool ShowFormulas { get; set; } = workbook.DefaultShowFormulas;

        internal bool ShowGridLines { get; set; } = workbook.DefaultShowGridLines;

        internal bool ShowOutlineSymbols { get; set; } = workbook.DefaultShowOutlineSymbols;

        internal bool ShowRowColHeaders { get; set; } = workbook.DefaultShowRowColHeaders;

        internal bool ShowRuler { get; set; } = workbook.DefaultShowRuler;

        internal bool ShowWhiteSpace { get; set; } = workbook.DefaultShowWhiteSpace;

        internal bool ShowZeros { get; set; } = workbook.DefaultShowZeros;

        internal bool RightToLeft { get; set; } = workbook.DefaultRightToLeft;

        internal string Author { get; set; } = Environment.UserName;
    }
}
