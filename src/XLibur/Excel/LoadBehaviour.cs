namespace XLibur.Excel;

/// <summary>
/// The process-wide switches of what a load leaves unread and what a save keeps. Production code
/// reads them here and never sets them. XLibur's tests set them, and <see cref="Reset"/> puts back
/// the values every workbook outside the tests is loaded and saved with.
/// </summary>
internal static class LoadBehaviour
{
    /// <summary>
    /// Whether a load leaves the workbook unread until something asks for it. Off, every load reads
    /// the workbook in the constructor.
    /// </summary>
    internal static bool DefersGraph { get; set; }

    /// <summary>Whether a load leaves any sheet's cells unread. Off, every load reads every sheet.</summary>
    internal static bool DefersCells { get; set; }

    /// <summary>
    /// Whether a load reads the cells of a sheet whose <c>&lt;sheetData&gt;</c> it placed in the part's
    /// bytes with <see cref="IO.Utf8XmlScanner"/>. Off, it reads them with <see cref="System.Xml.XmlReader"/>,
    /// as it reads the cells of every other sheet. The tests turn it off to compare the two.
    /// </summary>
    internal static bool ScansCells { get; set; }

    /// <summary>
    /// Whether a save of a workbook nothing has read writes the package it was loaded from. Most of
    /// XLibur's tests turn it off: they load a workbook and save it without reaching into it, to see
    /// what a save writes from the model, and with this on such a save writes nothing.
    /// </summary>
    internal static bool KeepsUntouchedPackages { get; set; }

    /// <summary>
    /// The largest package a load copies to read the workbook from later. A larger one is read in
    /// the constructor, from the caller's stream or file.
    /// </summary>
    internal static long MaxDeferredPackageBytes { get; set; }

    /// <remarks>
    /// Measured on generated plain workbooks of 28 to 405 MiB, loaded from a file. For a caller who
    /// then reads every cell, the copy adds about its own size to the peak working set, 14 to 21%
    /// over a load in the constructor, and no time. For a caller who only opens the workbook, the
    /// peak is 64 to 75% lower and the open 30 to 90 times faster. The trade does not turn at any
    /// size measured, so the cap only bounds the bytes the copy adds: at 206 MiB they were 19% of
    /// the peak of a full read.
    /// </remarks>
    internal const long DefaultMaxDeferredPackageBytes = 256L * 1024 * 1024;

    static LoadBehaviour() => Reset();

    /// <summary>Puts back the values every workbook outside XLibur's tests is loaded and saved with.</summary>
    internal static void Reset()
    {
        DefersGraph = true;
        DefersCells = true;
        ScansCells = true;
        KeepsUntouchedPackages = true;
        MaxDeferredPackageBytes = DefaultMaxDeferredPackageBytes;
    }
}
