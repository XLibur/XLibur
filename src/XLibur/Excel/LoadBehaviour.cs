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

    internal const long DefaultMaxDeferredPackageBytes = 64L * 1024 * 1024;

    static LoadBehaviour() => Reset();

    /// <summary>Puts back the values every workbook outside XLibur's tests is loaded and saved with.</summary>
    internal static void Reset()
    {
        DefersGraph = true;
        DefersCells = true;
        KeepsUntouchedPackages = true;
        MaxDeferredPackageBytes = DefaultMaxDeferredPackageBytes;
    }
}
