using System.Collections.Generic;

namespace XLibur.Excel.IO.Binary;

/// <summary>What the other parts take from the styles part by number.</summary>
/// <param name="Fonts">The fonts, for the runs of rich text.</param>
/// <param name="Formats">The differential formats.</param>
/// <param name="FutureFormats">The differential formats kept apart for the extensions.</param>
internal sealed record BinaryStyles(List<BinaryFont> Fonts, List<byte[]> Formats, List<byte[]> FutureFormats)
{
    /// <summary>
    /// The formats the rules that are extensions name. The specification has them name the ones kept
    /// apart. Excel writes none of those, and its rules name the others.
    /// </summary>
    internal List<byte[]> ExtensionFormats => FutureFormats.Count > 0 ? FutureFormats : Formats;
}
