using System.IO;

namespace XLibur.Excel.IO.Packaging;

/// <summary>
/// Markup cut out of a part that was taken unchecked (<see cref="PartDepthGuard.OpenUnchecked"/>),
/// and has passed <see cref="PartDepthGuard.Check(Stream, string)"/> since. The only form in which
/// such markup reaches a reader of the SDK.
/// </summary>
internal sealed class CheckedMarkup
{
    private CheckedMarkup(byte[] bytes) => Bytes = bytes;

    internal byte[] Bytes { get; }

    /// <summary>Checks <paramref name="markup"/>, and throws when it nests too deep.</summary>
    /// <param name="markup">A document, or the start of one.</param>
    /// <param name="partName">The part it was cut out of, as the package names it.</param>
    internal static CheckedMarkup Check(byte[] markup, string partName)
    {
        using var stream = new MemoryStream(markup, writable: false);
        PartDepthGuard.Check(stream, partName);
        return new CheckedMarkup(markup);
    }

    internal MemoryStream OpenRead() => new(Bytes, writable: false);
}
