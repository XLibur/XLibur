using System;

namespace XLibur.Excel.Streaming;

/// <summary>Options for <see cref="XLStreamingReader.Open(System.IO.Stream, XLStreamingReaderOptions?)"/>.</summary>
public sealed class XLStreamingReaderOptions
{
    /// <summary>
    /// Whether to read the text of each formula into <see cref="XLStreamingCell.FormulaA1"/>. Default value is
    /// <c>false</c>. Each formula cell then allocates a string.
    /// </summary>
    public bool ReadFormulas { get; set; }

    /// <summary>
    /// The password of a password-protected workbook, as <see cref="LoadOptions.Password"/>. Default value is
    /// <c>null</c>.
    /// </summary>
    public string? Password { get; set; }

    /// <summary>
    /// The most bytes the entries of the package may hold once inflated, all together, as
    /// <see cref="LoadOptions.MaxUncompressedSize"/>. Default value is 1 GiB.
    /// </summary>
    /// <exception cref="ArgumentOutOfRangeException">The value is not positive.</exception>
    public long MaxUncompressedSize
    {
        get;
        set
        {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(value);
            field = value;
        }
    } = LoadOptions.DefaultMaxUncompressedSize;
}
