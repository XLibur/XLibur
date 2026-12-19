namespace XLibur.Excel.Streaming;

/// <summary>
/// A number format as <see cref="IXLNumberFormatBase"/> states it: a built-in id with an empty format, or id -1
/// with a custom format.
/// </summary>
/// <param name="NumberFormatId">The id of a built-in format, or -1 for a custom one.</param>
/// <param name="Format">The format code of a custom format, or empty for a built-in one.</param>
public readonly record struct XLStreamingNumberFormat(int NumberFormatId, string Format);
