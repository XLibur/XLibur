namespace XLibur.Excel.IO.Packaging;

/// <summary>
/// What a zip archive records of a part's content. A save compares it with what an earlier save wrote,
/// to tell without reading the part whether something else has written the part since.
/// </summary>
internal readonly record struct PartChecksum(uint Crc, long Length);
