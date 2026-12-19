namespace XLibur.Excel.Streaming;

/// <summary>A worksheet as the workbook lists it. See <see cref="XLStreamingReader.Worksheets"/>.</summary>
public sealed class XLStreamingSheetInfo
{
    internal XLStreamingSheetInfo(string name, int position, XLWorksheetVisibility visibility, string? partName,
        XLStreamingReader owner)
    {
        Name = name;
        Position = position;
        Visibility = visibility;
        PartName = partName;
        Owner = owner;
    }

    /// <summary>The name of the worksheet.</summary>
    public string Name { get; }

    /// <summary>
    /// The 1-based position of the sheet in the workbook, as <see cref="IXLWorksheet.Position"/> gives it. A
    /// chartsheet takes a position too, so positions can skip a number.
    /// </summary>
    public int Position { get; }

    /// <summary>Whether the worksheet is visible, hidden or very hidden.</summary>
    public XLWorksheetVisibility Visibility { get; }

    /// <summary>The zip entry of the worksheet's part, or null for a sheet with no part, which has no cells.</summary>
    internal string? PartName { get; }

    internal XLStreamingReader Owner { get; }
}
