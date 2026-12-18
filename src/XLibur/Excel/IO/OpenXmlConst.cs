namespace XLibur.Excel.IO;

/// <summary>
/// Constants used across writers.
/// </summary>
internal static class OpenXmlConst
{
    public const string Main2006SsNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    public const string StrictMainSsNs = "http://purl.oclc.org/ooxml/spreadsheetml/main";

    public const string XmMain2006 = "http://schemas.microsoft.com/office/excel/2006/main";

    public const string X14Main2009SsNs = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";

    public const string X15Main2010SsNs = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";

    public const string ExtendedPropertiesNs = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";

    public const string CustomPropertiesNs = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties";

    public const string X14Ac2009SsNs = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac";

    public const string X12Ac2011SsNs = "http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac";

    public const string Xml1998Ns = "http://www.w3.org/XML/1998/namespace";

    public const string MarkupCompatibilityNs = "http://schemas.openxmlformats.org/markup-compatibility/2006";

    public const string RelationshipsNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    public const string RevisionNs = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision";

    public const string RichDataNs = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata";

    public const string RichData2Ns = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2";

    /// <summary>DrawingML main namespace, used by the theme part.</summary>
    public const string DrawingMain2006Ns = "http://schemas.openxmlformats.org/drawingml/2006/main";

    /// <summary>DrawingML chart namespace, used by chart parts.</summary>
    public const string DrawingChart2006Ns = "http://schemas.openxmlformats.org/drawingml/2006/chart";

    /// <summary>DrawingML main namespace of ISO Strict.</summary>
    public const string StrictDrawingMainNs = "http://purl.oclc.org/ooxml/drawingml/main"; // NOSONAR: a namespace name, never fetched

    /// <summary>
    /// A raw <see cref="System.Xml.XmlReader"/> sees the namespace as the file wrote it; the SDK's own
    /// readers translate Strict to Transitional.
    /// </summary>
    public static bool IsMainSsNs(string namespaceUri) =>
        namespaceUri == Main2006SsNs || namespaceUri == StrictMainSsNs;

    /// <inheritdoc cref="IsMainSsNs"/>
    public static bool IsDrawingMainNs(string namespaceUri) =>
        namespaceUri == DrawingMain2006Ns || namespaceUri == StrictDrawingMainNs;

    /// <summary>
    /// Valid and shorter than normal true.
    /// </summary>
    public static readonly string TrueValue = "1";

    /// <summary>
    /// Valid and shorter than normal false.
    /// </summary>
    public static readonly string FalseValue = "0";
}
