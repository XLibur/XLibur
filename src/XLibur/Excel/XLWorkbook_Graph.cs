using System;
using System.Collections.Generic;
using XLibur.Excel.IO;
using static XLibur.Excel.XLProtectionAlgorithm;

namespace XLibur.Excel;

public partial class XLWorkbook
{
    private readonly SheetGraph _graph;

    /// <summary>
    /// Everything the workbook holds besides its document properties. The one way to it, so that a
    /// load can leave it unread until something asks for it.
    /// </summary>
    private SheetGraph Graph => _graph;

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
