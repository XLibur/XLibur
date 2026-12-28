using System;
using System.Drawing;
using XLibur.Graphics;

namespace XLibur.Excel;

/// <summary>
/// A class that defines various aspects of a newly created workbook.
/// </summary>
public class LoadOptions
{
    /// <summary>
    /// A graphics engine that will be used for workbooks without explicitly set engine.
    /// </summary>
    public static IXLGraphicEngine? DefaultGraphicEngine { internal get; set; }

    /// <summary>
    /// A font engine that will be used for workbooks without explicitly set font engine.
    /// </summary>
    public static IXLFontEngine? DefaultFontEngine { get; set; }

    /// <summary>
    /// Should all formulas in a workbook be recalculated during a load? Default value is <c>false</c>.
    /// </summary>
    /// <remarks>
    /// When this is <c>true</c>, a workbook containing a circular reference still opens: the load
    /// leaves the cells of the cycle, and the formulas that depend on them, dirty, and calculates the
    /// rest. Reading one of those cells then throws
    /// <see cref="XLibur.Excel.CalcEngine.Exceptions.XLCircularReferenceException"/>. A workbook
    /// holding a formula the parser cannot read, or one that uses a feature XLibur does not evaluate,
    /// opens the same way, and reading that cell throws
    /// <see cref="XLibur.Excel.CalcEngine.ExpressionParseException"/> or
    /// <see cref="NotImplementedException"/>.
    /// </remarks>
    public bool RecalculateAllFormulas { get; set; } = false;

    /// <summary>
    /// Should the constructor read the whole workbook, every cell of every sheet included? Default
    /// value is <c>false</c>.
    /// </summary>
    /// <remarks>
    /// By default the constructor reads the package and the document properties. It reads the rest
    /// of the workbook the first time a member reaches into it (any member other than
    /// <see cref="XLWorkbook.Properties"/>, <c>Save</c>, <c>SaveAs</c>, <c>Dispose</c> and the constant
    /// <c>Default*</c> values), and the cells of a sheet without formulas when one of them is first
    /// read. A part or a cell that cannot be read then fails that first use, not the constructor.
    /// <para>
    /// The cells of a sheet are read with the rest of the workbook, not on first read, when:
    /// </para>
    /// <list type="bullet">
    /// <item>the sheet's part is larger than 16 MiB uncompressed, so it is streamed instead of kept;</item>
    /// <item>a cell has a formula, an inline string, or a <c>cm</c>, <c>vm</c> or <c>ph</c> attribute;</item>
    /// <item>the sheet has comments, threaded comments, tables or pivot tables;</item>
    /// <item>the workbook has a rich-text shared string, or a rich value part, which holds images in cells
    /// and errors newer than Excel 2007;</item>
    /// <item><see cref="RecalculateAllFormulas"/> is set;</item>
    /// <item>the sheets already waiting keep more than 64 MiB of the file between them.</item>
    /// </list>
    /// <para>
    /// Set this to <c>true</c> to have every such failure thrown by the constructor, for example to
    /// validate an uploaded file, or to pay for the whole load at a time of your choosing. The load
    /// then takes longer, and a save always writes the workbook from the model: it does not keep
    /// the loaded file for a workbook that only had its properties changed.
    /// </para>
    /// </remarks>
    public bool EagerLoad { get; set; } = false;

    /// <summary>
    /// Password used to decrypt a password-protected workbook. Default value is <c>null</c>, which
    /// is correct for the unencrypted files that make up nearly all input.
    /// </summary>
    /// <remarks>
    /// Only consulted when the file turns out to be encrypted, so setting it for a file that isn't
    /// encrypted is harmless and setting it wrongly for one that is throws
    /// <see cref="Exceptions.XLInvalidPasswordException"/>. This is the password that encrypts the
    /// whole file, unrelated to workbook and sheet protection, which control edit permissions
    /// inside a file that anyone can open.
    /// <para>
    /// When the file was encrypted, the password is retained for the lifetime of the workbook so
    /// that <c>Save</c> can write it back encrypted. It is an ordinary string, as passwords are
    /// throughout this API, so it lives until the GC reclaims it; keep the workbook short-lived if
    /// that matters to your threat model.
    /// </para>
    /// </remarks>
    public string? Password { get; set; }

    /// <summary>
    /// The most bytes the entries of a package may hold once inflated, all together. Default value
    /// is 1 GiB.
    /// </summary>
    /// <remarks>
    /// A package is a zip archive, and a small one can inflate to gigabytes. The constructor checks
    /// the sizes the archive declares before it inflates anything, and throws
    /// <see cref="IO.PartStructureException"/>, naming the largest entry, for a package over the
    /// limit. The default is far above what real workbooks hold. Lower it to bound the memory and
    /// time an open of an untrusted file can take, or set <see cref="long.MaxValue"/> to open a
    /// package of any size. <see cref="XLWorkbook.OpenFromTemplate"/> takes no options, and opens a
    /// template under the default. An .xlsb is converted to an .xlsx, whose parts have the same limit.
    /// </remarks>
    /// <exception cref="ArgumentOutOfRangeException">The value is not positive.</exception>
    public long MaxUncompressedSize
    {
        get;
        set
        {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(value);
            field = value;
        }
    } = DefaultMaxUncompressedSize;

    /// <summary>The default of <see cref="MaxUncompressedSize"/>.</summary>
    internal const long DefaultMaxUncompressedSize = 1L << 30;

    /// <summary>
    /// Graphic engine used by the workbook.
    /// </summary>
    public IXLGraphicEngine? GraphicEngine { get; set; }

    /// <summary>
    /// Font engine used by the workbook for text measurement and font metrics.
    /// </summary>
    /// <remarks>
    /// Resolution order: <see cref="FontEngine"/> if set, then <see cref="DefaultFontEngine"/>,
    /// then the workbook's <see cref="GraphicEngine"/> if it implements <see cref="IXLFontEngine"/>,
    /// otherwise a <see cref="GraphicEngineFontAdapter"/> wrapping the graphic engine.
    /// If no font engine or graphic engine is available, an <see cref="System.InvalidOperationException"/> is thrown.
    /// </remarks>
    public IXLFontEngine? FontEngine { get; set; }

    /// <summary>
    /// DPI for the workbook. Default is 96.
    /// </summary>
    /// <remarks>Used in various places, e.g., determining a physical size of an image without a DPI or to determine a size of a text in a cell.</remarks>
    public Point Dpi
    {
        get;
        set => field = value is { X: > 0, Y: > 0 } ? value : throw new ArgumentException("DPI must be positive");
    } = new(96, 96);
}
