using XLibur.Examples;
using XLibur.Excel;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using XLibur.Tests.Utils;
using Path = System.IO.Path;
using System.Threading.Tasks;

namespace XLibur.Tests;

internal static class TestHelper
{
    public static string CurrencySymbol => Thread.CurrentThread.CurrentCulture.NumberFormat.CurrencySymbol;

    private static string TestsOutputDirectory => Path.Combine(Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) ?? throw new InvalidOperationException(), "Generated");

    private const string ActualTestResultPostFix = "";
    private static readonly string ExampleTestsOutputDirectory = Path.Combine(TestsOutputDirectory, "Examples");

    private const bool CompareWithResources = true;

    private static readonly ResourceFileExtractor Extractor = new(".Resource.");

    public static void SaveWorkbook(XLWorkbook workbook, params string[] fileNameParts)
    {
        workbook.SaveAs(Path.Combine(new[] { TestsOutputDirectory }.Concat(fileNameParts).ToArray()), true);
    }

    // Because different fonts are installed on Unix,
    // the column widths after AdjustToContents() will
    // cause the tests to fail.
    // Therefore, we ignore the width attribute when running on Unix
    public static bool StripColumnWidths => IsRunningOnUnix;

    private static bool IsRunningOnUnix
    {
        get
        {
            var p = (int)Environment.OSVersion.Platform;
            return p is 4 or 6 or 128;
        }
    }

    public static async Task RunTestExample<T>(string filePartName, bool evaluateFormulae = false)
        where T : IXLExample, new()
    {
        // Make sure tests run on a deterministic culture
        Thread.CurrentThread.CurrentCulture = new System.Globalization.CultureInfo("en-US");

        var example = new T();
        var pathParts = filePartName.Split(['\\']);
        var filePath1 = Path.Combine(new List<string> { ExampleTestsOutputDirectory }.Concat(pathParts).ToArray());

        var extension = Path.GetExtension(filePath1);
        var directory = Path.GetDirectoryName(filePath1);

        var fileName = Path.GetFileNameWithoutExtension(filePath1);
        fileName += ActualTestResultPostFix;
        fileName = Path.ChangeExtension(fileName, extension);

        filePath1 = Path.Combine(directory ?? throw new InvalidOperationException(), "z" + fileName);
        var filePath2 = Path.Combine(directory, fileName);

        //Run test
        example.Create(filePath1);
        using (var wb = new XLWorkbook(filePath1))
            wb.SaveAs(filePath2, validate: true, evaluateFormulae);

        // Also load from template and save it again - but not necessary to test against reference file
        // We're just testing that it can save.
        using (var ms = new MemoryStream())
        using (var wb = XLWorkbook.OpenFromTemplate(filePath1))
            wb.SaveAs(ms, validate: true, evaluateFormulae);

        if (CompareWithResources)
        {
            var resourcePath = "Examples." + filePartName.Replace('\\', '.').TrimStart('.');
            using var streamExpected = Extractor.ReadFileFromResourceToStream(resourcePath);
            using var streamActual = File.OpenRead(filePath2);
            var success = ExcelDocsComparer.Compare(streamActual, streamExpected, out var message);
            var formattedMessage =
                $"Actual file '{filePath2}' is different than the expected file '{resourcePath}'. The difference is: '{message}'";

            await Assert.That(success).IsTrue().Because(formattedMessage);
        }
    }

    /// <summary>
    /// Create a workbook and compare it with a saved resource.
    /// </summary>
    /// <param name="workbookGenerator">A function that gets an empty workbook and fills it with data.</param>
    /// <param name="referenceResource">Reference workbook saved in resources</param>
    /// <param name="evaluateFormulae">Should formulas of created workbook be evaluated and values saved?</param>
    /// <param name="validate">Should the created workbook be validated during by OpenXmlSdk validator?</param>
    public static async Task CreateAndCompare(Action<XLWorkbook> workbookGenerator, string referenceResource, bool evaluateFormulae = false, bool validate = true)
    {
        await CreateAndCompare(() =>
        {
            var wb = new XLWorkbook();
            workbookGenerator(wb);
            return wb;
        }, referenceResource, evaluateFormulae, validate);
    }

    /// <param name="workbookGenerator">A function that creates the workbook to save.</param>
    /// <param name="referenceResource">Reference workbook saved in resources</param>
    /// <param name="evaluateFormulae">Should formulas of created workbook be evaluated and values saved?</param>
    /// <param name="validate">Should the created workbook be validated during by OpenXmlSdk validator?</param>
    /// <param name="rewriteUnchangedSheets">
    /// Should the save write every sheet from the model (<see cref="SaveOptions.RewriteUnchangedSheets"/>)?
    /// For a generator that loads a workbook and saves it before returning it: the references of
    /// those tests hold what the model writes, which the second save wrote until it learnt to keep
    /// what the first one wrote (#719).
    /// </param>
    public static async Task CreateAndCompare(Func<IXLWorkbook> workbookGenerator, string referenceResource, bool evaluateFormulae = false, bool validate = true,
        bool rewriteUnchangedSheets = false)
    {
        Thread.CurrentThread.CurrentCulture = new System.Globalization.CultureInfo("en-US");

        var pathParts = referenceResource.Split(['\\']);
        var filePath1 = Path.Combine(new List<string>() { TestsOutputDirectory }.Concat(pathParts).ToArray());

        var extension = Path.GetExtension(filePath1);
        var directory = Path.GetDirectoryName(filePath1);

        var fileName = Path.GetFileNameWithoutExtension(filePath1);
        fileName += ActualTestResultPostFix;
        fileName = Path.ChangeExtension(fileName, extension);

        var filePath2 = Path.Combine(directory ?? throw new InvalidOperationException(), fileName);

        using (var wb = workbookGenerator.Invoke())
        {
            wb.SaveAs(filePath2, new SaveOptions
            {
                ValidatePackage = validate,
                EvaluateFormulasBeforeSaving = evaluateFormulae,
                GenerateCalculationChain = true,
                RewriteUnchangedSheets = rewriteUnchangedSheets,
            });
        }

        if (CompareWithResources)
        {
            var resourcePath = referenceResource.Replace('\\', '.').TrimStart('.');
            using var streamExpected = Extractor.ReadFileFromResourceToStream(resourcePath);
            using var streamActual = File.OpenRead(filePath2);
            var success = ExcelDocsComparer.Compare(streamActual, streamExpected, out var message);
            var formattedMessage =
                $"Actual file '{filePath2}' is different than the expected file '{resourcePath}'. The difference is: '{message}'";

            await Assert.That(success).IsTrue().Because(formattedMessage);
        }
    }

    /// <summary>
    /// Load a file from the <paramref name="loadResourcePath"/>, modify it, save it through XLibur
    /// and compare the saved file against the <paramref name="expectedOutputResourcePath"/>.
    /// </summary>
    /// <remarks>Useful for checking whether we can load data from Excel and save it while keeping various feature in the OpenXML intact.</remarks>
    public static async Task LoadModifyAndCompare(string loadResourcePath, Action<XLWorkbook> modify, string expectedOutputResourcePath, bool evaluateFormulae = false, bool validate = true)
    {
        using var stream = GetStreamFromResource(GetResourcePath(loadResourcePath));
        using var ms = new MemoryStream();
        await CreateAndCompare(() =>
        {
            var wb = new XLWorkbook(stream);
            modify(wb);
            wb.SaveAs(ms, validate);
            return wb;
        }, expectedOutputResourcePath, evaluateFormulae, validate, rewriteUnchangedSheets: true);
    }

    /// <summary>
    /// Load a file from the <paramref name="loadResourcePath"/>, save it through XLibur without modifications
    /// and compare the saved file against the <paramref name="expectedOutputResourcePath"/>.
    /// </summary>
    /// <remarks>Useful for checking whether we can load data from Excel and save it while keeping various feature in the OpenXML intact.</remarks>
    public static async Task LoadSaveAndCompare(string loadResourcePath, string expectedOutputResourcePath, bool evaluateFormulae = false, bool validate = true)
    {
        await LoadModifyAndCompare(loadResourcePath, _ => { }, expectedOutputResourcePath, evaluateFormulae, validate);
    }

    /// <summary>
    /// A testing method to load a workbook from resource and assert the state of the loaded workbook.
    /// </summary>
    // The assert callbacks take Func<..., Task> rather than Action: TUnit assertions are
    // awaitable, so a callback that asserts must be awaited or the assertion never runs.
    public static async Task LoadAndAssert(Func<XLWorkbook, Task> assertWorkbook, string loadResourcePath, LoadOptions options = null!)
    {
        using var stream = GetStreamFromResource(GetResourcePath(loadResourcePath));
        using var wb = new XLWorkbook(stream, options ?? new LoadOptions());

        await assertWorkbook(wb);
    }

    /// <summary>
    /// A testing method to load a workbook with a single worksheet from resource and assert
    /// the state of the loaded workbook.
    /// </summary>
    public static async Task LoadAndAssert(Func<XLWorkbook, IXLWorksheet, Task> assertWorksheet, string loadResourcePath, LoadOptions options = null!)
    {
        await LoadAndAssert(async wb =>
        {
            var ws = wb.Worksheets.Single();
            await assertWorksheet(wb, ws);
        }, loadResourcePath, options);
    }

    public static string GetResourcePath(string filePartName)
    {
        return filePartName.Replace('\\', '.').TrimStart('.');
    }

    public static Stream GetStreamFromResource(string resourcePath)
    {
        return Extractor.ReadFileFromResourceToStream(resourcePath);
    }

    /// <summary>
    /// A writable, seekable, in-memory copy of an embedded test resource, rewound to the start.
    /// </summary>
    /// <remarks>
    /// A copy rather than the manifest stream itself, so a test can rewrite parts of the package in
    /// place, or read it again after a workbook has been loaded from it.
    /// </remarks>
    /// <param name="filePartName">The resource path under <c>Resource</c>, e.g. <c>@"Other\Slicers\Fixture.xlsx"</c>.</param>
    public static MemoryStream OpenResource(string filePartName)
    {
        using var resource = GetStreamFromResource(GetResourcePath(filePartName));
        var ms = new MemoryStream();
        resource.CopyTo(ms);
        ms.Position = 0;
        return ms;
    }

    /// <summary>
    /// Loads a workbook from an in-memory copy of an embedded test resource.
    /// </summary>
    /// <remarks>
    /// The copy is deliberately left open: a workbook reads its source stream again on save, to
    /// carry over the parts it did not load, so the stream has to live as long as the workbook.
    /// </remarks>
    public static XLWorkbook LoadWorkbook(string filePartName) => new(OpenResource(filePartName));

    /// <summary>
    /// Loads an embedded test resource and saves it unchanged, returning the saved package rewound
    /// to the start.
    /// </summary>
    public static MemoryStream LoadAndSave(string filePartName, bool validate = false)
    {
        using var source = GetStreamFromResource(GetResourcePath(filePartName));
        using var wb = new XLWorkbook(source);
        var ms = new MemoryStream();
        wb.SaveAs(ms, validate);
        ms.Position = 0;
        return ms;
    }

    /// <summary>
    /// Saves <paramref name="workbook"/> through the OpenXML validator and returns the package,
    /// rewound to the start.
    /// </summary>
    public static MemoryStream SaveValidated(IXLWorkbook workbook)
    {
        var ms = new MemoryStream();
        workbook.SaveAs(ms, validate: true);
        ms.Position = 0;
        return ms;
    }

    /// <summary>
    /// Saves <paramref name="workbook"/> to memory and loads the result as a new workbook. The
    /// original is left open; a test that means to prove nothing survives in memory disposes it
    /// before reloading, and does not use this.
    /// </summary>
    public static XLWorkbook SaveAndReload(IXLWorkbook workbook, SaveOptions? options = null)
    {
        var ms = new MemoryStream();
        if (options is null)
            workbook.SaveAs(ms);
        else
            workbook.SaveAs(ms, options);

        ms.Position = 0;

        // The stream stays open for the same reason as in LoadWorkbook.
        return new XLWorkbook(ms);
    }

    public static async Task LoadFile(string filePartName)
    {
        using var stream = GetStreamFromResource(GetResourcePath(filePartName));
        await Assert.That(() => LoadAndReadEverySheet(stream)).ThrowsNothing();
    }

    /// <summary>
    /// Loads the package and reads the cells of every sheet. The constructor leaves the workbook
    /// unread until something asks for it, and a plain sheet's cells until one is asked for.
    /// </summary>
    private static void LoadAndReadEverySheet(Stream package)
    {
        using var wb = new XLWorkbook(package);
        foreach (var ws in wb.Worksheets)
            _ = ws.LastCellUsed();
    }

    public static IEnumerable<string> ListResourceFiles(Func<string, bool> predicate = null!)
    {
        return Extractor.GetFileNames(predicate);
    }

    /// <summary>
    /// A method for testing of a saving and loading capability of XLibur. Use this
    /// method to check properties are correctly saved and loaded.
    /// </summary>
    /// <remarks>This method is specialized, so it only works on one sheet.</remarks>
    /// <param name="createWorksheet">
    /// Method to setup a worksheet that will be saved and the saved file will be compared to
    /// <paramref name="referenceResource"/>.
    /// </param>
    /// <param name="assertLoadedWorkbook">
    /// <paramref name="referenceResource"/> will be loaded and this method will check that it
    /// was loaded correctly (i.e. properties are what was set in <paramref name="createWorksheet"/>).
    /// </param>
    /// <param name="referenceResource">Saved reference file.</param>
    public static async Task CreateSaveLoadAssert(Action<XLWorkbook, IXLWorksheet> createWorksheet, Func<XLWorkbook, IXLWorksheet, Task> assertLoadedWorkbook, string referenceResource)
    {
        await CreateAndCompare(wb =>
        {
            var ws = wb.AddWorksheet();
            createWorksheet(wb, ws);
        }, referenceResource);
        await LoadAndAssert(assertLoadedWorkbook, referenceResource);
    }

    /// <summary>
    /// Basically can survive through save and load cycle. Doesn't check against actual file.
    /// Useful for testing is internal structures are correctly initialized after load.
    /// </summary>
    /// <param name="createWorksheet">Code to create a workbook.</param>
    /// <param name="assertLoadedWorkbook">Method to assert that workbook was loaded correctly.</param>
    /// <param name="validate">Whether to validate the workbook on save.</param>
    /// <param name="evaluateFormulas">Whether to evaluate formulas on save.</param>
    public static async Task CreateSaveLoadAssert(Action<XLWorkbook, IXLWorksheet> createWorksheet, Func<XLWorkbook, IXLWorksheet, Task> assertLoadedWorkbook, bool validate = true, bool evaluateFormulas = false)
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet();
            createWorksheet(wb, ws);
            wb.SaveAs(ms, validate, evaluateFormulas);
        }

        using (var wb = new XLWorkbook(ms))
        {
            var ws = wb.Worksheets.Single();
            await assertLoadedWorkbook(wb, ws);
        }
    }
}
