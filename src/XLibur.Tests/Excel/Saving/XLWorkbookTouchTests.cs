using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Threading.Tasks;
using XLibur.Excel;
using XLibur.Tests.Utils;
using Algorithm = XLibur.Excel.XLProtectionAlgorithm.Algorithm;
using SaveOptions = XLibur.Excel.SaveOptions;

namespace XLibur.Tests.Excel.Saving;

/// <summary>
/// A load leaves the workbook unread, and a save keeps the package it was loaded from, until a
/// caller reaches the model (<see cref="XLWorkbook.IsGraphLoaded"/>). Every public instance member
/// of <see cref="XLWorkbook"/> is listed here, either as one that reaches the model or as one that
/// does not, so a member added later fails <see cref="Every_public_member_is_listed"/> until it is
/// listed. One that reaches the model without reading it would work on a workbook that is not
/// there, and <see cref="A_member_that_reaches_the_model_reads_the_workbook"/> fails for it.
/// </summary>
public class XLWorkbookTouchTests
{
    private bool _suiteDefersGraphLoad;

    // The suite is serial, so the switches cannot reach a test running beside these.
    [Before(HookType.Test)]
    public void KeepUntouchedPackages()
    {
        _suiteDefersGraphLoad = XLWorkbook.DefersGraphLoad;
        XLWorkbook.DefersGraphLoad = true;
        XLWorkbook.KeepsUntouchedPackages = true;
    }

    [After(HookType.Test)]
    public void WriteTheModelAgain()
    {
        XLWorkbook.DefersGraphLoad = _suiteDefersGraphLoad;
        XLWorkbook.KeepsUntouchedPackages = false;
    }

    private static readonly Dictionary<string, Action<XLWorkbook>> ReachesTheModel = new()
    {
        ["get_Worksheets()"] = wb => _ = wb.Worksheets,
        ["get_DefinedNames()"] = wb => _ = wb.DefinedNames,
        ["get_Theme()"] = wb => _ = wb.Theme,
        ["get_PivotCaches()"] = wb => _ = wb.PivotCaches,
        ["get_Style()"] = wb => _ = wb.Style,
        ["set_Style(IXLStyle)"] = wb => wb.Style = XLWorkbook.DefaultStyle,
        ["get_RowHeight()"] = wb => _ = wb.RowHeight,
        ["set_RowHeight(Double)"] = wb => wb.RowHeight = 20,
        ["get_ColumnWidth()"] = wb => _ = wb.ColumnWidth,
        ["set_ColumnWidth(Double)"] = wb => wb.ColumnWidth = 12,
        ["get_PageOptions()"] = wb => _ = wb.PageOptions,
        ["set_PageOptions(IXLPageSetup)"] = wb => wb.PageOptions = XLWorkbook.DefaultPageOptions,
        ["get_Outline()"] = wb => _ = wb.Outline,
        ["set_Outline(IXLOutline)"] = wb => wb.Outline = XLWorkbook.DefaultOutline,
        ["get_CalculateMode()"] = wb => _ = wb.CalculateMode,
        ["set_CalculateMode(XLCalculateMode)"] = wb => wb.CalculateMode = XLCalculateMode.Manual,
        ["get_CalculationOnSave()"] = wb => _ = wb.CalculationOnSave,
        ["set_CalculationOnSave(Boolean)"] = wb => wb.CalculationOnSave = true,
        ["get_ForceFullCalculation()"] = wb => _ = wb.ForceFullCalculation,
        ["set_ForceFullCalculation(Boolean)"] = wb => wb.ForceFullCalculation = true,
        ["get_FullCalculationOnLoad()"] = wb => _ = wb.FullCalculationOnLoad,
        ["set_FullCalculationOnLoad(Boolean)"] = wb => wb.FullCalculationOnLoad = true,
        ["get_FullPrecision()"] = wb => _ = wb.FullPrecision,
        ["set_FullPrecision(Boolean)"] = wb => wb.FullPrecision = true,
        ["get_ReferenceStyle()"] = wb => _ = wb.ReferenceStyle,
        ["set_ReferenceStyle(XLReferenceStyle)"] = wb => wb.ReferenceStyle = XLReferenceStyle.R1C1,
        ["get_CustomProperties()"] = wb => _ = wb.CustomProperties,
        ["get_ShowFormulas()"] = wb => _ = wb.ShowFormulas,
        ["set_ShowFormulas(Boolean)"] = wb => wb.ShowFormulas = true,
        ["get_ShowGridLines()"] = wb => _ = wb.ShowGridLines,
        ["set_ShowGridLines(Boolean)"] = wb => wb.ShowGridLines = false,
        ["get_ShowOutlineSymbols()"] = wb => _ = wb.ShowOutlineSymbols,
        ["set_ShowOutlineSymbols(Boolean)"] = wb => wb.ShowOutlineSymbols = false,
        ["get_ShowRowColHeaders()"] = wb => _ = wb.ShowRowColHeaders,
        ["set_ShowRowColHeaders(Boolean)"] = wb => wb.ShowRowColHeaders = false,
        ["get_ShowRuler()"] = wb => _ = wb.ShowRuler,
        ["set_ShowRuler(Boolean)"] = wb => wb.ShowRuler = false,
        ["get_ShowWhiteSpace()"] = wb => _ = wb.ShowWhiteSpace,
        ["set_ShowWhiteSpace(Boolean)"] = wb => wb.ShowWhiteSpace = false,
        ["get_ShowZeros()"] = wb => _ = wb.ShowZeros,
        ["set_ShowZeros(Boolean)"] = wb => wb.ShowZeros = false,
        ["get_RightToLeft()"] = wb => _ = wb.RightToLeft,
        ["set_RightToLeft(Boolean)"] = wb => wb.RightToLeft = true,
        ["get_FileSharing()"] = wb => _ = wb.FileSharing,
        ["get_Persons()"] = wb => _ = wb.Persons,
        ["get_Use1904DateSystem()"] = wb => _ = wb.Use1904DateSystem,
        ["set_Use1904DateSystem(Boolean)"] = wb => wb.Use1904DateSystem = true,
        ["SetUse1904DateSystem()"] = wb => wb.SetUse1904DateSystem(),
        ["SetUse1904DateSystem(Boolean)"] = wb => wb.SetUse1904DateSystem(false),
        ["get_Author()"] = wb => _ = wb.Author,
        ["set_Author(String)"] = wb => wb.Author = "Somebody",
        ["DefinedName(String)"] = wb => wb.DefinedName("Name1"),
        ["TryGetWorksheet(String, IXLWorksheet&)"] = wb => wb.TryGetWorksheet("Data", out IXLWorksheet? _),
        ["RangeFromFullAddress(String, IXLWorksheet&)"] = wb => wb.RangeFromFullAddress("Data!A1:A2", out _),
        ["CellFromFullAddress(String, IXLWorksheet&)"] = wb => wb.CellFromFullAddress("Data!A1", out _),
        ["Table(String, StringComparison)"] = wb => wb.Table("Table1"),
        ["Worksheet(String)"] = wb => wb.Worksheet("Data"),
        ["Worksheet(Int32)"] = wb => wb.Worksheet(1),
        ["CustomProperty(String)"] = wb => wb.CustomProperty("Custom"),
        ["FindCells(Func`2)"] = wb => wb.FindCells(_ => false),
        ["FindRows(Func`2)"] = wb => wb.FindRows(_ => false),
        ["FindColumns(Func`2)"] = wb => wb.FindColumns(_ => false),
        ["Search(String, CompareOptions, Boolean)"] = wb => wb.Search("x", CompareOptions.Ordinal),
        ["Cell(String)"] = wb => wb.Cell("Name1"),
        ["Cells(String)"] = wb => wb.Cells("Name1"),
        ["Range(String)"] = wb => wb.Range("Name1"),
        ["Ranges(String)"] = wb => wb.Ranges("Name1"),
        ["AddWorksheet()"] = wb => wb.AddWorksheet(),
        ["AddWorksheet(Int32)"] = wb => wb.AddWorksheet(1),
        ["AddWorksheet(String)"] = wb => wb.AddWorksheet("Added"),
        ["AddWorksheet(String, Int32)"] = wb => wb.AddWorksheet("Added", 1),
        ["AddWorksheet(DataSet)"] = wb => wb.AddWorksheet(new DataSet()),
        ["AddWorksheet(IXLWorksheet)"] = wb =>
        {
            using var other = new XLWorkbook();
            wb.AddWorksheet(other.AddWorksheet("Other"));
        },
        ["AddWorksheet(DataTable)"] = wb => wb.AddWorksheet(Table("Added")),
        ["AddWorksheet(DataTable, String)"] = wb => wb.AddWorksheet(Table("Table"), "Added"),
        ["AddWorksheet(DataTable, String, String)"] = wb => wb.AddWorksheet(Table("Table"), "Added", "Table2"),
        ["Evaluate(String)"] = wb => wb.Evaluate("1+2"),
        ["TryEvaluate(String)"] = wb => wb.TryEvaluate("1+2"),
        ["RecalculateAllFormulas()"] = wb => wb.RecalculateAllFormulas(),
        ["get_LockStructure()"] = wb => _ = wb.LockStructure,
        ["set_LockStructure(Boolean)"] = wb => wb.LockStructure = true,
        ["SetLockStructure(Boolean)"] = wb => wb.SetLockStructure(true),
        ["get_LockWindows()"] = wb => _ = wb.LockWindows,
        ["set_LockWindows(Boolean)"] = wb => wb.LockWindows = true,
        ["SetLockWindows(Boolean)"] = wb => wb.SetLockWindows(true),
        ["get_IsPasswordProtected()"] = wb => _ = wb.IsPasswordProtected,
        ["get_IsProtected()"] = wb => _ = wb.IsProtected,
        ["Protect(Algorithm)"] = wb => wb.Protect(Algorithm.SHA512),
        ["Protect(XLWorkbookProtectionElements)"] = wb => wb.Protect(XLWorkbookProtectionElements.Windows),
        ["Protect(Algorithm, XLWorkbookProtectionElements)"] = wb =>
            wb.Protect(Algorithm.SHA512, XLWorkbookProtectionElements.Windows),
        ["Protect(String, Algorithm)"] = wb => wb.Protect("password", Algorithm.SHA512),
        ["Protect(String, Algorithm, XLWorkbookProtectionElements)"] = wb =>
            wb.Protect("password", Algorithm.SHA512, XLWorkbookProtectionElements.Windows),
        ["Unprotect()"] = wb => wb.Unprotect(),
        ["Unprotect(String)"] = wb => IgnoreWrongPassword(() => wb.Unprotect("password")),
        ["IXLProtectable<>.get_Protection()"] = wb => _ = Protectable(wb).Protection,
        ["IXLProtectable<>.set_Protection(IXLWorkbookProtection)"] = wb =>
        {
            using var other = new XLWorkbook();
            Protectable(wb).Protection = other.Protect();
        },
        ["IXLProtectable<>.Protect(XLWorkbookProtectionElements)"] = wb =>
            Protectable(wb).Protect(XLWorkbookProtectionElements.Windows),
        ["IXLProtectable<>.Protect(Algorithm, XLWorkbookProtectionElements)"] = wb =>
            Protectable(wb).Protect(Algorithm.SHA512, XLWorkbookProtectionElements.Windows),
        ["IXLProtectable<>.Protect(String, Algorithm, XLWorkbookProtectionElements)"] = wb =>
            Protectable(wb).Protect("password", Algorithm.SHA512, XLWorkbookProtectionElements.Windows),
        ["IXLProtectable.Protect(Algorithm)"] = wb => ((IXLProtectable)wb).Protect(Algorithm.SHA512),
        ["IXLProtectable.Protect(String, Algorithm)"] = wb => ((IXLProtectable)wb).Protect("password", Algorithm.SHA512),
        ["IXLProtectable.Unprotect()"] = wb => ((IXLProtectable)wb).Unprotect(),
        ["IXLProtectable.Unprotect(String)"] = wb => IgnoreWrongPassword(() => ((IXLProtectable)wb).Unprotect("password")),
    };

    private static readonly Dictionary<string, Action<XLWorkbook>> LeavesTheModelAlone = new()
    {
        ["get_Properties()"] = wb => wb.Properties.Title = "A new title",
        ["set_Properties(XLWorkbookProperties)"] = wb => wb.Properties = new XLWorkbookProperties { Title = "A new title" },
        ["get_DefaultShowFormulas()"] = wb => _ = wb.DefaultShowFormulas,
        ["get_DefaultShowGridLines()"] = wb => _ = wb.DefaultShowGridLines,
        ["get_DefaultShowOutlineSymbols()"] = wb => _ = wb.DefaultShowOutlineSymbols,
        ["get_DefaultShowRowColHeaders()"] = wb => _ = wb.DefaultShowRowColHeaders,
        ["get_DefaultShowRuler()"] = wb => _ = wb.DefaultShowRuler,
        ["get_DefaultShowWhiteSpace()"] = wb => _ = wb.DefaultShowWhiteSpace,
        ["get_DefaultShowZeros()"] = wb => _ = wb.DefaultShowZeros,
        ["get_DefaultRightToLeft()"] = wb => _ = wb.DefaultRightToLeft,
        ["Save()"] = wb => wb.Save(),
        ["Save(Boolean, Boolean)"] = wb => wb.Save(false),
        ["Save(SaveOptions)"] = wb => wb.Save(new SaveOptions()),
        ["SaveAs(String)"] = wb => ToFile(wb.SaveAs),
        ["SaveAs(String, Boolean, Boolean)"] = wb => ToFile(path => wb.SaveAs(path, false)),
        ["SaveAs(String, SaveOptions)"] = wb => ToFile(path => wb.SaveAs(path, new SaveOptions())),
        ["SaveAs(Stream)"] = wb => wb.SaveAs(new MemoryStream()),
        ["SaveAs(Stream, Boolean, Boolean)"] = wb => wb.SaveAs(new MemoryStream(), false),
        ["SaveAs(Stream, SaveOptions)"] = wb => wb.SaveAs(new MemoryStream(), new SaveOptions()),
        ["Dispose()"] = wb => wb.Dispose(),
        ["ToString()"] = wb => _ = wb.ToString(),
    };

    [Test]
    public async Task Every_public_member_is_listed()
    {
        var members = PublicInstanceMembers().Order().ToList();
        var listed = ReachesTheModel.Keys.Concat(LeavesTheModelAlone.Keys).Order().ToList();

        await Assert.That(members.Except(listed)).IsEmpty();
        await Assert.That(listed.Except(members)).IsEmpty();
    }

    [Test]
    public async Task A_member_that_reaches_the_model_reads_the_workbook()
    {
        var stillUnread = new List<string>();
        foreach (var (member, invoke) in ReachesTheModel)
        {
            // Protect refuses a workbook that is protected; the members that read or lift the protection need one.
            using var wb = Load(isProtected: !member.Contains("Protect("));
            invoke(wb);
            if (!wb.IsGraphLoaded)
                stillUnread.Add(member);
        }

        await Assert.That(stillUnread).IsEmpty();
    }

    [Test]
    public async Task A_member_that_leaves_the_model_alone_leaves_the_workbook_unread()
    {
        var read = new List<string>();
        foreach (var (member, invoke) in LeavesTheModelAlone)
        {
            using var wb = Load(isProtected: false);
            invoke(wb);
            if (wb.IsGraphLoaded)
                read.Add(member);
        }

        await Assert.That(read).IsEmpty();
    }

    /// <summary>
    /// Every public instance member <see cref="XLWorkbook"/> declares, a property as its accessors,
    /// and every interface member it implements explicitly, as <c>Interface.Member(Parameters)</c>.
    /// </summary>
    private static IEnumerable<string> PublicInstanceMembers()
    {
        const BindingFlags declared = BindingFlags.Instance | BindingFlags.DeclaredOnly;
        foreach (var method in typeof(XLWorkbook).GetMethods(declared | BindingFlags.Public | BindingFlags.NonPublic))
        {
            var parameters = string.Join(", ", method.GetParameters().Select(p => p.ParameterType.Name));
            var explicitName = method.Name.LastIndexOf('.');
            if (method.IsPublic)
                yield return $"{method.Name}({parameters})";
            else if (method.IsPrivate && explicitName >= 0)
            {
                var @interface = method.Name.Contains('<') ? "IXLProtectable<>" : "IXLProtectable";
                yield return $"{@interface}.{method.Name[(explicitName + 1)..]}({parameters})";
            }
        }
    }

    private static XLWorkbook Load(bool isProtected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Data");
        ws.Cell("A1").Value = "Header";
        ws.Cell("A2").Value = 1;
        ws.Range("A1:A2").CreateTable("Table1");
        wb.DefinedNames.Add("Name1", ws.Range("C1:C2"));
        wb.CustomProperties.Add("Custom", "Value");
        if (isProtected)
            wb.Protect();

        var package = new MemoryStream();
        wb.SaveAs(package);
        package.Position = 0;
        var loaded = new XLWorkbook(package);
        if (loaded.IsGraphLoaded)
            throw new InvalidOperationException("The load read the workbook.");

        return loaded;
    }

    private static DataTable Table(string name)
    {
        var table = new DataTable(name);
        table.Columns.Add("Column", typeof(int));
        table.Rows.Add(1);
        return table;
    }

    private static IXLProtectable<IXLWorkbookProtection, XLWorkbookProtectionElements> Protectable(XLWorkbook wb) => wb;

    private static void ToFile(Action<string> save)
    {
        using var file = new TemporaryFile();
        save(file.Path);
    }

    private static void IgnoreWrongPassword(Action unprotect)
    {
        try
        {
            unprotect();
        }
        catch (ArgumentException)
        {
            // The workbook is protected without a password; the member is reached all the same.
        }
    }
}
