using System;
using System.IO.Packaging;
using System.Linq;

namespace XLibur.Excel.IO;

internal static class BinaryWorkbook
{
    internal const string Extension = ".xlsb";

    private const string WorkbookContentType = "application/vnd.ms-excel.sheet.binary.macroEnabled.main";

    internal static bool IsBinaryWorkbook(Package package)
    {
        return package.GetParts().Any(part =>
            string.Equals(part.ContentType, WorkbookContentType, StringComparison.OrdinalIgnoreCase));
    }

    internal static NotSupportedException SaveNotSupported()
    {
        return new NotSupportedException(
            "A workbook cannot be saved in the Excel Binary Workbook format (.xlsb), which XLibur only reads. " +
            "Use SaveAs to save it as an Excel Workbook (.xlsx) instead.");
    }
}
