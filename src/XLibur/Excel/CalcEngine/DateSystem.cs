using System;
using XLibur.Excel.IO;

namespace XLibur.Excel.CalcEngine;

/// <summary>
/// The date system of a workbook: the day its serial 0 is. A formula reads and makes serials in
/// the date system of its workbook.
/// </summary>
/// <remarks>
/// Excel's 1904 serial of a day is its 1900 serial less 1462, for every day from 1900-01-01 on.
/// The 1900 serials keep their 29 February 1900, so <c>EDATE(0,-47)</c> in a 1904 workbook is
/// -1430, the 1900 serial 32 of 1900-02-01 less 1462. Measured in Excel 16.0.20527 (#1212).
/// </remarks>
internal readonly struct DateSystem
{
    /// <summary>Days from serial 0 of the 1900 date system to serial 0 of this one.</summary>
    private readonly int _shift;

    private DateSystem(int shift) => _shift = shift;

    internal static readonly DateSystem Excel1900 = default;

    internal static readonly DateSystem Excel1904 = new(CellXmlWriter.Date1904OffsetDays);

    internal static DateSystem Of(XLWorkbook? workbook)
        => workbook is { Use1904DateSystem: true } ? Excel1904 : Excel1900;

    internal bool Is1904 => _shift != 0;

    /// <summary>The first serial past 9999-12-31. A date serial is below it.</summary>
    internal double UpperLimit => XLHelper.Calendar1900UpperLimit - _shift;

    /// <summary>The serial of 1900-01-00, the day before the first day Excel has.</summary>
    internal int BeforeJanuary1900 => -_shift;

    /// <summary>
    /// The serial of the first day of the date system: 1 for 1 January 1900, and 0 for
    /// 1 January 1904.
    /// </summary>
    internal int FirstDay => Is1904 ? 0 : 1;

    internal int ToSerial1900(int serial) => serial + _shift;

    internal double FromSerial1900(double serial1900) => serial1900 - _shift;

    internal int FromSerial1900(int serial1900) => serial1900 - _shift;

    /// <summary>
    /// The serial that a function of securities, or <c>YEARFRAC</c>, reads for the serial of an argument.
    /// Excel 16.0.20625 adds the days between the date systems to it, and then reads it as a serial of
    /// the workbook, so in a 1904 workbook these functions count from a day 1462 days late: 28 February
    /// 2007 is 1 March 2011 to them. <c>EDATE</c>, <c>DAYS360</c>, <c>DATEDIF</c> and the other date
    /// functions do not. Nor does <c>YEARFRAC</c> with basis 2 or 3, which only subtracts (#1457).
    /// </summary>
    internal double ToSecuritySerial(double serial) => serial + _shift;

    /// <summary>The serial that <see cref="ToSecuritySerial"/> read as <paramref name="securitySerial"/>.</summary>
    internal int FromSecuritySerial(int securitySerial) => securitySerial - _shift;

    /// <summary>
    /// The serial a formula reads for a date that an <see cref="XLCellValue"/> holds, which counts
    /// in the 1900 date system in every workbook. A formula reads a cell through
    /// <see cref="ValueSlice.GetFormulaValue"/>, which keeps the serial of a loaded 1904 file.
    /// </summary>
    internal double FromModelSerial(double modelSerial)
        => CellXmlWriter.ToFileSerialDateTime(modelSerial, Is1904);

    /// <summary>
    /// Can a number format with a date or a time in it show the <paramref name="number"/>? The
    /// 1904 date system also shows a negative number, as a minus sign and the date of its
    /// magnitude: <c>TEXT(-1,"yyyy-mm-dd")</c> is <c>-1904-01-02</c>.
    /// </summary>
    internal bool CanFormatAsDate(double number)
        => (Is1904 ? Math.Abs(number) : number) is var date && date >= 0 && date < UpperLimit;

    /// <summary>
    /// Day of the week of a serial. The default is Sunday as 1 to Saturday as 7.
    /// </summary>
    /// <remarks>
    /// It follows the 1900 serials, so it counts their 29 February 1900: a day before 1 March 1900
    /// is one weekday off the calendar.
    /// </remarks>
    internal int Weekday(int serial, int weekStartOffset = 0, int numberOffset = 1)
        => (ToSerial1900(serial) + 6 + weekStartOffset) % 7 + numberOffset;
}
