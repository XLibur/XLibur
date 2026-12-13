using System;
using System.Collections.Generic;

#pragma warning disable S1244 // Intentional exact float comparison for Excel formula compatibility

namespace XLibur.Excel;

/// <summary>
/// Represents a single value in a pivot cache record.
/// </summary>
internal readonly struct XLPivotCacheValue
{
    /// <summary>
    /// A memory used to hold value of a <see cref="Type"/>. Its
    /// interpretation depends on the type. It doesn't hold value
    /// for strings directly, because GC doesn't allow aliasing
    /// same 8 bytes for number or references. For strings, it contains
    /// an index to a string storage array that is stored separately.
    /// </summary>
    private readonly double _value;

    private XLPivotCacheValue(XLPivotCacheValueType type, double value)
    {
        Type = type;
        _value = value;
    }

    internal XLPivotCacheValueType Type { get; }

    internal static XLPivotCacheValue ForMissing()
    {
        return new XLPivotCacheValue(XLPivotCacheValueType.Missing, 0);
    }

    internal static XLPivotCacheValue ForNumber(double number)
    {
        if (double.IsNaN(number) || double.IsInfinity(number))
            throw new ArgumentOutOfRangeException(nameof(number), number, "Value must be a finite number.");

        return new XLPivotCacheValue(XLPivotCacheValueType.Number, number);
    }

    internal static XLPivotCacheValue ForBoolean(bool boolean)
    {
        return new XLPivotCacheValue(XLPivotCacheValueType.Boolean, boolean ? 1 : 0);
    }

    internal static XLPivotCacheValue ForError(XLError error)
    {
        return new XLPivotCacheValue(XLPivotCacheValueType.Error, (int)error);
    }

    internal static XLPivotCacheValue ForText(string text, List<string> storage)
    {
        var index = storage.Count;
        storage.Add(text);
        return new XLPivotCacheValue(XLPivotCacheValueType.String, BitConverter.Int64BitsToDouble(index));
    }

    internal static XLPivotCacheValue ForText(string text, Dictionary<string, int> stringMap, List<string> storage)
    {
        if (!stringMap.TryGetValue(text, out var index))
        {
            index = storage.Count;
            storage.Add(text);
            stringMap.Add(text, index);
        }

        return new XLPivotCacheValue(XLPivotCacheValueType.String, BitConverter.Int64BitsToDouble(index));
    }

    internal static XLPivotCacheValue ForDateTime(DateTime dateTime)
    {
        return new XLPivotCacheValue(XLPivotCacheValueType.DateTime, BitConverter.Int64BitsToDouble(dateTime.Ticks));
    }

    /// <summary>
    /// Convert a <see cref="TimeSpan"/> to the date a pivot cache stores for it.
    /// </summary>
    /// <remarks>
    /// Excel writes the serial as a plain OLE Automation date, counted from 1899-12-30 and without the
    /// 1900 leap-year shift that cell dates use: 14:30 is <c>1899-12-30T14:30:00</c>, 25:00 is
    /// <c>1899-12-31T01:00:00</c> and serial 59.5 is <c>1900-02-27T12:00:00</c>. Shared items and
    /// records both go through this method, so a record and its shared item hold the same date.
    /// </remarks>
    internal static DateTime ToCacheDateTime(TimeSpan timeSpan)
    {
        return OADateEpoch.Add(timeSpan);
    }

    private static readonly DateTime OADateEpoch = new(1899, 12, 30, 0, 0, 0, DateTimeKind.Unspecified);

    internal static XLPivotCacheValue ForIndex(uint index)
    {
        return new XLPivotCacheValue(XLPivotCacheValueType.Index, BitConverter.Int64BitsToDouble(index));
    }

    internal XLCellValue GetCellValue(List<string> stringStorage, XLPivotCacheSharedItems sharedItems)
    {
        switch (Type)
        {
            case XLPivotCacheValueType.Missing:
                return Blank.Value;

            case XLPivotCacheValueType.Number:
                return _value;

            case XLPivotCacheValueType.Boolean:
                return _value != 0;

            case XLPivotCacheValueType.Error:
                return (XLError)_value;

            case XLPivotCacheValueType.String:
                return GetText(stringStorage);

            case XLPivotCacheValueType.DateTime:
                return XLCellValue.FromSerialDateTime(GetDateTime().ToOADate());

            case XLPivotCacheValueType.Index:
                var intIndex = unchecked((uint)BitConverter.DoubleToInt64Bits(_value));
                return sharedItems[intIndex];

            default:
                throw new NotSupportedException();
        }
    }

    internal double GetNumber() => _value;

    internal bool GetBoolean()
    {
        return _value != 0;
    }

    internal XLError GetError()
    {
        return (XLError)_value;
    }

    internal string GetText(IReadOnlyList<string> stringStorage)
    {
        var stringIndex = unchecked((int)BitConverter.DoubleToInt64Bits(_value));
        return stringStorage[stringIndex];
    }

    internal DateTime GetDateTime()
    {
        var ticks = BitConverter.DoubleToInt64Bits(_value);
        return new DateTime(ticks, DateTimeKind.Unspecified);
    }

    internal uint GetIndex()
    {
        return unchecked((uint)BitConverter.DoubleToInt64Bits(_value));
    }
}
