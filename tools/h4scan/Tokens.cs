using System;

namespace H4Scan;

/// <summary>One cell as either tokenizer hands it over. Spans are only valid during the callback.</summary>
public ref struct CellTok
{
    public int Row;
    public int Col;              // 0 when the cell had no r
    public int Style;
    public byte Type;            // 0 n, 1 s, 2 b, 3 e, 4 str, 5 inlineStr, 6 d
    public bool HasV;
    public ReadOnlySpan<char> V;
    public bool HasF;
    public string? F;            // formula text (decoded)
    public byte FType;           // 0 normal, 1 shared, 2 array, 3 dataTable
    public int Si;               // -1 none
    public string? FRef;
    public bool HasIs;
    public string? IsXml;        // raw outer xml of <is>, for the slow path
    public long Cm;              // -1 none
    public long Vm;              // -1 none
    public bool Ph;
}

public interface ISink
{
    void Row(int rowIndex, int explicitR, double dyDescent, double ht, int style);
    void Cell(in CellTok cell);
}

public static class Num
{
    private static readonly double[] Pow10 = { 1, 1e1, 1e2, 1e3, 1e4, 1e5, 1e6, 1e7, 1e8, 1e9, 1e10, 1e11, 1e12, 1e13, 1e14, 1e15, 1e16, 1e17, 1e18 };

    // Same algorithm as WorksheetSheetDataReader.TryParseOoxmlDouble.
    public static bool TryParseDouble(ReadOnlySpan<char> s, out double result)
    {
        var len = s.Length;
        if (len == 0) { result = 0; return false; }
        var i = 0; var first = s[0];
        if (first == ' ' || first == '+')
            return double.TryParse(s, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out result);
        var negative = false;
        if (first == '-') { negative = true; i++; if (i >= len) { result = 0; return false; } }
        long m = 0; var start = i;
        while (i < len && (uint)(s[i] - '0') <= 9) { m = m * 10 + (s[i] - '0'); i++; }
        var intDigits = i - start; var frac = 0;
        if (i < len && s[i] == '.') { i++; var fs = i; while (i < len && (uint)(s[i] - '0') <= 9) { m = m * 10 + (s[i] - '0'); i++; } frac = i - fs; }
        var total = intDigits + frac;
        if (total == 0 || i != len || total > 18 || m > (1L << 53))
            return double.TryParse(s, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out result);
        var d = frac == 0 ? m : m / Pow10[frac];
        result = negative ? -d : d;
        return true;
    }

    public static bool TryParseNonNegInt(ReadOnlySpan<char> s, out int result)
    {
        result = 0;
        if (s.Length == 0 || s.Length > 9) return int.TryParse(s, out result);
        foreach (var c in s) { var d = (uint)(c - '0'); if (d > 9) return int.TryParse(s, out result); result = result * 10 + (int)d; }
        return true;
    }

    // A1 reference -> (row, col); false when malformed.
    public static bool TryParseRef(ReadOnlySpan<char> s, out int row, out int col)
    {
        row = col = 0; var i = 0;
        // Mirrors Point.TryParse (internal to XLibur): upper-case letters only, no leading zero, sheet limits.
        while (i < s.Length && (uint)(s[i] - 'A') <= 25) { col = col * 26 + (s[i] - 'A' + 1); i++; }
        if (i == 0 || i > 3 || i == s.Length || s[i] == '0') return false;
        var ds = i;
        while (i < s.Length && (uint)(s[i] - '0') <= 9) { row = row * 10 + (s[i] - '0'); i++; }
        return i == s.Length && i - ds <= 7 && row is > 0 and <= 1_048_576 && col <= 16_384;
    }
}

/// <summary>Checksum sink: does the per-cell parse work XLibur does (ref, style, number/SST index), no model.</summary>
public struct ChecksumSink : ISink
{
    public long Sum;
    public int Cells;
    public int Rows;
    private int _lastCol;
    private int _row;

    public void Row(int rowIndex, int explicitR, double dyDescent, double ht, int style)
    {
        Rows++; _row = rowIndex; _lastCol = 0;
        Sum += rowIndex + (long)(dyDescent * 100);
    }

    public void Cell(in CellTok c)
    {
        Cells++;
        var col = c.Col == 0 ? _lastCol + 1 : c.Col;
        _lastCol = col;
        Sum += c.Row * 31 + col * 7 + c.Style + c.Type;
        if (c.HasV)
        {
            if (c.Type == 0) { if (Num.TryParseDouble(c.V, out var d)) Sum += BitConverter.DoubleToInt64Bits(d) & 0xFFFF; }
            else if (c.Type == 1) { if (Num.TryParseNonNegInt(c.V, out var k)) Sum += k; }
            else Sum += c.V.Length;
        }
        if (c.HasF) Sum += (c.F?.Length ?? 0) + c.FType * 3 + c.Si;
        if (c.HasIs) Sum += c.IsXml?.Length ?? 0;
    }
}

public struct NullSink : ISink
{
    public int Cells;
    public void Row(int rowIndex, int explicitR, double dyDescent, double ht, int style) { }
    public void Cell(in CellTok c) => Cells++;
}

/// <summary>Records every token as a line, for the differential comparison.</summary>
public sealed class RecordSink : ISink
{
    public readonly System.Collections.Generic.List<string> Lines = new();
    public void Row(int rowIndex, int explicitR, double dyDescent, double ht, int style) =>
        Lines.Add($"R {rowIndex} r={explicitR} dy={dyDescent:R} ht={ht:R} s={style}");
    public void Cell(in CellTok c) =>
        Lines.Add($"C {c.Row}/{c.Col} s={c.Style} t={c.Type} v={(c.HasV ? "[" + c.V.ToString() + "]" : "-")} f={(c.HasF ? "[" + c.F + "]" + c.FType + "/" + c.Si + "/" + c.FRef : "-")} is={(c.HasIs ? "[" + c.IsXml + "]" : "-")} cm={c.Cm} vm={c.Vm} ph={c.Ph}");
}
