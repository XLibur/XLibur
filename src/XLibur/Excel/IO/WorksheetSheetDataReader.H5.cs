using System;
using System.Buffers;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using DocumentFormat.OpenXml.Spreadsheet;
using XLibur.Excel.Coordinates;
using XLibur.Excel.IO.H4;
using XLibur.Utils;
#pragma warning disable S3776, S1067, S907, S1541, S138, S2368, S1854, S1481, S108, S3218, S4136, CA1502, S1144, S2933, S4487, S1450, S3260, S2325, S1172, CA1822, S125

namespace XLibur.Excel.IO;

// THROWAWAY H5 prototype: a lazy, read-only sheet. Not for merge.
internal static partial class WorksheetSheetDataReader
{
    internal static string? H5Mode => AppContext.GetData("XLibur.H5.Lazy") as string ?? Environment.GetEnvironmentVariable("XLIBUR_H5_LAZY");

    /// <summary>One cell as the lazy enumerator hands it to the caller.</summary>
    internal struct LazyRec
    {
        public int Row;
        public int Col;
        public XLCellValue Value;
        public bool NeedsModel;
    }

    /// <summary>
    /// A sheet whose cells are still bytes. Materialise() runs the normal (H4) loader over them;
    /// Scan() decodes them for CellsUsed() + GetString() without building any slice.
    /// </summary>
    internal sealed class LazySheet
    {
        private byte[]? _buffer;
        private readonly int _start;
        private readonly int _end;
        private readonly bool _pooled;
        private readonly byte[]? _package;
        private readonly string? _entry;
        private readonly byte[] _prefix;
        private readonly byte[]? _x14ac;
        private readonly SheetDataReadContext _context;
        private SheetDataReadState _state;
        private int _activeScans;
        private bool _released;
        internal static long Materialisations;
        private bool _materialised;

        internal static void Log(string s)
        {
            if (Environment.GetEnvironmentVariable("XLIBUR_H5_LOG") is { } p)
                System.IO.File.AppendAllText(p, s + "\n");
        }

        internal LazySheet(byte[] buffer, int start, int end, bool pooled, byte[] prefix, byte[]? x14ac,
            in SheetDataReadContext context, in SheetDataReadState state)
        {
            _buffer = buffer; _start = start; _end = end; _pooled = pooled; _prefix = prefix; _x14ac = x14ac;
            _context = context; _state = state;
        }

        /// <summary>The OfficeIMO shape: hold the package bytes only, inflate the sheet again for each walk.</summary>
        internal LazySheet(byte[] package, string entry, byte[] prefix, byte[]? x14ac,
            in SheetDataReadContext context, in SheetDataReadState state)
        {
            _package = package; _entry = entry; _prefix = prefix; _x14ac = x14ac; _context = context; _state = state;
        }

        internal static long Inflations;

        /// <summary>The cells' bytes: the held buffer, or a fresh inflate into a pooled buffer the caller returns.</summary>
        internal void Acquire(out byte[] buf, out int start, out int end, out bool returnAfter)
        {
            if (_package is null)
            {
                buf = _buffer!; start = _start; end = _end; returnAfter = false;
                return;
            }

            Inflations++;
            using var zip = new System.IO.Compression.ZipArchive(new System.IO.MemoryStream(_package, false), System.IO.Compression.ZipArchiveMode.Read);
            var e = zip.GetEntry(_entry!) ?? throw new InvalidOperationException("H5: entry not found " + _entry);
            var length = (int)e.Length;
            buf = ArrayPool<byte>.Shared.Rent(length + 1);
            using (var s = e.Open())
                if (s.ReadAtLeast(buf, length, throwOnEndOfStream: false) != length || !SheetDataLocator.TryLocate(buf.AsSpan(0, length), out var sd))
                    throw new InvalidOperationException("H5: cannot locate sheetData again");
                else { start = sd.StartTagEnd; end = sd.End; }
            returnAfter = true;
        }

        internal XLWorksheet Worksheet => _context.Worksheet;
        internal int HeldBytes => _buffer?.Length ?? 0;

        internal void Materialise()
        {
            Materialisations++;
            _materialised = true;
            Log("materialise " + Environment.StackTrace.Split('\n').Skip(3).Take(4).Select(l => l.Trim()).Aggregate((a, b) => a + " <- " + b));
            var ws = _context.Worksheet;
            var wb = ws.Workbook;
            var sst = _context.SharedStrings;
            wb.CalcEngine.BeginLoad();
            if (sst is { Length: > 0 }) wb.SharedStringTable.BeginLoad(sst.Length);
            try
            {
                Acquire(out var buf, out var start, out var end, out var returnAfter);
                LoadSheetDataBytes(buf.AsSpan(start, end - start), _prefix, _x14ac, in _context, ref _state);
                if (returnAfter) ArrayPool<byte>.Shared.Return(buf);
            }
            finally
            {
                FormulaRuns.Reset();
                if (sst is { Length: > 0 }) wb.SharedStringTable.TrimExcess();
                wb.CalcEngine.EndLoad(wb);
            }
            ws.RecordLoadedCells();
            ws.RecordLoadedAnnotations();
            Release();
        }

        internal void Release()
        {
            if (!_materialised) Log("released-unmaterialised");
            _released = true;
            if (_activeScans == 0) ReturnBuffer();
        }

        private void ReturnBuffer()
        {
            var b = _buffer;
            _buffer = null;
            if (b is not null && _pooled) ArrayPool<byte>.Shared.Return(b);
        }

        internal Scanner Scan() => new(this);

        /// <summary>Pulls rows out of the bytes a window at a time into a reused record buffer.</summary>
        internal sealed class Scanner
        {
            private readonly LazySheet _owner;
            private readonly byte[] _buf;
            private readonly int _end;
            private readonly bool _returnAfter;
            private readonly ScanContext _ctx;
            private int _pos;
            private bool _done;
            internal LazyRec[] Recs = new LazyRec[2048];
            internal int Count;

            internal Scanner(LazySheet owner)
            {
                _owner = owner;
                owner.Acquire(out _buf, out _pos, out _end, out _returnAfter);
                _ctx = new ScanContext { Prefix = owner._prefix, X14acPrefix = owner._x14ac };
                owner._activeScans++;
            }

            /// <summary>Refills Recs with the next complete rows. False at the end of sheetData.</summary>
            internal bool Next()
            {
                Count = 0;
                var window = 64 * 1024;
                while (!_done && Count == 0)
                {
                    var len = Math.Min(window, _end - _pos);
                    var isFinal = _pos + len >= _end;
                    var sink = new CollectSink(this, _owner._context);
                    var st = Utf8SheetScanner.Scan(_buf.AsSpan(_pos, len), isFinal, _ctx, ref sink, out var consumed);
                    if (st == ScanStatus.Refused)
                        throw new NotSupportedException("H5 lazy scan refused: " + _ctx.RefuseReason);
                    _pos += consumed;
                    if (st == ScanStatus.Done) _done = true;
                    else if (consumed == 0) window *= 2;
                }
                if (_done && Count == 0) { Close(); return false; }
                return true;
            }

            private bool _closed;

            internal void Close()
            {
                if (_closed) return;
                _closed = true;
                _owner._activeScans--;
                if (_returnAfter) ArrayPool<byte>.Shared.Return(_buf);
                if (_owner._released && _owner._activeScans == 0) _owner.ReturnBuffer();
                _done = true;
            }

            internal void Add(in LazyRec r)
            {
                if (Count == Recs.Length) Array.Resize(ref Recs, Recs.Length * 2);
                Recs[Count++] = r;
            }
        }
    }

    private struct CollectSink(LazySheet.Scanner scanner, SheetDataReadContext context) : ISink
    {
        private readonly LazySheet.Scanner _scanner = scanner;
        private readonly SheetDataReadContext _context = context;
        private int _row;
        private int _lastCol;

        public void Row(int rowIndex, in RowAttrs attrs) { _row = rowIndex; _lastCol = 0; }

        public void Cell(in CellTok c)
        {
            var row = c.Col != 0 ? c.Row : _row;
            var col = c.Col != 0 ? c.Col : _lastCol + 1;
            _lastCol = col;
            var rec = new LazyRec { Row = row, Col = col, Value = Blank.Value };
            var needs = c.HasIs || c.FType == 3 || c.Cm >= 0 || c.Vm >= 0 || c.Ph || _context.Use1904DateSystem;
            if (c.HasF && !c.HasV) needs = true;   // uncached formula: GetString evaluates it
            if (!needs && c.HasV)
            {
                switch (c.Type)
                {
                    case 0: // number
                        if (TryParseOoxmlDouble(c.V, out var number) && double.IsFinite(number))
                        {
                            var style = _context.StyleCache.Resolve(c.Style);
                            var dt = GetCachedNumberDataType(style.NumberFormat, _context.NumberDataTypeCache);
                            if (dt is XLDataType.DateTime or XLDataType.TimeSpan && !number.IsValidOADateNumber())
                                dt = XLDataType.Number;
                            rec.Value = dt switch
                            {
                                XLDataType.DateTime => XLCellValue.FromSerialDateTime(number),
                                XLDataType.TimeSpan => XLCellValue.FromSerialTimeSpan(number),
                                _ => number
                            };
                        }
                        else needs = true;
                        break;
                    case 1: // shared string
                        if (TryParseOoxmlNonNegativeInt(c.V, out var id) && _context.SharedStrings is { } sst && id < sst.Length && !sst[id].IsRichText)
                            rec.Value = sst[id].PlainText;
                        else needs = true;
                        break;
                    case 2: // boolean
                        rec.Value = c.V.SequenceEqual("1") || c.V.Equals("TRUE", StringComparison.OrdinalIgnoreCase);
                        break;
                    case 4: // str
                        rec.Value = XmlEncoder.DecodeString(c.V.ToString());
                        break;
                    default:
                        needs = true;
                        break;
                }
            }
            rec.NeedsModel = needs;
            // CellsUsed(AllContents): a formula, or a value that is not blank and not empty text.
            var used = needs || c.HasF || (!rec.Value.IsBlank && !(rec.Value.IsText && rec.Value.GetText().Length == 0));
            if (used) _scanner.Add(in rec);
        }
    }
}
