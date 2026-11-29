using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Xml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;
using XLibur.Excel.CalcEngine;
using XLibur.Excel.Coordinates;
using XLibur.Excel.RichText;
using XLibur.Excel.Rows;
using XLibur.Extensions;
using XLibur.Utils;
using static XLibur.Excel.XLPredefinedFormat.DateTime;
using XLibur.Excel.IO.H4;

namespace XLibur.Excel.IO;

// THROWAWAY H4 prototype: the byte scanner feeding the existing setters. Not for merge.
internal static partial class WorksheetSheetDataReader
{
    internal static void LoadSheetDataBytes(ReadOnlySpan<byte> content, byte[] prefix, byte[]? x14acPrefix,
        in SheetDataReadContext context, ref SheetDataReadState state)
    {
        var ctx = new ScanContext { Prefix = prefix, X14acPrefix = x14acPrefix };
        var sink = new ModelSink(context, state);
        var st = Utf8SheetScanner.Scan(content, true, ctx, ref sink, out _);
        state = sink.State;
        if (st != ScanStatus.Done)
            throw new NotSupportedException("H4 scanner refused: " + ctx.RefuseReason + " at " + ctx.RefusedAt);
    }

    /// <summary>Scans with a sink that does nothing: the validation pass of a validate-then-apply design.</summary>
    internal static bool ValidateSheetDataBytes(ReadOnlySpan<byte> content, byte[] prefix, byte[]? x14acPrefix, out string? reason)
    {
        var ctx = new ScanContext { Prefix = prefix, X14acPrefix = x14acPrefix };
        var sink = new NullSink();
        var st = Utf8SheetScanner.Scan(content, true, ctx, ref sink, out _);
        reason = ctx.RefuseReason;
        return st == ScanStatus.Done && sink.Clean;
    }

    private struct NullSink : ISink
    {
        public bool Clean = true;
        public NullSink() { }
        public void Row(int rowIndex, in RowAttrs attrs) { }
        public void Cell(in CellTok cell)
        {
            // Inline strings and data tables are not wired into the prototype's sink.
            if (cell.HasIs || cell.FType == 3) Clean = false;
        }
    }

    private struct ModelSink(SheetDataReadContext context, SheetDataReadState state) : ISink
    {
        private readonly SheetDataReadContext _context = context;
        public SheetDataReadState State = state;

        public void Row(int rowIndex, in RowAttrs a)
        {
            State.LastRow = rowIndex;
            var props = new RowProperties(double.IsNaN(a.Ht) ? null : a.Ht, a.CustomHeight, double.IsNaN(a.Dy) ? null : a.Dy,
                a.Hidden, a.Collapsed, a.OutlineLevel == 0 ? null : a.OutlineLevel, a.Ph, a.CustomFormat, a.Style < 0 ? null : a.Style);
            if (props.HasCustomProps)
                ApplyRowCustomProps(in props, _context.Worksheet, rowIndex, _context.Styles);

            var ws = _context.Worksheet;
            var hasRow = ws.Internals.RowsCollection.TryGetValue(rowIndex, out var r);
            State.CachedRowInheritedStyle = hasRow ? r!.StyleValue : ws.StyleValue;
            State.CachedRowIsFormatted = hasRow && r!.IsFormatted;
            State.LastColumnNumber = 0;
        }

        public void Cell(in CellTok c)
        {
            var context = _context;
            var dataType = c.Type switch
            {
                1 => CellValues.SharedString, 2 => CellValues.Boolean, 3 => CellValues.Error, 4 => CellValues.String,
                5 => CellValues.InlineString, 6 => CellValues.Date, _ => CellValues.Number,
            };
            uint? cellMetaIndex = c.Cm < 0 ? null : (uint)c.Cm;
            var cellAddress = c.Col != 0 ? new Point(c.Row, c.Col) : new Point(State.LastRow, State.LastColumnNumber + 1);
            State.LastColumnNumber = cellAddress.Column;

            var cellStyleValue = context.StyleCache.Resolve(c.Style);
            var ws = context.Worksheet;
            var cellsCollection = ws.Internals.CellsCollection;
            var inherited = GetInheritedStyleFast(ws, State.CachedRowInheritedStyle!, State.CachedRowIsFormatted, cellAddress.Column, context.HasColumnStyles);
            var styleMatchesInherited = ReferenceEquals(cellStyleValue, inherited);
            if (!styleMatchesInherited)
                cellsCollection.StyleSlice.SetNonDefault(cellAddress.Row, cellAddress.Column, cellStyleValue);

            if (c.Ph || c.Cm >= 0 || c.Vm >= 0)
            {
                var misc = new XLMiscSliceContent { HasPhonetic = c.Ph, CellMetaIndex = cellMetaIndex, ValueMetaIndex = c.Vm < 0 ? null : (uint)c.Vm };
                cellsCollection.MiscSlice.Set(cellAddress, in misc);
            }

            XLCellFormula? formula = null;
            if (c.HasF)
            {
                var text = c.F ?? string.Empty;
                var formulaSlice = cellsCollection.FormulaSlice;
                if (c.FType == 0)
                {
                    // H1 spike wired into the H4 sink, so "eager + H1" is measurable on the scanner path.
                    formula = FormulaRuns.Enabled ? FormulaRuns.LoadNormal(ws, text, cellAddress) : XLCellFormula.NormalA1(text);
                    formulaSlice.SetDuringLoad(cellAddress, formula);
                }
                else if (c.FType == 2 && c.FRef is not null)
                    formula = LoadArrayFormulaXml(text, c.FRef, false, cellAddress, cellMetaIndex, context.DynamicArrayCmIndexes, formulaSlice);
                else if (c.FType == 1 && c.Si >= 0)
                    formula = LoadSharedFormula(text, cellAddress, (uint)c.Si, context.SharedFormulas, formulaSlice);
            }

            var formulaInline = formula is not null || dataType == CellValues.String;
            var set = false;
            if (c.HasV)
            {
                SetCellValue(dataType, c.V, cellsCollection, cellAddress, cellStyleValue, ws, context.SharedStrings, formulaInline, context.NumberDataTypeCache);
                set = true;
            }
            else if (dataType == CellValues.SharedString || dataType == CellValues.String)
            {
                cellsCollection.ValueSlice.SetCellValueDuringLoad(cellAddress, string.Empty, formulaInline);
                set = true;
            }

            if (formula is not null && set)
                formula.MarkClean();

            if (context.Use1904DateSystem && dataType == CellValues.Number)
                Adjust1904DateSystem(cellsCollection, cellAddress);

            if (styleMatchesInherited)
                EnsureStyleForBlankCell(cellsCollection, cellAddress, cellStyleValue);
        }
    }
}
