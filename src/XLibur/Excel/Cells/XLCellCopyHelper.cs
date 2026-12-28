using System;
using System.Collections.Generic;
using System.Linq;
using XLibur.Excel.ConditionalFormats;
using XLibur.Excel.Coordinates;
using XLibur.Excel.Rows;

namespace XLibur.Excel;

internal static class XLCellCopyHelper
{
    internal static void CopyValues(XLCell target, XLCell source)
    {
        XLArrayFormulaPartGuard.EnsureNotPart(target.Worksheet, target.SheetPoint);

        // Rich text is basically a superset of a value. Setting a value would override rich text and vice versa.
        var sourceRichText = source.SliceRichText;
        if (sourceRichText is null)
            target.SliceCellValue = source.SliceCellValue;
        else
            target.SliceRichText = sourceRichText;

        // Not through FormulaR1C1: reading it throws on a refused normal formula, whose text a copy
        // keeps exactly as it is (#508). A data table, or a refused array formula, still throws.
        target.FormulaA1 = source.Formula?.GetCopiedA1(source.SheetPoint, target.SheetPoint) ?? string.Empty;
        // Clear both annotation kinds before assigning, because a note and a thread cannot coexist
        // and the target may currently hold the other kind.
        target.SliceComment = null;
        target.SliceThreadedComment = null;

        if (source.SliceComment is { } sourceComment)
        {
            target.SliceComment =
                new XLComment(target, sourceComment, source.Style.Font, sourceComment.Style);
        }
        else if (source.SliceThreadedComment is { } sourceThread)
        {
            target.SliceThreadedComment = sourceThread.CopyTo(target);
        }

        if (source.Worksheet.Hyperlinks.TryGet(source.SheetPoint, out var sourceHyperlink))
        {
            target.SetCellHyperlink(new XLHyperlink(sourceHyperlink));
        }

        target.CellImage = source.CellImage;
    }

    internal static IXLCell CopyFromInternal(XLCell target, XLCell otherCell, XLCellCopyOptions options)
    {
        if (options.HasFlag(XLCellCopyOptions.Values))
            CopyValues(target, otherCell);

        if (options.HasFlag(XLCellCopyOptions.Styles))
            target.InnerStyle = otherCell.InnerStyle;

        if (options.HasFlag(XLCellCopyOptions.Sparklines))
            CopySparklineFrom(target, otherCell);

        if (options.HasFlag(XLCellCopyOptions.ConditionalFormats))
            CopyConditionalFormatsFrom(target, otherCell);

        if (options.HasFlag(XLCellCopyOptions.DataValidations))
            CopyDataValidationFrom(target, otherCell);

        return target;
    }

    internal static IXLCell CopyFromRange(XLCell target, IXLRangeBase rangeObject,
        List<(XLCell Cell, XLCellValue Value)>? spillSources = null)
    {
        ArgumentNullException.ThrowIfNull(rangeObject);

        var asRange = (XLRangeBase)rangeObject;
        var maxRows = asRange.RowCount();
        var maxColumns = asRange.ColumnCount();

        var targetRow = target.SheetPoint.Row;
        var targetCol = target.SheetPoint.Column;

        var lastRow = Math.Min(targetRow + maxRows - 1, XLHelper.MaxRowNumber);
        var lastColumn = Math.Min(targetCol + maxColumns - 1, XLHelper.MaxColumnNumber);

        var targetRange = target.Worksheet.Range(targetRow, targetCol, lastRow, lastColumn);

        spillSources ??= GetSpillSources(asRange, targetRange);

        if (!(asRange is XLRow || asRange is XLColumn))
        {
            targetRange.Clear();
        }

        var minRow = asRange.RangeAddress.FirstAddress.RowNumber;
        var minColumn = asRange.RangeAddress.FirstAddress.ColumnNumber;
        var cellsUsed = asRange.CellsUsed(XLCellsUsedOptions.All
                                          & ~XLCellsUsedOptions.ConditionalFormats
                                          & ~XLCellsUsedOptions.DataValidation
                                          & ~XLCellsUsedOptions.MergedRanges);
        foreach (var sourceCell in cellsUsed)
            CopyCell((XLCell)sourceCell);

        foreach (var (sourceCell, value) in spillSources)
        {
            if (sourceCell.SliceCellValue.IsBlank)
                CopyCell(sourceCell).SliceCellValue = value;
        }

        var rangesToMerge = asRange.Worksheet.Internals.MergedRanges
            .Where(asRange.Contains)
            .Select(IXLRange (mr) =>
            {
                var firstRow = targetRow +
                               (mr.RangeAddress.FirstAddress.RowNumber - asRange.RangeAddress.FirstAddress.RowNumber);
                var firstColumn = targetCol + (mr.RangeAddress.FirstAddress.ColumnNumber -
                                               asRange.RangeAddress.FirstAddress.ColumnNumber);
                return target.Worksheet.Range
                (
                    firstRow,
                    firstColumn,
                    firstRow + mr.RowCount() - 1,
                    firstColumn + mr.ColumnCount() - 1
                );
            })
            .ToList();

        rangesToMerge.ForEach(r => r.Merge(false));

        var dataValidations = asRange.Worksheet.DataValidations
            .GetAllInRange(asRange.RangeAddress)
            .ToList();

        foreach (var dataValidation in dataValidations)
        {
            XLDataValidation? newDataValidation = null;
            foreach (var dvRange in dataValidation.Ranges.Where(r => r.Intersects(asRange)))
            {
                var dvTargetAddress = dvRange.RangeAddress.Relative(asRange.RangeAddress, targetRange.RangeAddress);
                var dvTargetRange = target.Worksheet.Range(dvTargetAddress);
                if (newDataValidation == null)
                {
                    newDataValidation = (XLDataValidation)dvTargetRange.CreateDataValidation();
                    newDataValidation.CopyFrom(dataValidation);
                }
                else
                    newDataValidation.AddRange(dvTargetRange);
            }
        }

        CopyConditionalFormatsFrom(target, asRange);
        return target;

        XLCell CopyCell(XLCell sourceCell)
        {
            var targetCell = target.Worksheet.Cell(
                targetRow + sourceCell.SheetPoint.Row - minRow,
                targetCol + sourceCell.SheetPoint.Column - minColumn);

            // Conditional formats and data validation are copied separately
            CopyFromInternal(targetCell, sourceCell, XLCellCopyOptions.All
                & ~XLCellCopyOptions.ConditionalFormats
                & ~XLCellCopyOptions.DataValidations);
            return targetCell;
        }
    }

    /// <summary>
    /// The values that the copy can empty before it reads them: the target can hold a dynamic-array
    /// formula that spilled into the source, and loses it. A caller that clears the target itself has to
    /// get them before that.
    /// </summary>
    internal static List<(XLCell Cell, XLCellValue Value)> GetSpillSources(XLRangeBase source, XLRangeBase target)
    {
        if (source.Worksheet != target.Worksheet || !source.Worksheet.Internals.CellsCollection.FormulaSlice.MayHoldDynamicArray)
            return [];

        var targetArea = Area.FromRangeAddress(target.RangeAddress);
        return source.CellsUsed(XLCellsUsedOptions.Contents)
            .Cast<XLCell>()
            .Where(cell => cell.Formula is null && !targetArea.Contains(cell.SheetPoint))
            .Select(cell => (cell, cell.SliceCellValue))
            .ToList();
    }

    internal static void CopyConditionalFormatsFrom(XLCell target, XLCell otherCell)
    {
        var conditionalFormats = otherCell
            .Worksheet
            .ConditionalFormats
            .Where(c => c.Ranges.GetIntersectedRanges(otherCell).Any())
            .ToList();

        foreach (var cf in conditionalFormats)
        {
            if (otherCell.Worksheet == target.Worksheet)
            {
                if (!cf.Ranges.GetIntersectedRanges(target).Any())
                {
                    var xlCf = (XLConditionalFormat)cf;
                    xlCf.SetAreas(xlCf.Areas.With(new Area(target.SheetPoint)));
                }
            }
            else
            {
                CopyConditionalFormatsFrom(target, otherCell.AsRange());
            }
        }
    }

    internal static void CopyConditionalFormatsFrom(XLCell target, XLRangeBase fromRange)
    {
        var srcSheet = fromRange.Worksheet;
        var targetRow = target.SheetPoint.Row;
        var targetCol = target.SheetPoint.Column;
        var minRo = fromRange.RangeAddress.FirstAddress.RowNumber;
        var minCo = fromRange.RangeAddress.FirstAddress.ColumnNumber;
        if (srcSheet.ConditionalFormats.Any(r => r.Ranges.GetIntersectedRanges(fromRange.RangeAddress).Any()))
        {
            var fs = srcSheet.ConditionalFormats
                .SelectMany(cf => cf.Ranges.GetIntersectedRanges(fromRange.RangeAddress)).ToArray();
            if (fs.Length > 0)
            {
                minRo = fs.Max(r => r.RangeAddress.LastAddress.RowNumber);
                minCo = fs.Max(r => r.RangeAddress.LastAddress.ColumnNumber);
            }
        }

        var rCnt = minRo - fromRange.RangeAddress.FirstAddress.RowNumber + 1;
        var cCnt = minCo - fromRange.RangeAddress.FirstAddress.ColumnNumber + 1;
        rCnt = Math.Min(rCnt, fromRange.RowCount());
        cCnt = Math.Min(cCnt, fromRange.ColumnCount());
        var toRange = target.Worksheet.Range(target, target.Worksheet.Cell(targetRow + rCnt - 1, targetCol + cCnt - 1));
        var formats =
            srcSheet.ConditionalFormats.Where(f => f.Ranges.GetIntersectedRanges(fromRange.RangeAddress).Any());

        foreach (var cf in formats.ToList())
        {
            var fmtRanges = cf.Ranges
                .GetIntersectedRanges(fromRange.RangeAddress)
                .Select(r => (XLRange)r.RangeAddress.Intersection(fromRange.RangeAddress)
                    .Relative(fromRange.RangeAddress, toRange.RangeAddress).AsRange()!)
                .ToList();

            var c = new XLConditionalFormat(fmtRanges, true);
            c.CopyFrom(cf);

            // Read from the source rule's anchor and re-expressed for the copy's: the corner of the
            // rectangle bounding each range (XLConditionalFormat.AnchorOf), where every holder of a
            // rule's formulas reads them from (issue #499). An area's first cell need not be that corner.
            var sourceAnchor = XLConditionalFormat.AnchorOf(((XLConditionalFormat)cf).Areas);
            var targetAnchor = XLConditionalFormat.AnchorOf(c.Areas);
            c.AdjustFormulas(srcSheet.Cell(sourceAnchor.Row, sourceAnchor.Column),
                target.Worksheet.Cell(targetAnchor.Row, targetAnchor.Column));

            target.Worksheet.ConditionalFormats.Add(c);
        }
    }

    internal static void ClearMerged(XLCell cell)
    {
        var mergeToDelete = cell.Worksheet.Internals.MergedRanges.GetIntersectedRanges(cell.Address).ToList();

        mergeToDelete.ForEach(m => cell.Worksheet.Internals.MergedRanges.Remove(m));
    }

    internal static IXLCell GetTargetCell(string target, XLWorksheet defaultWorksheet)
    {
        var pair = target.Split('!');
        if (pair.Length == 1)
            return defaultWorksheet.Cell(target)!;

        var wsName = pair[0];
        if (wsName.StartsWith('\''))
            wsName = wsName.Substring(1, wsName.Length - 2);
        return defaultWorksheet.Workbook.Worksheet(wsName).Cell(pair[1]);
    }

    internal static void CopySparklineFrom(XLCell target, XLCell otherCell)
    {
        if (!otherCell.HasSparkline) return;

        var sparkline = otherCell.Sparkline!;
        // A sparkline loaded with a data reference that named no range has no source data to copy.
        if (!sparkline.IsValid) return;
        var sourceDataAddress = sparkline.SourceData.RangeAddress.ToString();
        var shiftedRangeAddress = XLCellFormula.GetCopiedA1(sourceDataAddress, otherCell.SheetPoint, target.SheetPoint);
        var sourceDataWorksheet = otherCell.Worksheet == sparkline.SourceData.Worksheet
            ? target.Worksheet
            : (XLWorksheet)sparkline.SourceData.Worksheet;
        var sourceData = sourceDataWorksheet.Range(shiftedRangeAddress)!;

        IXLSparklineGroup group;
        if (otherCell.Worksheet == target.Worksheet)
        {
            group = sparkline.SparklineGroup;
        }
        else
        {
            group = target.Worksheet.SparklineGroups.Add(new XLSparklineGroup(target.Worksheet, sparkline.SparklineGroup));
            if (sparkline.SparklineGroup.DateRange != null)
            {
                var dateRangeWorksheet =
                    otherCell.Worksheet == sparkline.SparklineGroup.DateRange.Worksheet
                        ? target.Worksheet
                        : sparkline.SparklineGroup.DateRange.Worksheet;
                var dateRangeAddress = sparkline.SparklineGroup.DateRange.RangeAddress.ToString();
                var shiftedDateRangeAddress =
                    XLCellFormula.GetCopiedA1(dateRangeAddress, otherCell.SheetPoint, target.SheetPoint);
                group.SetDateRange(dateRangeWorksheet.Range(shiftedDateRangeAddress));
            }
        }

        group.Add(target, sourceData);
    }

    internal static void CopyDataValidationFrom(XLCell target, XLCell otherCell)
    {
        if (otherCell.HasDataValidation)
            CopyDataValidation(target, otherCell, otherCell.GetDataValidation());
        else if (target.HasDataValidation)
        {
            target.Worksheet.DataValidations.Delete(target.AsRange());
        }
    }

    internal static void CopyDataValidation(XLCell target, XLCell otherCell, IXLDataValidation otherDv)
    {
        var thisDv = (XLDataValidation)target.GetDataValidation();
        thisDv.CopyFrom(otherDv);
        thisDv.Value = XLCellFormula.GetCopiedA1(otherDv.Value, otherCell.SheetPoint, target.SheetPoint);
        thisDv.MinValue = XLCellFormula.GetCopiedA1(otherDv.MinValue, otherCell.SheetPoint, target.SheetPoint);
        thisDv.MaxValue = XLCellFormula.GetCopiedA1(otherDv.MaxValue, otherCell.SheetPoint, target.SheetPoint);
    }
}
