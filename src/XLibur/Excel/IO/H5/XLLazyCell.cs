using System;
using System.Globalization;
#nullable disable
#pragma warning disable IL2046, IL3051, IL2026, IL3050, CS8603, CS8613, CS8614, CS8616, CS8617, CS8766, CS8767, CS8769, S1144, S2325, CA1822

namespace XLibur.Excel.IO.H5;

/// <summary>
/// THROWAWAY H5 prototype. A cell handed out by a lazy sheet's CellsUsed(). It answers Address, Value and
/// GetString() from what the scan decoded while the sheet is still unmaterialised; every other member, and
/// every member once the sheet has materialised, goes to the real cell (which materialises the sheet).
/// </summary>
internal sealed class XLLazyCell : IXLCell
{
    private readonly XLWorksheet _ws;
    private readonly int _row;
    private readonly int _col;
    private readonly XLCellValue _value;
    private readonly bool _needsModel;

    internal XLLazyCell(XLWorksheet ws, in WorksheetSheetDataReader.LazyRec rec)
    {
        _ws = ws; _row = rec.Row; _col = rec.Col; _value = rec.Value; _needsModel = rec.NeedsModel;
    }

    private bool Live => !_needsModel && _ws.Internals.HasPendingCells;
    private IXLCell Model => _ws.Cell(_row, _col);

    global::XLibur.Excel.XLAddress global::XLibur.Excel.IXLCell.Address => new XLAddress(_ws, _row, _col, false, false);
    global::XLibur.Excel.XLCellValue global::XLibur.Excel.IXLCell.Value { get => Live ? _value : Model.Value; set => Model.Value = value; }
    string global::XLibur.Excel.IXLCell.GetString() => Live ? _value.ToString(CultureInfo.CurrentCulture) : Model.GetString();

    bool global::XLibur.Excel.IXLCell.Active { get => ((global::XLibur.Excel.IXLCell)Model).Active; set => ((global::XLibur.Excel.IXLCell)Model).Active = value; }
    // custom: global::XLibur.Excel.IXLCell.Address
    global::XLibur.Excel.XLCellValue global::XLibur.Excel.IXLCell.CachedValue { get => ((global::XLibur.Excel.IXLCell)Model).CachedValue; }
    global::XLibur.Excel.IXLRange global::XLibur.Excel.IXLCell.CurrentRegion { get => ((global::XLibur.Excel.IXLCell)Model).CurrentRegion; }
    global::XLibur.Excel.XLDataType global::XLibur.Excel.IXLCell.DataType { get => ((global::XLibur.Excel.IXLCell)Model).DataType; }
    string global::XLibur.Excel.IXLCell.FormulaA1 { get => ((global::XLibur.Excel.IXLCell)Model).FormulaA1; set => ((global::XLibur.Excel.IXLCell)Model).FormulaA1 = value; }
    string global::XLibur.Excel.IXLCell.FormulaR1C1 { get => ((global::XLibur.Excel.IXLCell)Model).FormulaR1C1; set => ((global::XLibur.Excel.IXLCell)Model).FormulaR1C1 = value; }
    global::XLibur.Excel.IXLRangeAddress global::XLibur.Excel.IXLCell.FormulaReference { get => ((global::XLibur.Excel.IXLCell)Model).FormulaReference; set => ((global::XLibur.Excel.IXLCell)Model).FormulaReference = value; }
    bool global::XLibur.Excel.IXLCell.HasArrayFormula { get => ((global::XLibur.Excel.IXLCell)Model).HasArrayFormula; }
    bool global::XLibur.Excel.IXLCell.HasComment { get => ((global::XLibur.Excel.IXLCell)Model).HasComment; }
    bool global::XLibur.Excel.IXLCell.HasThreadedComment { get => ((global::XLibur.Excel.IXLCell)Model).HasThreadedComment; }
    bool global::XLibur.Excel.IXLCell.HasDataValidation { get => ((global::XLibur.Excel.IXLCell)Model).HasDataValidation; }
    bool global::XLibur.Excel.IXLCell.HasFormula { get => ((global::XLibur.Excel.IXLCell)Model).HasFormula; }
    bool global::XLibur.Excel.IXLCell.HasHyperlink { get => ((global::XLibur.Excel.IXLCell)Model).HasHyperlink; }
    bool global::XLibur.Excel.IXLCell.HasRichText { get => ((global::XLibur.Excel.IXLCell)Model).HasRichText; }
    bool global::XLibur.Excel.IXLCell.HasSparkline { get => ((global::XLibur.Excel.IXLCell)Model).HasSparkline; }
    bool global::XLibur.Excel.IXLCell.HasCellImage { get => ((global::XLibur.Excel.IXLCell)Model).HasCellImage; }
    bool global::XLibur.Excel.IXLCell.NeedsRecalculation { get => ((global::XLibur.Excel.IXLCell)Model).NeedsRecalculation; }
    bool global::XLibur.Excel.IXLCell.ShareString { get => ((global::XLibur.Excel.IXLCell)Model).ShareString; set => ((global::XLibur.Excel.IXLCell)Model).ShareString = value; }
    global::XLibur.Excel.IXLSparkline global::XLibur.Excel.IXLCell.Sparkline { get => ((global::XLibur.Excel.IXLCell)Model).Sparkline; }
    global::XLibur.Excel.IXLStyle global::XLibur.Excel.IXLCell.Style { get => ((global::XLibur.Excel.IXLCell)Model).Style; set => ((global::XLibur.Excel.IXLCell)Model).Style = value; }
    // custom: global::XLibur.Excel.IXLCell.Value
    global::XLibur.Excel.IXLWorksheet global::XLibur.Excel.IXLCell.Worksheet { get => ((global::XLibur.Excel.IXLCell)Model).Worksheet; }
    bool global::XLibur.Excel.IXLCell.ShowPhonetic { get => ((global::XLibur.Excel.IXLCell)Model).ShowPhonetic; set => ((global::XLibur.Excel.IXLCell)Model).ShowPhonetic = value; }
    global::XLibur.Excel.IXLCell global::XLibur.Excel.IXLCell.SetCellImage(global::System.IO.Stream imageStream, global::XLibur.Excel.Drawings.XLPictureFormat format, string altText) => ((global::XLibur.Excel.IXLCell)Model).SetCellImage(imageStream, format, altText);
    void global::XLibur.Excel.IXLCell.RemoveCellImage() => ((global::XLibur.Excel.IXLCell)Model).RemoveCellImage();
    global::XLibur.Excel.XLEvaluationResult global::XLibur.Excel.IXLCell.TryEvaluate() => ((global::XLibur.Excel.IXLCell)Model).TryEvaluate();
    global::XLibur.Excel.IXLConditionalFormat global::XLibur.Excel.IXLCell.AddConditionalFormat() => ((global::XLibur.Excel.IXLCell)Model).AddConditionalFormat();
    global::XLibur.Excel.IXLCell global::XLibur.Excel.IXLCell.AddToNamed(string rangeName) => ((global::XLibur.Excel.IXLCell)Model).AddToNamed(rangeName);
    global::XLibur.Excel.IXLCell global::XLibur.Excel.IXLCell.AddToNamed(string rangeName, global::XLibur.Excel.XLScope scope) => ((global::XLibur.Excel.IXLCell)Model).AddToNamed(rangeName, scope);
    global::XLibur.Excel.IXLCell global::XLibur.Excel.IXLCell.AddToNamed(string rangeName, global::XLibur.Excel.XLScope scope, string comment) => ((global::XLibur.Excel.IXLCell)Model).AddToNamed(rangeName, scope, comment);
    global::XLibur.Excel.IXLRange global::XLibur.Excel.IXLCell.AsRange() => ((global::XLibur.Excel.IXLCell)Model).AsRange();
    global::XLibur.Excel.IXLCell global::XLibur.Excel.IXLCell.CellAbove() => ((global::XLibur.Excel.IXLCell)Model).CellAbove();
    global::XLibur.Excel.IXLCell global::XLibur.Excel.IXLCell.CellAbove(int step) => ((global::XLibur.Excel.IXLCell)Model).CellAbove(step);
    global::XLibur.Excel.IXLCell global::XLibur.Excel.IXLCell.CellBelow() => ((global::XLibur.Excel.IXLCell)Model).CellBelow();
    global::XLibur.Excel.IXLCell global::XLibur.Excel.IXLCell.CellBelow(int step) => ((global::XLibur.Excel.IXLCell)Model).CellBelow(step);
    global::XLibur.Excel.IXLCell global::XLibur.Excel.IXLCell.CellLeft() => ((global::XLibur.Excel.IXLCell)Model).CellLeft();
    global::XLibur.Excel.IXLCell global::XLibur.Excel.IXLCell.CellLeft(int step) => ((global::XLibur.Excel.IXLCell)Model).CellLeft(step);
    global::XLibur.Excel.IXLCell global::XLibur.Excel.IXLCell.CellRight() => ((global::XLibur.Excel.IXLCell)Model).CellRight();
    global::XLibur.Excel.IXLCell global::XLibur.Excel.IXLCell.CellRight(int step) => ((global::XLibur.Excel.IXLCell)Model).CellRight(step);
    global::XLibur.Excel.IXLCell global::XLibur.Excel.IXLCell.Clear(global::XLibur.Excel.XLClearOptions clearOptions) => ((global::XLibur.Excel.IXLCell)Model).Clear(clearOptions);
    global::XLibur.Excel.IXLCell global::XLibur.Excel.IXLCell.CopyFrom(global::XLibur.Excel.IXLCell otherCell) => ((global::XLibur.Excel.IXLCell)Model).CopyFrom(otherCell);
    global::XLibur.Excel.IXLCell global::XLibur.Excel.IXLCell.CopyFrom(string otherCell) => ((global::XLibur.Excel.IXLCell)Model).CopyFrom(otherCell);
    global::XLibur.Excel.IXLCell global::XLibur.Excel.IXLCell.CopyFrom(global::XLibur.Excel.IXLRangeBase rangeBase) => ((global::XLibur.Excel.IXLCell)Model).CopyFrom(rangeBase);
    global::XLibur.Excel.IXLCell global::XLibur.Excel.IXLCell.CopyTo(global::XLibur.Excel.IXLCell target) => ((global::XLibur.Excel.IXLCell)Model).CopyTo(target);
    global::XLibur.Excel.IXLCell global::XLibur.Excel.IXLCell.CopyTo(string target) => ((global::XLibur.Excel.IXLCell)Model).CopyTo(target);
    global::XLibur.Excel.IXLComment global::XLibur.Excel.IXLCell.CreateComment() => ((global::XLibur.Excel.IXLCell)Model).CreateComment();
    global::XLibur.Excel.IXLDataValidation global::XLibur.Excel.IXLCell.CreateDataValidation() => ((global::XLibur.Excel.IXLCell)Model).CreateDataValidation();
    global::XLibur.Excel.XLHyperlink global::XLibur.Excel.IXLCell.CreateHyperlink() => ((global::XLibur.Excel.IXLCell)Model).CreateHyperlink();
    global::XLibur.Excel.IXLRichText global::XLibur.Excel.IXLCell.CreateRichText() => ((global::XLibur.Excel.IXLCell)Model).CreateRichText();
    void global::XLibur.Excel.IXLCell.Delete(global::XLibur.Excel.XLShiftDeletedCells shiftDeleteCells) => ((global::XLibur.Excel.IXLCell)Model).Delete(shiftDeleteCells);
    global::XLibur.Excel.IXLComment global::XLibur.Excel.IXLCell.GetComment() => ((global::XLibur.Excel.IXLCell)Model).GetComment();
    global::XLibur.Excel.IXLThreadedComment global::XLibur.Excel.IXLCell.GetThreadedComment() => ((global::XLibur.Excel.IXLCell)Model).GetThreadedComment();
    global::XLibur.Excel.IXLThreadedComment global::XLibur.Excel.IXLCell.CreateThreadedComment(global::XLibur.Excel.IXLPerson author, string text) => ((global::XLibur.Excel.IXLCell)Model).CreateThreadedComment(author, text);
    global::XLibur.Excel.IXLDataValidation global::XLibur.Excel.IXLCell.GetDataValidation() => ((global::XLibur.Excel.IXLCell)Model).GetDataValidation();
    bool global::XLibur.Excel.IXLCell.GetBoolean() => ((global::XLibur.Excel.IXLCell)Model).GetBoolean();
    double global::XLibur.Excel.IXLCell.GetDouble() => ((global::XLibur.Excel.IXLCell)Model).GetDouble();
    string global::XLibur.Excel.IXLCell.GetText() => ((global::XLibur.Excel.IXLCell)Model).GetText();
    global::XLibur.Excel.XLError global::XLibur.Excel.IXLCell.GetError() => ((global::XLibur.Excel.IXLCell)Model).GetError();
    global::System.DateTime global::XLibur.Excel.IXLCell.GetDateTime() => ((global::XLibur.Excel.IXLCell)Model).GetDateTime();
    global::System.TimeSpan global::XLibur.Excel.IXLCell.GetTimeSpan() => ((global::XLibur.Excel.IXLCell)Model).GetTimeSpan();
    bool global::XLibur.Excel.IXLCell.TryGetValue<T>(out T value) => ((global::XLibur.Excel.IXLCell)Model).TryGetValue<T>(out value);
    T global::XLibur.Excel.IXLCell.GetValue<T>() => ((global::XLibur.Excel.IXLCell)Model).GetValue<T>();
    // custom: string global::XLibur.Excel.IXLCell.GetString()
    string global::XLibur.Excel.IXLCell.GetFormattedString(global::System.Globalization.CultureInfo culture) => ((global::XLibur.Excel.IXLCell)Model).GetFormattedString(culture);
    global::XLibur.Excel.XLHyperlink global::XLibur.Excel.IXLCell.GetHyperlink() => ((global::XLibur.Excel.IXLCell)Model).GetHyperlink();
    global::XLibur.Excel.IXLRichText global::XLibur.Excel.IXLCell.GetRichText() => ((global::XLibur.Excel.IXLCell)Model).GetRichText();
    global::XLibur.Excel.IXLCells global::XLibur.Excel.IXLCell.InsertCellsAbove(int numberOfRows) => ((global::XLibur.Excel.IXLCell)Model).InsertCellsAbove(numberOfRows);
    global::XLibur.Excel.IXLCells global::XLibur.Excel.IXLCell.InsertCellsAfter(int numberOfColumns) => ((global::XLibur.Excel.IXLCell)Model).InsertCellsAfter(numberOfColumns);
    global::XLibur.Excel.IXLCells global::XLibur.Excel.IXLCell.InsertCellsBefore(int numberOfColumns) => ((global::XLibur.Excel.IXLCell)Model).InsertCellsBefore(numberOfColumns);
    global::XLibur.Excel.IXLCells global::XLibur.Excel.IXLCell.InsertCellsBelow(int numberOfRows) => ((global::XLibur.Excel.IXLCell)Model).InsertCellsBelow(numberOfRows);
    global::XLibur.Excel.IXLRange global::XLibur.Excel.IXLCell.InsertData(global::System.Collections.IEnumerable data) => ((global::XLibur.Excel.IXLCell)Model).InsertData(data);
    global::XLibur.Excel.IXLRange global::XLibur.Excel.IXLCell.InsertData(global::System.Collections.IEnumerable data, bool transpose) => ((global::XLibur.Excel.IXLCell)Model).InsertData(data, transpose);
    global::XLibur.Excel.IXLRange global::XLibur.Excel.IXLCell.InsertData(global::System.Data.DataTable dataTable) => ((global::XLibur.Excel.IXLCell)Model).InsertData(dataTable);
    global::XLibur.Excel.IXLTable global::XLibur.Excel.IXLCell.InsertTable<T>(global::System.Collections.Generic.IEnumerable<T> data) => ((global::XLibur.Excel.IXLCell)Model).InsertTable<T>(data);
    global::XLibur.Excel.IXLTable global::XLibur.Excel.IXLCell.InsertTable<T>(global::System.Collections.Generic.IEnumerable<T> data, bool createTable) => ((global::XLibur.Excel.IXLCell)Model).InsertTable<T>(data, createTable);
    global::XLibur.Excel.IXLTable global::XLibur.Excel.IXLCell.InsertTable<T>(global::System.Collections.Generic.IEnumerable<T> data, string tableName) => ((global::XLibur.Excel.IXLCell)Model).InsertTable<T>(data, tableName);
    global::XLibur.Excel.IXLTable global::XLibur.Excel.IXLCell.InsertTable<T>(global::System.Collections.Generic.IEnumerable<T> data, string tableName, bool createTable) => ((global::XLibur.Excel.IXLCell)Model).InsertTable<T>(data, tableName, createTable);
    global::XLibur.Excel.IXLTable global::XLibur.Excel.IXLCell.InsertTable(global::System.Data.DataTable data) => ((global::XLibur.Excel.IXLCell)Model).InsertTable(data);
    global::XLibur.Excel.IXLTable global::XLibur.Excel.IXLCell.InsertTable(global::System.Data.DataTable data, bool createTable) => ((global::XLibur.Excel.IXLCell)Model).InsertTable(data, createTable);
    global::XLibur.Excel.IXLTable global::XLibur.Excel.IXLCell.InsertTable(global::System.Data.DataTable data, string tableName) => ((global::XLibur.Excel.IXLCell)Model).InsertTable(data, tableName);
    global::XLibur.Excel.IXLTable global::XLibur.Excel.IXLCell.InsertTable(global::System.Data.DataTable data, string tableName, bool createTable) => ((global::XLibur.Excel.IXLCell)Model).InsertTable(data, tableName, createTable);
    void global::XLibur.Excel.IXLCell.InvalidateFormula() => ((global::XLibur.Excel.IXLCell)Model).InvalidateFormula();
    bool global::XLibur.Excel.IXLCell.IsEmpty() => ((global::XLibur.Excel.IXLCell)Model).IsEmpty();
    bool global::XLibur.Excel.IXLCell.IsEmpty(global::XLibur.Excel.XLCellsUsedOptions options) => ((global::XLibur.Excel.IXLCell)Model).IsEmpty(options);
    bool global::XLibur.Excel.IXLCell.IsMerged() => ((global::XLibur.Excel.IXLCell)Model).IsMerged();
    global::XLibur.Excel.IXLRange global::XLibur.Excel.IXLCell.MergedRange() => ((global::XLibur.Excel.IXLCell)Model).MergedRange();
    void global::XLibur.Excel.IXLCell.Select() => ((global::XLibur.Excel.IXLCell)Model).Select();
    global::XLibur.Excel.IXLCell global::XLibur.Excel.IXLCell.SetActive(bool value) => ((global::XLibur.Excel.IXLCell)Model).SetActive(value);
    global::XLibur.Excel.IXLCell global::XLibur.Excel.IXLCell.Focus() => ((global::XLibur.Excel.IXLCell)Model).Focus();
    global::XLibur.Excel.IXLCell global::XLibur.Excel.IXLCell.SetFormulaA1(string formula) => ((global::XLibur.Excel.IXLCell)Model).SetFormulaA1(formula);
    global::XLibur.Excel.IXLCell global::XLibur.Excel.IXLCell.SetDynamicFormulaA1(string formula) => ((global::XLibur.Excel.IXLCell)Model).SetDynamicFormulaA1(formula);
    global::XLibur.Excel.IXLCell global::XLibur.Excel.IXLCell.SetFormulaR1C1(string formula) => ((global::XLibur.Excel.IXLCell)Model).SetFormulaR1C1(formula);
    void global::XLibur.Excel.IXLCell.SetHyperlink(global::XLibur.Excel.XLHyperlink hyperlink) => ((global::XLibur.Excel.IXLCell)Model).SetHyperlink(hyperlink);
    global::XLibur.Excel.IXLCell global::XLibur.Excel.IXLCell.SetValue(global::XLibur.Excel.XLCellValue value) => ((global::XLibur.Excel.IXLCell)Model).SetValue(value);
    global::XLibur.Excel.XLTableCellType global::XLibur.Excel.IXLCell.TableCellType() => ((global::XLibur.Excel.IXLCell)Model).TableCellType();
    string global::XLibur.Excel.IXLCell.ToString(string format) => ((global::XLibur.Excel.IXLCell)Model).ToString(format);
    global::XLibur.Excel.IXLColumn global::XLibur.Excel.IXLCell.WorksheetColumn() => ((global::XLibur.Excel.IXLCell)Model).WorksheetColumn();
    global::XLibur.Excel.IXLRow global::XLibur.Excel.IXLCell.WorksheetRow() => ((global::XLibur.Excel.IXLCell)Model).WorksheetRow();
}
