using System;
using System.Linq;
using XLibur.Excel.RichText;
using XLibur.Extensions;

namespace XLibur.Excel;

internal sealed class XLRichText : XLFormattedText<IXLRichText>, IXLRichText
{
    // Should be set as the last thing in ctor to prevent firing changes to immutable rich text during ctor
    private readonly XLCell? _cell;

    /// <summary>
    /// Copy ctor to return user-modifiable rich text from immutable rich text stored
    /// in the shared string table.
    /// </summary>
    public XLRichText(XLCell cell, XLImmutableRichText original)
        : base(cell.Style.Font)
    {
        if (original.Runs.Count == 0 && original.Text.Length > 0)
        {
            // The stored text has no runs (plain text with a phonetic guide). The mutable API is
            // run-based, so materialize one from the cell font - otherwise the first edit would
            // write back an empty cell.
            AddText(original.Text);
        }

        foreach (var originalRun in original.Runs)
        {
            var runText = original.GetRunText(originalRun);
            AddText(new XLRichString(runText, new XLFont(originalRun.Font.Key), this, OnContentChanged,
                originalRun.InheritsCellFont, originalRun.StatedProperties));
        }

        var hasPhonetics = original.PhoneticRuns.Count > 0 || original.PhoneticsProperties.HasValue;
        if (hasPhonetics)
        {
            // Access to phonetics instantiate a new instance.
            var phonetics = Phonetics;
            if (original.PhoneticsProperties.HasValue)
            {
                var phoneticProps = original.PhoneticsProperties.Value;
                phonetics.CopyFont(new XLFont(phoneticProps.Font.Key));
                phonetics.Type = phoneticProps.Type;
                phonetics.Alignment = phoneticProps.Alignment;
            }

            foreach (var phoneticRun in original.PhoneticRuns)
                phonetics.Add(phoneticRun.Text, phoneticRun.StartIndex, phoneticRun.EndIndex);
        }

        Container = this;
        _cell = cell;
    }

    public XLRichText(XLCell cell, IXLFontBase defaultFont)
        : base(defaultFont)
    {
        Container = this;
        _cell = cell;
    }

    public XLRichText(XLCell cell, string text, IXLFontBase defaultFont)
        : base(text, defaultFont)
    {
        Container = this;
        _cell = cell;
    }

    /// <summary>
    /// Is this the content of the cell? If not, it is a copy of a part of the result of an array formula,
    /// and becomes the content with the first edit.
    /// </summary>
    internal bool IsStored { get; set; } = true;

    protected override void OnContentChanged()
    {
        // The rich text is still being created
        if (_cell is null)
            return;

        var isContent = IsStored ? _cell.DataType == XLDataType.Text && _cell.HasRichText : _cell.IsPartOfArrayResult();
        if (!isContent)
            throw new InvalidOperationException("The rich text isn't a content of a cell.");

        // The file can hold a rich text as the result of a formula, and a load is not an edit.
        if (!_cell.Worksheet.Workbook.CalcEngine.IsLoading)
        {
            XLArrayFormulaPartGuard.EnsureNotPart(_cell.Worksheet, _cell.SheetPoint);
            _cell.RemoveFormula();
        }

        _cell.SetOnlyValue(Text);
        var point = _cell.SheetPoint;
        var richText = XLImmutableRichText.Create(this);
        _cell.Worksheet.Internals.CellsCollection.ValueSlice.SetRichText(point, richText);
        IsStored = true;
    }
}
