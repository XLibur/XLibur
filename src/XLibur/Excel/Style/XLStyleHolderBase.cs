namespace XLibur.Excel;

/// <summary>
/// Base for a stylized element that holds its own style value and its own <see cref="XLStyle"/>
/// facade. <see cref="XLCell"/> does not derive from it: a cell's style lives in the worksheet's
/// style slice, so the cell wrapper carries neither field and stays two references wide.
/// </summary>
internal abstract class XLStyleHolderBase : XLStylizedBase
{
    private XLStyle? _cachedStyle;

    protected XLStyleHolderBase(XLStyleValue? styleValue)
    {
        StyleValue = styleValue ?? XLWorkbook.DefaultStyleValue;
    }

    internal override XLStyleValue StyleValue { get; private protected set; }

    private protected override XLStyle GetStyleFacade()
    {
        if (_cachedStyle == null)
            _cachedStyle = new XLStyle(this, StyleValue);
        else
            _cachedStyle.SyncValue(StyleValue);
        return _cachedStyle;
    }
}
