using System;
using System.Collections;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Linq;
using XLibur.Excel.CalcEngine.Visitors;
using XLibur.Excel.Coordinates;
using XLibur.Extensions;

namespace XLibur.Excel;

/// <summary>
/// A collection of a named ranges, either for workbook or for worksheet.
/// </summary>
internal sealed class XLDefinedNames : IXLDefinedNames, IEnumerable<XLDefinedName>, ISheetListener
{
    private readonly Dictionary<string, XLDefinedName> _namedRanges = new(XLHelper.NameComparer);

    internal XLWorkbook Workbook { get; set; }

    internal XLWorksheet? Worksheet { get; set; }

    internal XLNamedRangeScope Scope { get; }

    public XLDefinedNames(XLWorksheet worksheet)
        : this(worksheet.Workbook)
    {
        Worksheet = worksheet;
        Scope = XLNamedRangeScope.Worksheet;
    }

    public XLDefinedNames(XLWorkbook workbook)
    {
        Workbook = workbook;
        Scope = XLNamedRangeScope.Workbook;
    }

    #region ISheetListener

    /// <summary>
    /// Re-points every name in this collection at the edited range's new addresses.
    /// </summary>
    /// <remarks>
    /// <b>Deliberately unguarded.</b> Unlike <see cref="XLHyperlinks"/> this does not compare
    /// <c>edit.Sheet</c> with its own sheet, because a name defined on one sheet may refer to
    /// another, and every collection in the workbook — each sheet's and the workbook's own — is
    /// yielded for every edit. The filtering happens one level down:
    /// <see cref="XLCellFormulaShifter"/> re-points only references to the sheet that was edited and
    /// leaves references to any other sheet alone, which is the same reasoning that let the
    /// hardcoded pass this replaced visit every worksheet.
    /// <para>
    /// The whole <c>RefersTo</c> formula is shifted, not the list of references it contains. Rebuilding
    /// the formula from its references discarded everything around them — a name defined as
    /// <c>OFFSET(Sheet1!$A$1,0,0,COUNTA(Sheet1!$A:$A),1)</c>, the usual growing-list idiom, came back
    /// as the union of its own two arguments — and produced an empty formula for a name that had no
    /// references to rebuild from at all.
    /// </para>
    /// </remarks>
    void ISheetListener.OnInsertAreaAndShiftDown(in SheetEdit edit) => MoveDefinedNames<RowAxis>(in edit);

    void ISheetListener.OnInsertAreaAndShiftRight(in SheetEdit edit) => MoveDefinedNames<ColumnAxis>(in edit);

    void ISheetListener.OnDeleteAreaAndShiftUp(in SheetEdit edit) => MoveDefinedNames<RowAxis>(in edit);

    void ISheetListener.OnDeleteAreaAndShiftLeft(in SheetEdit edit) => MoveDefinedNames<ColumnAxis>(in edit);

    private void MoveDefinedNames<TAxis>(in SheetEdit edit)
        where TAxis : struct, IGridAxis
    {
        var axis = default(TAxis);

        // The edit arrives as an `in` parameter, which the Select lambda below cannot capture.
        var sheet = edit.Sheet;
        var range = edit.Range;
        var shift = edit.Shift;

        foreach (var definedName in this)
        {
            // A formula the parser could not read is left exactly as it was found. The regex fallback
            // inside the shifter would still match address-shaped text inside it, but rewriting text
            // whose meaning was never established is a guess, and such a name has to round-trip.
            //
            // A cell holding the same text does shift, because XLCellFormulaShifter falls back to that
            // regex and a cell formula has to move or the sheet stops meaning anything. A name has no
            // such obligation, so it takes the safer answer. The divergence is only reachable for an
            // external reference written in the path form, 'ProperSheet'!A1 with a [Book2.xlsx] prefix,
            // which the parser rejects; the indexed form Excel itself writes, [1]Sheet1!$A$1, parses and
            // shifts here like anywhere else. Trading that for regex-rewriting genuinely broken text
            // would cost the round-trip above, which is what makes loading such a name safe at all.
            if (!definedName.IsFormulaUnderstood)
                continue;

            // A name that reaches no sheet has nothing a shift can move — a constant, a structured
            // reference, a bare #REF!. The answer is already cached from the parse that stored the
            // formula, so those names stay free instead of costing a parse to discover it. This also
            // means what reaches the shifter always names a sheet, and so is never the empty formula
            // the shifter answers with an empty string.
            if (!definedName.HasSheetReferences)
                continue;

            var shifted = axis.ShiftFormula(definedName.RefersTo, sheet, range, shift);

            // The shifter hands back the very instance it was given when the shift reached nothing it
            // refers to, which is the common case. Storing that again would parse the formula a second
            // time only to rebuild the references it already holds.
            if (ReferenceEquals(shifted, definedName.RefersTo))
                continue;

            definedName.SetRefersToUnchecked(shifted);
        }
    }

    #endregion ISheetListener

    #region IXLNamedRanges Members

    IXLDefinedName IXLDefinedNames.DefinedName(string name) => DefinedName(name);

    internal XLDefinedName DefinedName(string name)
    {
        if (_namedRanges.TryGetValue(name, out XLDefinedName? range))
            return range;

        throw new KeyNotFoundException($"Name {name} not found.");
    }

    public IXLDefinedName Add(string name, string rangeAddress)
    {
        return Add(name, rangeAddress, null);
    }

    public IXLDefinedName Add(string name, IXLRange range)
    {
        return Add(name, range, null);
    }

    public IXLDefinedName Add(string name, IXLRanges ranges)
    {
        return Add(name, ranges, null);
    }

    public IXLDefinedName Add(string name, string rangeAddress, string? comment)
    {
        return Add(name, rangeAddress, comment, validateName: true, validateRangeAddress: true);
    }

    /// <summary>
    /// Adds the specified range name.
    /// </summary>
    /// <param name="name">Name of the range.</param>
    /// <param name="rangeAddress">The range address.</param>
    /// <param name="comment">The comment.</param>
    /// <param name="validateName">if set to <c>true</c> validates the name.</param>
    /// <param name="validateRangeAddress">if set to <c>true</c> range address will be checked for validity.</param>
    /// <exception cref="NotSupportedException"></exception>
    /// <exception cref="ArgumentException">
    /// For named ranges in the workbook scope, specify the sheet name in the reference.
    /// </exception>
    internal IXLDefinedName Add(string name, string rangeAddress, string? comment, bool validateName, bool validateRangeAddress)
    {
        if (validateRangeAddress)
            rangeAddress = ValidateAndResolveAddress(name, rangeAddress);

        // A caller that skips address validation is reading an existing workbook, which may hold a
        // name Excel accepted and this parser cannot read. One of those must not stop the whole file
        // from opening, so the text is kept as found and the name reports itself invalid instead.
        var namedRange = new XLDefinedName(this, name, validateName, rangeAddress, comment,
            acceptUnusableFormula: !validateRangeAddress);
        return Add(name, namedRange);
    }

    public IXLDefinedName Add(string name, IXLRange range, string? comment)
    {
        var ranges = new XLRanges { range };
        return Add(name, ranges, comment);
    }

    public IXLDefinedName Add(string name, IXLRanges ranges, string? comment)
    {
        var formula = string.Join(",", ranges.Select(r => r.RangeAddress.ToStringFixed(XLReferenceStyle.A1, true)));
        var namedRange = new XLDefinedName(this, name, true, formula, comment);
        return Add(name, namedRange);
    }

    internal XLDefinedName Add(string name, XLDefinedName namedRange)
    {
        _namedRanges.Add(name, namedRange);
        Workbook.CalcEngine.OnDefinedNamesChanged(name);
        return namedRange;
    }

    private string ValidateAndResolveAddress(string name, string rangeAddress)
    {
        var match = XLHelper.NamedRangeReferenceRegex.Match(rangeAddress);
        if (match.Success)
            return rangeAddress;

        if (!XLHelper.IsValidRangeAddress(rangeAddress))
            return rangeAddress;

        var range = ResolveRange(rangeAddress);

        if (range == null)
            throw new ArgumentException(string.Format(
                "The range address '{0}' for the named range '{1}' is not a valid range.", rangeAddress,
                name));

        if (Scope == XLNamedRangeScope.Workbook && !XLHelper.NamedRangeReferenceRegex.IsMatch(range.ToString()!))
            throw new ArgumentException(
                "For named ranges in the workbook scope, specify the sheet name in the reference.");

        return range.ToString()!;
    }

    private IXLRange? ResolveRange(string rangeAddress)
    {
        if (Scope == XLNamedRangeScope.Worksheet)
            return Worksheet!.Range(rangeAddress);

        if (Scope == XLNamedRangeScope.Workbook)
            return Workbook.Range(rangeAddress);

        throw new NotSupportedException($"Scope {Scope} is not supported");
    }

    /// <summary>
    /// The names of this sheet-scoped collection that outlive its sheet, while the sheet is being
    /// deleted, and empty otherwise. <see cref="XLWorksheets.Delete(int)"/> finds them before any holder
    /// hears of the delete (see <see cref="FindNamesOutlivingSheet"/>), and every holder's rewrite reads
    /// them (see <see cref="SheetRewrite"/>).
    /// </summary>
    internal IReadOnlySet<string> NamesOutlivingSheet { get; private set; } = new HashSet<string>();

    /// <summary>
    /// Finds the names scoped to this collection's sheet that outlive the sheet when it is deleted, and
    /// keeps them in <see cref="NamesOutlivingSheet"/>.
    /// </summary>
    /// <remarks>
    /// <para>
    /// Excel keeps a name scoped to a deleted sheet only if something refers to it. The
    /// <c>scoped-delete-*</c> fixture shows it: <c>Used</c>, which the cell formula <c>Other!A1</c>
    /// refers to, was kept, and <c>Alone</c> and <c>Clash</c>, which nothing refers to, went with the
    /// sheet. In <c>delete-*</c> the name <c>Local</c>, which the name <c>Q</c> refers to, was kept, and
    /// the print area went. A kept name moves to workbook scope (see <see cref="AdoptFromDeletedSheet"/>),
    /// and a reference to it, <c>Data!Used</c>, becomes <c>[0]!Used</c>.
    /// </para>
    /// <para>
    /// Two cases are unverified. Each follows the call recorded in spec 55's Results, and a test says
    /// so. Only cell formulas on the other sheets and defined names count as referring to a name: a
    /// conditional format, a chart or any other holder does not keep one alive. And a name that a
    /// workbook-scoped name already holds is not kept: the workbook-scoped one is left as it is, and a
    /// reference to the sheet-scoped one becomes <c>#REF!</c> like any other reference to the sheet.
    /// </para>
    /// </remarks>
    internal void FindNamesOutlivingSheet()
    {
        var sheet = Worksheet;
        var found = new HashSet<string>(XLHelper.NameComparer);
        NamesOutlivingSheet = found;
        if (sheet is null)
            return;

        var candidates = FindNamesNotHeldByWorkbook();
        if (candidates.Count == 0)
            return;

        foreach (var other in Workbook.WorksheetsInternal)
        {
            if (other != sheet)
                CollectReferencesFromSheet(other, sheet.Name, candidates, found);
        }

        foreach (var definedName in Workbook.DefinedNamesInternal)
            definedName.CollectReferencesToNames(sheet.Name, candidates, found);
    }

    /// <summary>
    /// Names of this collection that no workbook-scoped name holds, i.e. the names that can outlive the sheet.
    /// </summary>
    private HashSet<string> FindNamesNotHeldByWorkbook()
    {
        var candidates = new HashSet<string>(XLHelper.NameComparer);
        foreach (var name in _namedRanges.Keys)
        {
            if (!Workbook.DefinedNamesInternal.TryGetScopedValue(name, out _))
                candidates.Add(name);
        }

        return candidates;
    }

    /// <summary>
    /// Collects the <paramref name="candidates"/> that cell formulas or defined names of the
    /// <paramref name="other"/> sheet refer to.
    /// </summary>
    private static void CollectReferencesFromSheet(XLWorksheet other, string sheetName, HashSet<string> candidates, HashSet<string> found)
    {
        other.Internals.CellsCollection.CollectReferencesToNames(sheetName, candidates, found);
        other.Tables.CollectReferencesToNames(sheetName, candidates, found);
        foreach (var definedName in other.DefinedNames)
            definedName.CollectReferencesToNames(sheetName, candidates, found);
    }

    /// <summary>
    /// Moves <paramref name="definedName"/>, a name scoped to a sheet being deleted, into this
    /// workbook-scoped collection, with the text the delete left it (see
    /// <see cref="FindNamesOutlivingSheet"/>). In both Excel fixtures that text is <c>#REF!</c>.
    /// </summary>
    internal void AdoptFromDeletedSheet(XLDefinedName definedName)
    {
        var adopted = new XLDefinedName(this, definedName.Name, validateName: false, formula: definedName.RefersTo,
            comment: definedName.Comment, acceptUnusableFormula: true)
        {
            Visible = definedName.Visible,
            UnmodelledAttributes = definedName.UnmodelledAttributes,
        };
        _namedRanges.Add(adopted.Name, adopted);
    }

    private static readonly IReadOnlyDictionary<string, Area> NoChartDataNames = new Dictionary<string, Area>();

    /// <summary>
    /// The names of this workbook-scoped collection that hold a ChartEx chart's references and go with
    /// the sheet being deleted, each with the area it referred to, and empty otherwise.
    /// <see cref="XLWorksheets.Delete(int)"/> finds them before any holder hears of the delete, and the
    /// charts read them (see <see cref="XLCharts"/>).
    /// </summary>
    internal IReadOnlyDictionary<string, Area> ChartDataNamesGoingWithSheet { get; private set; } = NoChartDataNames;

    /// <summary>
    /// The hidden chart-data names that a ChartEx chart part XLibur keeps as it was loaded refers to,
    /// which a sheet delete therefore leaves in place (see <see cref="KeepChartDataNames"/>).
    /// </summary>
    private readonly HashSet<string> _chartDataNamesInKeptCharts = new(XLHelper.NameComparer);

    /// <summary>
    /// Notes the hidden chart-data names among <paramref name="references"/>, which a ChartEx chart part
    /// that XLibur saves as it was loaded refers to. The reader calls it for a part it does not load,
    /// and for a loaded part's references its series do not model (see <c>ChartReader</c>). The delete
    /// cannot take such a reference out of the part, so it does not take the name either.
    /// </summary>
    internal void KeepChartDataNames(IEnumerable<string> references)
    {
        foreach (var reference in references)
        {
            if (reference.StartsWith("_xlchart.", StringComparison.OrdinalIgnoreCase))
                _chartDataNamesInKeptCharts.Add(reference);
        }
    }

    /// <summary>
    /// Finds the names that hold a ChartEx chart's references and go with <paramref name="sheetName"/>
    /// when it is deleted, and keeps them in <see cref="ChartDataNamesGoingWithSheet"/>.
    /// </summary>
    /// <remarks>
    /// <para>
    /// Excel removes such a name, where it makes any other name <c>#REF!</c>. The
    /// <c>chartex-pivotcf-*</c> fixture shows it: each of the seven hidden <c>_xlchart.v1.*</c> names
    /// was one reference to <c>Data</c>, and none was left after <c>Data</c> was deleted. In spec 55's
    /// <c>delete-*</c> fixture the name <c>W</c>, also one reference to the deleted sheet, became
    /// <c>#REF!</c>.
    /// </para>
    /// <para>
    /// The rule is as narrow as the fixture: a hidden <c>_xlchart.</c> name goes when its formula is
    /// one reference to the sheet and nothing else. Any other such name, one that refers to another
    /// sheet as well say, follows the rule for any other name, and a test says that is unverified.
    /// </para>
    /// <para>
    /// A name goes only when no chart that XLibur keeps as it was loaded refers to it: a histogram, a
    /// ChartEx chart on a chartsheet, or a reference a loaded chart's series do not model. Such a part
    /// would otherwise be saved naming a name the workbook no longer has. The name stays, and reads
    /// <c>#REF!</c> by the rule for any other name.
    /// </para>
    /// </remarks>
    internal void FindChartDataNamesGoingWithSheet(string sheetName)
    {
        var going = new Dictionary<string, Area>(XLHelper.NameComparer);
        ChartDataNamesGoingWithSheet = going;

        SheetRewrite? rewrite = null;
        foreach (var definedName in _namedRanges.Values)
        {
            if (!definedName.IsChartData || _chartDataNamesInKeptCharts.Contains(definedName.Name))
                continue;

            rewrite ??= SheetRewrite.Delete(Workbook, sheetName);
            if (definedName.TryGetOnlyAreaOn(sheetName, rewrite, out var area))
                going.Add(definedName.Name, area);
        }
    }

    /// <summary>
    /// Removes the names <see cref="FindChartDataNamesGoingWithSheet"/> found, once every holder has
    /// heard of the delete.
    /// </summary>
    internal void RemoveChartDataNamesGoingWithSheet()
    {
        foreach (var name in ChartDataNamesGoingWithSheet.Keys)
            _namedRanges.Remove(name);

        ChartDataNamesGoingWithSheet = NoChartDataNames;
    }

    public void Delete(string name)
    {
        if (_namedRanges.Remove(name))
            Workbook.CalcEngine.OnDefinedNamesChanged(name);
    }

    public void Delete(int index)
    {
        Delete(_namedRanges.ElementAt(index).Key);
    }

    public void DeleteAll()
    {
        string[] names = [.. _namedRanges.Keys];
        _namedRanges.Clear();
        Workbook.CalcEngine.OnDefinedNamesChanged(names);
    }

    /// <summary>
    /// Returns a subset of named ranges that do not have invalid references.
    /// </summary>
    public IEnumerable<IXLDefinedName> ValidNamedRanges()
    {
        return _namedRanges.Values.Where(nr => nr.IsValid);
    }

    /// <summary>
    /// Returns a subset of named ranges that do have invalid references.
    /// </summary>
    public IEnumerable<IXLDefinedName> InvalidNamedRanges()
    {
        return _namedRanges.Values.Where(nr => !nr.IsValid);
    }

    #endregion IXLNamedRanges Members

    IEnumerator<XLDefinedName> IEnumerable<XLDefinedName>.GetEnumerator() => GetEnumerator();

    IEnumerator<IXLDefinedName> IEnumerable<IXLDefinedName>.GetEnumerator() => GetEnumerator();

    public Dictionary<string, XLDefinedName>.ValueCollection.Enumerator GetEnumerator()
    {
        return _namedRanges.Values.GetEnumerator();
    }

    #region IEnumerable Members

    IEnumerator IEnumerable.GetEnumerator()
    {
        return GetEnumerator();
    }

    #endregion IEnumerable Members

    public bool TryGetValue(string name, [NotNullWhen(true)] out IXLDefinedName? range)
    {
        if (TryGetScopedValue(name, out var sheetDefinedName))
        {
            range = sheetDefinedName;
            return true;
        }

        range = Scope == XLNamedRangeScope.Workbook
            ? Workbook.DefinedName(name)
            : null;

        return range is not null;
    }

    internal bool TryGetScopedValue(string name, [NotNullWhen(true)] out XLDefinedName? definedName)
    {
        if (_namedRanges.TryGetValue(name, out definedName))
        {
            return true;
        }

        return false;
    }

    public bool Contains(string name)
    {
        if (_namedRanges.ContainsKey(name)) return true;

        if (Scope == XLNamedRangeScope.Workbook)
            return Workbook.DefinedName(name) is not null;
        return false;
    }
}
