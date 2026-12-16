using System;
using System.Linq;
using XLibur.Excel;
using System.Threading.Tasks;

namespace XLibur.Tests.Excel.AutoFilters;
/// <summary>
/// Equal/NotEqual operators in custom filter are wildcard filters, *NOT* comparator filter.
/// LessThan/EqualOrLessThan/EqualOrGreaterThan/GreaterThan are comparator filters.
/// </summary>
public class CustomFilterTests
{
    [Test]
    public async Task EqualOrLessThan_with_logical_compares_against_values_of_same_type()
    {
        await new AutoFilterTester(f => f.EqualOrLessThan(true))
            .AddTrue(false, true)
            .AddFalse(Blank.Value, 1, "FALSE", "TRUE", XLError.NullValue)
            .AssertVisibility();
    }

    [Test]
    public async Task EqualOrLessThan_with_number_compares_against_values_of_same_type()
    {
        await WithOneAndOtherTypes(f => f.EqualOrLessThan(1))
            .Add(0.9, true)
            .Add(1.1, false)
            .AssertVisibility();
    }

    [Test]
    public async Task EqualOrLessThan_with_text_compares_against_values_of_same_type()
    {
        await new AutoFilterTester(f => f.EqualOrLessThan("b"))
            .AddTrue("", "A", "b", "B")
            .AddFalse("C", Blank.Value, 1, false, XLError.NullValue)
            .AssertVisibility();
    }

    [Test]
    public async Task EqualOrLessThan_with_error_compares_against_numeric_types_of_error()
    {
        await new AutoFilterTester(f => f.EqualOrLessThan(XLError.CellReference))
            .AddTrue(XLError.NullValue, XLError.IncompatibleValue, XLError.CellReference)
            .AddFalse(XLError.NameNotRecognized, 1, "#NULL!", "Test", "", true, false, Blank.Value)
            .AssertVisibility();
    }

    [Test]
    public async Task LessThan_with_logical_compares_against_values_of_same_type()
    {
        await new AutoFilterTester(f => f.LessThan(true))
            .AddTrue(false)
            .AddFalse(true, -1, Blank.Value, 1, "FALSE", "TRUE", XLError.NullValue)
            .AssertVisibility();
    }

    [Test]
    public async Task LessThan_with_number_compares_against_values_of_same_type()
    {
        await WithOneAndOtherTypes(f => f.LessThan(2))
            .Add(1.1, true)
            .Add(2, false)
            .AssertVisibility();
    }

    [Test]
    public async Task LessThan_with_text_compares_against_values_of_same_type()
    {
        await new AutoFilterTester(f => f.LessThan("b"))
            .AddTrue("", "A")
            .AddFalse("b", "B", "C", Blank.Value, 1, false, XLError.NullValue)
            .AssertVisibility();
    }

    [Test]
    public async Task LessThan_with_error_compares_against_numeric_types_of_error()
    {
        await new AutoFilterTester(f => f.LessThan(XLError.CellReference))
            .AddTrue(XLError.NullValue, XLError.IncompatibleValue)
            .AddFalse(XLError.CellReference, XLError.NameNotRecognized, 1, "#NULL!", "Test", "", true, false,
                Blank.Value)
            .AssertVisibility();
    }

    [Test]
    public async Task GreaterThan_with_logical_compares_against_values_of_same_type()
    {
        await new AutoFilterTester(f => f.GreaterThan(false))
            .AddTrue(true)
            .AddFalse(false, -1, Blank.Value, 1, "FALSE", "TRUE", XLError.NullValue)
            .AssertVisibility();
    }

    [Test]
    public async Task GreaterThan_with_number_compares_against_values_of_same_type()
    {
        await WithOneAndOtherTypes(f => f.GreaterThan(0))
            .Add(0.1, true)
            .AddFalse(-0.1, -1)
            .AssertVisibility();
    }

    [Test]
    public async Task GreaterThan_with_text_compares_against_values_of_same_type()
    {
        await new AutoFilterTester(f => f.GreaterThan("b"))
            .AddTrue("C", "c")
            .AddFalse("", "A", "b", "B", Blank.Value, 1, false, XLError.NullValue)
            .AssertVisibility();
    }

    [Test]
    public async Task GreaterThan_with_error_compares_against_numeric_types_of_error()
    {
        await new AutoFilterTester(f => f.GreaterThan(XLError.CellReference))
            .AddTrue(XLError.NameNotRecognized, XLError.NumberInvalid, XLError.NoValueAvailable)
            .AddFalse(XLError.CellReference, XLError.IncompatibleValue, XLError.NullValue, 1, "#NULL!", "Test", "",
                true, false, Blank.Value)
            .AssertVisibility();
    }

    [Test]
    public async Task EqualOrGreaterThan_with_logical_compares_against_values_of_same_type()
    {
        await new AutoFilterTester(f => f.EqualOrGreaterThan(false))
            .AddTrue(false, true)
            .AddFalse(-1, 0, Blank.Value, 1, "FALSE", "TRUE", XLError.NullValue)
            .AssertVisibility();
    }

    [Test]
    public async Task EqualOrGreaterThan_with_number_compares_against_values_of_same_type()
    {
        await WithOneAndOtherTypes(f => f.EqualOrGreaterThan(1))
            .Add(0.9, false)
            .Add(1.1, true)
            .AssertVisibility();
    }

    [Test]
    public async Task EqualOrGreaterThan_with_text_compares_against_values_of_same_type()
    {
        await new AutoFilterTester(f => f.EqualOrGreaterThan("b"))
            .AddTrue("b", "B", "Ba", "C", "c")
            .AddFalse("", "A", Blank.Value, 1, false, XLError.NullValue)
            .AssertVisibility();
    }

    [Test]
    public async Task EqualOrGreaterThan_with_error_compares_against_numeric_types_of_error()
    {
        await new AutoFilterTester(f => f.EqualOrGreaterThan(XLError.CellReference))
            .AddTrue(XLError.CellReference, XLError.NameNotRecognized, XLError.NumberInvalid, XLError.NoValueAvailable)
            .AddFalse(XLError.IncompatibleValue, XLError.NullValue, 1, "#NULL!", "Test", "", true, false, Blank.Value)
            .AssertVisibility();
    }

    [Test]
    public async Task Equal_uses_wildcard_matching_for_patterns_against_text_only()
    {
        await new AutoFilterTester(f => f.EqualTo("1*0"))
            .AddTrue("1.0", "1 and 0")
            .AddFalse(1, "A", "B", 2, XLError.DivisionByZero, true, false)
            .Add(1, nf => nf.SetFormat("1.0"), false)
            .Add(1, nf => nf.SetNumberFormatId((int)XLPredefinedFormat.Number.Precision2), false)
            .AssertVisibility();
    }

    // Recorded with Excel 16 over COM (#1274): an equal pattern matches the whole text with its
    // leading and trailing spaces removed, ignoring case.
    [Test]
    public async Task Equal_text_matches_the_whole_trimmed_text()
    {
        await new AutoFilterTester(f => f.EqualTo("a"))
            .AddTrue("a", "A", " A ")
            .AddFalse("a b", " a  b ", "ab", " ab", "ba", "aab", "b", 1)
            .AssertVisibility();
    }

    [Test]
    public async Task Equal_text_with_wildcards_matches_the_whole_trimmed_text()
    {
        await new AutoFilterTester(f => f.EqualTo("a?b"))
            .AddTrue("a b", "aab", "A*B", " axb ")
            .AddFalse("a  b", " a  b ", "ab", "aabb", "xaab")
            .AssertVisibility();
    }

    [Test]
    public async Task Equal_text_with_escaped_wildcard_matches_it_literally()
    {
        await new AutoFilterTester(f => f.EqualTo("a~*b"))
            .AddTrue("a*b")
            .AddFalse("ab", "aab", "a*bb")
            .AssertVisibility();
    }

    // Recorded with Excel 16 over COM (#1282): a value with no * or ? is plain text, so each ~ is a tilde.
    [Test]
    public async Task Equal_text_without_wildcards_keeps_tildes_literal()
    {
        await new AutoFilterTester(f => f.EqualTo("a~b"))
            .AddTrue("a~b", "A~B", " a~b ")
            .AddFalse("ab", "a~~b")
            .AssertVisibility();
        await new AutoFilterTester(f => f.EqualTo("a~~b"))
            .AddTrue("a~~b")
            .AddFalse("a~b", "ab")
            .AssertVisibility();
        await new AutoFilterTester(f => f.EqualTo("a~"))
            .AddTrue("a~")
            .AddFalse("a", "a~~")
            .AssertVisibility();
        await new AutoFilterTester(f => f.NotEqualTo("a~b"))
            .AddTrue("ab", "a~~b")
            .AddFalse("a~b")
            .AssertVisibility();
    }

    // With a * or ? anywhere, ~ escapes the next char, whatever it is.
    [Test]
    public async Task Equal_text_with_wildcards_drops_the_tilde_before_any_char()
    {
        await new AutoFilterTester(f => f.EqualTo("*~b"))
            .AddTrue("ab", "a~b", "a~~b")
            .AddFalse("ab~")
            .AssertVisibility();
        await new AutoFilterTester(f => f.EqualTo("a~~*b"))
            .AddTrue("a~b", "a~~b", "a~cb")
            .AddFalse("ab")
            .AssertVisibility();
        await new AutoFilterTester(f => f.BeginsWith("a~b"))
            .AddTrue("ab", "abc")
            .AddFalse("a~b")
            .AssertVisibility();
    }

    [Test]
    public async Task NotEqual_text_hides_only_the_whole_trimmed_text()
    {
        await new AutoFilterTester(f => f.NotEqualTo("a"))
            .AddTrue("a b", "ab", " ab", "ba", "b", 1)
            .AddFalse("a", "A", " A ")
            .AssertVisibility();
    }

    [Test]
    public async Task BeginsWith_and_EndsWith_match_the_trimmed_text()
    {
        await new AutoFilterTester(f => f.BeginsWith("a"))
            .AddTrue("a", " A ", "ab", " ab", "a b")
            .AddFalse("ba", "b", 1)
            .AssertVisibility();
        await new AutoFilterTester(f => f.EndsWith("b"))
            .AddTrue("b", "ab", "ab ", " a  b ")
            .AddFalse("ba", "a", 1)
            .AssertVisibility();
        await new AutoFilterTester(f => f.NotBeginsWith("a"))
            .AddTrue("ba", "b", 1)
            .AddFalse("a", " ab", "ab ")
            .AssertVisibility();
    }

    [Test]
    public async Task Equal_text_loaded_from_a_file_matches_the_whole_text()
    {
        using var stream = new System.IO.MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("Data");
            ws.Cell("A1").Value = "Data";
            ws.Cell("A2").Value = "a";
            ws.Cell("A3").Value = "ab";
            ws.Cell("A4").Value = " A ";
            ws.Range("A1:A4").SetAutoFilter().Column(1).EqualTo("a");
            wb.SaveAs(stream);
        }

        using var loaded = new XLWorkbook(stream);
        var autoFilter = loaded.Worksheet("Data").AutoFilter;
        autoFilter.Reapply();

        await Assert.That(autoFilter.VisibleRows.Select(r => r.Cell(1).GetText()).ToList())
            .IsEquivalentTo(new[] { "Data", "a", " A " });
    }

    [Test]
    [SetCulture("cs-CZ")]
    public async Task Equal_uses_format_string_matching_for_filter_values_that_look_like_non_patterns()
    {
        // Note the ',' separator used to detect number. Excel doesn't use invariant culture.
        await new AutoFilterTester(f => f.EqualTo("1,00"))
            .Add("1,00", true)
            .Add(1, nf => nf.SetNumberFormatId((int)XLPredefinedFormat.Number.Precision2), true)
            .Add(99, nf => nf.SetFormat("\"1,00\""), true)
            .AddFalse(1, "A", "B", 2, XLError.DivisionByZero, true, false)
            .AssertVisibility();
    }

    [Test]
    [SetCulture("cs-CZ")]
    public async Task NotEqual_matches_detected_type_and_value_of_filter_value_for_non_text_data_types()
    {
        // 1,00 is detected as a type number with value 1.
        await new AutoFilterTester(f => f.NotEqualTo("1,00"))
            .Add(1, false) // Value is equal => hide
            .Add(1, nf => nf.SetNumberFormatId((int)XLPredefinedFormat.Number.Precision2),
                false) // Value is equal => hide
            .Add("1,00", true) // wrong type
            .Add(99, nf => nf.SetFormat("\"1,00\""), true) // Value is wrong => non-equal
            .AddTrue("A", "B", 2, XLError.DivisionByZero, true, false) // Wrong type
            .AssertVisibility();
    }

    [Test]
    [SetCulture("cs-CZ")]
    public async Task NotEqual_for_detected_wildcard_matches_only_texts()
    {
        // NotEqual with text pattern must have text type.
        await new AutoFilterTester(f => f.NotEqualTo("1*0"))
            .Add(1, true)
            .Add(1, nf => nf.SetNumberFormatId((int)XLPredefinedFormat.Number.Precision2), true)
            .Add("1,00", false)
            .Add("100", false)
            .Add(100, true)
            .Add(99, nf => nf.SetFormat("\"1,00\""), true)
            .AddTrue("A", "B", 2, XLError.DivisionByZero, true, false)
            .AssertVisibility();
    }

    private static AutoFilterTester WithOneAndOtherTypes(Action<IXLFilterColumn> filter)
    {
        // Add equivalent of 1 and other types
        return new AutoFilterTester(filter)
            .Add(1, true)
            .Add(new DateTime(1900, 1, 1, 0, 0, 0, DateTimeKind.Unspecified), true) // =1 in serial date time
            .Add(new TimeSpan(1, 0, 0, 0), true) // =1 in serial date time
            .Add("1", false)
            .Add(Blank.Value, false)
            .Add("Hello", false)
            .Add(true, false)
            .Add(XLError.NullValue, false); // #NULL! has type value 1
    }
}
