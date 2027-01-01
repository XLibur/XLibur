using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;

namespace XLibur.Excel.CalcEngine.Functions;

/// <summary>
/// Rewrites a regular expression in the PCRE2 syntax Excel reads into a .NET pattern that matches
/// the same texts (#1321). .NET reads most PCRE2 syntax as PCRE2 does; this rewrites the constructs
/// it reads differently or not at all: POSIX classes, possessive quantifiers, <c>\Q..\E</c>,
/// <c>\h \H \v \V \N \R \K</c>, <c>\x{..} \o{..} \N{U+..}</c>, PCRE2's <c>\c</c> and <c>\x</c>, and
/// <c>{,n}</c> and spaces inside quantifier braces. The translation serves a match test only:
/// <c>\K</c>, which moves where a match starts, is dropped, except under <c>(*NOTEMPTY)</c>, where
/// whether a match is empty depends on it. A pattern Excel rejects throws
/// <see cref="ArgumentException"/>, as .NET does for a pattern it cannot read.
/// </summary>
/// <remarks>
/// A newline is CR, LF or CR LF, for <c>.</c>, <c>^</c>, <c>$</c> and <c>\Z</c> (#1343), unless a
/// start option chooses another newline (#1381). Every set of
/// characters, from <c>.</c> and <c>\w</c> to a class with nested classes and set operators, is
/// computed as a <see cref="CodePointSet"/> and written out so that a code point above U+FFFF is
/// one character (#1344).
/// <para>
/// Excel's PCRE2 is 10.46 (#1345). It numbers named and unnamed groups together from left to
/// right, where .NET numbers the named ones last, so every capture group is written with its
/// PCRE2 number, <c>(?&lt;n&gt;</c>, and every reference by name or number becomes that number.
/// Digits after a backslash are read as with PCRE2_EXTRA_PYTHON_OCTAL and PCRE2_EXTRA_NO_BS0, which
/// Excel sets. Recursion, subroutine calls, the backtracking verbs other than <c>(*FAIL)</c> and
/// script runs have no .NET form and are rejected. A script in <c>\p</c> is read from
/// <see cref="UnicodeScripts"/>.
/// </para>
/// </remarks>
internal static partial class Pcre2Pattern
{
    private const string Horizontal = "h";

    private const string Vertical = "v";

    /// <summary>
    /// Each set PCRE2 reads as a fixed list of characters, by the name in <c>[:name:]</c>, plus
    /// <c>h</c> and <c>v</c> for <c>\h</c> and <c>\v</c>. Excel reads POSIX classes as PCRE2 does
    /// with Unicode properties on, so <c>[:alpha:]</c> is every letter, not only ASCII ones.
    /// <c>\d</c>, <c>\s</c> and <c>\w</c> are <c>digit</c>, <c>space</c> and <c>word</c>.
    /// </summary>
    private const string Digit = "digit";

    private const string Space = "space";

    private const string Word = "word";

    private static readonly Dictionary<string, Func<int, bool>> Sets = new()
    {
        ["alpha"] = IsLetter,
        [Digit] = static c => Category(c) == UnicodeCategory.DecimalDigitNumber,
        ["alnum"] = static c => IsLetter(c) || IsNumber(c),
        ["upper"] = static c => Category(c) == UnicodeCategory.UppercaseLetter,
        ["lower"] = static c => Category(c) == UnicodeCategory.LowercaseLetter,
        [Space] = static c => IsHorizontal(c) || IsVertical(c) || IsSeparator(c),
        ["blank"] = IsHorizontal,
        ["cntrl"] = static c => Category(c) == UnicodeCategory.Control,
        ["punct"] = static c => IsPunctuation(c) || (c < 128 && IsSymbol(c)),
        ["xdigit"] = IsHexDigit,
        [Word] = IsWord,
        ["graph"] = IsGraph,
        ["print"] = IsPrint,
        ["ascii"] = static c => c < 128,
        [Horizontal] = IsHorizontal,
        [Vertical] = IsVertical,
    };

    /// <summary>The <c>\p</c> properties PCRE2 reads that .NET can compute, by their name in lower case without spaces, <c>-</c> or <c>_</c>.</summary>
    private static readonly Dictionary<string, Func<int, bool>> Properties = BuildProperties();

    private static readonly ConcurrentDictionary<(string Name, bool Negated, bool Ascii), CodePointSet> NamedSets = new();

    private static readonly CodePointSet AsciiSet = CodePointSet.FromRanges([(0, 0x7F)]);

    /// <summary><c>\R</c> under <c>(*BSR_ANYCRLF)</c>.</summary>
    private const string AnyCrlf = @"(?>\r\n|[\n\r])";

    /// <summary>The start of a conditional group whose condition is always false, or always true.</summary>
    private const string Never = "(?(?!)";

    private const string Always = "(?(?=)";

    /// <summary>
    /// Marks where a match starts, for <see cref="RefuseEmpty"/>. Every group of the pattern is
    /// written with a number, so none can be named so.
    /// </summary>
    private const string MatchStart = "(?<start>)";

    /// <summary>
    /// Fails where the match is empty. The balancing group captures the text since
    /// <see cref="MatchStart"/>, and only an empty text matches again at the end of the whole text.
    /// It gets to the end by lines, as .NET searches <c>.*</c> many characters at a time. Any
    /// slower way is run at each start of a match and times out on a long cell.
    /// </summary>
    private const string RefuseEmpty = @"(?<gap-start>)(?!(?>(?:.*\n)*.*)\k<gap>)";

    /// <summary>The highest group number and repeat count PCRE2 reads.</summary>
    private const int MaxNumber = 65535;

    /// <summary>PCRE2's alphabetic assertions, <c>(*name:..)</c>. A non-atomic one is read as atomic, which differs only when backtracking into it would change a capture.</summary>
    private static readonly Dictionary<string, (string Opener, GroupKind Kind, bool Negative)> AlphabeticAssertions = new()
    {
        ["pla"] = ("(?=", GroupKind.Lookahead, false),
        ["positive_lookahead"] = ("(?=", GroupKind.Lookahead, false),
        ["nla"] = ("(?!", GroupKind.Lookahead, false),
        ["negative_lookahead"] = ("(?!", GroupKind.Lookahead, false),
        ["plb"] = ("(?<=", GroupKind.Lookbehind, false),
        ["positive_lookbehind"] = ("(?<=", GroupKind.Lookbehind, false),
        ["nlb"] = ("(?<!", GroupKind.Lookbehind, true),
        ["negative_lookbehind"] = ("(?<!", GroupKind.Lookbehind, true),
        ["napla"] = ("(?=", GroupKind.Lookahead, false),
        ["non_atomic_positive_lookahead"] = ("(?=", GroupKind.Lookahead, false),
        ["naplb"] = ("(?<=", GroupKind.Lookbehind, false),
        ["non_atomic_positive_lookbehind"] = ("(?<=", GroupKind.Lookbehind, false),
        ["atomic"] = ("(?>", GroupKind.NonCapture, false),
    };

    /// <summary>
    /// Reads the pattern twice. The first pass numbers the capture groups and finds their names and
    /// lengths, so that the second can resolve a reference to a group that comes after it.
    /// </summary>
    internal static string ToDotNet(string pattern)
    {
        var first = new Translator(pattern, known: null);
        first.Run();
        return new Translator(pattern, first.Captures).Run();
    }

    private static Dictionary<string, Func<int, bool>> BuildProperties()
    {
        string[] names =
        [
            "lu", "ll", "lt", "lm", "lo", "mn", "mc", "me", "nd", "nl", "no", "zs", "zl", "zp", "cc",
            "cf", "cs", "co", "pc", "pd", "ps", "pe", "pi", "pf", "po", "sm", "sc", "sk", "so", "cn",
        ];
        var properties = new Dictionary<string, Func<int, bool>>
        {
            ["any"] = static _ => true,
            ["l&"] = IsCasedLetter,
            ["lc"] = IsCasedLetter,
            ["l"] = IsLetter,
            ["m"] = static c => Category(c) is >= UnicodeCategory.NonSpacingMark and <= UnicodeCategory.EnclosingMark,
            ["n"] = IsNumber,
            ["z"] = IsSeparator,
            ["c"] = IsOther,
            ["p"] = IsPunctuation,
            ["s"] = IsSymbol,
            ["xan"] = static c => IsLetter(c) || IsNumber(c),
            ["xps"] = Sets[Space],
            ["xsp"] = Sets[Space],
            ["xwd"] = Sets[Word],
            ["xuc"] = static c => c is '$' or '@' or '`' or >= 0xA0 and < 0xD800 or >= 0xE000,
        };
        for (var i = 0; i < names.Length; i++)
        {
            var category = (UnicodeCategory)i;
            properties[names[i]] = c => Category(c) == category;
        }

        return properties;
    }

    private static bool IsHexDigit(int c) => c is >= '0' and <= '9' or >= 'A' and <= 'F' or >= 'a' and <= 'f' or >= 0xFF10 and <= 0xFF19 or >= 0xFF21 and <= 0xFF26 or >= 0xFF41 and <= 0xFF46;

    private static bool IsWord(int c) => IsLetter(c) || IsNumber(c) || Category(c) is UnicodeCategory.NonSpacingMark or UnicodeCategory.ConnectorPunctuation;

    private static bool IsGraph(int c) => !IsSeparator(c) && (!IsOther(c) || (IsVisibleFormat(c) && c != 0x180E));

    private static bool IsPrint(int c) => (!IsOther(c) && Category(c) is not (UnicodeCategory.LineSeparator or UnicodeCategory.ParagraphSeparator)) || IsVisibleFormat(c);

    private static UnicodeCategory Category(int c) => CharUnicodeInfo.GetUnicodeCategory(c);

    private static bool IsLetter(int c) => Category(c) <= UnicodeCategory.OtherLetter;

    private static bool IsCasedLetter(int c) => Category(c) <= UnicodeCategory.TitlecaseLetter;

    private static bool IsNumber(int c) => Category(c) is >= UnicodeCategory.DecimalDigitNumber and <= UnicodeCategory.OtherNumber;

    private static bool IsSeparator(int c) => Category(c) is >= UnicodeCategory.SpaceSeparator and <= UnicodeCategory.ParagraphSeparator;

    private static bool IsOther(int c) => Category(c) is >= UnicodeCategory.Control and <= UnicodeCategory.PrivateUse or UnicodeCategory.OtherNotAssigned;

    private static bool IsPunctuation(int c) => Category(c) is >= UnicodeCategory.ConnectorPunctuation and <= UnicodeCategory.OtherPunctuation;

    private static bool IsSymbol(int c) => Category(c) is >= UnicodeCategory.MathSymbol and <= UnicodeCategory.OtherSymbol;

    /// <summary>A format character PCRE2 counts as printing: all but the Arabic letter mark and the bidi isolates.</summary>
    private static bool IsVisibleFormat(int c) => Category(c) == UnicodeCategory.Format && c != 0x061C && c is < 0x2066 or > 0x2069;

    /// <summary>PCRE2's <c>\h</c>, its fixed list of horizontal space characters.</summary>
    private static bool IsHorizontal(int c) => c is '\t' or ' ' or 0xA0 or 0x1680 or 0x180E or >= 0x2000 and <= 0x200A or 0x202F or 0x205F or 0x3000;

    /// <summary>PCRE2's <c>\v</c>. .NET reads <c>\v</c> as the vertical tab alone.</summary>
    private static bool IsVertical(int c) => c is >= '\n' and <= '\r' or 0x85 or 0x2028 or 0x2029;

    private static ArgumentException Invalid(string reason) => new($"Invalid PCRE2 pattern: {reason}.");

    private static ArgumentException Unsupported(string what) => new($"PCRE2 pattern not supported: {what}.");

    private readonly record struct Flags(
        bool IgnoreCase,
        bool Extended,
        bool ExtendedMore,
        bool DotAll,
        bool Multiline,
        bool NoAutoCapture,
        bool Ungreedy,
        bool DuplicateNames,
        bool CaselessRestrict,
        AsciiOnly Ascii);

    /// <summary>What <c>(?a)</c> restricts to ASCII: <c>\d</c>, <c>\s</c>, <c>\w</c> with <c>\b</c>, the POSIX classes, and <c>[:digit:]</c> with <c>[:xdigit:]</c>.</summary>
    [System.Flags]
    private enum AsciiOnly
    {
        None = 0,
        Digit = 1,
        Space = 2,
        Word = 4,
        Posix = 8,
        PosixDigit = 16,
        All = Digit | Space | Word | Posix | PosixDigit,
    }

    /// <summary>Which empty matches the start options refuse, from the weakest condition to the strongest.</summary>
    private enum EmptyMatch
    {
        Allowed,

        /// <summary><c>(*NOTEMPTY_ATSTART)</c>: not at the start of the text.</summary>
        RefusedAtStart,

        /// <summary><c>(*NOTEMPTY)</c>: nowhere.</summary>
        Refused,
    }

    /// <summary>
    /// A newline convention, which <c>.</c>, <c>\N</c>, <c>^</c>, <c>$</c>, <c>\Z</c> and the end of
    /// a <c>#</c> comment follow. Excel's default is ANYCRLF, and a start option such as
    /// <c>(*CR)</c> chooses another (#1381).
    /// </summary>
    private sealed class Newline
    {
        public static readonly Newline Default = new("\r\n", crlf: true);

        public static readonly Dictionary<string, Newline> ByOption = new()
        {
            ["CR"] = new("\r", crlf: false),
            ["LF"] = new("\n", crlf: false),
            ["NUL"] = new("\0", crlf: false),
            ["CRLF"] = new(string.Empty, crlf: true),
            ["ANYCRLF"] = Default,
            ["ANY"] = new("\n\v\f\r\u0085\u2028\u2029", crlf: true),
        };

        private readonly CodePointSet _chars;

        /// <param name="chars">The characters that are a newline alone.</param>
        /// <param name="crlf">Whether CR LF is one newline.</param>
        private Newline(string chars, bool crlf)
        {
            _chars = CodePointSet.FromRanges(chars.Select(static c => ((int)c, (int)c)));
            CrLf = crlf;
            var sequence = (crlf, _chars.IsEmpty) switch
            {
                (false, _) => _chars.Pattern,
                (true, true) => @"\r\n",
                (true, false) => $@"\r\n|{_chars.Pattern}",
            };
            NotNewline = _chars.IsEmpty ? $@"(?:(?!\r\n){CodePointSet.All.Pattern})" : _chars.Complement().Pattern;
            End = $"(?=(?:{sequence})?\\z)";
            LineEnd = $"(?={sequence}|\\z)";
            LineStart = $@"(?:\A|(?<={sequence}))";
        }

        /// <summary>Whether CR LF is one newline. PCRE2 then does not start a match between the CR and the LF.</summary>
        public bool CrLf { get; }

        /// <summary><c>.</c> outside dotall mode, and <c>\N</c>.</summary>
        public string NotNewline { get; }

        /// <summary><c>$</c> outside multiline mode and <c>\Z</c>: the end, or before a newline that ends the text.</summary>
        public string End { get; }

        /// <summary><c>$</c> in multiline mode.</summary>
        public string LineEnd { get; }

        /// <summary><c>^</c> in multiline mode.</summary>
        public string LineStart { get; }

        public bool StartsAt(string text, int i) =>
            _chars.Contains(text[i]) || (CrLf && text[i] == '\r' && i + 1 < text.Length && text[i + 1] == '\n');
    }

    /// <summary>
    /// Whether every alternative of a group, or of the pattern, starts with a multiline <c>^</c> or
    /// with <c>.*</c> outside dotall mode, directly or through a group of such alternatives. PCRE2
    /// calls such a pattern startline. Where CR LF is a newline, it does not start a match between
    /// the CR and the LF, even when the pattern names CR or LF (#1364).
    /// </summary>
    private sealed class Startline
    {
        private bool _allSoFar = true;

        public bool Started { get; private set; }

        public bool Current { get; set; }

        /// <summary>Where the first item of the current alternative starts in the output.</summary>
        public int FirstAtom { get; private set; } = -1;

        public bool FirstIsDot { get; set; }

        public bool Result => _allSoFar && Started && Current;

        public void Item(int atom, bool startline)
        {
            if (Started)
                return;

            Started = true;
            Current = startline;
            FirstAtom = atom;
            FirstIsDot = false;
        }

        public void Alternate()
        {
            _allSoFar &= Started && Current;
            Started = false;
        }
    }

    /// <param name="pattern">The PCRE2 pattern.</param>
    /// <param name="known">The groups the first pass found, or null in the first pass.</param>
    private sealed partial class Translator(string pattern, Captures? known)
    {
        private readonly StringBuilder _out = new(pattern.Length + 16);

        private readonly Stack<Group> _groups = new();

        private int _i;

        /// <summary>Where the last item a quantifier can repeat starts in the output, or -1 when there is none.</summary>
        private int _atom = -1;

        private Flags _flags;

        /// <summary>
        /// Whether the pattern names CR or LF as a character. If not, and CR LF is a newline, PCRE2
        /// does not try a match that starts between a CR and the LF after it.
        /// </summary>
        private bool _namesNewline;

        private Newline _newline = Newline.Default;

        private EmptyMatch _emptyMatch;

        private readonly Startline _top = new();

        private readonly Branches _topLengths = new();

        /// <summary>The number of the capture group opened last, as PCRE2 counts.</summary>
        private int _groupCount;

        /// <summary>The length of the item at <see cref="_atom"/>.</summary>
        private Length _atomLength;

        /// <summary>Whether <c>(*BSR_ANYCRLF)</c> limits <c>\R</c> to CR, LF and CR LF.</summary>
        private bool _anyCrlfR;

        /// <summary>How many lookbehinds were rewritten to match forward, which names each one's capture.</summary>
        private int _forwardLookbehinds;

        /// <summary>The capture groups this pass has read.</summary>
        public Captures Captures { get; } = new();

        private Startline Lines => _groups.TryPeek(out var group) ? group.Lines : _top;

        private Branches Lengths => _groups.TryPeek(out var group) ? group.Lengths : _topLengths;

        private bool AsciiWord => _flags.Ascii.HasFlag(AsciiOnly.Word);

        private char? Peek(int offset = 0) => _i + offset < pattern.Length ? pattern[_i + offset] : null;

        private static CodePointSet Named(string name, bool negated, bool ascii = false) =>
            NamedSets.GetOrAdd((name, negated, ascii), static key =>
            {
                var set = CodePointSet.Where(Sets.TryGetValue(key.Name, out var contains) ? contains : Properties[key.Name]);
                if (key.Ascii)
                    set = set.Intersect(AsciiSet);

                return key.Negated ? set.Complement() : set;
            });

        /// <summary>Whitespace PCRE2 skips in extended mode: Unicode Pattern_White_Space.</summary>
        private static bool IsPatternWhiteSpace(int c) => c is >= '\t' and <= '\r' or ' ' or 0x85 or 0x200E or 0x200F or 0x2028 or 0x2029;

        private static bool IsNewline(int c) => c is '\n' or '\r';

        public string Run()
        {
            StartOptions();
            while (_i < pattern.Length)
            {
                var c = pattern[_i];
                if (_flags.Extended && (IsPatternWhiteSpace(c) || c == '#'))
                    SkipExtendedSpace();
                else
                    Read(c);
            }

            var body = _emptyMatch switch
            {
                EmptyMatch.Refused => $"{MatchStart}(?:{_out}){RefuseEmpty}",
                EmptyMatch.RefusedAtStart => $@"(?:{_out})(?!\A)",
                _ => _out.ToString(),
            };
            return !_newline.CrLf || (_namesNewline && !_top.Result) ? body : $@"(?!(?<=\r)\n)(?:{body})";
        }

        private void Read(char c)
        {
            switch (c)
            {
                case '\\':
                    Escape();
                    break;
                case '[':
                    Class();
                    break;
                case '(':
                    OpenGroup();
                    break;
                case ')':
                    CloseGroup();
                    break;
                case '|':
                    Alternate();
                    break;
                case '^':
                    _i++;
                    EmitAssertion(_flags.Multiline ? _newline.LineStart : @"\A", startline: _flags.Multiline);
                    break;
                case '$':
                    _i++;
                    EmitAssertion(_flags.Multiline ? _newline.LineEnd : _newline.End);
                    break;
                case '.':
                    _i++;
                    Dot();
                    break;
                case '*' or '+' or '?':
                    _i++;
                    Quantify(c.ToString(), c == '+' ? 1 : 0, c == '?' ? 1 : Length.Unbounded);
                    break;
                case '{' when BracesEnd(_i, out var braces, out var min, out var max) is var end and >= 0:
                    _i = end;
                    Quantify(braces, min, max);
                    break;
                case '{':
                    EmitAtom("\\{");
                    _i++;
                    break;
                default:
                    Literal(c);
                    break;
            }
        }

        private void Dot()
        {
            if (_flags.DotAll)
            {
                EmitSet(CodePointSet.All);
                return;
            }

            EmitAtom(_newline.NotNewline);
            if (Lines.FirstAtom == _atom)
                Lines.FirstIsDot = true;
        }

        private void Literal(char c)
        {
            if (char.IsSurrogatePair(pattern, _i))
            {
                EmitCodePoint(char.ConvertToUtf32(pattern, _i));
                _i += 2;
                return;
            }

            _i++;
            if (_flags is { IgnoreCase: true, CaselessRestrict: true })
            {
                EmitCodePoint(c);
                return;
            }

            _namesNewline |= IsNewline(c);
            EmitAtom(c.ToString());
        }

        /// <summary>
        /// The options PCRE2 reads at the start of a pattern. Excel's PCRE2 has UTF and UCP on, and
        /// the options that tune matching do not change what matches. A newline option chooses the
        /// newline, and <c>(*BSR_ANYCRLF)</c> limits <c>\R</c>; of two, the last wins.
        /// <c>(*NOTEMPTY)</c> and <c>(*NOTEMPTY_ATSTART)</c> refuse empty matches; of the two, the
        /// stronger wins.
        /// </summary>
        private void StartOptions()
        {
            while (Peek() == '(' && Peek(1) == '*')
            {
                var close = pattern.IndexOf(')', _i);
                var option = close < 0 ? string.Empty : pattern[(_i + 2)..close];
                if (!IsStartOption(option))
                    return;

                if (option == "NOTEMPTY")
                    _emptyMatch = EmptyMatch.Refused;
                else if (option == "NOTEMPTY_ATSTART" && _emptyMatch == EmptyMatch.Allowed)
                    _emptyMatch = EmptyMatch.RefusedAtStart;
                else if (option.StartsWith("BSR_", StringComparison.Ordinal))
                    _anyCrlfR = option == "BSR_ANYCRLF";
                else if (Newline.ByOption.TryGetValue(option, out var newline))
                    _newline = newline;

                _i = close + 1;
            }
        }

        private static bool IsStartOption(string option)
        {
            if (option is "UTF" or "UCP" or "NO_AUTO_POSSESS" or "NO_START_OPT" or "NO_DOTSTAR_ANCHOR" or "NO_JIT" or "NOTEMPTY" or "NOTEMPTY_ATSTART" or "BSR_ANYCRLF" or "BSR_UNICODE" || Newline.ByOption.ContainsKey(option))
                return true;

            var equals = option.IndexOf('=');
            return equals > 0 && option[..equals] is "LIMIT_MATCH" or "LIMIT_DEPTH" or "LIMIT_HEAP" or "LIMIT_RECURSION" &&
                   equals + 1 < option.Length && option[(equals + 1)..].All(char.IsAsciiDigit);
        }

        private void Alternate()
        {
            _out.Append('|');
            _i++;
            _atom = -1;
            Lines.Alternate();
            Lengths.Alternate();
            if (!_groups.TryPeek(out var group))
                return;

            if (group.Kind == GroupKind.Define)
                throw Invalid("(?(DEFINE) with more than one branch");

            if (group.Kind == GroupKind.BranchReset)
            {
                group.ResetMax = Math.Max(group.ResetMax, _groupCount);
                _groupCount = group.ResetFrom;
            }
        }

        /// <summary>Skips extended-mode whitespace and <c>#</c> comments, which end at a newline, and writes one space .NET also skips.</summary>
        private void SkipExtendedSpace()
        {
            var skipped = false;
            while (_flags.Extended && Peek() is { } c && (IsPatternWhiteSpace(c) || c == '#'))
            {
                skipped = true;
                _i++;
                if (c == '#')
                {
                    while (_i < pattern.Length && !_newline.StartsAt(pattern, _i))
                        _i++;
                }
            }

            if (skipped)
                _out.Append(' ');
        }

        /// <summary>
        /// A quantifier that repeats the item at <see cref="_atom"/> from <paramref name="min"/> to
        /// <paramref name="max"/> times. Under <c>(?U)</c> a quantifier is lazy unless <c>?</c> follows it.
        /// </summary>
        private void Quantify(string quantifier, int min, int max)
        {
            if (_atom < 0)
                throw Invalid("a quantifier does not follow a repeatable item");

            var atom = _atom;
            _atom = -1;
            Lengths.Repeat(_atomLength, min, max);
            var lines = Lines;
            if (atom == lines.FirstAtom && lines.FirstIsDot && quantifier is "*" or "{0,}")
                lines.Current = true;
            else if (atom == lines.FirstAtom && (quantifier is "*" or "?" or "{0}" || quantifier.StartsWith("{0,", StringComparison.Ordinal)))
                lines.Current = false;

            SkipExtendedSpace();
            switch (Peek())
            {
                case '+':
                    _i++;
                    _out.Insert(atom, "(?>").Append(quantifier).Append(')');
                    break;
                case '?':
                    _i++;
                    _out.Append(quantifier);
                    if (!_flags.Ungreedy)
                        _out.Append('?');

                    break;
                default:
                    _out.Append(quantifier);
                    if (_flags.Ungreedy)
                        _out.Append('?');

                    break;
            }
        }

        /// <summary>
        /// Reads a quantifier in braces as Excel's PCRE2 does: <c>{n}</c>, <c>{n,}</c>, <c>{n,m}</c>
        /// and <c>{,m}</c>, with spaces and tabs allowed around each number. Anything else is a
        /// literal brace. Returns the index after the quantifier, or -1. A count above 65535 is an error.
        /// </summary>
        private int BracesEnd(int at, out string braces, out int min, out int max)
        {
            braces = string.Empty;
            min = max = 0;
            var j = at + 1;
            var low = ReadDigits(ref j);
            var comma = j < pattern.Length && pattern[j] == ',';
            var high = string.Empty;
            if (comma)
            {
                j++;
                high = ReadDigits(ref j);
            }

            if (j >= pattern.Length || pattern[j] != '}' || (low.Length == 0 && high.Length == 0))
                return -1;

            min = low.Length == 0 ? 0 : RepeatCount(low);
            max = (comma, high.Length) switch
            {
                (false, _) => min,
                (true, 0) => Length.Unbounded,
                _ => RepeatCount(high),
            };
            braces = (comma, max) switch
            {
                (false, _) => $"{{{min}}}",
                (true, Length.Unbounded) => $"{{{min},}}",
                _ => $"{{{min},{max}}}",
            };
            return j + 1;
        }

        private static int RepeatCount(string digits) =>
            digits.Length <= 5 && int.Parse(digits, CultureInfo.InvariantCulture) is var count and <= MaxNumber
                ? count
                : throw Invalid("a repeat count above 65535");

        private string ReadDigits(ref int j)
        {
            j = SkipBlanks(j);
            var start = j;
            while (j < pattern.Length && char.IsAsciiDigit(pattern[j]))
                j++;

            var digits = pattern[start..j];
            j = SkipBlanks(j);
            return digits;
        }

        private int SkipBlanks(int j)
        {
            while (j < pattern.Length && pattern[j] is ' ' or '\t')
                j++;

            return j;
        }

        private void Escape()
        {
            if (Peek(1) is not { } e)
                throw Invalid("a pattern ends with \\");

            switch (e)
            {
                case 'Q':
                    Quote();
                    break;
                case 'E':
                    _i += 2;
                    break;
                case 'K':
                    ResetMatchStart();
                    break;
                case 'h' or 'H' or 'v' or 'V' or 'd' or 'D' or 'w' or 'W' or 's' or 'S':
                    _i += 2;
                    EmitSet(EscapeSet(e));
                    break;
                case 'p' or 'P':
                    EmitSet(ReadProperty());
                    break;
                case 'N' when Peek(2) != '{' || BracesEnd(_i + 2, out _, out _, out _) >= 0:
                    _i += 2;
                    EmitAtom(_newline.NotNewline);
                    break;
                case 'X':
                    _i += 2;
                    EmitAtom(_flags.IgnoreCase ? $"(?-i:{GraphemeCluster.Value})" : GraphemeCluster.Value, new Length(1, Length.Unbounded));
                    break;
                case 'g':
                    GReference();
                    break;
                case 'k':
                    KReference();
                    break;
                case >= '0' and <= '9':
                    DigitEscape();
                    break;
                case 'R' when _anyCrlfR:
                    _i += 2;
                    EmitAtom(AnyCrlf, new Length(1, 2));
                    break;
                case 'R':
                    _i += 2;
                    EmitAtom("(?>\\r\\n|[\\n\\v\\f\\r\\u0085\\u2028\\u2029])", new Length(1, 2));
                    break;
                case 'x' or 'o' or 'c' or 'N':
                    EmitCodePoint(ReadCodePoint());
                    break;
                case 'u':
                    throw Invalid("PCRE2 does not read \\u");
                case 'b' or 'B':
                    _i += 2;
                    EmitAssertion(WordBoundary(e == 'b', AsciiWord));
                    break;
                case 'Z':
                    _i += 2;
                    EmitAssertion(_newline.End);
                    break;
                case 'A' or 'z' or 'G':
                    _i += 2;
                    EmitAssertion($"\\{e}");
                    break;
                default:
                    _namesNewline |= e is 'n' or 'r';
                    EmitAtom(pattern.Substring(_i, 2));
                    _i += 2;
                    break;
            }
        }

        private void ResetMatchStart()
        {
            if (_groups.Any(static g => g.Lookaround))
                throw Invalid("\\K in a lookaround");

            if (_emptyMatch == EmptyMatch.Refused)
                _out.Append(MatchStart);

            _i += 2;
            _atom = -1;
        }

        private CodePointSet EscapeSet(char e)
        {
            var (name, ascii) = char.ToLowerInvariant(e) switch
            {
                'd' => (Digit, AsciiOnly.Digit),
                's' => (Space, AsciiOnly.Space),
                'w' => (Word, AsciiOnly.Word),
                var other => (other.ToString(), AsciiOnly.None),
            };
            return Named(name, char.IsUpper(e), ascii != AsciiOnly.None && _flags.Ascii.HasFlag(ascii));
        }

        /// <summary>
        /// Reads <c>\p</c> or <c>\P</c> with a one-letter name or a name in braces, which PCRE2 reads
        /// without regard to case, spaces, <c>-</c> and <c>_</c>, and where <c>^</c> negates. Under
        /// caseless matching, Lu, Ll and Lt are read as cased letters. A name is a property of
        /// <see cref="Properties"/> or else a script with its extensions. After <c>sc</c> or
        /// <c>script</c> it is the script alone, and after <c>scx</c> or <c>scriptextensions</c> the
        /// script with its extensions, each followed by <c>=</c> or <c>:</c>.
        /// </summary>
        private CodePointSet ReadProperty()
        {
            var negated = pattern[_i + 1] == 'P';
            _i += 2;
            var name = ReadPropertyName();
            var loose = string.Concat(name.Where(static c => !char.IsWhiteSpace(c) && c is not ('-' or '_'))).ToLowerInvariant();
            if (loose.StartsWith('^'))
            {
                negated = !negated;
                loose = loose[1..];
            }

            var separator = loose.AsSpan().IndexOfAny('=', ':');
            if (separator >= 0)
            {
                var extensions = loose[..separator] switch
                {
                    "sc" or "script" => false,
                    "scx" or "scriptextensions" => true,
                    _ => throw Invalid($"unknown property {name}"),
                };
                return UnicodeScripts.Find(loose[(separator + 1)..], extensions, negated) ?? throw Invalid($"unknown script {name}");
            }

            if (_flags.IgnoreCase && loose is "lu" or "ll" or "lt")
                loose = "lc";

            if (Properties.ContainsKey(loose))
                return Named(loose, negated);

            return UnicodeScripts.Find(loose, extensions: true, negated) ?? throw Invalid($"unknown property {name}");
        }

        private string ReadPropertyName()
        {
            if (Peek() is not { } first)
                throw Invalid("\\p without a property");

            if (first != '{')
            {
                _i++;
                return first.ToString();
            }

            var close = pattern.IndexOf('}', _i);
            if (close < 0)
                throw Invalid("\\p{ without }");

            var name = pattern[(_i + 1)..close];
            _i = close + 1;
            return name;
        }

        /// <summary>Reads <c>\x</c>, <c>\o{..}</c>, <c>\c</c> or <c>\N{U+..}</c> at the cursor into the code point it names.</summary>
        private int ReadCodePoint()
        {
            var e = pattern[_i + 1];
            _i += 2;
            switch (e)
            {
                case 'x' when Peek() == '{':
                    return ReadBraced(16, allowBlanks: true);
                case 'x':
                    var start = _i;
                    while (_i - start < 2 && Peek() is { } h && char.IsAsciiHexDigit(h))
                        _i++;

                    if (_i == start)
                        throw Invalid("\\x without hex digits");

                    return int.Parse(pattern.AsSpan(start, _i - start), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture);
                case 'o' when Peek() == '{':
                    return ReadBraced(8, allowBlanks: true);
                case 'o':
                    throw Invalid("\\o without braces");
                case 'c':
                    if (Peek() is not { } control || control < ' ' || control > '~')
                        throw Invalid("\\c without a printable ASCII character");

                    _i++;
                    return char.ToUpperInvariant(control) ^ 0x40;
                default:
                    if (Peek(1) != 'U' || Peek(2) != '+')
                        throw Invalid("\\N{ without U+");

                    _i += 2;
                    return ReadBraced(16, allowBlanks: false);
            }
        }

        /// <summary>The number in braces at the cursor, where <c>{</c> or, for <c>\N{U+</c>, the <c>+</c> is.</summary>
        private int ReadBraced(int radix, bool allowBlanks)
        {
            _i++;
            if (allowBlanks)
                _i = SkipBlanks(_i);

            var value = 0;
            var digits = 0;
            while (Peek() is { } d && DigitValue(d, radix) is { } v)
            {
                value = value * radix + v;
                if (value > 0x10FFFF)
                    throw Invalid("a character code above U+10FFFF");

                digits++;
                _i++;
            }

            if (allowBlanks)
                _i = SkipBlanks(_i);

            if (digits == 0 || Peek() != '}')
                throw Invalid("a malformed character code");

            _i++;
            if (value is >= 0xD800 and <= 0xDFFF)
                throw Invalid("a surrogate character code");

            return value;
        }

        private static int? DigitValue(char d, int radix)
        {
            if (radix == 8)
                return d is >= '0' and <= '7' ? d - '0' : null;

            return char.IsAsciiHexDigit(d) ? int.Parse(d.ToString(), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture) : null;
        }

        /// <summary><c>\Q..\E</c>: the text up to <c>\E</c>, or to the end, is literal. A quantifier after it repeats its last character.</summary>
        private void Quote()
        {
            _i += 2;
            var end = pattern.IndexOf("\\E", _i, StringComparison.Ordinal);
            var stop = end < 0 ? pattern.Length : end;
            while (_i < stop)
            {
                var cp = char.ConvertToUtf32(pattern, _i);
                _i += char.IsSurrogatePair(pattern, _i) ? 2 : 1;
                EmitCodePoint(cp);
            }

            _i = end < 0 ? pattern.Length : end + 2;
        }

        private void EmitAtom(string text, Length? length = null)
        {
            _atom = _out.Length;
            _atomLength = length ?? Length.One;
            Lengths.Add(_atomLength);
            Lines.Item(_atom, startline: false);
            _out.Append(text);
        }

        /// <summary>A set's pattern, kept from the other case .NET would add under <c>(?i)</c>, because the set already holds the cases PCRE2 matches.</summary>
        private void EmitSet(CodePointSet set) => EmitAtom(_flags.IgnoreCase ? $"(?-i:{set.Pattern})" : set.Pattern);

        /// <summary>An assertion, which a quantifier cannot repeat.</summary>
        private void EmitAssertion(string text, bool startline = false)
        {
            Lines.Item(_out.Length, startline);
            _out.Append(_flags.IgnoreCase ? $"(?-i:{text})" : text);
            _atom = -1;
        }

        /// <summary>
        /// A literal code point. One beyond the BMP is a surrogate pair, grouped so that a quantifier
        /// repeats both halves. Under <c>(?ir)</c> it is the set of its cases on its side of U+0080.
        /// </summary>
        private void EmitCodePoint(int cp)
        {
            _namesNewline |= IsNewline(cp);
            if (_flags is { IgnoreCase: true, CaselessRestrict: true })
            {
                EmitSet(CodePointSet.Of(cp).CaseClosed(restrict: true));
                return;
            }

            if (cp <= char.MaxValue)
            {
                EmitAtom(Unit(cp));
                return;
            }

            var pair = char.ConvertFromUtf32(cp);
            EmitAtom($"(?:{Unit(pair[0])}{Unit(pair[1])})");
        }

        private static string Unit(int unit) => "\\u" + unit.ToString("X4", CultureInfo.InvariantCulture);

        /// <summary><c>\b</c> or <c>\B</c> over PCRE2's word characters, which count every number, or under <c>(?a)</c> only ASCII ones.</summary>
        private static string WordBoundary(bool boundary, bool ascii)
        {
            var w = Named(Word, false, ascii).Pattern;
            return boundary ? $"(?:(?<={w})(?!{w})|(?<!{w})(?={w}))" : $"(?:(?<={w})(?={w})|(?<!{w})(?!{w}))";
        }
    }
}
