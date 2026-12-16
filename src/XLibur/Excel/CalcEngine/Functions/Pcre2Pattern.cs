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
/// <c>\K</c>, which moves where a match starts, is dropped. A pattern Excel rejects throws
/// <see cref="ArgumentException"/>, as .NET does for a pattern it cannot read.
/// </summary>
/// <remarks>
/// A newline is CR or LF, for <c>.</c>, <c>^</c>, <c>$</c> and <c>\Z</c> (#1343). Every set of
/// characters, from <c>.</c> and <c>\w</c> to a class with nested classes and set operators, is
/// computed as a <see cref="CodePointSet"/> and written out so that a code point above U+FFFF is
/// one character (#1344).
/// </remarks>
internal static class Pcre2Pattern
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

    private static readonly ConcurrentDictionary<(string Name, bool Negated), CodePointSet> NamedSets = new();

    private static readonly CodePointSet NotNewline = CodePointSet.FromRanges([(0, '\n' - 1), ('\n' + 1, '\r' - 1), ('\r' + 1, 0x10FFFF)]);

    /// <summary><c>$</c> outside multiline mode and <c>\Z</c>: the end, or before a newline that ends the text.</summary>
    private const string EndOrFinalNewline = @"(?=(?:\r\n|[\r\n])?\z)";

    internal static string ToDotNet(string pattern) => new Translator(pattern).Run();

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

    private readonly record struct Flags(bool IgnoreCase, bool Extended, bool ExtendedMore, bool DotAll, bool Multiline);

    /// <param name="OutStart">Where the group starts in the output, so a quantifier after it can wrap it.</param>
    /// <param name="Lookaround">Whether the group is a lookahead or lookbehind, where PCRE2 rejects <c>\K</c>.</param>
    /// <param name="Outer">The flags to restore when the group closes.</param>
    /// <param name="Lines">Whether the group's alternatives are startline.</param>
    /// <param name="FirstOfParent">Whether the group is the first item of an alternative of the group around it.</param>
    private readonly record struct Group(int OutStart, bool Lookaround, Flags Outer, Startline Lines, bool FirstOfParent);

    /// <summary>
    /// Whether every alternative of a group, or of the pattern, starts with a multiline <c>^</c> or
    /// with <c>.*</c> outside dotall mode, directly or through a group of such alternatives. PCRE2
    /// calls such a pattern startline, and does not start a match between a CR and the LF after it,
    /// even when the pattern names CR or LF (#1364).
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

    private enum ClassItemKind
    {
        /// <summary>The <c>]</c> that closes the class.</summary>
        End,

        /// <summary>A set operator, <c>&amp;&amp; -- || ~~</c>.</summary>
        Operator,

        CodePoint,

        /// <summary>A set named by an escape or a POSIX class, which caseless matching does not widen.</summary>
        Set,

        /// <summary>A nested class, which can be followed by a literal <c>-</c>.</summary>
        Nested,
    }

    /// <summary>One item of a character class.</summary>
    /// <param name="Kind">What the item is.</param>
    /// <param name="Value">The code point, or the operator's character.</param>
    /// <param name="Set">The set of a named set or a nested class.</param>
    private readonly record struct ClassItem(ClassItemKind Kind, int Value = 0, CodePointSet? Set = null);

    private sealed class Translator(string pattern)
    {
        private readonly StringBuilder _out = new(pattern.Length + 16);

        private readonly Stack<Group> _groups = new();

        private int _i;

        /// <summary>Where the last item a quantifier can repeat starts in the output, or -1 when there is none.</summary>
        private int _atom = -1;

        private Flags _flags;

        /// <summary>
        /// Whether the pattern names CR or LF as a character. If not, PCRE2 does not try a match
        /// that starts between a CR and the LF after it.
        /// </summary>
        private bool _namesNewline;

        private readonly Startline _top = new();

        private Startline Lines => _groups.TryPeek(out var group) ? group.Lines : _top;

        private char? Peek(int offset = 0) => _i + offset < pattern.Length ? pattern[_i + offset] : null;

        private static CodePointSet Named(string name, bool negated) =>
            NamedSets.GetOrAdd((name, negated), static key =>
            {
                var set = CodePointSet.Where(Sets.TryGetValue(key.Name, out var contains) ? contains : Properties[key.Name]);
                return key.Negated ? set.Complement() : set;
            });

        /// <summary>Whitespace PCRE2 skips in extended mode: Unicode Pattern_White_Space.</summary>
        private static bool IsPatternWhiteSpace(int c) => c is >= '\t' and <= '\r' or ' ' or 0x85 or 0x200E or 0x200F or 0x2028 or 0x2029;

        private static bool IsNewline(int c) => c is '\n' or '\r';

        public string Run()
        {
            while (_i < pattern.Length)
            {
                var c = pattern[_i];
                if (_flags.Extended && (IsPatternWhiteSpace(c) || c == '#'))
                    SkipExtendedSpace();
                else
                    Read(c);
            }

            return _namesNewline && !_top.Result ? _out.ToString() : $@"(?!(?<=\r)\n)(?:{_out})";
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
                    _out.Append(c);
                    _i++;
                    _atom = -1;
                    Lines.Alternate();
                    break;
                case '^':
                    _i++;
                    EmitAssertion(_flags.Multiline ? @"(?:\A|(?<=[\r\n]))" : @"\A", startline: _flags.Multiline);
                    break;
                case '$':
                    _i++;
                    EmitAssertion(_flags.Multiline ? @"(?=[\r\n]|\z)" : EndOrFinalNewline);
                    break;
                case '.':
                    _i++;
                    Dot();
                    break;
                case '*' or '+' or '?':
                    _i++;
                    Quantify(c.ToString());
                    break;
                case '{' when BracesEnd(_i, out var braces) is var end and >= 0:
                    _i = end;
                    Quantify(braces);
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
            EmitSet(_flags.DotAll ? CodePointSet.All : NotNewline);
            if (!_flags.DotAll && Lines.FirstAtom == _atom)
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

            _namesNewline |= IsNewline(c);
            EmitAtom(c.ToString());
            _i++;
        }

        /// <summary>Skips extended-mode whitespace and <c>#</c> comments, which end at CR or LF, and writes one space .NET also skips.</summary>
        private void SkipExtendedSpace()
        {
            var skipped = false;
            while (_flags.Extended && Peek() is { } c && (IsPatternWhiteSpace(c) || c == '#'))
            {
                skipped = true;
                _i++;
                if (c == '#')
                {
                    while (Peek() is { } d && d != '\n' && d != '\r')
                        _i++;
                }
            }

            if (skipped)
                _out.Append(' ');
        }

        private void Quantify(string quantifier)
        {
            if (_atom < 0)
                throw Invalid("a quantifier does not follow a repeatable item");

            var atom = _atom;
            _atom = -1;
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
                    _out.Append(quantifier).Append('?');
                    break;
                default:
                    _out.Append(quantifier);
                    break;
            }
        }

        /// <summary>
        /// Reads a quantifier in braces as Excel's PCRE2 does: <c>{n}</c>, <c>{n,}</c>, <c>{n,m}</c>
        /// and <c>{,m}</c>, with spaces and tabs allowed around each number. Anything else is a
        /// literal brace. Returns the index after the quantifier, or -1.
        /// </summary>
        private int BracesEnd(int at, out string braces)
        {
            braces = string.Empty;
            var j = at + 1;
            var min = ReadDigits(ref j);
            var comma = j < pattern.Length && pattern[j] == ',';
            var max = string.Empty;
            if (comma)
            {
                j++;
                max = ReadDigits(ref j);
            }

            if (j >= pattern.Length || pattern[j] != '}' || (min.Length == 0 && max.Length == 0))
                return -1;

            if (comma && min.Length == 0)
                min = "0";

            braces = comma ? $"{{{min},{max}}}" : $"{{{min}}}";
            return j + 1;
        }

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
                    if (_groups.Any(static g => g.Lookaround))
                        throw Invalid("\\K in a lookaround");

                    _i += 2;
                    _atom = -1;
                    break;
                case 'h' or 'H' or 'v' or 'V' or 'd' or 'D' or 'w' or 'W' or 's' or 'S':
                    _i += 2;
                    EmitSet(EscapeSet(e));
                    break;
                case 'p' or 'P':
                    EmitSet(ReadProperty());
                    break;
                case 'N' when Peek(2) != '{' || BracesEnd(_i + 2, out _) >= 0:
                    _i += 2;
                    EmitSet(NotNewline);
                    break;
                case 'R':
                    _i += 2;
                    EmitAtom("(?>\\r\\n|[\\n\\v\\f\\r\\u0085\\u2028\\u2029])");
                    break;
                case 'x' or 'o' or 'c' or 'N':
                    EmitCodePoint(ReadCodePoint());
                    break;
                case 'u':
                    throw Invalid("PCRE2 does not read \\u");
                case 'b' or 'B':
                    _i += 2;
                    EmitAssertion(WordBoundary(e == 'b'));
                    break;
                case 'Z':
                    _i += 2;
                    EmitAssertion(EndOrFinalNewline);
                    break;
                case 'A' or 'z' or 'G':
                    _i += 2;
                    EmitAssertion($"\\{e}");
                    break;
                default:
                    _namesNewline |= e is 'n' or 'r';
                    var start = _i;
                    _i += 2;
                    SkipEscapeOperand(e);
                    EmitAtom(pattern[start.._i]);
                    break;
            }
        }

        /// <summary>
        /// Moves past what follows <c>\k</c>, <c>\g</c> or a backreference digit, so that a
        /// quantifier after it repeats the whole escape. .NET reads or rejects the text itself.
        /// </summary>
        private void SkipEscapeOperand(char e)
        {
            var close = (e, Peek()) switch
            {
                ('k' or 'g', '{') => '}',
                ('k' or 'g', '<') => '>',
                ('k' or 'g', '\'') => '\'',
                _ => (char?)null,
            };
            if (close is { } end)
            {
                var at = pattern.IndexOf(end, _i + 1);
                _i = at < 0 ? pattern.Length : at + 1;
            }
            else if (char.IsAsciiDigit(e) || e == 'g')
            {
                if (e == 'g' && Peek() is '-' or '+')
                    _i++;

                while (Peek() is { } d && char.IsAsciiDigit(d))
                    _i++;
            }
        }

        private static CodePointSet EscapeSet(char e)
        {
            var name = char.ToLowerInvariant(e) switch
            {
                'd' => Digit,
                's' => Space,
                'w' => Word,
                var other => other.ToString(),
            };
            return Named(name, char.IsUpper(e));
        }

        /// <summary>
        /// Reads <c>\p</c> or <c>\P</c> with a one-letter name or a name in braces, which PCRE2 reads
        /// without regard to case, spaces, <c>-</c> and <c>_</c>, and where <c>^</c> negates. Under
        /// caseless matching, Lu, Ll and Lt are read as cased letters.
        /// </summary>
        private CodePointSet ReadProperty()
        {
            var negated = pattern[_i + 1] == 'P';
            _i += 2;
            string name;
            if (Peek() == '{')
            {
                var close = pattern.IndexOf('}', _i);
                if (close < 0)
                    throw Invalid("\\p{ without }");

                name = pattern[(_i + 1)..close];
                _i = close + 1;
            }
            else
            {
                if (Peek() is not { } letter)
                    throw Invalid("\\p without a property");

                name = letter.ToString();
                _i++;
            }

            var loose = string.Concat(name.Where(static c => !char.IsWhiteSpace(c) && c is not ('-' or '_'))).ToLowerInvariant();
            if (loose.StartsWith('^'))
            {
                negated = !negated;
                loose = loose[1..];
            }

            if (_flags.IgnoreCase && loose is "lu" or "ll" or "lt")
                loose = "lc";

            if (!Properties.ContainsKey(loose))
                throw Invalid($"unknown property {name}");

            return Named(loose, negated);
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

        private void EmitAtom(string text)
        {
            _atom = _out.Length;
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

        /// <summary>A literal code point. One beyond the BMP is a surrogate pair, grouped so that a quantifier repeats both halves.</summary>
        private void EmitCodePoint(int cp)
        {
            _namesNewline |= IsNewline(cp);
            if (cp <= char.MaxValue)
            {
                EmitAtom(Unit(cp));
                return;
            }

            var pair = char.ConvertFromUtf32(cp);
            EmitAtom($"(?:{Unit(pair[0])}{Unit(pair[1])})");
        }

        private static string Unit(int unit) => "\\u" + unit.ToString("X4", CultureInfo.InvariantCulture);

        /// <summary><c>\b</c> or <c>\B</c> over PCRE2's word characters, which count every number.</summary>
        private static string WordBoundary(bool boundary)
        {
            var w = Named(Word, false).Pattern;
            return boundary ? $"(?:(?<={w})(?!{w})|(?<!{w})(?={w}))" : $"(?:(?<={w})(?={w})|(?<!{w})(?!{w}))";
        }

        private void OpenGroup()
        {
            var start = _out.Length;
            if (Peek(1) != '?')
            {
                Push(start, lookaround: false, _flags);
                _out.Append('(');
                _i++;
                return;
            }

            if (Peek(2) == '#')
            {
                var close = pattern.IndexOf(')', _i);
                var end = close < 0 ? pattern.Length : close + 1;
                _out.Append(pattern, _i, end - _i);
                _i = end;
                return;
            }

            if (Peek(2) == '[')
            {
                PerlClass();
                return;
            }

            if (TryFlagGroup())
                return;

            var opener = (Peek(2), Peek(3)) switch
            {
                ('=' or '!', _) => 3,
                ('<', '=' or '!') => 4,
                (':' or '>' or '|', _) => 3,
                _ => 2,
            };
            var lookaround = opener == 4 || Peek(2) is '=' or '!';
            Push(start, lookaround, _flags);
            _out.Append(pattern, _i, opener);
            _i += opener;
        }

        private void Push(int start, bool lookaround, Flags outer)
        {
            var lines = Lines;
            var first = !lines.Started;
            lines.Item(start, startline: false);
            _groups.Push(new Group(start, lookaround, outer, new Startline(), first));
            _atom = -1;
        }

        private void CloseGroup()
        {
            _i++;
            if (!_groups.TryPop(out var group))
            {
                _out.Append(')');
                _atom = -1;
                return;
            }

            _out.Append(')');
            _flags = group.Outer;
            _atom = group.OutStart;
            if (group.FirstOfParent && !group.Lookaround)
                Lines.Current = group.Lines.Result;
        }

        /// <summary>
        /// <c>(?flags)</c> or <c>(?flags:</c> with the flags .NET also has, i m n s x, plus PCRE2's
        /// <c>xx</c> and <c>^</c>. Other PCRE2 flags are left for .NET to reject.
        /// </summary>
        private bool TryFlagGroup()
        {
            const string dotNetFlags = "imnsx";
            var j = _i + 2;
            var on = new StringBuilder();
            var off = new StringBuilder();
            var caret = j < pattern.Length && pattern[j] == '^';
            var turningOff = false;
            var flags = caret ? default : _flags;
            if (caret)
                j++;

            while (j < pattern.Length && pattern[j] is not (')' or ':'))
            {
                var f = pattern[j++];
                if (f == '-' && !turningOff && !caret)
                {
                    turningOff = true;
                    continue;
                }

                if (!dotNetFlags.Contains(f))
                    return false;

                var extendedMore = f == 'x' && j < pattern.Length && pattern[j] == 'x';
                if (extendedMore)
                    j++;

                (turningOff ? off : on).Append(f);
                flags = f switch
                {
                    'i' => flags with { IgnoreCase = !turningOff },
                    'x' => flags with { Extended = !turningOff, ExtendedMore = !turningOff && extendedMore },
                    's' => flags with { DotAll = !turningOff },
                    'm' => flags with { Multiline = !turningOff },
                    _ => flags,
                };
            }

            if (j >= pattern.Length)
                return false;

            if (caret)
                off.Append(dotNetFlags.Where(f => !on.ToString().Contains(f)).ToArray());

            var start = _out.Length;
            _out.Append("(?").Append(on);
            if (off.Length > 0)
                _out.Append('-').Append(off);

            _out.Append(pattern[j]);
            if (pattern[j] == ':')
                Push(start, lookaround: false, _flags);
            else
                _atom = -1;

            _i = j + 1;
            _flags = flags;
            return true;
        }

        private void Class()
        {
            if (string.CompareOrdinal(pattern, _i, "[[:<:]]", 0, 7) == 0 || string.CompareOrdinal(pattern, _i, "[[:>:]]", 0, 7) == 0)
            {
                // PCRE2 reads these as \b(?=\w) and \b(?<=\w).
                var w = Named(Word, false).Pattern;
                var side = pattern[_i + 3] == '<' ? $"(?={w})" : $"(?<={w})";
                _i += 7;
                EmitAssertion(WordBoundary(true) + side);
                return;
            }

            if (PosixAt(_i, out _))
                throw Invalid("a POSIX class outside a character class");

            EmitSet(ReadClass(extended: true));
        }

        /// <summary>
        /// Reads the class at the cursor. Excel reads a class as PCRE2 does with its extended class
        /// syntax (UTS #18): a <c>[</c> starts a nested class, and the operands of <c>&amp;&amp;</c>,
        /// <c>--</c>, <c>||</c> and <c>~~</c> are runs of items, which may not mix operators. Inside
        /// Perl's <c>(?[ ])</c> a class is a plain one, where <c>[</c> and the operators are literal.
        /// </summary>
        private CodePointSet ReadClass(bool extended)
        {
            _i++;
            var negated = Peek() == '^';
            if (negated)
                _i++;

            var quoted = false;
            var set = ReadOperand(ref quoted, first: true, extended, out var op);
            var firstOp = op;
            while (op is { } o)
            {
                if (o != firstOp)
                    throw Invalid("set operators mixed without brackets");

                var right = ReadOperand(ref quoted, first: false, extended, out op);
                set = o switch
                {
                    '&' => set.Intersect(right),
                    '-' => set.Except(right),
                    '|' => set.Union(right),
                    _ => set.SymmetricExcept(right),
                };
            }

            return negated ? set.Complement() : set;
        }

        /// <summary>
        /// The union of the items up to the next set operator or the <c>]</c> that closes the class,
        /// each of which it reads. <paramref name="op"/> is the operator, or null at the end.
        /// Under <c>(?i)</c> characters are widened to their other cases, and named sets are not.
        /// </summary>
        private CodePointSet ReadOperand(ref bool quoted, bool first, bool extended, out char? op)
        {
            var points = new List<(int First, int Last)>();
            var sets = new List<CodePointSet>();
            while (true)
            {
                var item = ReadClassItem(ref quoted, first && points.Count == 0 && sets.Count == 0, extended);
                if (item.Kind is ClassItemKind.End or ClassItemKind.Operator)
                {
                    op = item.Kind == ClassItemKind.Operator ? (char)item.Value : null;
                    break;
                }

                SkipQuoteMarks(ref quoted);
                if (item.Kind == ClassItemKind.CodePoint)
                    points.Add(ReadRange(item.Value, ref quoted, extended));
                else if (item.Kind == ClassItemKind.Set && RangeFollows(quoted, extended))
                    throw Invalid("a set as the start of a range");
                else
                    sets.Add(item.Set!);
            }

            if (points.Count == 0 && sets.Count == 0)
                throw Invalid("an empty operand of a set operator");

            var chars = CodePointSet.FromRanges(points);
            return sets.Aggregate(_flags.IgnoreCase ? chars.CaseClosed() : chars, static (all, set) => all.Union(set));
        }

        /// <summary>
        /// Whether a <c>-</c> at the cursor makes a range. It does not before <c>]</c>, and in an
        /// extended class not before <c>-</c>, which makes the operator <c>--</c>, nor before a
        /// nested class.
        /// </summary>
        private bool RangeFollows(bool quoted, bool extended) =>
            !quoted && Peek() == '-' && Peek(1) is { } next && next != ']' && !(extended && (next == '-' || (next == '[' && !PosixAt(_i + 1, out _))));

        /// <summary>The range that starts at <paramref name="low"/>, or the one character when no <c>-</c> follows it.</summary>
        private (int First, int Last) ReadRange(int low, ref bool quoted, bool extended)
        {
            var high = low;
            if (RangeFollows(quoted, extended))
            {
                _i++;
                var end = ReadClassItem(ref quoted, first: false, extended);
                if (end.Kind != ClassItemKind.CodePoint)
                    throw Invalid("a set as the end of a range");

                high = end.Value;
                if (high < low)
                    throw Invalid("a range out of order");
            }

            _namesNewline |= IsNewline(low) || IsNewline(high);
            return (low, high);
        }

        /// <summary>
        /// Moves past an <c>\E</c> and any empty <c>\Q\E</c> after a class item, so that a range
        /// is read across them: PCRE2 reads <c>[\Qa\E-c]</c> and <c>[a\Q\E-c]</c> as <c>[a-c]</c>.
        /// </summary>
        private void SkipQuoteMarks(ref bool quoted)
        {
            while (true)
            {
                if (Peek() == '\\' && Peek(1) == 'E')
                {
                    _i += 2;
                    quoted = false;
                }
                else if (!quoted && Peek() == '\\' && Peek(1) == 'Q' && Peek(2) == '\\' && Peek(3) == 'E')
                {
                    _i += 4;
                }
                else
                {
                    return;
                }
            }
        }

        /// <summary>The next item of a class, the <c>]</c> that closes it, or a set operator.</summary>
        private ClassItem ReadClassItem(ref bool quoted, bool first, bool extended)
        {
            SkipClassMarks(ref quoted);
            var c = pattern[_i];
            if (quoted)
                return ReadClassChar();

            if (c == ']' && !first)
            {
                _i++;
                return new ClassItem(ClassItemKind.End);
            }

            if (extended && c is '&' or '-' or '|' or '~' && Peek(1) == c)
            {
                _i += 2;
                if (Peek() == c)
                    throw Invalid($"{c}{c}{c} in a character class");

                return new ClassItem(ClassItemKind.Operator, c);
            }

            if (c == '[' && PosixAt(_i, out var end))
                return new ClassItem(ClassItemKind.Set, Set: Posix(end));

            if (c == '[' && extended)
                return new ClassItem(ClassItemKind.Nested, Set: ReadClass(extended: true));

            return c == '\\' ? ReadClassEscape(pattern[_i + 1]) : ReadClassChar();
        }

        /// <summary>
        /// Moves past <c>\Q</c> and <c>\E</c>, and the spaces and tabs <c>(?xx)</c> ignores in a
        /// class, to the next character of the class.
        /// </summary>
        private void SkipClassMarks(ref bool quoted)
        {
            while (true)
            {
                if (Peek() is not { } c)
                    throw Invalid("a character class without ]");

                if (c == '\\' && Peek(1) == 'E')
                {
                    _i += 2;
                    quoted = false;
                }
                else if (!quoted && c == '\\' && Peek(1) is not { })
                {
                    throw Invalid("a pattern ends with \\");
                }
                else if (!quoted && c == '\\' && Peek(1) == 'Q')
                {
                    _i += 2;
                    quoted = true;
                }
                else if (!quoted && _flags.ExtendedMore && c is ' ' or '\t')
                {
                    _i++;
                }
                else
                {
                    return;
                }
            }
        }

        private ClassItem ReadClassEscape(char e)
        {
            switch (e)
            {
                case 'h' or 'H' or 'v' or 'V' or 'd' or 'D' or 'w' or 'W' or 's' or 'S':
                    _i += 2;
                    return new ClassItem(ClassItemKind.Set, Set: EscapeSet(e));
                case 'p' or 'P':
                    return new ClassItem(ClassItemKind.Set, Set: ReadProperty());
                case 'x' or 'o' or 'c':
                case 'N' when Peek(2) == '{':
                    return new ClassItem(ClassItemKind.CodePoint, ReadCodePoint());
                case >= '0' and <= '7':
                    _i++;
                    var octal = 0;
                    for (var n = 0; n < 3 && Peek() is { } d and >= '0' and <= '7'; n++, _i++)
                        octal = octal * 8 + (d - '0');

                    return new ClassItem(ClassItemKind.CodePoint, octal);
                default:
                    if (char.IsAsciiLetterOrDigit(e) && ClassEscapes.IndexOf(e) < 0)
                        throw Invalid($"\\{e} in a character class");

                    _i += 2;
                    return new ClassItem(ClassItemKind.CodePoint, ClassEscapeValue(e));
            }
        }

        private const string ClassEscapes = "abefnrt";

        private static int ClassEscapeValue(char e) => e switch
        {
            'a' => 7,
            'b' => 8,
            'e' => 27,
            'f' => 12,
            'n' => 10,
            'r' => 13,
            't' => 9,
            _ => e,
        };

        private ClassItem ReadClassChar()
        {
            var cp = char.ConvertToUtf32(pattern, _i);
            _i += char.IsSurrogatePair(pattern, _i) ? 2 : 1;
            return new ClassItem(ClassItemKind.CodePoint, cp);
        }

        /// <summary>
        /// Perl's extended class <c>(?[ .. ])</c>: escapes, POSIX classes and plain classes joined by
        /// <c>&amp;</c>, then by <c>+ | - ^</c>, from left to right, with <c>!</c> to negate and
        /// parentheses to group. Whitespace is ignored.
        /// </summary>
        private void PerlClass()
        {
            _i += 3;
            var set = PerlUnion();
            SkipPerlSpace();
            if (Peek() != ']' || Peek(1) != ')')
                throw Invalid("(?[ without ])");

            _i += 2;
            EmitSet(set);
        }

        private CodePointSet PerlUnion()
        {
            var set = PerlIntersection();
            while (true)
            {
                SkipPerlSpace();
                if (Peek() is not ({ } op and ('+' or '|' or '-' or '^')))
                    return set;

                _i++;
                var right = PerlIntersection();
                set = op switch
                {
                    '-' => set.Except(right),
                    '^' => set.SymmetricExcept(right),
                    _ => set.Union(right),
                };
            }
        }

        private CodePointSet PerlIntersection()
        {
            var set = PerlFactor();
            while (true)
            {
                SkipPerlSpace();
                if (Peek() != '&')
                    return set;

                _i++;
                set = set.Intersect(PerlFactor());
            }
        }

        private CodePointSet PerlFactor()
        {
            SkipPerlSpace();
            switch (Peek())
            {
                case '!':
                    _i++;
                    return PerlFactor().Complement();
                case '(':
                    _i++;
                    var inner = PerlUnion();
                    SkipPerlSpace();
                    if (Peek() != ')')
                        throw Invalid("( without ) in (?[ ])");

                    _i++;
                    return inner;
                case '[' when PosixAt(_i, out var end):
                    return Posix(end);
                case '[':
                    return ReadClass(extended: false);
                case '\\' when Peek(1) is { } e:
                    var item = ReadClassEscape(e);
                    if (item.Set is { } set)
                        return set;

                    _namesNewline |= IsNewline(item.Value);
                    var point = CodePointSet.Of(item.Value);
                    return _flags.IgnoreCase ? point.CaseClosed() : point;
                default:
                    throw Invalid("an item of (?[ ]) that is not an escape or a class");
            }
        }

        private void SkipPerlSpace()
        {
            while (Peek() is { } c && IsPatternWhiteSpace(c))
                _i++;
        }

        /// <summary>
        /// Whether <c>[:</c>, <c>[.</c> or <c>[=</c> at <paramref name="at"/> opens POSIX class
        /// syntax, found as PCRE2's check_posix_syntax finds it: its terminator and <c>]</c> come
        /// before any other <c>]</c>. <paramref name="end"/> is the index of the terminator.
        /// </summary>
        private bool PosixAt(int at, out int end)
        {
            end = -1;
            if (at + 1 >= pattern.Length || pattern[at + 1] is not (':' or '.' or '='))
                return false;

            var terminator = pattern[at + 1];
            var j = at + 2;
            while (j + 1 < pattern.Length)
            {
                var c = pattern[j];
                if (c == '\\' && pattern[j + 1] is ']' or '\\')
                    j++;
                else if ((c == '[' && pattern[j + 1] == terminator) || c == ']')
                    return false;
                else if (c == terminator && pattern[j + 1] == ']')
                {
                    end = j;
                    return true;
                }

                j++;
            }

            return false;
        }

        /// <summary>A POSIX class, which PCRE2 does not widen to the other case under <c>(?i)</c>.</summary>
        private CodePointSet Posix(int end)
        {
            if (pattern[_i + 1] != ':')
                throw Invalid("POSIX collating elements are not supported");

            var name = pattern[(_i + 2)..end];
            var negated = name.StartsWith('^');
            if (negated)
                name = name[1..];

            if (name is Horizontal or Vertical || !Sets.ContainsKey(name))
                throw Invalid($"unknown POSIX class [:{name}:]");

            _i = end + 2;
            return Named(name, negated);
        }
    }
}
