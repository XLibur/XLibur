using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;

namespace XLibur.Excel.CalcEngine.Functions;

internal static partial class Pcre2Pattern
{
    private enum GroupKind
    {
        NonCapture,
        Capture,
        Lookahead,
        Lookbehind,

        /// <summary><c>(?|</c>, whose branches each number their groups from the same number.</summary>
        BranchReset,
        Conditional,

        /// <summary><c>(?(DEFINE)</c>, which is never matched.</summary>
        Define,
    }

    /// <param name="outStart">Where the group starts in the output, so a quantifier after it can wrap it.</param>
    /// <param name="kind">What the group is.</param>
    /// <param name="outer">The flags to restore when the group closes.</param>
    /// <param name="firstOfParent">Whether the group is the first item of an alternative of the group around it.</param>
    private sealed class Group(int outStart, GroupKind kind, Flags outer, bool firstOfParent)
    {
        public int OutStart { get; } = outStart;

        public GroupKind Kind { get; } = kind;

        public Flags Outer { get; } = outer;

        public bool FirstOfParent { get; } = firstOfParent;

        /// <summary>Whether the group's alternatives are startline.</summary>
        public Startline Lines { get; } = new();

        public Branches Lengths { get; } = new();

        /// <summary>A capture group's PCRE2 number.</summary>
        public int Number { get; init; }

        /// <summary>The group count when the group opened, from which each branch of a branch reset group numbers.</summary>
        public int ResetFrom { get; init; }

        /// <summary>The highest group count a branch of a branch reset group reached.</summary>
        public int ResetMax { get; set; }

        /// <summary>Whether a lookbehind is negative.</summary>
        public bool Negative { get; init; }

        /// <summary>Whether a lookbehind holds a backreference.</summary>
        public bool HasBackreference { get; set; }

        /// <summary>Whether the group is a lookahead or lookbehind, where PCRE2 rejects <c>\K</c>.</summary>
        public bool Lookaround => Kind is GroupKind.Lookahead or GroupKind.Lookbehind;
    }

    /// <summary>The fewest and most code points an item matches, for the limits PCRE2 sets on a lookbehind.</summary>
    private readonly record struct Length(int Min, int Max)
    {
        public const int Unbounded = int.MaxValue;

        public static Length Zero => default;

        public static Length One => new(1, 1);

        public static Length operator +(Length a, Length b) => new(Saturate((long)a.Min + b.Min), Saturate((long)a.Max + b.Max));

        public Length Repeat(int min, int max) => new(Times(Min, min), Times(Max, max));

        public Length Or(Length other) => new(Math.Min(Min, other.Min), Math.Max(Max, other.Max));

        private static int Times(int length, int count) => length == 0 || count == 0 ? 0 : Saturate((long)length * count);

        private static int Saturate(long value) => (int)Math.Min(value, Unbounded);
    }

    /// <summary>The lengths of the branches of a group: the one being read, and all of them so far.</summary>
    private sealed class Branches
    {
        private Length _beforeLast;

        private Length? _done;

        private bool _variable;

        private bool _failed;

        private Length _current;

        public int Count { get; private set; } = 1;

        public Length Total => _done is { } done ? done.Or(_current) : _current;

        /// <summary>Whether a branch can match different lengths, which PCRE2 limits further in a lookbehind.</summary>
        public bool Variable => _variable || _current.Min != _current.Max;

        public void Add(Length item)
        {
            if (_failed)
                return;

            _beforeLast = _current;
            _current += item;
        }

        /// <summary>The item added last repeats from <paramref name="min"/> to <paramref name="max"/> times.</summary>
        public void Repeat(Length item, int min, int max)
        {
            if (!_failed)
                _current = _beforeLast + item.Repeat(min, max);
        }

        /// <summary>PCRE2 stops measuring a branch at <c>(*FAIL)</c>.</summary>
        public void Fail() => _failed = true;

        public void Alternate()
        {
            _done = Total;
            _variable = Variable;
            _current = _beforeLast = Length.Zero;
            _failed = false;
            Count++;
        }
    }

    /// <summary>The capture groups of a pattern, with the numbers PCRE2 gives them: named and unnamed together, from left to right.</summary>
    private sealed class Captures
    {
        private readonly Dictionary<string, List<int>> _numbers = new(StringComparer.Ordinal);

        private readonly Dictionary<int, string> _names = [];

        private readonly Dictionary<int, Length> _lengths = [];

        public int Count { get; private set; }

        /// <summary>Whether two groups share a number or a name, after which PCRE2 rejects a backreference in a lookbehind.</summary>
        public bool Duplicated { get; set; }

        public void Add(int number, string? name, bool duplicateNames)
        {
            Count = Math.Max(Count, number);
            if (name is null)
                return;

            if (_names.TryGetValue(number, out var existing))
            {
                if (existing != name)
                    throw Invalid($"two names for group {number}");

                return;
            }

            _names[number] = name;
            if (!_numbers.TryGetValue(name, out var numbers))
            {
                _numbers[name] = [number];
                return;
            }

            if (!duplicateNames)
                throw Invalid($"the name {name} used twice");

            numbers.Add(number);
            Duplicated = true;
        }

        public List<int>? Numbers(string name) => _numbers.GetValueOrDefault(name);

        public void SetLength(int number, Length length) =>
            _lengths[number] = _lengths.TryGetValue(number, out var other) ? other.Or(length) : length;

        public Length LengthOf(int number) => _lengths.GetValueOrDefault(number);
    }

    private sealed partial class Translator
    {
        /// <summary>
        /// <c>\g</c> with a number, a relative number or a name, in braces or not. <c>\g&lt;..&gt;</c>
        /// and <c>\g'..'</c> are subroutine calls.
        /// </summary>
        private void GReference()
        {
            _i += 2;
            if (Peek() is '<' or '\'')
                throw Unsupported("a subroutine call");

            if (Peek() == '{')
            {
                var reference = ReadName('}', trim: true);
                EmitBackreference(IsGroupNumber(reference) ? ResolveNumber(reference) : ResolveName(reference));
                return;
            }

            var start = _i;
            if (Peek() is '+' or '-')
                _i++;

            while (Peek() is { } d && char.IsAsciiDigit(d))
                _i++;

            var number = pattern[start.._i];
            if (!IsGroupNumber(number))
                throw Invalid("\\g without a group");

            EmitBackreference(ResolveNumber(number));
        }

        /// <summary><c>\k&lt;name&gt;</c>, <c>\k'name'</c> or <c>\k{name}</c>, where only the braces allow spaces.</summary>
        private void KReference()
        {
            _i += 2;
            var (terminator, trim) = Peek() switch
            {
                '<' => ('>', false),
                '\'' => ('\'', false),
                '{' => ('}', true),
                _ => throw Invalid("\\k without a name"),
            };
            EmitBackreference(ResolveName(ReadName(terminator, trim)));
        }

        /// <summary>
        /// A backslash and a digit, read with Python's rule as Excel's PCRE2 reads it: <c>\0</c> and
        /// three octal digits start an octal escape, and any other number is a backreference.
        /// </summary>
        private void DigitEscape()
        {
            _i++;
            if (pattern[_i] == '0' || (IsOctal(Peek()) && IsOctal(Peek(1)) && IsOctal(Peek(2))))
            {
                EmitCodePoint(ReadOctal());
                return;
            }

            var start = _i;
            while (Peek() is { } d && char.IsAsciiDigit(d))
                _i++;

            EmitBackreference(ResolveNumber(pattern[start.._i]));
        }

        private static bool IsOctal(char? c) => c is >= '0' and <= '7';

        /// <summary>Up to three octal digits at the cursor. A value above <c>\377</c>, or <c>\0</c> alone, is an error.</summary>
        private int ReadOctal()
        {
            var value = 0;
            var digits = 0;
            for (; digits < 3 && IsOctal(Peek()); digits++, _i++)
                value = value * 8 + (pattern[_i] - '0');

            if (value > 0xFF)
                throw Invalid("an octal escape above \\377");

            if (digits == 1 && value == 0)
                throw Invalid("\\0 alone");

            return value;
        }

        private static bool IsGroupNumber(string text)
        {
            var digits = text.AsSpan(text.Length > 0 && text[0] is '+' or '-' ? 1 : 0);
            return digits.Length > 0 && !digits.ContainsAnyExceptInRange('0', '9');
        }

        /// <summary>The group a number names: as it is, or with a sign, relative to the groups opened so far.</summary>
        private int[] ResolveNumber(string text)
        {
            var digits = text.TrimStart('+', '-');
            if (digits.Length > 5 || int.Parse(digits, CultureInfo.InvariantCulture) is not (var value and <= MaxNumber))
                throw Invalid("a group number above 65535");

            var number = text[0] switch
            {
                '+' when value > 0 => _groupCount + value,
                '-' when value > 0 => _groupCount + 1 - value,
                '+' or '-' => 0,
                _ => value,
            };
            if (number <= 0 || (known is not null && number > known.Count))
                throw Invalid($"a reference to group {number}, which is not there");

            return [number];
        }

        /// <summary>The groups of a name. In the first pass a name not seen yet may belong to a later group.</summary>
        private int[] ResolveName(string name)
        {
            CheckName(name);
            if ((known ?? Captures).Numbers(name) is { } numbers)
                return [.. numbers];

            return known is null ? [] : throw Invalid($"a reference to the name {name}, which is not there");
        }

        /// <summary>The text from after the character at the cursor to <paramref name="terminator"/>, moving past both.</summary>
        private string ReadName(char terminator, bool trim = false)
        {
            var close = pattern.IndexOf(terminator, _i + 1);
            if (close < 0)
                throw Invalid($"a name without {terminator}");

            var name = pattern[(_i + 1)..close];
            _i = close + 1;
            return trim ? name.Trim(' ', '\t') : name;
        }

        /// <summary>PCRE2 takes a name of up to 128 letters, digits and underscores that does not start with a digit.</summary>
        private static void CheckName(string name)
        {
            if (name.Length is 0 or > 128 || char.IsDigit(name[0]) || !name.All(static c => c == '_' || char.IsLetterOrDigit(c)))
                throw Invalid($"the group name '{name}'");
        }

        /// <summary>
        /// A backreference to the groups of a name or number. PCRE2 compares with the first of them
        /// that is set, and fails when none is.
        /// </summary>
        private void EmitBackreference(int[] numbers)
        {
            foreach (var group in _groups.Where(static g => g.Kind == GroupKind.Lookbehind))
                group.HasBackreference = true;

            var text = numbers switch
            {
                [var number] => $@"\k<{number}>",
                _ => Enumerable.Reverse(numbers).Aggregate("(?!)", static (rest, n) => $@"(?({n})\k<{n}>|{rest})"),
            };
            var length = known switch
            {
                null => Length.Zero,
                { Duplicated: false } => known.LengthOf(numbers[0]),
                _ => new Length(0, Length.Unbounded),
            };
            EmitAtom(text, length);
        }

        private void OpenGroup()
        {
            if (Peek(1) == '*')
            {
                Verb();
                return;
            }

            if (Peek(1) != '?')
            {
                OpenCapture(null, 1);
                return;
            }

            switch (Peek(2))
            {
                case '#':
                    Comment();
                    break;
                case '[':
                    PerlClass();
                    break;
                case '(':
                    Condition();
                    break;
                case '|':
                    Open("(?:", 3, GroupKind.BranchReset);
                    Captures.Duplicated = true;
                    break;
                case ':' or '>':
                    Open(pattern.Substring(_i, 3), 3, GroupKind.NonCapture);
                    break;
                case '=' or '!':
                    Open(pattern.Substring(_i, 3), 3, GroupKind.Lookahead);
                    break;
                case '*':
                    Open("(?=", 3, GroupKind.Lookahead);
                    break;
                case '<' when Peek(3) is '=' or '!':
                    Open(pattern.Substring(_i, 4), 4, GroupKind.Lookbehind, negative: Peek(3) == '!');
                    break;
                case '<' when Peek(3) == '*':
                    Open("(?<=", 4, GroupKind.Lookbehind);
                    break;
                case '<' or '\'':
                    _i += 2;
                    OpenCapture(ReadName(Peek() == '<' ? '>' : '\''), 0);
                    break;
                case 'P' when Peek(3) == '<':
                    _i += 3;
                    OpenCapture(ReadName('>'), 0);
                    break;
                case 'P' when Peek(3) == '=':
                    _i += 3;
                    EmitBackreference(ResolveName(ReadName(')')));
                    break;
                case 'P' when Peek(3) == '>':
                case 'R' or '&' or '+' or (>= '0' and <= '9'):
                case '-' when Peek(3) is >= '0' and <= '9':
                    throw Unsupported("recursion and subroutine calls");
                default:
                    if (!TryFlagGroup())
                        throw Invalid("an unknown group or a callout");

                    break;
            }
        }

        /// <summary><c>(?#..)</c>, which .NET reads as PCRE2 does.</summary>
        private void Comment()
        {
            var close = pattern.IndexOf(')', _i);
            var end = close < 0 ? pattern.Length : close + 1;
            _out.Append(pattern, _i, end - _i);
            _i = end;
        }

        /// <summary>A capture group, written with its PCRE2 number. Under <c>(?n)</c> an unnamed group does not capture.</summary>
        private void OpenCapture(string? name, int consumed)
        {
            if (name is null && _flags.NoAutoCapture)
            {
                Open("(?:", consumed, GroupKind.NonCapture);
                return;
            }

            if (name is not null)
                CheckName(name);

            var number = ++_groupCount;
            Captures.Add(number, name, _flags.DuplicateNames);
            Open($"(?<{number}>", consumed, GroupKind.Capture, number);
        }

        private void Open(string opener, int consumed, GroupKind kind, int number = 0, bool negative = false)
        {
            var lines = Lines;
            var start = _out.Length;
            var first = !lines.Started;
            lines.Item(start, startline: false);
            _groups.Push(new Group(start, kind, _flags, first) { Number = number, Negative = negative, ResetFrom = _groupCount });
            _atom = -1;
            _out.Append(opener);
            _i += consumed;
        }

        /// <summary>
        /// A conditional group. Its condition is an assertion, or tests a group by number, relative
        /// number or name. <c>(?(R..)</c> asks whether a recursion is under way, which is never, as
        /// recursion is rejected; <c>(?(DEFINE)</c> is never matched; and <c>(?(VERSION..)</c>
        /// compares with 10.46.
        /// </summary>
        private void Condition()
        {
            if (IsAssertionCondition())
            {
                Open("(?", 2, GroupKind.Conditional);
                return;
            }

            var close = pattern.IndexOf(')', _i + 3);
            if (close < 0)
                throw Invalid("a condition without )");

            var (test, kind) = ConditionTest(pattern[(_i + 3)..close]);
            Open(test, close + 1 - _i, kind);
        }

        private bool IsAssertionCondition() =>
            Peek(3) == '*' || (Peek(3) == '?' && (Peek(4) is '=' or '!' || (Peek(4) == '<' && Peek(5) is '=' or '!')));

        /// <summary>The start of the conditional group for a condition that is not an assertion.</summary>
        private (string Test, GroupKind Kind) ConditionTest(string condition) => condition switch
        {
            "DEFINE" => (Never, GroupKind.Define),
            _ when condition.StartsWith("VERSION", StringComparison.Ordinal) => (Version(condition[7..]) ? Always : Never, GroupKind.Conditional),
            "R" => (Never, GroupKind.Conditional),
            _ when IsRecursionTest(condition) => (Never, GroupKind.Conditional),
            ['<', .., '>'] or ['\'', .., '\''] => (GroupTest(ResolveName(condition[1..^1])), GroupKind.Conditional),
            _ => (GroupTest(IsGroupNumber(condition) ? ResolveNumber(condition) : ResolveName(condition)), GroupKind.Conditional),
        };

        /// <summary>Whether the condition is <c>R</c> with a group number or <c>&amp;</c> and a name, after checking that the group is there.</summary>
        private bool IsRecursionTest(string condition)
        {
            if (condition.StartsWith("R&", StringComparison.Ordinal))
                ResolveName(condition[2..]);
            else if (condition.Length > 1 && condition[0] == 'R' && char.IsAsciiDigit(condition[1]) && IsGroupNumber(condition[1..]))
                ResolveNumber(condition[1..]);
            else
                return false;

            return true;
        }

        /// <summary>Whether a group of the numbers is set: one group by its number, or several, as for a duplicate name, through a lookahead.</summary>
        private static string GroupTest(int[] numbers) => numbers switch
        {
            [] => Never,
            [var number] => $"(?({number})",
            _ => $"(?(?={Enumerable.Reverse(numbers).Aggregate("(?!)", static (rest, n) => $"(?({n})|{rest})")})",
        };

        /// <summary>Whether <c>(?(VERSION&gt;=n.m)</c> or <c>(?(VERSION=n.m)</c> holds for PCRE2 10.46, the one in Excel 16.0.20625.</summary>
        private static bool Version(string text)
        {
            var atLeast = text.StartsWith(">=", StringComparison.Ordinal);
            if (!atLeast && !text.StartsWith('='))
                throw Invalid("(?(VERSION without = or >=");

            var number = text[(atLeast ? 2 : 1)..];
            var dot = number.IndexOf('.');
            var major = dot < 0 ? number : number[..dot];
            var minor = dot < 0 ? "0" : number[(dot + 1)..];
            if (major.Length is 0 or > 5 || minor.Length is 0 or > 2 || !major.All(char.IsAsciiDigit) || !minor.All(char.IsAsciiDigit))
                throw Invalid("(?(VERSION without a version");

            var version = (int.Parse(major, CultureInfo.InvariantCulture), int.Parse(minor, CultureInfo.InvariantCulture) * (minor.Length == 1 ? 10 : 1));
            var excel = (10, 46);
            return atLeast ? version.CompareTo(excel) <= 0 : version == excel;
        }

        /// <summary>
        /// <c>(*FAIL)</c> or <c>(*F)</c>, which fails; <c>(*MARK:name)</c> or <c>(*:name)</c>, which
        /// only names a path and is dropped; or an alphabetic assertion. The other verbs steer
        /// backtracking in ways .NET cannot express, and start options belong at the start.
        /// </summary>
        private void Verb()
        {
            var j = _i + 2;
            while (j < pattern.Length && (char.IsAsciiLetter(pattern[j]) || pattern[j] == '_'))
                j++;

            var name = pattern[(_i + 2)..j];
            var next = j < pattern.Length ? pattern[j] : '\0';
            if (next == ':' && AlphabeticAssertions.TryGetValue(name, out var assertion))
            {
                Open(assertion.Opener, j + 1 - _i, assertion.Kind, negative: assertion.Negative);
            }
            else if (next == ')' && name is "F" or "FAIL")
            {
                _i = j + 1;
                EmitAssertion("(?!)");
                Lengths.Fail();
            }
            else if (next == ':' && name is "" or "MARK")
            {
                var close = pattern.IndexOf(')', j);
                if (close <= j + 1)
                    throw Invalid("(*MARK) without a name");

                _i = close + 1;
                _atom = -1;
            }
            else
            {
                throw Unsupported($"(*{name})");
            }
        }

        private void CloseGroup()
        {
            _i++;

            // .NET would reject it too, but not inside the groups Run wraps the pattern in, where a)(b balances.
            if (!_groups.TryPop(out var group))
                throw Invalid("a ) without (");

            _out.Append(')');
            _flags = group.Outer;
            var length = group.Lengths.Total;
            switch (group.Kind)
            {
                case GroupKind.Capture:
                    Captures.SetLength(group.Number, length);
                    break;
                case GroupKind.BranchReset:
                    _groupCount = Math.Max(_groupCount, group.ResetMax);
                    break;
                case GroupKind.Lookbehind:
                    CheckLookbehind(group.Lengths);
                    if (group.HasBackreference)
                        MatchForward(group);

                    break;
                case GroupKind.Conditional when group.Lengths.Count == 1:
                    length = length.Or(Length.Zero);
                    break;
            }

            _atom = group.OutStart;
            _atomLength = group.Lookaround || group.Kind == GroupKind.Define ? Length.Zero : length;
            Lengths.Add(_atomLength);
            if (group.FirstOfParent && !group.Lookaround)
                Lines.Current = group.Lines.Result;
        }

        /// <summary>
        /// PCRE2 measures each branch of a lookbehind. Every branch needs a longest match of at most
        /// 65535 characters, and if any branch can match different lengths, at most 255.
        /// </summary>
        private static void CheckLookbehind(Branches branches)
        {
            var max = branches.Total.Max;
            if (max == Length.Unbounded)
                throw Invalid("a lookbehind without a longest match");

            if (max > (branches.Variable ? 255 : MaxNumber))
                throw Invalid("a lookbehind that is too long");
        }

        /// <summary>
        /// Rewrites a lookbehind that holds a backreference so that its body matches forward, as PCRE2
        /// matches it. .NET matches a lookbehind from right to left, so it would read a reference
        /// before the group it refers to. The body must end where the lookbehind is, at the text
        /// that remains, which a lookahead captures first.
        /// </summary>
        private void MatchForward(Group group)
        {
            const int opener = 4;
            var body = _out.ToString(group.OutStart + opener, _out.Length - group.OutStart - opener - 1);
            var rest = $"rest{_forwardLookbehinds++}";
            _out.Length = group.OutStart;
            _out.Append($@"(?:(?=(?<{rest}>[\s\S]*)){(group.Negative ? "(?<!" : "(?<=")}(?={body}\k<{rest}>\z)[\s\S]*))");
        }

        /// <summary>
        /// <c>(?flags)</c> or <c>(?flags:</c> with PCRE2's flags i m n r s x xx U J and a, which D P S
        /// T or W may follow, and <c>^</c> to unset i m n r s x. Only i m n s x are passed on to .NET.
        /// </summary>
        private bool TryFlagGroup()
        {
            var caret = Peek(2) == '^';
            var j = _i + (caret ? 3 : 2);
            if (ReadFlags(ref j, caret) is not { } read || j >= pattern.Length)
                return false;

            var (flags, on, off) = read;
            var opener = off.Length > 0 ? $"(?{on}-{off}{pattern[j]}" : $"(?{on}{pattern[j]}";
            if (pattern[j] == ':')
            {
                Open(opener, j + 1 - _i, GroupKind.NonCapture);
            }
            else
            {
                if (on.Length + off.Length > 0)
                    _out.Append(opener);

                _atom = -1;
                _i = j + 1;
            }

            _flags = flags;
            return true;
        }

        /// <summary>
        /// The flags from <paramref name="j"/> to the <c>)</c> or <c>:</c> after them, with the .NET
        /// flags they set and unset, or null when PCRE2 has no such flag.
        /// </summary>
        private (Flags Flags, string On, string Off)? ReadFlags(ref int j, bool caret)
        {
            const string dotNetFlags = "imnsx";
            var on = new StringBuilder();
            var off = new StringBuilder();
            var turningOff = false;
            var flags = caret
                ? _flags with { IgnoreCase = false, Multiline = false, NoAutoCapture = false, DotAll = false, Extended = false, ExtendedMore = false, CaselessRestrict = false }
                : _flags;
            while (j < pattern.Length && pattern[j] is not (')' or ':'))
            {
                var f = pattern[j];
                if (f == '-' && !turningOff && !caret)
                {
                    turningOff = true;
                    j++;
                    continue;
                }

                if (ApplyFlag(ref j, flags, set: !turningOff) is not { } changed)
                    return null;

                flags = changed;
                if (dotNetFlags.Contains(f))
                    (turningOff ? off : on).Append(f);
            }

            if (caret)
                off.Append(dotNetFlags.Where(f => !on.ToString().Contains(f)).ToArray());

            return (flags, on.ToString(), off.ToString());
        }

        /// <summary>The flags with the flag at <paramref name="j"/> set or unset, moving past it, or null when PCRE2 has no such flag.</summary>
        private Flags? ApplyFlag(ref int j, Flags flags, bool set)
        {
            var f = pattern[j++];
            var next = j < pattern.Length ? pattern[j] : '\0';
            switch (f)
            {
                case 'x':
                    var more = next == 'x';
                    if (more)
                        j++;

                    return flags with { Extended = set, ExtendedMore = set && more };
                case 'a':
                    var ascii = next switch
                    {
                        'D' => AsciiOnly.Digit,
                        'P' => AsciiOnly.Posix | AsciiOnly.PosixDigit,
                        'S' => AsciiOnly.Space,
                        'T' => AsciiOnly.PosixDigit,
                        'W' => AsciiOnly.Word,
                        _ => AsciiOnly.All,
                    };
                    if (ascii != AsciiOnly.All)
                        j++;

                    return flags with { Ascii = set ? flags.Ascii | ascii : flags.Ascii & ~ascii };
                default:
                    return f switch
                    {
                        'i' => flags with { IgnoreCase = set },
                        'm' => flags with { Multiline = set },
                        'n' => flags with { NoAutoCapture = set },
                        's' => flags with { DotAll = set },
                        'r' => flags with { CaselessRestrict = set },
                        'U' => flags with { Ungreedy = set },
                        'J' => flags with { DuplicateNames = set },
                        _ => null,
                    };
            }
        }
    }
}
