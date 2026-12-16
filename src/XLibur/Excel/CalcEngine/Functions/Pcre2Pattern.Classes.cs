using System;
using System.Collections.Generic;
using System.Linq;

namespace XLibur.Excel.CalcEngine.Functions;

internal static partial class Pcre2Pattern
{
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

    private sealed partial class Translator
    {
        private void Class()
        {
            if (string.CompareOrdinal(pattern, _i, "[[:<:]]", 0, 7) == 0 || string.CompareOrdinal(pattern, _i, "[[:>:]]", 0, 7) == 0)
            {
                // PCRE2 reads these as \b(?=\w) and \b(?<=\w).
                var w = Named(Word, false, AsciiWord).Pattern;
                var side = pattern[_i + 3] == '<' ? $"(?={w})" : $"(?<={w})";
                _i += 7;
                EmitAssertion(WordBoundary(true, AsciiWord) + side);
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
            return sets.Aggregate(CaseWidened(chars), static (all, set) => all.Union(set));
        }

        /// <summary>The characters with their other cases under <c>(?i)</c>, limited as <c>(?r)</c> says.</summary>
        private CodePointSet CaseWidened(CodePointSet chars) => _flags.IgnoreCase ? chars.CaseClosed(_flags.CaselessRestrict) : chars;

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
                    return new ClassItem(ClassItemKind.CodePoint, ReadOctal());
                case '8' or '9':
                    _i += 2;
                    return new ClassItem(ClassItemKind.CodePoint, e);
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
                    return CaseWidened(point);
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

        /// <summary>
        /// A POSIX class, which PCRE2 does not widen to the other case under <c>(?i)</c>. <c>(?aP)</c>
        /// restricts every POSIX class to ASCII, and <c>(?aT)</c> only <c>[:digit:]</c> and <c>[:xdigit:]</c>.
        /// </summary>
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
            var ascii = _flags.Ascii.HasFlag(AsciiOnly.Posix) || (name is Digit or "xdigit" && _flags.Ascii.HasFlag(AsciiOnly.PosixDigit));
            return Named(name, negated, ascii);
        }
    }
}
