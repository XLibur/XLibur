using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using XLibur.Excel.Coordinates;
using XLibur.Extensions;

namespace XLibur.Excel.IO.Binary;

/// <summary>
/// Writes the text of a formula a binary part holds as tokens in reverse Polish order (MS-XLSB 2.5.98).
/// The text is the one Excel writes into the XML of an .xlsx, function prefixes included.
/// </summary>
/// <remarks>
/// The operands lie one after the other in one buffer, so an operator is put between the last two by
/// moving the last one, and no operand is ever a string of its own.
/// </remarks>
internal sealed class BinaryFormulaReader(BinaryFormulaContext context)
{
    /// <summary>
    /// The longest text a formula may have. Excel stops at 8,192 characters as the user sees them. A
    /// token of five bytes can stand for a name of 255 characters, so a small file could ask for a
    /// text of any size.
    /// </summary>
    private const int MaxTextLength = 64 * 1024;

    private const string RefError = "#REF!";

    private const int RowMask = XLHelper.MaxRowNumber - 1;
    private const int ColumnMask = XLHelper.MaxColumnNumber - 1;
    private const ushort RelativeColumn = 0x4000;
    private const ushort RelativeRow = 0x8000;

    /// <summary>The functions Excel stores as future ones and yet writes without the prefix.</summary>
    private static readonly HashSet<string> UnprefixedFutureFunctions = new(StringComparer.OrdinalIgnoreCase)
    {
        "_xlfn.ECMA.CEILING", "_xlfn.ISO.CEILING", "_xlfn.NETWORKDAYS.INTL", "_xlfn.WORKDAY.INTL",
    };

    private static readonly string[] BinaryOperators =
        ["+", "-", "*", "/", "^", "&", "<", "<=", "=", ">=", ">", "<>", " ", ",", ":"];

    private readonly List<int> _operands = [];
    private char[] _text = new char[256];
    private int _length;
    private int _spacesBeforeToken;
    private int _spacesBeforeOpen;
    private int _spacesBeforeClose;

    /// <summary>
    /// Reads the formula at the current field of <paramref name="record"/>. Returns null when there is
    /// none.
    /// </summary>
    /// <param name="record">The record, at the lengths and the tokens of the formula.</param>
    /// <param name="origin">The cell that references relative to a cell are relative to.</param>
    /// <param name="hasRelativeSheetReferences">
    /// Whether a reference to a cell of a sheet is relative to <paramref name="origin"/> too. It is in a
    /// defined name, a conditional format and a data validation, and not in a cell.
    /// </param>
    internal string? Read(ref BinaryRecord record, Point origin, bool hasRelativeSheetReferences)
    {
        var tokens = record.Bytes(record.UInt32());
        var extra = record.Bytes(record.UInt32());
        return Read(tokens, extra, record.PartName, origin, hasRelativeSheetReferences);
    }

    /// <summary>Reads a formula whose two lengths come before both of its parts, as a future record has it.</summary>
    internal string? ReadFuture(ref BinaryRecord record, Point origin)
    {
        var tokenLength = record.UInt32();
        var extraLength = record.UInt32();
        var tokens = record.Bytes(tokenLength);
        return Read(tokens, record.Bytes(extraLength), record.PartName, origin, hasRelativeSheetReferences: true);
    }

    /// <summary>
    /// Whether the formula at the current field of <paramref name="record"/> only names the cell that
    /// holds the shared formula, the array formula or the data table this cell belongs to.
    /// </summary>
    internal static bool IsPartOfOther(BinaryRecord record, out Point master)
    {
        master = default;
        var tokens = record.Bytes(record.UInt32());
        if (tokens.Length != 5 || tokens[0] != 0x01)
            return false;

        var extra = record.Bytes(record.UInt32());
        if (extra.Length < 4)
            throw record.Malformed("a formula is shorter than its fields");

        master = record.CellAt(BinaryPrimitives.ReadUInt32LittleEndian(tokens[1..]),
            BinaryPrimitives.ReadUInt32LittleEndian(extra));
        return true;
    }

    private string? Read(ReadOnlySpan<byte> tokenBytes, ReadOnlySpan<byte> extraBytes, string partName, Point origin,
        bool hasRelativeSheetReferences)
    {
        if (tokenBytes.IsEmpty)
            return null;

        _operands.Clear();
        _length = 0;
        ClearSpaces();

        var tokens = new BinaryRecord(tokenBytes, partName);
        var extra = new BinaryRecord(extraBytes, partName);
        var scope = new Scope(origin, hasRelativeSheetReferences);
        while (tokens.Remaining > 0)
            ReadToken(ref tokens, ref extra, scope);

        if (_operands.Count != 1)
            throw tokens.Malformed("a formula does not end in one value");

        return new string(_text, 0, _length);
    }

    private void ReadToken(ref BinaryRecord tokens, ref BinaryRecord extra, Scope scope)
    {
        var token = tokens.Byte();

        // The two bits above the lowest five are the class of an operand, which its text does not show.
        var kind = token is >= 0x40 and < 0x80 ? (token & 0x1F) | 0x20 : token;
        if (kind < 0x20)
            ReadOperatorOrConstant(kind, ref tokens, ref extra);
        else
            ReadOperand(kind, token, ref tokens, ref extra, scope);
    }

    /// <summary>Reads a token that has no class: an operator, a constant or a note about the text.</summary>
    private void ReadOperatorOrConstant(int kind, ref BinaryRecord tokens, ref BinaryRecord extra)
    {
        switch (kind)
        {
            case >= 0x03 and <= 0x11:
                AppendBinaryOperator(BinaryOperators[kind - 0x03], ref tokens);
                break;
            case 0x12:
                InsertBefore(Top(ref tokens), Spaced("+"));
                break;
            case 0x13:
                InsertBefore(Top(ref tokens), Spaced("-"));
                break;
            case 0x14:
                _ = Top(ref tokens);
                Append(Spaced("%"));
                break;
            case 0x15:
                InsertBefore(Top(ref tokens), Spaces(_spacesBeforeToken + _spacesBeforeOpen) + "(");
                Append(Spaces(_spacesBeforeClose) + ")");
                ClearSpaces();
                break;
            case 0x16:
                Push("");
                break;
            case 0x17:
                Push(Quoted(tokens.ShortText()));
                break;
            case 0x18:
                ReadExtendedToken(ref tokens, ref extra);
                break;
            case 0x19:
                ReadAttribute(ref tokens);
                break;
            case 0x1C:
                Push(ErrorText(tokens.Byte()));
                break;
            case 0x1D:
                Push(tokens.Byte() != 0 ? "TRUE" : "FALSE");
                break;
            case 0x1E:
                Push(tokens.UInt16().ToString(CultureInfo.InvariantCulture));
                break;
            case 0x1F:
                Push(NumberText(tokens.Double()));
                break;
            default:
                throw UnknownToken(kind, ref tokens);
        }
    }

    private void ReadOperand(int kind, int token, ref BinaryRecord tokens, ref BinaryRecord extra, Scope scope)
    {
        switch (kind)
        {
            case 0x20:
                _ = tokens.Bytes(14);
                Push(ReadArray(ref extra));
                break;
            case 0x21:
                ReadFunction(ref tokens);
                break;
            case 0x22:
                ReadVariableFunction(ref tokens);
                break;
            case 0x23:
                Push(FindDefinedName(tokens.UInt32(), ref tokens).Name);
                break;
            case 0x24:
                Push(ReadCell(ref tokens, null));
                break;
            case 0x25:
                Push(ReadArea(ref tokens, null));
                break;
            case 0x26:
                _ = tokens.Bytes(6);
                _ = extra.Bytes((uint)(extra.Count(itemLength: 16) * 16));
                break;
            case 0x27 or 0x28:
                _ = tokens.Bytes(6);
                break;
            case 0x29:
                _ = tokens.Bytes(2);
                break;
            case 0x2A:
                _ = tokens.Bytes(6);
                Push(RefError);
                break;
            case 0x2B:
                _ = tokens.Bytes(12);
                Push(RefError);
                break;
            case 0x2C:
                Push(ReadCell(ref tokens, scope.Origin));
                break;
            case 0x2D:
                Push(ReadArea(ref tokens, scope.Origin));
                break;
            case 0x39:
                Push(ExternalNameText(SheetSpan(ref tokens), tokens.UInt32(), ref tokens));
                break;
            case 0x3A:
                Push(SheetPrefix(SheetSpan(ref tokens)) + ReadCell(ref tokens, scope.SheetReferenceOrigin));
                break;
            case 0x3B:
                Push(SheetPrefix(SheetSpan(ref tokens)) + ReadArea(ref tokens, scope.SheetReferenceOrigin));
                break;
            case 0x3C:
                Push(LostReference(SheetSpan(ref tokens)));
                _ = tokens.Bytes(6);
                break;
            case 0x3D:
                Push(LostReference(SheetSpan(ref tokens)));
                _ = tokens.Bytes(12);
                break;
            default:
                throw UnknownToken(token, ref tokens);
        }
    }

    private static PartStructureException UnknownToken(int token, ref BinaryRecord tokens) =>
        tokens.Malformed($"a formula holds the unknown token 0x{token:X2}");

    private void ReadAttribute(ref BinaryRecord tokens)
    {
        var attribute = tokens.Byte();
        if ((attribute & 0x04) != 0)
        {
            var count = tokens.UInt16();
            _ = tokens.Bytes((uint)(count + 1) * 2);
        }
        else if ((attribute & 0x40) != 0)
        {
            var kind = tokens.Byte();
            var count = tokens.Byte();
            switch (kind)
            {
                case 0:
                    _spacesBeforeToken = count;
                    break;
                case 2:
                    _spacesBeforeOpen = count;
                    break;
                case 4:
                    _spacesBeforeClose = count;
                    break;
            }
        }
        else
        {
            _ = tokens.Bytes(2);
            if ((attribute & 0x10) != 0)
                Call("SUM", 1, ref tokens);
        }
    }

    private void ReadFunction(ref BinaryRecord tokens)
    {
        var number = tokens.UInt16();
        var name = BinaryFunctionTable.NameOf(number);
        var count = BinaryFunctionTable.FixedArgumentCountOf(number);
        if (name is null || count < 0)
            throw tokens.Malformed($"a formula calls the unknown function {number}");

        Call(name, count, ref tokens);
    }

    private void ReadVariableFunction(ref BinaryRecord tokens)
    {
        const int userDefined = 0xFF;
        var count = tokens.Byte();
        var number = tokens.UInt16();
        if (number == userDefined)
        {
            // The first argument is the name of the function.
            if (count == 0)
                throw tokens.Malformed("a formula calls a function without a name");

            CallNamed(count - 1, ref tokens);
            return;
        }

        // A command of a macro sheet. Nothing here reads macros, so the call keeps its place only.
        if ((number & 0x8000) != 0)
        {
            Call("", count, ref tokens);
            _length = _operands[^1];
            Pop();
            Push("#NAME?");
            return;
        }

        Call(BinaryFunctionTable.NameOf(number) ?? throw tokens.Malformed($"a formula calls the unknown function {number}"),
            count, ref tokens);
    }

    private void Call(string name, int argumentCount, ref BinaryRecord tokens)
    {
        if (argumentCount > _operands.Count)
            throw tokens.Malformed("a formula calls a function with too few arguments");

        var first = _operands.Count - argumentCount;
        if (argumentCount == 0)
            _operands.Add(_length);

        JoinArguments(first + 1);
        InsertBefore(_operands[first], Spaces(_spacesBeforeToken) + name + Spaces(_spacesBeforeOpen) + "(");
        Append(Spaces(_spacesBeforeClose) + ")");
        ClearSpaces();
    }

    private void CallNamed(int argumentCount, ref BinaryRecord tokens)
    {
        if (argumentCount >= _operands.Count)
            throw tokens.Malformed("a formula calls a function with too few arguments");

        var nameIndex = _operands.Count - argumentCount - 1;
        var nameStart = _operands[nameIndex];
        var nameEnd = argumentCount == 0 ? _length : _operands[nameIndex + 1];
        var name = new string(_text, nameStart, nameEnd - nameStart);
        if (UnprefixedFutureFunctions.Contains(name))
        {
            const int prefixLength = 6;
            RemoveAt(nameStart, prefixLength);
            nameEnd -= prefixLength;
        }

        JoinArguments(nameIndex + 2);
        InsertBefore(nameEnd, Spaces(_spacesBeforeOpen) + "(");
        if (_operands.Count > nameIndex + 1)
            _operands.RemoveAt(nameIndex + 1);

        InsertBefore(nameStart, Spaces(_spacesBeforeToken));
        Append(Spaces(_spacesBeforeClose) + ")");
        ClearSpaces();
    }

    /// <summary>
    /// Puts a comma before each operand from <paramref name="second"/> on and makes them one with the
    /// operand before.
    /// </summary>
    private void JoinArguments(int second)
    {
        var commas = _operands.Count - second;
        if (commas <= 0)
            return;

        MakeRoom(commas);
        var end = _length;
        for (var i = _operands.Count - 1; i >= second; i--)
        {
            var start = _operands[i];
            Array.Copy(_text, start, _text, start + commas, end - start);
            commas--;
            _text[start + commas] = ',';
            end = start;
        }

        _length += _operands.Count - second;
        _operands.RemoveRange(second, _operands.Count - second);
    }

    private void AppendBinaryOperator(string text, ref BinaryRecord tokens)
    {
        if (_operands.Count < 2)
            throw tokens.Malformed("a formula has an operator without its operands");

        var right = _operands[^1];
        Pop();
        InsertBefore(right, Spaced(text));
    }

    private void ReadExtendedToken(ref BinaryRecord tokens, ref BinaryRecord extra)
    {
        var kind = tokens.Byte();
        if (kind != 0x19)
            throw tokens.Malformed($"a formula holds the unknown token 0x18 0x{kind:X2}");

        // Only a table of another workbook has a sheet that counts. A table that is gone may have none.
        var links = tokens;
        _ = tokens.UInt16();
        var flags = tokens.UInt16();
        var table = tokens.UInt32();
        var firstColumn = tokens.UInt16();
        var lastColumn = tokens.UInt16();

        var isInvalid = (flags & 0x1000) != 0;
        var isInOtherWorkbook = (flags & 0x2000) != 0;
        if (isInOtherWorkbook && !isInvalid)
        {
            Push(ReadExternalTableReference(SheetSpan(ref links), ref extra));
            return;
        }

        if (isInvalid || !context.Tables.TryGetValue(table, out var definition))
        {
            Push(RefError);
            return;
        }

        var columns = (flags & 0x3) switch
        {
            0 => null,
            1 => ColumnText(definition, firstColumn),
            _ => ColumnText(definition, firstColumn) is { } first && ColumnText(definition, lastColumn) is { } last
                ? $"{first}:{last}"
                : null,
        };
        if (columns is null && (flags & 0x3) != 0)
        {
            Push(RefError);
            return;
        }

        Push(TableReference(definition.Name, (flags >> 2) & 0x1F, columns));
    }

    private string ReadExternalTableReference(BinarySheetSpan link, ref BinaryRecord extra)
    {
        var hasColumns = extra.Byte() != 0;
        var rows = extra.Byte() & 0x1F;
        var name = extra.ShortText();
        string? columns = null;
        if (hasColumns)
        {
            _ = extra.Bytes(2);
            var count = extra.Byte();
            columns = ReadColumn(ref extra);
            if (count == 2)
                columns += ":" + ReadColumn(ref extra);
        }

        return SheetPrefix(link) + TableReference(name, rows, columns);

        static string ReadColumn(ref BinaryRecord extra)
        {
            _ = extra.Bytes(3);
            return Bracketed(extra.ShortText());
        }
    }

    private static string? ColumnText(BinaryTable table, int column) =>
        column < table.Columns.Count ? Bracketed(table.Columns[column]) : null;

    private static string Bracketed(string columnName)
    {
        if (columnName.AsSpan().ContainsAny("[]#'"))
        {
            columnName = columnName.Replace("'", "''").Replace("[", "'[").Replace("]", "']").Replace("#", "'#");
        }

        return $"[{columnName}]";
    }

    private static string TableReference(string table, int rows, string? columns)
    {
        var items = rows switch
        {
            0x01 => "[#All]",
            0x02 => "[#Headers]",
            0x04 => "[#Data]",
            0x06 => "[#Headers],[#Data]",
            0x08 => "[#Totals]",
            0x0C => "[#Data],[#Totals]",
            0x10 => "[#This Row]",
            _ => null,
        };

        if (items is null && columns is null)
            return table + "[]";

        if (items is null)
            return columns!.Contains("]:[") ? $"{table}[{columns}]" : table + columns;

        if (columns is not null)
            return $"{table}[{items},{columns}]";

        return items.Contains(',') ? $"{table}[{items}]" : table + items;
    }

    private BinaryDefinedName FindDefinedName(uint number, ref BinaryRecord tokens) =>
        number >= 1 && number <= context.DefinedNames.Count
            ? context.DefinedNames[(int)number - 1]
            : throw tokens.Malformed($"a formula names the defined name {number}, which the workbook does not have");

    private string ExternalNameText(BinarySheetSpan span, uint number, ref BinaryRecord tokens)
    {
        var link = context.Links[span.Link];
        if (link.Kind == BinaryLinkKind.ThisWorkbook)
        {
            // The link to this workbook is there because the plain name would mean one of the sheet's own.
            const string thisWorkbook = "[0]!";
            var (name, sheet) = FindDefinedName(number, ref tokens);
            if (span.FirstSheet < 0 && sheet is { } owner)
                span = span with { FirstSheet = owner, LastSheet = owner };

            return span.FirstSheet >= 0 ? SheetPrefix(span) + name : thisWorkbook + name;
        }

        if (number < 1 || number > link.Names.Count)
            return RefError;

        var text = link.Names[(int)number - 1];
        return link.Kind == BinaryLinkKind.AddIn ? text : SheetPrefix(span) + text;
    }

    private BinarySheetSpan SheetSpan(ref BinaryRecord tokens)
    {
        var index = tokens.UInt16();
        return index < context.SheetSpans.Count
            ? context.SheetSpans[index]
            : throw tokens.Malformed("a formula names a sheet the workbook does not list");
    }

    /// <summary>A reference to cells that are gone, on a sheet that may be gone as well.</summary>
    private string LostReference(BinarySheetSpan span)
    {
        var prefix = SheetPrefix(span);
        return prefix.EndsWith(RefError, StringComparison.Ordinal) ? prefix : prefix + RefError;
    }

    private string SheetPrefix(BinarySheetSpan span)
    {
        const int wholeWorkbook = -2;
        var link = context.Links[span.Link];
        if (link.Kind == BinaryLinkKind.SameSheet)
            return "!";

        var book = link.Kind == BinaryLinkKind.External ? $"[{link.Number}]" : "";
        if (span.FirstSheet == wholeWorkbook)
            return book + "!";

        var names = link.Kind == BinaryLinkKind.External ? link.SheetNames : context.SheetNames;
        if ((uint)span.FirstSheet >= (uint)names.Count || (uint)span.LastSheet >= (uint)names.Count)
            return book + RefError;

        var first = names[span.FirstSheet];
        var last = names[span.LastSheet];
        var isQuoted = IsQuoted(first) || IsQuoted(last);
        var sheets = span.FirstSheet == span.LastSheet ? first : $"{first}:{last}";
        return isQuoted ? $"'{book}{sheets.Replace("'", "''")}'!" : $"{book}{sheets}!";

        static bool IsQuoted(string name) => name.EscapeSheetName().StartsWith('\'');
    }

    private static string ReadCell(ref BinaryRecord tokens, Point? origin)
    {
        var row = tokens.UInt32();
        var column = tokens.UInt16();
        return ColumnReference(column, origin) + RowReference(row, column, origin);
    }

    private static string ReadArea(ref BinaryRecord tokens, Point? origin)
    {
        var firstRow = tokens.UInt32();
        var lastRow = tokens.UInt32();
        var firstColumn = tokens.UInt16();
        var lastColumn = tokens.UInt16();

        // An area over every column, or over every row, is written as whole rows or columns.
        var hasFixedColumns = origin is null || ((firstColumn | lastColumn) & RelativeColumn) == 0;
        if (hasFixedColumns && (firstColumn & ColumnMask) == 0 && (lastColumn & ColumnMask) == ColumnMask)
            return $"{RowReference(firstRow, firstColumn, origin)}:{RowReference(lastRow, lastColumn, origin)}";

        if (firstRow == 0 && lastRow == RowMask && ((firstColumn | lastColumn) & RelativeRow) == 0)
            return $"{ColumnReference(firstColumn, origin)}:{ColumnReference(lastColumn, origin)}";

        return $"{ColumnReference(firstColumn, origin)}{RowReference(firstRow, firstColumn, origin)}:" +
               $"{ColumnReference(lastColumn, origin)}{RowReference(lastRow, lastColumn, origin)}";
    }

    private static string ColumnReference(ushort column, Point? origin)
    {
        var isRelative = (column & RelativeColumn) != 0;
        var index = column & ColumnMask;
        if (isRelative && origin is { } cell)
            index = (index + cell.Column - 1) & ColumnMask;

        var letters = XLHelper.GetColumnLetterFromNumber(index + 1);
        return isRelative ? letters : "$" + letters;
    }

    private static string RowReference(uint row, ushort column, Point? origin)
    {
        var isRelative = (column & RelativeRow) != 0;
        var index = (int)(row & RowMask);
        if (isRelative && origin is { } cell)
            index = (index + cell.Row - 1) & RowMask;

        var number = (index + 1).ToString(CultureInfo.InvariantCulture);
        return isRelative ? number : "$" + number;
    }

    private static string ReadArray(ref BinaryRecord extra)
    {
        var rows = extra.UInt32();
        var columns = extra.UInt32();

        // No item is shorter than a tag and a logical value.
        const int shortestItem = 2;
        if (rows == 0 || columns == 0 || (ulong)rows * columns > (ulong)(extra.Remaining / shortestItem))
            throw extra.Malformed("a formula holds an array of a size it does not have the items for");

        var text = new StringBuilder("{");
        for (var row = 0; row < rows; row++)
        {
            if (row > 0)
                text.Append(';');

            for (var column = 0; column < columns; column++)
            {
                if (column > 0)
                    text.Append(',');

                text.Append(ReadArrayItem(ref extra));
            }
        }

        return text.Append('}').ToString();
    }

    private static string ReadArrayItem(ref BinaryRecord extra)
    {
        switch (extra.Byte())
        {
            case 0:
                return NumberText(extra.Double());
            case 1:
                return Quoted(extra.ShortText());
            case 2:
                return extra.Byte() != 0 ? "TRUE" : "FALSE";
            case 4:
                var error = ErrorText(extra.Byte());
                _ = extra.Bytes(3);
                return error;
            default:
                throw extra.Malformed("a formula holds an array with an item of an unknown type");
        }
    }

    internal static string ErrorText(byte error) => error switch
    {
        0x00 => "#NULL!",
        0x07 => "#DIV/0!",
        0x0F => "#VALUE!",
        0x17 => RefError,
        0x1D => "#NAME?",
        0x24 => "#NUM!",
        0x2A => "#N/A",
        0x2B => "#GETTING_DATA",
        _ => "#VALUE!",
    };

    /// <summary>The text of a number, with every digit of a whole one up to 21 digits, as Excel writes it.</summary>
    private static string NumberText(double value) =>
        Math.Abs(value) is >= 1e15 and < 1e21 && double.IsInteger(value)
            ? value.ToString("F0", CultureInfo.InvariantCulture)
            : value.ToString("R", CultureInfo.InvariantCulture);

    /// <summary>The text as a literal in a formula.</summary>
    internal static string Quoted(string text) => $"\"{text.Replace("\"", "\"\"")}\"";

    private int Top(ref BinaryRecord tokens) =>
        _operands.Count > 0 ? _operands[^1] : throw tokens.Malformed("a formula has an operator without its operands");

    private void Pop() => _operands.RemoveAt(_operands.Count - 1);

    private void Push(string text)
    {
        _operands.Add(_length);
        Append(Spaced(text));
    }

    private void Append(string text)
    {
        MakeRoom(text.Length);
        text.CopyTo(0, _text, _length, text.Length);
        _length += text.Length;
    }

    /// <summary>
    /// Inserts text at <paramref name="index"/>. It becomes part of the operand that starts there, and of
    /// the one before when nothing does.
    /// </summary>
    private void InsertBefore(int index, string text)
    {
        if (text.Length == 0)
            return;

        MakeRoom(text.Length);
        Array.Copy(_text, index, _text, index + text.Length, _length - index);
        text.CopyTo(0, _text, index, text.Length);
        _length += text.Length;
    }

    private void RemoveAt(int index, int count)
    {
        Array.Copy(_text, index + count, _text, index, _length - index - count);
        _length -= count;
        for (var i = 0; i < _operands.Count; i++)
        {
            if (_operands[i] > index)
                _operands[i] -= count;
        }
    }

    private void MakeRoom(int count)
    {
        var length = _length + count;
        if (length > MaxTextLength)
            throw PartStructureException.FormulaTooLong(MaxTextLength);

        if (length > _text.Length)
            Array.Resize(ref _text, Math.Max(length, _text.Length * 2));
    }

    private string Spaced(string text)
    {
        if (_spacesBeforeToken == 0)
            return text;

        var spaced = Spaces(_spacesBeforeToken) + text;
        _spacesBeforeToken = 0;
        return spaced;
    }

    private void ClearSpaces() => _spacesBeforeToken = _spacesBeforeOpen = _spacesBeforeClose = 0;

    private static string Spaces(int count) => count == 0 ? "" : new string(' ', count);

    private readonly record struct Scope(Point Origin, bool HasRelativeSheetReferences)
    {
        internal Point? SheetReferenceOrigin => HasRelativeSheetReferences ? Origin : null;
    }
}
