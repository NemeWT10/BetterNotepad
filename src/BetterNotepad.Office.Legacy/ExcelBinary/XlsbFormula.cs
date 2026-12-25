using System.Buffers.Binary;
using System.Globalization;
using System.Text;
using BetterNotepad.Office.Legacy.Excel;

namespace BetterNotepad.Office.Legacy.ExcelBinary;

/// <summary>
/// Writes the stored form of a formula of an .xlsb (a list of tokens in the order they are calculated) as the text an .xlsx has for it.
/// Null means it cannot be written — it is damaged or calls something that is left behind — and the cell keeps its value.
/// The tokens are those of the .xls with larger rows and columns, and a few new ones.
/// </summary>
internal sealed class XlsbFormula(XlsbBook book)
{
    private const int MaxLength = 32768, LastRow = XlsXml.NewLastRow, LastColumn = XlsXml.NewLastColumn;

    private readonly List<string> _stack = [];
    private byte[] _data = [];
    private int _at, _end, _extra, _extraEnd, _row, _column, _size;
    private int _spaces, _lines, _openSpaces, _openLines, _closeSpaces, _closeLines;

    /// <summary>A shared formula reached over the edge of the sheet and came in again on the other side.</summary>
    public bool Wrapped { get; private set; }

    /// <summary>Names of the fields a formula of a pivot table points to.</summary>
    public Func<int, string?>? PivotName { get; set; }

    /// <summary>Reads a formula with its two lengths where the reader stands and goes on behind it.</summary>
    public string? Read(BrtReader r, int row = 0, int column = 0) => ToText(r.Data, Place.Read(r), row, column);

    /// <summary>Where a formula stands in a part: its tokens, and behind them what belongs to some of them.</summary>
    public readonly record struct Place(int At, int Length, int ExtraLength, int ExtraAt)
    {
        public bool IsEmpty => Length == 0;

        /// <summary>The usual order: length, tokens, length, extra.</summary>
        public static Place Read(BrtReader r)
        {
            var length = r.I32();
            var at = r.At;
            r.Skip(length);
            var extra = r.I32();
            var extraAt = r.At;
            r.Skip(extra);
            return new Place(at, length, extra, extraAt);
        }

        /// <summary>The order in records of Excel 2010: both lengths first.</summary>
        public static Place ReadNew(BrtReader r)
        {
            int length = r.I32(), extra = r.I32(), at = r.At;
            r.Skip(length);
            var extraAt = r.At;
            r.Skip(extra);
            return new Place(at, length, extra, extraAt);
        }
    }

    /// <param name="row">The cell the formula is for: some references are stored as distances from it.</param>
    public string? ToText(byte[] data, Place p, int row = 0, int column = 0)
    {
        Wrapped = false;
        if (p.Length <= 0) return null;
        (_data, _at, _end, _extra, _extraEnd, _row, _column) = (data, p.At, p.At + p.Length, p.ExtraAt, p.ExtraAt + p.ExtraLength, row, column);
        _stack.Clear();
        _size = 0;
        ClearSpaces();
        try
        {
            while (_at < _end)
                if (!Token()) return null;
            return _stack.Count == 1 ? _stack[0] : null;
        }
        catch (InvalidDataException)
        {
            return null;
        }
    }

    // ───────────── reading ─────────────

    private int Take(int count)
    {
        if (count < 0 || count > _end - _at) throw new InvalidDataException("A formula is cut short.");
        _at += count;
        return _at - count;
    }

    private int U8() => _data[Take(1)];
    private int U16() => BinaryPrimitives.ReadUInt16LittleEndian(_data.AsSpan(Take(2)));
    private int I32() => BinaryPrimitives.ReadInt32LittleEndian(_data.AsSpan(Take(4)));
    private double F64() => BinaryPrimitives.ReadDoubleLittleEndian(_data.AsSpan(Take(8)));

    private int TakeExtra(int count)
    {
        if (count < 0 || count > _extraEnd - _extra) throw new InvalidDataException("A formula is cut short.");
        _extra += count;
        return _extra - count;
    }

    // ───────────── the stack ─────────────

    private string Pop()
    {
        if (_stack.Count == 0) throw new InvalidDataException("A formula has no value where it needs one.");
        var text = _stack[^1];
        _stack.RemoveAt(_stack.Count - 1);
        return text;
    }

    private bool Push(string? text)
    {
        // a formula may use its parts over and over, but text cannot grow without end
        if (text is null || (_size += text.Length) > MaxLength * 64 || text.Length > MaxLength) return false;
        _stack.Add(_spaces + _lines == 0 ? text : Before(ref _spaces, ref _lines) + text);
        return true;
    }

    private bool Binary(string sign)
    {
        var space = Before(ref _spaces, ref _lines);
        var right = Pop();
        return Push(string.Concat(Pop(), space, sign, right));
    }

    /// <summary>Spaces and new lines the author typed: they stand before the token they belong to.</summary>
    private static string Before(ref int spaces, ref int lines)
    {
        if (spaces + lines == 0) return "";
        var text = new string('\n', lines) + new string(' ', spaces);
        (spaces, lines) = (0, 0);
        return text;
    }

    private void ClearSpaces() => _spaces = _lines = _openSpaces = _openLines = _closeSpaces = _closeLines = 0;

    // ───────────── tokens ─────────────

    private bool Token()
    {
        var token = U8();
        switch (token)
        {
            case 0x03: return Binary("+");
            case 0x04: return Binary("-");
            case 0x05: return Binary("*");
            case 0x06: return Binary("/");
            case 0x07: return Binary("^");
            case 0x08: return Binary("&");
            case 0x09: return Binary("<");
            case 0x0A: return Binary("<=");
            case 0x0B: return Binary("=");
            case 0x0C: return Binary(">=");
            case 0x0D: return Binary(">");
            case 0x0E: return Binary("<>");
            case 0x0F: return Binary(" ");
            case 0x10: return Binary(",");
            case 0x11: return Binary(":");
            case 0x12: return Push("+" + Pop());
            case 0x13: return Push("-" + Pop());
            case 0x14: return Push(Pop() + Before(ref _spaces, ref _lines) + "%");
            case 0x15:
                var close = Before(ref _closeSpaces, ref _closeLines);
                (_spaces, _lines) = (_spaces + _openSpaces, _lines + _openLines);
                (_openSpaces, _openLines) = (0, 0);
                return Push("(" + Pop() + close + ")");
            case 0x16: return Push("");
            case 0x17:
                var length = U16() * 2;
                return Push(Quoted(Encoding.Unicode.GetString(_data, Take(length), length)));
            case 0x18: return Extended();
            case 0x19: return Attribute();
            case 0x1C: return Push(Error(U8()));
            case 0x1D: return Push(U8() != 0 ? "TRUE" : "FALSE");
            case 0x1E: return Push(U16().ToString(CultureInfo.InvariantCulture));
            case 0x1F: return Push(XlsXml.Number(F64()));
        }
        // the same token comes in three classes: reference, value, array
        if (token is < 0x20 or > 0x7F) return false;
        switch (token & 0x1F)
        {
            case 0x00:
                Take(14);
                return Push(ArrayConstant());
            case 0x01:
                var number = U16();
                return XlsFunctions.FixedCount(number) is { } fixedCount && Call(XlsFunctions.Name(number), fixedCount);
            case 0x02:
                var count = U8() & 0x7F;
                var function = U16();
                if ((function & 0x8000) != 0) return false; // a command of a macro sheet
                return function == 0xFF ? count > 0 && Call(null, count - 1) : XlsFunctions.Name(function) is { } name && Call(name, count);
            case 0x03: return Push(book.NameOf(I32()));
            case 0x04: return Push(Reference(false));
            case 0x05: return Push(Area(false));
            case 0x06:
                // a precalculated area: its parts follow as tokens; the areas themselves stand behind the formula
                Take(6);
                var areas = BinaryPrimitives.ReadInt32LittleEndian(_data.AsSpan(TakeExtra(4)));
                if (areas < 0 || areas > (_extraEnd - _extra) / 16) return false;
                TakeExtra(areas * 16);
                return true;
            case 0x07 or 0x08: Take(6); return true;
            case 0x09: Take(2); return true;
            case 0x0A: Take(6); return Push("#REF!");
            case 0x0B: Take(12); return Push("#REF!");
            case 0x0C: return Push(Reference(true));
            case 0x0D: return Push(Area(true));
            case 0x19:
                var link = U16();
                return Push(book.LinkedNameOf(link, I32()));
            case 0x1A:
                link = U16();
                return OtherSheet(link, Reference(false));
            case 0x1B:
                link = U16();
                return OtherSheet(link, Area(false));
            case 0x1C or 0x1D:
                link = U16();
                Take((token & 0x1F) == 0x1C ? 6 : 12);
                return OtherSheet(link, "#REF!");
            default: return false;
        }
    }

    private static string Quoted(string text) => "\"" + text.Replace("\"", "\"\"") + "\"";

    public static string Error(int code) => code switch
    {
        0x2B => "#GETTING_DATA", 0x2D => "#SPILL!", 0x2E => "#CONNECT!", 0x2F => "#BLOCKED!", 0x30 => "#UNKNOWN!", 0x31 => "#FIELD!", 0x32 => "#CALC!", _ => XlsXml.Error(code),
    };

    private bool OtherSheet(int index, string reference)
    {
        // a link to something that is not carried over: only the value of the cell stays; a deleted sheet is an error like in Excel
        if (book.SheetPrefix(index) is { } prefix) return Push(prefix + reference);
        return !book.IsOutside(index) && Push("#REF!");
    }

    private bool Attribute()
    {
        var kind = U8();
        if ((kind & 0x40) != 0)
        {
            int where = U8(), count = U8();
            switch (where)
            {
                case 0: _spaces += count; break;
                case 1: _lines += count; break;
                case 2: _openSpaces += count; break;
                case 3: _openLines += count; break;
                case 4: _closeSpaces += count; break;
                case 5: _closeLines += count; break;
            }
            return true;
        }
        var data = U16();
        if ((kind & 0x04) != 0) Take((data + 1) * 2); // the jump table of CHOOSE
        if ((kind & 0x10) == 0) return true; // jumps of IF, "recalculate always"
        var close = Before(ref _closeSpaces, ref _closeLines);
        return Push("SUM(" + Pop() + close + ")");
    }

    /// <param name="name">Null: functions of add-ins, of macros, and those added after 2007 have their name as the first argument.</param>
    private bool Call(string? name, int count)
    {
        var close = Before(ref _closeSpaces, ref _closeLines);
        if (count > _stack.Count) return false;
        var arguments = string.Join(',', _stack.Skip(_stack.Count - count));
        _stack.RemoveRange(_stack.Count - count, count);
        return Push(string.Concat(name ?? Pop(), "(", arguments, close + ")"));
    }

    private bool Extended()
    {
        switch (U8())
        {
            case 0x19:
                Take(2);
                int flags = U16(), table = I32(), first = U16(), last = U16();
                return Push(book.TableReference(flags, table, first, last));
            case 0x1D: return Push(PivotName?.Invoke(I32()));
            default: return false;
        }
    }

    // ───────────── references ─────────────

    private string Reference(bool near)
    {
        var row = I32();
        return Cell(row, U16(), near);
    }

    private string Area(bool near)
    {
        int row1 = I32(), row2 = I32(), column1 = U16(), column2 = U16();
        // whole columns and rows
        if (row1 == 0 && row2 == LastRow && (!near || ((column1 | column2) & 0x8000) == 0) && !((column1 & LastColumn) == 0 && (column2 & LastColumn) == LastColumn))
            return ColumnText(column1, near) + ":" + ColumnText(column2, near);
        if ((column1 & LastColumn) == 0 && (column2 & LastColumn) == LastColumn && (!near || ((column1 | column2) & 0x4000) == 0))
            return RowText(row1, column1, near) + ":" + RowText(row2, column2, near);
        return Cell(row1, column1, near) + ":" + Cell(row2, column2, near);
    }

    private string Cell(int row, int column, bool near)
    {
        var c = Column(column, near);
        var r = Row(row, column, near) + 1;
        Span<char> text = stackalloc char[16];
        var at = 16;
        for (; r > 0; r /= 10) text[--at] = (char)('0' + r % 10);
        if ((column & 0x8000) == 0) text[--at] = '$';
        for (c++; c > 0; c = (c - 1) / 26) text[--at] = (char)('A' + (c - 1) % 26);
        if ((column & 0x4000) == 0) text[--at] = '$';
        return new string(text[at..]);
    }

    private string ColumnText(int column, bool near) => ((column & 0x4000) == 0 ? "$" : "") + XlsXml.Column(Column(column, near));

    private string RowText(int row, int column, bool near) => ((column & 0x8000) == 0 ? "$" : "") + (Row(row, column, near) + 1).ToString(CultureInfo.InvariantCulture);

    private int Column(int column, bool near)
    {
        var c = column & LastColumn;
        if (!near || (column & 0x4000) == 0) return c;
        // a distance: 14 bits with a sign
        c = _column + (c << 18 >> 18);
        if (c is < 0 or > LastColumn) (Wrapped, c) = (true, c & LastColumn);
        return c;
    }

    private int Row(int row, int column, bool near)
    {
        row &= LastRow;
        if (!near || (column & 0x8000) == 0) return row;
        row = _row + (row << 12 >> 12);
        if (row is < 0 or > LastRow) (Wrapped, row) = (true, row & LastRow);
        return row;
    }

    private string? ArrayConstant()
    {
        int rows = BinaryPrimitives.ReadInt32LittleEndian(_data.AsSpan(TakeExtra(4))), columns = BinaryPrimitives.ReadInt32LittleEndian(_data.AsSpan(TakeExtra(4)));
        if (rows < 1 || columns < 1 || (long)rows * columns > _extraEnd - _extra) return null;
        var sb = new StringBuilder("{");
        for (var i = 0; i < rows * columns; i++)
        {
            if (i > 0) sb.Append(i % columns == 0 ? ';' : ',');
            switch (_data[TakeExtra(1)])
            {
                case 0: sb.Append(XlsXml.Number(BinaryPrimitives.ReadDoubleLittleEndian(_data.AsSpan(TakeExtra(8))))); break;
                case 1:
                    var length = BinaryPrimitives.ReadUInt16LittleEndian(_data.AsSpan(TakeExtra(2))) * 2;
                    sb.Append(Quoted(Encoding.Unicode.GetString(_data, TakeExtra(length), length)));
                    break;
                case 2: sb.Append(_data[TakeExtra(1)] != 0 ? "TRUE" : "FALSE"); break;
                case 4: sb.Append(Error(_data[TakeExtra(4)])); break;
                default: return null;
            }
            if (sb.Length > MaxLength) return null;
        }
        return sb.Append('}').ToString();
    }
}
