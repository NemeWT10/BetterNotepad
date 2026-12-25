namespace BetterNotepad.Sheet.Formulas;

/// <summary>What a piece of a formula is; used by the parser and for coloring while typing.</summary>
public enum TokenKind : byte
{
    Whitespace, Number, Text, Bool, Error, Reference, Name, Function, Structured, Operator, ArgumentSeparator, ArrayColumnSeparator, ArrayRowSeparator,
    OpenParen, CloseParen, OpenBrace, CloseBrace, Unknown,
}

/// <summary>The shape of a reference.</summary>
public enum RefKind : byte { Cell, Range, Columns, Rows, Invalid }

/// <summary>One corner of a reference; parts without "$" move when the formula is copied.</summary>
public readonly record struct RefPart(int Row, int Column, bool RowAbsolute, bool ColumnAbsolute);

/// <summary>A reference as written: external book, sheet (or 3-D sheet span) and cells.</summary>
public sealed record RefInfo(string? Book, string? Sheet, string? LastSheet, RefKind Kind, RefPart A, RefPart B)
{
    /// <summary>Empty rows and columns at the edges are left out: "A1.:B9" at the start, "A1:.B9" at the end, "A1.:.B9" at both.</summary>
    public RefTrim Trim { get; init; }
}

[Flags]
public enum RefTrim : byte { None = 0, Leading = 1, Trailing = 2 }

/// <summary>A token with its place in the formula text.</summary>
public readonly record struct Token(TokenKind Kind, int Start, int Length, RefInfo? Ref = null)
{
    public int End => Start + Length;

    public string In(string formula) => formula.Substring(Start, Length);
}

/// <summary>Splits formula text (without "=") into tokens. Never fails: what it cannot read becomes <see cref="TokenKind.Unknown"/>.</summary>
public static class Tokenizer
{
    private static readonly string[] Errors =
    [
        "#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA", "#SPILL!", "#CALC!",
        "#ZERO!", "#DZIEL/0!", "#ARG!", "#ADR!", "#NAZWA?", "#LICZBA!", "#N/D", "#ROZLANIE!", "#OBL!",
    ];

    public static List<Token> Tokenize(string text, FormulaLocale? locale = null)
    {
        var tokens = new List<Token>(16);
        Tokenize(text, locale ?? FormulaLocale.English, tokens);
        return tokens;
    }

    internal static void Tokenize(string text, FormulaLocale locale, List<Token> tokens)
    {
        var i = 0;
        var braces = 0;
        while (i < text.Length)
        {
            var c = text[i];
            var start = i;
            if (char.IsWhiteSpace(c))
            {
                while (i < text.Length && char.IsWhiteSpace(text[i])) i++;
                tokens.Add(new Token(TokenKind.Whitespace, start, i - start));
                continue;
            }
            if (c == '"')
            {
                i++;
                var closed = false;
                while (i < text.Length)
                {
                    if (text[i++] != '"') continue;
                    if (i < text.Length && text[i] == '"') { i++; continue; }
                    closed = true;
                    break;
                }
                tokens.Add(new Token(closed ? TokenKind.Text : TokenKind.Unknown, start, i - start));
                continue;
            }
            if (c == '#')
            {
                var error = MatchError(text, i);
                if (error > 0) { tokens.Add(new Token(TokenKind.Error, i, error)); i += error; }
                else { tokens.Add(new Token(TokenKind.Operator, i, 1)); i++; }
                continue;
            }
            if (c == '{') { braces++; tokens.Add(new Token(TokenKind.OpenBrace, i++, 1)); continue; }
            if (c == '}') { braces--; tokens.Add(new Token(TokenKind.CloseBrace, i++, 1)); continue; }
            if (c == '(') { tokens.Add(new Token(TokenKind.OpenParen, i++, 1)); continue; }
            if (c == ')') { tokens.Add(new Token(TokenKind.CloseParen, i++, 1)); continue; }
            if (braces > 0 && (c == locale.ArrayColumnSeparator || c == locale.ArrayRowSeparator))
            {
                tokens.Add(new Token(c == locale.ArrayRowSeparator ? TokenKind.ArrayRowSeparator : TokenKind.ArrayColumnSeparator, i++, 1));
                continue;
            }
            if (char.IsAsciiDigit(c) || c == locale.DecimalSeparator && i + 1 < text.Length && char.IsAsciiDigit(text[i + 1]))
            {
                if (TryReference(text, i, out var rowsEnd, out var rows)) { tokens.Add(new Token(TokenKind.Reference, i, rowsEnd - i, rows)); i = rowsEnd; continue; }
                i = NumberEnd(text, i, locale.DecimalSeparator);
                tokens.Add(new Token(TokenKind.Number, start, i - start));
                continue;
            }
            if (c == locale.ArgumentSeparator || c == ';') { tokens.Add(new Token(TokenKind.ArgumentSeparator, i++, 1)); continue; }
            if (c == '\'' || c == '[' || c == '$' || IsNameStart(c))
            {
                i = Word(text, i, tokens);
                continue;
            }
            if (c is '<' or '>' && i + 1 < text.Length && (text[i + 1] == '=' || c == '<' && text[i + 1] == '>')) { tokens.Add(new Token(TokenKind.Operator, i, 2)); i += 2; continue; }
            tokens.Add(new Token(c is '+' or '-' or '*' or '/' or '^' or '&' or '=' or '<' or '>' or '%' or ':' or '@' or '!' ? TokenKind.Operator : TokenKind.Unknown, i++, 1));
        }
    }

    private static int Word(string text, int i, List<Token> tokens)
    {
        if (TryReference(text, i, out var end, out var reference))
        {
            tokens.Add(new Token(TokenKind.Reference, i, end - i, reference));
            return end;
        }
        if (text[i] == '[')
        {
            end = BracketEnd(text, i);
            tokens.Add(new Token(end < 0 ? TokenKind.Unknown : TokenKind.Structured, i, (end < 0 ? text.Length : end) - i));
            return end < 0 ? text.Length : end;
        }
        // A sheet-qualified name ("Sheet1!Total", "'My sheet'!Total", "[1]!Total").
        var p = i;
        if (TryPrefix(text, ref p, out _, out _, out _) && p < text.Length && IsNameStart(text[p]))
        {
            while (p < text.Length && IsNameChar(text[p])) p++;
            tokens.Add(new Token(p < text.Length && text[p] == '(' ? TokenKind.Function : TokenKind.Name, i, p - i));
            return p;
        }
        if (!IsNameStart(text[i])) { tokens.Add(new Token(TokenKind.Unknown, i, 1)); return i + 1; }
        p = i + 1;
        while (p < text.Length && IsNameChar(text[p])) p++;
        var word = text.AsSpan(i, p - i);
        if (p < text.Length && text[p] == '(') tokens.Add(new Token(TokenKind.Function, i, p - i));
        else if (p < text.Length && text[p] == '[')
        {
            var close = BracketEnd(text, p);
            p = close < 0 ? text.Length : close;
            tokens.Add(new Token(close < 0 ? TokenKind.Unknown : TokenKind.Structured, i, p - i));
        }
        else tokens.Add(new Token(IsBool(word, out _) ? TokenKind.Bool : TokenKind.Name, i, p - i));
        return p;
    }

    internal static bool IsBool(ReadOnlySpan<char> word, out bool value)
    {
        value = word.Equals("TRUE", StringComparison.OrdinalIgnoreCase) || word.Equals("PRAWDA", StringComparison.OrdinalIgnoreCase);
        return value || word.Equals("FALSE", StringComparison.OrdinalIgnoreCase) || word.Equals("FAŁSZ", StringComparison.OrdinalIgnoreCase);
    }

    private static int MatchError(string text, int i)
    {
        foreach (var e in Errors)
            if (string.Compare(text, i, e, 0, e.Length, StringComparison.OrdinalIgnoreCase) == 0) return e.Length;
        return 0;
    }

    private static int NumberEnd(string text, int i, char point)
    {
        while (i < text.Length && char.IsAsciiDigit(text[i])) i++;
        if (i < text.Length && text[i] == point)
        {
            i++;
            while (i < text.Length && char.IsAsciiDigit(text[i])) i++;
        }
        if (i + 1 < text.Length && text[i] is 'e' or 'E')
        {
            var p = i + 1;
            if (text[p] is '+' or '-') p++;
            if (p < text.Length && char.IsAsciiDigit(text[p]))
            {
                while (p < text.Length && char.IsAsciiDigit(text[p])) p++;
                i = p;
            }
        }
        return i;
    }

    private static int BracketEnd(string text, int i)
    {
        var depth = 0;
        for (var p = i; p < text.Length; p++)
        {
            if (text[p] == '\'') p++;
            else if (text[p] == '[') depth++;
            else if (text[p] == ']' && --depth == 0) return p + 1;
        }
        return -1;
    }

    internal static bool IsNameStart(char c) => char.IsLetter(c) || c is '_' or '\\';

    internal static bool IsNameChar(char c) => char.IsLetterOrDigit(c) || c is '_' or '.' or '\\' or '?';

    /// <summary>Reads "[1]", "Sheet1!", "'My sheet'!", "Sheet1:Sheet3!" at p.</summary>
    private static bool TryPrefix(string text, ref int p, out string? book, out string? sheet, out string? last)
    {
        book = sheet = last = null;
        if (p >= text.Length) return false;
        if (text[p] == '\'')
        {
            var sb = new System.Text.StringBuilder();
            var q = p + 1;
            while (true)
            {
                if (q >= text.Length) return false;
                if (text[q] == '\'')
                {
                    if (q + 1 < text.Length && text[q + 1] == '\'') { sb.Append('\''); q += 2; continue; }
                    break;
                }
                sb.Append(text[q++]);
            }
            if (q + 1 >= text.Length || text[q + 1] != '!') return false;
            var name = sb.ToString();
            var close = name.LastIndexOf(']');
            if (close >= 0) { book = name[..(close + 1)]; name = name[(close + 1)..]; }
            var colon = name.IndexOf(':');
            if (colon >= 0) { last = name[(colon + 1)..]; name = name[..colon]; }
            sheet = name;
            p = q + 2;
            return true;
        }
        var i = p;
        if (text[i] == '[')
        {
            var close = text.IndexOf(']', i);
            if (close < 0 || close == i + 1 || text.AsSpan(i + 1, close - i - 1).ContainsAnyExceptInRange('0', '9')) return false;
            book = text[i..(close + 1)];
            i = close + 1;
        }
        var from = i;
        while (i < text.Length && IsNameChar(text[i])) i++;
        if (i < text.Length && text[i] == '!' && (i > from || book is not null))
        {
            sheet = i > from ? text[from..i] : null;
            p = i + 1;
            return true;
        }
        if (i < text.Length && text[i] == ':' && i > from)
        {
            var second = i + 1;
            var j = second;
            while (j < text.Length && IsNameChar(text[j])) j++;
            if (j > second && j < text.Length && text[j] == '!')
            {
                sheet = text[from..i];
                last = text[second..j];
                p = j + 1;
                return true;
            }
        }
        book = null;
        return false;
    }

    private static bool Boundary(string text, int p) => p >= text.Length || !IsNameChar(text[p]) && text[p] is not ('(' or '[' or '!' or '$');

    private static bool TryCorner(string text, ref int p, out RefPart part, out bool hasRow, out bool hasColumn)
    {
        part = default;
        hasRow = hasColumn = false;
        var i = p;
        var abs1 = i < text.Length && text[i] == '$';
        if (abs1) i++;
        int column = 0, letters = 0;
        while (i < text.Length && char.IsAsciiLetter(text[i]) && letters < 4) { column = column * 26 + (text[i++] & ~0x20) - 'A' + 1; letters++; }
        if (letters > 3 || column > CellRef.MaxColumns) return false;
        var abs2 = false;
        if (letters > 0 && i < text.Length && text[i] == '$') { abs2 = true; i++; }
        long row = 0;
        var digits = 0;
        while (i < text.Length && char.IsAsciiDigit(text[i]) && digits < 8) { row = row * 10 + text[i++] - '0'; digits++; }
        if (digits > 0 && (row < 1 || row > CellRef.MaxRows) || letters == 0 && digits == 0 || abs2 && digits == 0) return false;
        hasRow = digits > 0;
        hasColumn = letters > 0;
        part = new RefPart(hasRow ? (int)row - 1 : 0, hasColumn ? column - 1 : 0, letters > 0 ? abs2 : abs1, letters > 0 && abs1);
        p = i;
        return true;
    }

    internal static bool TryReference(string text, int i, out int end, out RefInfo? reference)
    {
        reference = null;
        end = i;
        var p = i;
        var prefixed = TryPrefix(text, ref p, out var book, out var sheet, out var last);
        if (!prefixed) p = i;
        if (prefixed && (string.Compare(text, p, "#REF!", 0, 5, StringComparison.OrdinalIgnoreCase) == 0 || string.Compare(text, p, "#ADR!", 0, 5, StringComparison.OrdinalIgnoreCase) == 0))
        {
            end = p + 5;
            reference = new RefInfo(book, sheet, last, RefKind.Invalid, default, default);
            return true;
        }
        if (!TryCorner(text, ref p, out var a, out var aRow, out var aColumn)) return false;
        var leading = p + 1 < text.Length && text[p] == '.' && text[p + 1] == ':';
        if (p < text.Length && text[p] == ':' || leading)
        {
            var q = p + (leading ? 2 : 1);
            var trailing = q < text.Length && text[q] == '.';
            if (trailing) q++;
            if (TryCorner(text, ref q, out var b, out var bRow, out var bColumn) && bRow == aRow && bColumn == aColumn && Boundary(text, q))
            {
                var kind = aRow && aColumn ? RefKind.Range : aRow ? RefKind.Rows : RefKind.Columns;
                reference = new RefInfo(book, sheet, last, kind, a, b) { Trim = (leading ? RefTrim.Leading : 0) | (trailing ? RefTrim.Trailing : 0) };
                end = q;
                return true;
            }
        }
        if (!aRow || !aColumn || !Boundary(text, p)) return false;
        reference = new RefInfo(book, sheet, last, RefKind.Cell, a, a);
        end = p;
        return true;
    }
}
