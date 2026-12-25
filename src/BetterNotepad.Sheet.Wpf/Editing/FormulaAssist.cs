using BetterNotepad.Sheet.Formulas;

namespace BetterNotepad.Sheet.Wpf.Editing;

using TokenKind = BetterNotepad.Sheet.Formulas.TokenKind; // number formats have tokens too

/// <summary>A reference inside a formula being typed; <see cref="Color"/> = its place in the row of colors (the same cells share one).</summary>
public readonly record struct TypedReference(int Start, int Length, RefInfo Info, int Color)
{
    public int End => Start + Length;

    /// <summary>The cells it names; null when it is broken.</summary>
    public CellRange? Range => Info.Kind switch
    {
        RefKind.Cell or RefKind.Range => CellRange.Between(new CellRef(Info.A.Row, Info.A.Column), new CellRef(Info.B.Row, Info.B.Column)),
        RefKind.Columns => new CellRange(0, Math.Min(Info.A.Column, Info.B.Column), CellRef.MaxRows - 1, Math.Max(Info.A.Column, Info.B.Column)),
        RefKind.Rows => new CellRange(Math.Min(Info.A.Row, Info.B.Row), 0, Math.Max(Info.A.Row, Info.B.Row), CellRef.MaxColumns - 1),
        _ => null,
    };
}

/// <summary>The function whose arguments are being typed.</summary>
/// <param name="Argument">0-based argument the caret is in.</param>
public readonly record struct OpenFunction(FunctionInfo Info, int Start, int Argument);

/// <summary>
/// What the editor has to understand about a formula while it is typed: which references it names, where a click may put another one,
/// which function's arguments are being written. Texts as the user sees them, with the leading "=".
/// </summary>
public static class FormulaAssist
{
    /// <summary>Typed text that is meant as a formula.</summary>
    public static bool IsFormula(string text) => text.Length > 0 && text[0] == '=' || text.Length > 1 && text[0] is '+' or '-' && !double.TryParse(text, out _);

    /// <summary>The tokens with places counted in the whole text.</summary>
    public static List<Token> Tokens(string text, FormulaLocale locale)
    {
        if (text.Length == 0) return [];
        var skip = text[0] == '=' ? 1 : 0;
        var tokens = Tokenizer.Tokenize(text[skip..], locale);
        if (skip > 0)
            for (var i = 0; i < tokens.Count; i++) tokens[i] = tokens[i] with { Start = tokens[i].Start + skip };
        return tokens;
    }

    public static List<TypedReference> References(string text, FormulaLocale locale)
    {
        List<TypedReference> found = [];
        if (!IsFormula(text)) return found;
        var colors = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        foreach (var t in Tokens(text, locale))
        {
            if (t is not { Kind: TokenKind.Reference, Ref: { } r }) continue;
            var key = t.In(text).Replace("$", "");
            if (!colors.TryGetValue(key, out var c)) colors[key] = c = colors.Count;
            found.Add(new TypedReference(t.Start, t.Length, r, c));
        }
        return found;
    }

    /// <summary>The reference the caret is in or directly behind.</summary>
    public static TypedReference? ReferenceAt(string text, int caret, FormulaLocale locale)
    {
        foreach (var r in References(text, locale))
            if (caret >= r.Start && caret <= r.End) return r;
        return null;
    }

    /// <summary>
    /// Whether a click on the sheet at this moment means "put that cell here": after an operator, a bracket, a separator. Behind a
    /// finished value it does not (the click ends the editing).
    /// </summary>
    public static bool TakesReference(string text, int caret, FormulaLocale locale)
    {
        if (!IsFormula(text) || caret < 1) return false;
        Token? before = null;
        foreach (var t in Tokens(text, locale))
        {
            if (t.Start >= caret) break;
            if (t.Kind == TokenKind.Unknown && t.End > caret) return false; // inside an open text
            if (t.Kind == TokenKind.Text && t.End > caret) return false;
            if (t.Kind != TokenKind.Whitespace) before = t;
        }
        return before is not { } b || b.Kind is TokenKind.ArgumentSeparator or TokenKind.OpenParen || (b.Kind == TokenKind.Operator && b.In(text) is not ("%" or "#"));
    }

    /// <summary>The text of a reference to a place, with the sheet's name when it is another sheet than the formula's.</summary>
    public static string Write(CellRange range, string? sheet)
    {
        var prefix = sheet is null ? "" : ReferenceText.Prefix(null, sheet, null);
        if (range.Top == 0 && range.Bottom == CellRef.MaxRows - 1) return prefix + CellRef.ColumnName(range.Left) + ":" + CellRef.ColumnName(range.Right);
        if (range.Left == 0 && range.Right == CellRef.MaxColumns - 1) return prefix + (range.Top + 1) + ":" + (range.Bottom + 1);
        return prefix + range;
    }

    /// <summary>F4: A1 → $A$1 → A$1 → $A1 → A1 for every reference touched by the selection.</summary>
    public static (string Text, int Start, int Length) CycleDollars(string text, int start, int length, FormulaLocale locale)
    {
        var end = start + length;
        var hit = References(text, locale).Where(r => r.Info.Kind != RefKind.Invalid && r.Start <= end && r.End >= start).ToArray();
        if (hit.Length == 0) return (text, start, length);
        // all follow the first one, so a mixed selection becomes equal
        var a = hit[0].Info.A;
        var (row, column) = hit[0].Info.Kind switch
        {
            RefKind.Rows => (!a.RowAbsolute, false),
            RefKind.Columns => (false, !a.ColumnAbsolute),
            _ => (a.RowAbsolute, a.ColumnAbsolute) switch { (false, false) => (true, true), (true, true) => (true, false), (true, false) => (false, true), _ => (false, false) },
        };
        for (var i = hit.Length - 1; i >= 0; i--)
        {
            var r = hit[i].Info;
            RefPart Fix(RefPart p) => p with { RowAbsolute = row, ColumnAbsolute = column };
            text = text[..hit[i].Start] + ReferenceText.Write(r with { A = Fix(r.A), B = Fix(r.B) }) + text[hit[i].End..];
        }
        var again = References(text, locale);
        var first = again.First(r => r.Start == hit[0].Start);
        var last = again[again.IndexOf(first) + hit.Length - 1];
        return hit.Length == 1 && length == 0 ? (text, first.End, 0) : (text, first.Start, last.End - first.Start);
    }

    /// <summary>The innermost function whose brackets are open at the caret.</summary>
    public static OpenFunction? FunctionAt(string text, int caret, FormulaLocale locale)
    {
        if (!IsFormula(text)) return null;
        var open = new Stack<(Token? Function, int Argument)>();
        Token? last = null;
        foreach (var t in Tokens(text, locale))
        {
            if (t.Start >= caret) break;
            switch (t.Kind)
            {
                case TokenKind.OpenParen: open.Push((last is { Kind: TokenKind.Function } f && f.End == t.Start ? f : null, 0)); break;
                case TokenKind.CloseParen when open.Count > 0: open.Pop(); break;
                case TokenKind.ArgumentSeparator when open.Count > 0:
                    var top = open.Pop();
                    open.Push((top.Function, top.Argument + 1));
                    break;
            }
            last = t;
        }
        foreach (var (function, argument) in open)
            if (function is { } f) return FunctionCatalog.Find(f.In(text)) is { } info ? new OpenFunction(info, f.Start, argument) : null;
        return null;
    }

    /// <summary>The beginning of a name just being typed at the caret (for the list of functions and names); null when there is none.</summary>
    public static (int Start, string Prefix)? WordAt(string text, int caret, FormulaLocale locale)
    {
        if (!IsFormula(text)) return null;
        foreach (var t in Tokens(text, locale))
        {
            if (t.Start >= caret) break;
            if (caret > t.End) continue;
            if (t.Kind is not (TokenKind.Name or TokenKind.Reference or TokenKind.Function or TokenKind.Bool)) continue;
            var prefix = text[t.Start..caret];
            // "LOG10" and "A1" read as cells: a word of letters may still become a function
            if (t.Kind == TokenKind.Reference && !prefix.All(char.IsLetter)) return null;
            if (t.Kind == TokenKind.Function && caret == t.End) return null; // finished, its bracket is there
            return prefix.Length > 0 && char.IsLetter(prefix[0]) && !prefix.Contains('!') ? (t.Start, prefix) : null;
        }
        return null;
    }

    /// <summary>The bracket that belongs to the one at or before the caret, -1 = none.</summary>
    public static (int Open, int Close) Brackets(string text, int caret, FormulaLocale locale)
    {
        if (!IsFormula(text)) return (-1, -1);
        var open = new Stack<int>();
        foreach (var t in Tokens(text, locale))
        {
            if (t.Kind == TokenKind.OpenParen) open.Push(t.Start);
            else if (t.Kind == TokenKind.CloseParen && open.Count > 0)
            {
                var from = open.Pop();
                if (t.End == caret || from == caret) return (from, t.Start);
            }
        }
        return (-1, -1);
    }

    /// <summary>What Enter adds: missing closing brackets at the end, as Excel does.</summary>
    public static string Completed(string text, FormulaLocale locale)
    {
        if (!IsFormula(text)) return text;
        var depth = 0;
        foreach (var t in Tokens(text, locale))
        {
            if (t.Kind == TokenKind.OpenParen) depth++;
            else if (t.Kind == TokenKind.CloseParen) depth--;
            else if (t.Kind == TokenKind.Unknown) return text;
        }
        return depth > 0 ? text + new string(')', depth) : text;
    }
}
