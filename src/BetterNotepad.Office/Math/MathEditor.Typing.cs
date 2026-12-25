using System.Collections.Immutable;

namespace BetterNotepad.Office.Equations;

// Typing: symbols by name, two characters that make one, and the automatic build-up.
public sealed partial class MathEditor
{
    /// <summary>Types text as from the keyboard, character by character.</summary>
    public void Type(string text)
    {
        foreach (var rune in text.EnumerateRunes())
            if (rune.Value >= 0x20) Type(rune.Value);
    }

    private void Type(int c)
    {
        var next = _nextStyle;
        if (HasSelection)
        {
            Remember();
            RemoveSelection();
            _typing = true;
            _nextStyle = next;
        }
        var s = char.ConvertFromUtf32(c);
        if (InText || InQuotes())
        {
            var like = new MathRun("", InText ? MathRunStyle.Text : MathRunStyle.Default, Caret.Offset > 0 && CurrentRow.NodeAt(Caret.Offset - 1).Node is MathRun before ? before.Props : CurrentProps);
            Begin();
            InsertRaw(s, like);
            _nextStyle = next is { Normal: true } ? next : null;
            if (c == '"' && next is null) CloseQuotes();
            return;
        }
        var last = Caret.Offset > 0 ? CurrentRow.CharAt(Caret.Offset - 1) : '\0';
        if (c < 0x10000 && MathSymbols.Pair(last, (char)c) is { } pair)
        {
            Remember();
            ReplaceBefore(1, pair);
            return;
        }
        if (!(c < 128 && char.IsAsciiLetter((char)c)) && Name() is { } name && Symbol(name, c)) return;
        while (LeaveOperand(c)) { }
        if (Trigger(c) && Build(c)) return;
        var run = new MathRun("", CurrentStyle, CurrentProps);
        Begin();
        InsertRaw(c == '\'' ? "′" : s, run);
        // a chosen style lasts while it is typed on
        _nextStyle = next;
        if (c == '}') CloseLatex();
    }

    /// <summary>Typed characters after each other are undone together.</summary>
    private void Begin()
    {
        if (_typing) return;
        Remember();
        _typing = true;
    }

    private void ReplaceBefore(int count, string text) => ReplaceBefore(count, [.. MathLetters.Normalize(text, CurrentStyle, CurrentProps)]);

    private void ReplaceBefore(int count, ImmutableArray<MathNode> nodes)
    {
        var from = Caret.Offset - count;
        Commit(Equation.WithRow(Caret, CurrentRow.Replace(from, Caret.Offset, nodes.AsSpan())), Caret with { Offset = from + nodes.Sum(n => n.Length) });
    }

    private static bool IsLetter(char c) => c is not '\0' && char.IsAsciiLetter(c);

    // ───────────── quotes ─────────────

    /// <summary>An opening quotation mark stands somewhere before the caret.</summary>
    private bool InQuotes()
    {
        var row = CurrentRow;
        var open = false;
        for (var i = 0; i < Caret.Offset; i++)
            if (row.CharAt(i) == '"' && row.NodeAt(i).Node is MathRun { Style.Normal: false }) open = !open;
        return open;
    }

    private void CloseQuotes()
    {
        var row = CurrentRow;
        var from = Caret.Offset - 2;
        while (from >= 0 && row.CharAt(from) != '"') from--;
        if (from < 0) return;
        var parsed = LinearParser.Parse(new MathRow(row.Slice(from, Caret.Offset)), CurrentProps, false, out var p);
        if (!p.Built) return;
        Remember();
        ReplaceBefore(Caret.Offset - from, parsed.Items);
    }

    // ───────────── names ─────────────

    /// <summary>The letters after a backslash right in front of the caret.</summary>
    private string? Name()
    {
        var row = CurrentRow;
        var i = Caret.Offset;
        while (i > 0 && IsLetter(row.CharAt(i - 1))) i--;
        if (i == 0 || row.CharAt(i - 1) != '\\') return null;
        // "\\alpha" is a line break in LaTeX and then text
        return i > 1 && row.CharAt(i - 2) == '\\' ? null : string.Concat(Enumerable.Range(i, Caret.Offset - i).Select(row.CharAt));
    }

    /// <summary>"\alpha" followed by something that is no letter becomes α. True when the typed character is used up.</summary>
    private bool Symbol(string name, int c)
    {
        var latex = InLatex();
        if (name.Length == 0)
        {
            string? space = c switch { ',' => "\u2006", ':' => "\u205F", ';' => "\u2005", _ => null };
            if (space is null || latex) return false;
            Remember();
            ReplaceBefore(1, space);
            return true;
        }
        if (c is '{' or '[' && LatexParser.TakesArguments(name) || name is "begin" or "end" or "left" or "right" or "limits" or "nolimits" or "over") return false;
        if (latex && (LatexParser.TakesArguments(name) || MathSymbols.IsFunction(name))) return false;
        // \sin is the word itself
        if ((MathSymbols.Named(name) ?? (MathSymbols.IsFunction(name) ? name : null)) is not { } symbol) return false;
        Remember();
        ReplaceBefore(name.Length + 1, symbol);
        _typing = true;
        if (c != ' ') return false;
        // "x\hat " puts the hat on at once, "\sin " goes on to the argument
        if (symbol == name || MathLetters.IsCombining(symbol[0])) Build(c);
        return true;
    }

    // ───────────── build-up ─────────────

    /// <summary>Characters that end what was typed before them.</summary>
    private static bool Trigger(int c) => c is ' ' or '&' or '@' or '/' or '#' or '|' or '‖' || MathSymbols.ClassOf(c) is MathClass.Binary or MathClass.Relation or MathClass.Punctuation or MathClass.Close;

    /// <summary>The caret is between "{" and "}" of a LaTeX command, or inside \begin … \end: that is built as a whole when it is complete.</summary>
    private bool InLatex() => InLatex(CurrentRow, Caret.Offset);

    private static bool InLatex(MathRow row, int at)
    {
        var depth = 0;
        for (var i = at - 1; i >= 0; i--)
        {
            var c = row.CharAt(i);
            if (c == '}') depth++;
            else if (c == '{' && depth-- == 0)
            {
                if (i > 0 && (row.CharAt(i - 1) is '^' or '_' or '}' or ']' || CommandBefore(row, i) is not null)) return true;
                depth = 0;
            }
        }
        var text = row.PlainText()[..at];
        return Count(text, "\\begin{") > Count(text, "\\end{") || Count(text, "\\left") > Count(text, "\\right");
    }

    private static int Count(string s, string what)
    {
        var n = 0;
        for (var i = s.IndexOf(what, StringComparison.Ordinal); i >= 0; i = s.IndexOf(what, i + 1, StringComparison.Ordinal)) n++;
        return n;
    }

    private static string? CommandBefore(MathRow row, int at)
    {
        var i = at;
        while (i > 0 && IsLetter(row.CharAt(i - 1))) i--;
        return i < at && i > 0 && row.CharAt(i - 1) == '\\' ? string.Concat(Enumerable.Range(i, at - i).Select(row.CharAt)) : null;
    }

    /// <summary>
    /// Builds up what stands before the caret, back to the bracket it is in. True when the typed character is dealt with: the
    /// text was built and the character put after it (a space that only ended an operand is dropped).
    /// </summary>
    private bool Build(int c)
    {
        var row = CurrentRow;
        if (Caret.Offset == 0 || InLatex()) return false;
        // a space after the name of a function goes on to its argument
        if (c == ' ' && CurrentStructure is MathFunction && Caret.Steps[^1].Slot == 0 && Caret.Offset == row.Length && MathSymbols.IsFunction(row.PlainText()))
        {
            var outer = Caret.Out();
            SetCaret(outer.Into(outer.Offset, 1));
            return true;
        }
        int from = Caret.Offset, depth = 0;
        while (from > 0)
        {
            var b = row.CharAt(from - 1);
            if (b == '\n') break;
            if (MathSymbols.IsClosing(b)) depth++;
            else if (MathSymbols.Closing(b) != '\0' && depth-- == 0) break;
            else if (b is '&' or '@' && depth == 0) break;
            from--;
        }
        if (c is '|' or '‖')
        {
            // it closes a bar that was opened, or is none of our business yet
            var bar = 0;
            for (var i = from; i < Caret.Offset; i++)
                if (row.CharAt(i) == c) bar = i + 1;
            if (bar == 0) return false;
            from = bar;
        }
        if (from == Caret.Offset) return false;
        var built = LinearParser.Parse(new MathRow(row.Slice(from, Caret.Offset)), CurrentProps, c == ' ', out var parser);
        if (!parser.Built) return false;
        // first the character itself: undoing the build-up brings the text back as it was typed
        var typed = new MathRun(char.ConvertFromUtf32(c), MathRunStyle.Default, CurrentProps);
        Begin();
        InsertRaw(typed.Text, typed);
        Remember();
        var place = Caret with { Offset = from };
        var end = from + built.Length;
        var nodes = c == ' ' ? built.Items : built.Items.Add(typed);
        Commit(Equation.WithRow(place, CurrentRow.Replace(from, Caret.Offset, nodes.AsSpan())), place with { Offset = end + (c == ' ' ? 0 : typed.Length) });
        if (c == ' ' && parser.EndsOpen && built.Items[^1] is MathStructure last && FirstEmpty(new MathRow(last), place with { Offset = 0 }) is { } slot)
            SetCaret(slot with { Steps = slot.Steps.SetItem(place.Steps.Length, slot.Steps[place.Steps.Length] with { Offset = end - 1 }) });
        _typing = true;
        return true;
    }

    /// <summary>
    /// "sin x" is over when an operator follows, the operand of a sum at "=": the caret goes on behind the structure, where the
    /// linear format puts the operator too. Brackets keep it inside: sin (x+1).
    /// </summary>
    private bool LeaveOperand(int c)
    {
        var row = CurrentRow;
        if (Caret.Steps.IsEmpty || row.IsEmpty || Caret.Offset != row.Length) return false;
        var kind = MathSymbols.ClassOf(c);
        var over = CurrentStructure switch
        {
            MathFunction => Caret.Steps[^1].Slot == 1 && kind is (MathClass.Relation or MathClass.Binary or MathClass.Punctuation),
            MathNary => Caret.Steps[^1].Slot == 2 && kind == MathClass.Relation,
            _ => false,
        };
        if (!over || InLatex()) return false;
        var open = 0;
        for (var i = 0; i < row.Length; i++)
        {
            var b = row.CharAt(i);
            if (MathSymbols.Closing(b) != '\0') open++;
            else if (MathSymbols.IsClosing(b)) open--;
        }
        if (open > 0) return false;
        var outer = Caret.Out();
        Remember();
        var built = LinearParser.Parse(row, CurrentProps, false, out _);
        Commit(Equation.WithRow(Caret, built), outer with { Offset = outer.Offset + 1 });
        _typing = true;
        return true;
    }

    /// <summary>After "}": a LaTeX command whose last argument this closes is built, an environment at its \end.</summary>
    private void CloseLatex()
    {
        var row = CurrentRow;
        var end = Caret.Offset;
        int i = end, groups = 0;
        while (i > 0 && row.CharAt(i - 1) is '}' or ']')
        {
            var (open, close) = row.CharAt(i - 1) == '}' ? ('{', '}') : ('[', ']');
            int depth = 0, k = i - 1;
            for (; k >= 0; k--)
            {
                if (k > 0 && row.CharAt(k - 1) == '\\') continue;
                if (row.CharAt(k) == close) depth++;
                else if (row.CharAt(k) == open && --depth == 0) break;
            }
            if (k < 0) return;
            if (close == '}') groups++;
            i = k;
        }
        if (groups == 0 || CommandBefore(row, i) is not { } name) return;
        var from = i - name.Length - 1;
        if (name == "end")
        {
            // back to the \begin that belongs to it
            var text = row.PlainText();
            do from = from == 0 ? -1 : text.LastIndexOf("\\begin{", from - 1, StringComparison.Ordinal);
            while (from >= 0 && Count(text[from..end], "\\begin{") != Count(text[from..end], "\\end{"));
            if (from < 0) return;
        }
        else if (LatexParser.GroupsOf(name) == 0 || groups < LatexParser.GroupsOf(name)) return;
        if (InLatex(row, from)) return;
        var t = new MathTokens(new MathRow(row.Slice(from, end)), CurrentProps);
        if (new LatexParser(t).Command() is not { } nodes || !t.AtEnd) return;
        Remember();
        ReplaceBefore(end - from, NodeList.Row(nodes).Items);
        _typing = true;
    }
}
