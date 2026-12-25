using System.Globalization;
using BetterNotepad.Office.Drawing;

namespace BetterNotepad.Office.Wpf.Drawing;

internal enum CaretMove : byte { Left, Right, WordLeft, WordRight, Up, Down, LineStart, LineEnd, ParagraphUp, ParagraphDown, Start, End }

/// <summary>
/// The text of a shape while somebody writes in it: caret, selection and what keys do to them. It knows nothing of the sheet around; the
/// owner lays the text out, shows it and takes every change over.
/// </summary>
internal sealed class ShapeTextEditor(DrawingText text)
{
    private enum Kind : byte { None, Typing, Deleting }

    private Kind _last;
    private double _x = double.NaN;
    private char _half;

    public DrawingText Text { get; private set; } = text;

    /// <summary>Where the selection was begun; the caret is at its other end.</summary>
    public TextSpot Anchor { get; private set; }

    public TextSpot Caret { get; private set; }

    public bool HasSelection => Anchor != Caret && Anchor.CompareTo(Caret) != 0;
    public TextSpot From => Anchor < Caret ? Anchor : Caret;
    public TextSpot To => Anchor < Caret ? Caret : Anchor;

    /// <summary>The look chosen for what is typed next; null = that of the letters around.</summary>
    public string? NextLook { get; private set; }

    /// <summary>The text as it is laid out now.</summary>
    public Func<IEditableText?> Layout { get; init; } = static () => null;

    /// <summary>The text is another one; true = undo should stop between this change and the one before.</summary>
    public event Action<bool>? Changed;

    /// <summary>Caret or selection moved, or the look for the next letters was chosen.</summary>
    public event Action? Moved;

    private void Put((DrawingText Text, TextSpot Behind) next, Kind kind, bool fresh)
    {
        if (ReferenceEquals(next.Text, Text)) return;
        Text = next.Text;
        Anchor = Caret = next.Behind;
        _x = double.NaN;
        NextLook = null;
        var stop = fresh || kind == Kind.None || kind != _last;
        _last = kind;
        Changed?.Invoke(stop);
    }

    /// <summary>Another version of the text from outside (undo): the caret goes where it differs.</summary>
    public void Load(DrawingText text)
    {
        var before = Text;
        Text = text;
        _last = Kind.None;
        NextLook = null;
        if (before.Paragraphs.Select(static p => p.Text).SequenceEqual(text.Paragraphs.Select(static p => p.Text)))
        {
            (Anchor, Caret) = (text.Settled(Anchor), text.Settled(Caret));
            return;
        }
        // behind the part that changed: what is the same at the end is counted from there
        int same = 0, least = Math.Min(before.Paragraphs.Count, text.Paragraphs.Count);
        while (same < least && before.Paragraphs[^(same + 1)].Text == text.Paragraphs[^(same + 1)].Text) same++;
        var at = text.Paragraphs.Count - 1 - same;
        if (at < 0) Anchor = Caret = default;
        else
        {
            string now = text.Paragraphs[at].Text, old = before.Paragraphs.Count - 1 - same is >= 0 and var o ? before.Paragraphs[o].Text : "";
            int head = 0, tail = 0, max = Math.Min(now.Length, old.Length);
            while (head < max && now[head] == old[head]) head++;
            while (tail < max - head && now[^(tail + 1)] == old[^(tail + 1)]) tail++;
            Anchor = Caret = text.Settled(new TextSpot(at, now.Length - tail));
        }
    }

    // ───────────── typing ─────────────

    public void Type(string typed)
    {
        // letters outside the basic plane may come in two halves
        if (_half != 0) typed = _half + typed;
        _half = '\0';
        if (typed.Length > 0 && char.IsHighSurrogate(typed[^1])) (_half, typed) = (typed[^1], typed[..^1]);
        if (typed.Length == 0) return;
        // a new word is a new step for undo
        var before = Caret.Offset > 0 ? Text.Paragraphs[Caret.Paragraph].Text[Caret.Offset - 1] : ' ';
        var word = char.IsWhiteSpace(before) && !char.IsWhiteSpace(typed[0]) && Caret.Offset > 0;
        var look = NextLook;
        Put(Text.Replace(From, To, typed, look), Kind.Typing, word || HasSelection || look is not null);
    }

    public void NewParagraph()
    {
        var p = Caret.Paragraph;
        if (!HasSelection && Text.Paragraphs[p].Text.Length == 0 && Text.HasBullet(p)) Put((Text.WithoutBullet(p), Caret), Kind.None, true);
        else Put(Text.Replace(From, To, "\n", NextLook), Kind.None, true);
    }

    public void NewLine() => Put(Text.Replace(From, To, "\v", NextLook), Kind.None, true);

    public void Insert(string plain) => Put(Text.Replace(From, To, plain, NextLook), Kind.None, true);

    /// <summary>Text with looks of its own.</summary>
    public void Insert(IReadOnlyList<ShapeTextParagraph> piece) => Put(Text.Replace(From, To, piece), Kind.None, true);

    public void Delete(bool back, bool word)
    {
        if (HasSelection)
        {
            Put(Text.Replace(From, To, ""), Kind.None, true);
            return;
        }
        if (back && Caret.Offset == 0 && Text.HasBullet(Caret.Paragraph))
        {
            Put((Text.WithoutBullet(Caret.Paragraph), Caret), Kind.None, true);
            return;
        }
        var other = back ? Step(Caret, word ? CaretMove.WordLeft : CaretMove.Left) : Step(Caret, word ? CaretMove.WordRight : CaretMove.Right);
        if (other.CompareTo(Caret) != 0) Put(Text.Replace(Caret, other, ""), Kind.Deleting, false);
    }

    // ───────────── caret and selection ─────────────

    public void Select(TextSpot anchor, TextSpot caret)
    {
        (Anchor, Caret) = (Text.Settled(anchor), Text.Settled(caret));
        Quiet();
        _x = double.NaN;
        Moved?.Invoke();
    }

    public void SelectAll() => Select(default, Text.End);

    private void Quiet()
    {
        _last = Kind.None;
        NextLook = null;
        _half = '\0';
    }

    /// <summary>The word around a place (a double click).</summary>
    public (TextSpot From, TextSpot To) WordAt(TextSpot at)
    {
        var t = Text.Paragraphs[at.Paragraph].Text;
        if (t.Length == 0) return (at, at);
        int from = Math.Min(at.Offset, t.Length - 1), to = from, kind = Class(t[from]);
        while (from > 0 && Class(t[from - 1]) == kind) from--;
        while (to < t.Length && Class(t[to]) == kind) to++;
        return (at with { Offset = from, AtLineEnd = false }, at with { Offset = to, AtLineEnd = false });
    }

    private static int Class(char c) => char.IsWhiteSpace(c) ? 0 : char.IsLetterOrDigit(c) || c == '_' || char.IsSurrogate(c) || char.GetUnicodeCategory(c) == UnicodeCategory.NonSpacingMark ? 1 : 2;

    public void Move(CaretMove how, bool extend)
    {
        TextSpot to;
        if (how is CaretMove.Up or CaretMove.Down)
        {
            if (Layout() is not { } l) return;
            if (double.IsNaN(_x)) _x = l.CaretAt(Caret).X;
            to = l.MoveLine(HasSelection && !extend ? how == CaretMove.Up ? From : To : Caret, how == CaretMove.Up ? -1 : 1, _x) ?? (how == CaretMove.Up ? default : Text.End);
        }
        else
        {
            _x = double.NaN;
            // an arrow takes a selection back to its end
            to = HasSelection && !extend && how is CaretMove.Left or CaretMove.Right ? how == CaretMove.Left ? From : To : Step(Caret, how);
        }
        Caret = Text.Settled(to, forward: to > Caret);
        if (!extend) Anchor = Caret;
        Quiet();
        Moved?.Invoke();
    }

    private TextSpot Step(TextSpot at, CaretMove how)
    {
        var t = Text.Paragraphs[at.Paragraph].Text;
        var i = at.Offset;
        at = at with { AtLineEnd = false };
        switch (how)
        {
            case CaretMove.Left or CaretMove.WordLeft when i == 0: return at.Paragraph == 0 ? at : new TextSpot(at.Paragraph - 1, Text.Paragraphs[at.Paragraph - 1].Text.Length);
            case CaretMove.Right or CaretMove.WordRight when i == t.Length: return at.Paragraph == Text.Paragraphs.Count - 1 ? at : new TextSpot(at.Paragraph + 1, 0);
            case CaretMove.Left:
                var from = 0;
                foreach (var n in StringInfo.ParseCombiningCharacters(t)) if (n < i) from = n;
                return Text.Settled(at with { Offset = from }, forward: false);
            case CaretMove.Right: return Text.Settled(at with { Offset = i + StringInfo.GetNextTextElementLength(t.AsSpan(i)) });
            case CaretMove.WordLeft:
                while (i > 0 && Class(t[i - 1]) == 0) i--;
                for (var k = i > 0 ? Class(t[i - 1]) : 0; i > 0 && Class(t[i - 1]) == k; i--) { }
                return Text.Settled(at with { Offset = i }, forward: false);
            case CaretMove.WordRight:
                for (var k = Class(t[i]); i < t.Length && Class(t[i]) == k; i++) { }
                while (i < t.Length && Class(t[i]) == 0) i++;
                return Text.Settled(at with { Offset = i });
            case CaretMove.LineStart: return Layout()?.LineOf(Caret).Start ?? at with { Offset = 0 };
            case CaretMove.LineEnd: return Layout()?.LineOf(Caret).End ?? at with { Offset = t.Length };
            case CaretMove.ParagraphUp: return i > 0 || at.Paragraph == 0 ? at with { Offset = 0 } : new TextSpot(at.Paragraph - 1, 0);
            case CaretMove.ParagraphDown: return at.Paragraph < Text.Paragraphs.Count - 1 ? new TextSpot(at.Paragraph + 1, 0) : Text.End;
            case CaretMove.Start: return default;
            default: return Text.End;
        }
    }

    // ───────────── looks ─────────────

    /// <summary>Changes the selected letters; without a selection the ones typed next. <paramref name="change"/> gets the look each stretch has now.</summary>
    public void Format(Func<LetterLook, LetterChange> change)
    {
        if (Layout() is not { } l) return;
        var looks = l.LooksOf(From, To);
        if (looks.Count == 0) return;
        if (!HasSelection && Text.Paragraphs[Caret.Paragraph].Text.Length > 0)
        {
            NextLook = Text.Changed(NextLook ?? Text.LookAt(Caret), change(NextLetters() ?? looks[0].Look));
            Moved?.Invoke();
            return;
        }
        var next = Text;
        foreach (var (from, to, look) in looks) next = next.Format(from, to, change(look));
        Keep(next);
    }

    /// <summary>What <see cref="NextLook"/> says over the look of the letters around; null = nothing was chosen.</summary>
    public LetterLook? NextLetters()
    {
        if (NextLook is not { } chosen || Layout()?.LooksOf(Caret, Caret) is not [var (_, _, look)]) return null;
        string? A(string name) => System.Text.RegularExpressions.Regex.Match(chosen[..chosen.IndexOf('>')], $" {name}=\"([^\"]*)\"") is { Success: true } m ? m.Groups[1].Value : null;
        var font = System.Text.RegularExpressions.Regex.Match(chosen, "latin typeface=\"([^\"]*)\"");
        return look with
        {
            Size = double.TryParse(A("sz"), NumberStyles.Float, CultureInfo.InvariantCulture, out var s) ? s / 100 : look.Size, Bold = A("b") is { } b ? b is "1" or "true" : look.Bold,
            Italic = A("i") is { } i ? i is "1" or "true" : look.Italic, Underline = A("u") ?? look.Underline, Strike = A("strike") is { } st ? st != "noStrike" : look.Strike,
            Font = font.Success && !font.Groups[1].Value.StartsWith('+') ? font.Groups[1].Value : look.Font,
        };
    }

    public void Align(string how) => Keep(Text.Align(From.Paragraph, To.Paragraph, how));

    private void Keep(DrawingText next)
    {
        if (next.Xml == Text.Xml) return;
        Text = next;
        Quiet();
        Changed?.Invoke(true);
    }
}
