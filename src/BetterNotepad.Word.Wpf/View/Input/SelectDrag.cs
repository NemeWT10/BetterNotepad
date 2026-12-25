using System.Windows;
using System.Windows.Input;
using BetterNotepad.Office;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.Layout;

namespace BetterNotepad.Word.Wpf.View.Input;

internal enum SelectionUnit { Character, Word, Sentence, Line, Paragraph, All }

/// <summary>Selecting with the mouse, by characters or (after a double or triple click, or beside the text) by larger units.</summary>
internal sealed class SelectDrag(WordView view, Point start, HitResult hit, SelectionUnit unit, bool extend) : Drag(view, start)
{
    private DocRange _first;

    public override void Start()
    {
        _first = Unit(hit);
        if (extend)
        {
            var anchor = View.Editor.Selection.Anchor;
            if (anchor.Story == hit.Position.Story)
            {
                _first = new DocRange(anchor);
                To(hit);
                return;
            }
        }
        View.SelectFromMouse(_first, unit == SelectionUnit.Character && hit.LineEnd);
    }

    private DocRange Unit(HitResult h)
    {
        var d = View.Editor.Document;
        var p = d.Nearest(h.Position);
        var text = d.ParagraphAt(p).Text;
        switch (unit)
        {
            case SelectionUnit.Word:
                var (a, b) = TextNavigator.WordAt(text, h.Character >= 0 ? h.Character : p.Offset);
                return new DocRange(p.At(a), p.At(b));
            case SelectionUnit.Sentence:
                var (from, to) = Sentence(text, p.Offset);
                return new DocRange(p.At(from), p.At(to));
            case SelectionUnit.Line when h.Line is { } line: return new DocRange(p.At(line.Start), line.IsLast ? Behind(p.At(text.Length)) : p.At(line.End));
            case SelectionUnit.Paragraph: return new DocRange(p.At(0), Behind(p.At(text.Length)));
            default: return new DocRange(p);
        }

        // with the paragraph mark, as long as another paragraph follows in the same cell or text
        DocPosition Behind(DocPosition end) => CaretWalk.NextParagraph(d, end) is { } next && next.Path.Container == end.Path.Container ? next : end;
    }

    internal static (int Start, int End) Sentence(string text, int at)
    {
        int start = 0, end = text.Length;
        for (var i = 0; i < text.Length; i++)
        {
            if (text[i] is not ('.' or '!' or '?' or '…')) continue;
            var k = i + 1;
            while (k < text.Length && text[k] is '.' or '!' or '?' or '"' or '”' or ')') k++;
            if (k < text.Length && !char.IsWhiteSpace(text[k])) continue;
            while (k < text.Length && char.IsWhiteSpace(text[k])) k++;
            if (k <= at) start = k;
            else
            {
                end = k;
                break;
            }
            i = k - 1;
        }
        return (start, end);
    }

    protected override void Move(Point at, ModifierKeys mods)
    {
        if (View.HitText(at, _first.Story) is { } h) To(h);
    }

    private void To(HitResult h)
    {
        var u = Unit(h);
        // whole units on both sides, whichever way the pointer goes
        var forward = u.End >= _first.End;
        var range = forward ? new DocRange(_first.Start, u.End) : new DocRange(_first.End, u.Start);
        View.SelectFromMouse(WholeCells(range), forward && unit == SelectionUnit.Character && h.LineEnd);
    }

    /// <summary>A selection that leaves a cell means cells; from outside a table it takes whole rows (the editor does that).</summary>
    private static DocRange WholeCells(DocRange r) => r;

    public override void Finish(Point at) => View.SelectionDone();
}

/// <summary>Pressing on selected text: a move (or, with Ctrl, a copy) of it — or, without movement, just a click.</summary>
internal sealed class MoveTextDrag(WordView view, Point start, HitResult hit) : Drag(view, start)
{
    private bool _started;

    protected override bool ScrollsAtEdge => false;

    protected override void Move(Point at, ModifierKeys mods)
    {
        if (_started)
        {
            if (View.IsVisible) return;
            View.DragSelectionTo(at, mods.HasFlag(ModifierKeys.Control), drop: false);
            return;
        }
        _started = true;
        // without a window (tests) the same steps are gone through here
        if (!View.IsVisible) return;
        // the drag goes on as a drag and drop operation, so the text can also leave the window
        View.DragSelectionOut();
    }

    public override void Finish(Point at)
    {
        if (!_started) View.SelectFromMouse(new DocRange(hit.Position), hit.LineEnd);
        else if (!View.IsVisible) View.DragSelectionTo(at, false, drop: true);
    }

    public override void Cancel()
    {
        if (_started && !View.IsVisible) View.DragSelectionTo(null, false, drop: false);
    }
}
