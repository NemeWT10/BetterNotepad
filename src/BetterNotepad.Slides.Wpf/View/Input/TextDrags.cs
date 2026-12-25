using System.Windows;
using System.Windows.Input;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Wpf.View.Objects;

namespace BetterNotepad.Slides.Wpf.View.Input;

internal enum TextUnit { Character, Word, Paragraph }

/// <summary>Selecting text with the mouse: characters, after a double click words, after a third one paragraphs. In a table it goes on over whole cells.</summary>
internal sealed class SelectTextDrag(SlidesView view, Point start, TextRef text, TextUnit unit, bool extend) : SlideDrag(view, start)
{
    private TextRange _first;

    public override bool HidesCaret => false;

    public override void Start()
    {
        if (View.TextAt(text, PageFrom) is not { } hit) return;
        var goesOn = extend && View.Editor.Selection.Text is { } t && t.Text == text;
        _first = goesOn ? new TextRange(View.Editor.Selection.Text!.Value.Anchor) : Around(hit.Position);
        View.Select(goesOn ? new TextRange(_first.Anchor, hit.Position) : _first, unit == TextUnit.Character && hit.LineEnd);
    }

    private TextRange Around(TextPosition at) => View.Editor.TextOf(text) is not { } body ? new TextRange(at) : unit switch
    {
        TextUnit.Word => TextWalk.WordAt(body, at), TextUnit.Paragraph => new TextRange(at.At(0), at.At(body.Paragraphs[at.Paragraph].Length)), _ => new TextRange(at),
    };

    protected override void Move(Point at, ModifierKeys mods)
    {
        var page = ToPage(at);
        if (text.InCell && View.CellAt(text.Shape, page) is { } cell && cell != (text.Row, text.Column))
        {
            View.Editor.SelectCells(text.Shape, CellRange.Between(text.Row, text.Column, cell.Row, cell.Column));
            return;
        }
        if (View.TextAt(text, page) is not { } hit) return;
        if (unit == TextUnit.Character)
        {
            View.Select(new TextRange(_first.Anchor, hit.Position), hit.LineEnd);
            return;
        }
        // whole words or paragraphs at both ends
        var now = Around(hit.Position);
        View.Select(now.Start < _first.Start ? new TextRange(_first.End, now.Start) : new TextRange(_first.Start, now.End > _first.End ? now.End : _first.End));
    }

    public override void Finish(Point at, ModifierKeys mods) => View.TextWasSelected();
}

/// <summary>A frame drawn over empty space: selects what lies wholly inside.</summary>
internal sealed class MarqueeDrag(SlidesView view, Point start, bool adds) : SlideDrag(view, start)
{
    private readonly IReadOnlyList<int> _before = [.. view.SelectedIds];

    protected override void Move(Point at, ModifierKeys mods)
    {
        View.Marquee = new Rect(PageFrom, ToPage(at));
        View.Surface.RedrawTop();
    }

    public override void Finish(Point at, ModifierKeys mods)
    {
        var area = View.Marquee;
        View.Marquee = null;
        int[] found = HasMoved && area is { } r && View.Scene is { } s ? [.. ShapeHits.Within(s, r)] : [];
        View.SelectShapes(adds ? [.. _before.Where(x => !found.Contains(x)), .. found.Where(x => !_before.Contains(x))] : found);
    }

    public override void Cancel() => View.Marquee = null;
}

/// <summary>The middle button pushes the slide around.</summary>
internal sealed class PanDrag(SlidesView view, Point start) : SlideDrag(view, start)
{
    private Point _at = start;

    protected override bool ScrollsAtEdge => false;
    public override bool HidesCaret => false;

    public override void Start() => View.Surface.Cursor = Cursors.ScrollAll;

    protected override void Move(Point at, ModifierKeys mods)
    {
        View.ScrollBy(_at.X - at.X, _at.Y - at.Y);
        _at = at;
    }

    public override void Finish(Point at, ModifierKeys mods)
    {
    }
}
