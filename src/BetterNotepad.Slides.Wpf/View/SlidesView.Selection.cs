using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;
using BetterNotepad.Slides.Wpf.View.Objects;

namespace BetterNotepad.Slides.Wpf.View;

/// <summary>Laid out text and where it stands.</summary>
/// <param name="To">From the text's measures to the slide (or, for notes, to their pane).</param>
internal readonly record struct TextPlace(ITextFlow Flow, Matrix To);

// Selected shapes and text: where they are, the caret, moving it.
public sealed partial class SlidesView
{
    private bool _lineEnd;
    private double? _goal;

    // ───────────── shapes ─────────────

    /// <summary>The presentation as it is shown now (while trying out: the version that is tried).</summary>
    private Presentation Shown => _wanted?.Presentation ?? Document;

    /// <summary>The shapes that are selected on the slide in front, as far as they are drawn.</summary>
    internal IReadOnlyList<int> SelectedIds => Editor.Selection.Page == Front?.Part ? Editor.Selection.Shapes : [];

    /// <summary>The caret stands in a text of the slide (not of its notes).</summary>
    internal bool IsWriting => Editor.Selection.Text is { } t && t.Text.Page == Front?.Part;

    /// <summary>The caret stands in the notes under the slide.</summary>
    internal bool IsInNotes => Editor.Selection.Text is { } t && t.Text.Page != Front?.Part;

    /// <summary>The box of a shape on the slide, also inside of groups.</summary>
    internal ShapeFrame? FrameOf(int id)
    {
        if (_wanted is not { } w || w.Page.Find(id) is not { } shape) return null;
        var piece = _scene?.Find(id);
        if (w.Page.GroupsAround(id).Count == 0)
        {
            var f = ShapeFrame.Of(PageResolver.Of(w.Presentation, w.Page).BoxOf(shape));
            // rows of a table grow with their text
            return shape is TableShape && piece is not null ? f with { Width = piece.Width, Height = piece.Height } : f;
        }
        if (piece is null) return null;
        // through the groups around: size and turn are read off the way to the slide
        var m = piece.ToPage;
        var own = shape.OwnBox ?? default;
        double w1 = piece.Width * Math.Sqrt(m.M11 * m.M11 + m.M12 * m.M12), h1 = piece.Height * Math.Sqrt(m.M21 * m.M21 + m.M22 * m.M22);
        var c = m.Transform(new Point(piece.Width / 2, piece.Height / 2));
        var mirrored = m.Determinant < 0;
        var overX = mirrored ? own.FlipH || !own.FlipV : own is { FlipH: true, FlipV: true };
        var overY = mirrored ? !overX : overX;
        var angle = Math.Atan2(m.M12 * (overX ? -1 : 1), m.M11 * (overX ? -1 : 1)) * 180 / Math.PI;
        return new ShapeFrame(c.X - w1 / 2, c.Y - h1 / 2, w1, h1, Math.Round((angle + 360) % 360, 4), overX, overY);
    }

    /// <summary>What is selected, points of the slide; empty = nothing on the slide.</summary>
    internal Rect SelectionBounds
    {
        get
        {
            if (IsWriting && CaretOnPage is { IsEmpty: false } caret) return caret;
            return ShapeFrame.Around(SelectedIds.Select(FrameOf).OfType<ShapeFrame>());
        }
    }

    private IEnumerable<Shape> SelectedShapes => Front is { } p ? SelectedIds.Select(p.Find).OfType<Shape>() : [];

    /// <summary>The only selected shape.</summary>
    internal Shape? OnlyShape => SelectedIds is [var one] ? Front?.Find(one) : null;

    /// <summary>Selects a shape, or adds it to the selection and takes it out again.</summary>
    internal void Choose(int id, bool toggle)
    {
        CloseFloating();
        if (!toggle) SelectShapes([id]);
        else if (SelectedIds.Contains(id)) SelectShapes([.. SelectedIds.Where(x => x != id)]);
        else SelectShapes([.. SelectedIds, id]);
    }

    internal void SelectShapes(int[] ids)
    {
        if (Front is not { } page) return;
        _lineEnd = false;
        var s = Editor.Selection;
        Editor.Select(s with { Page = page.Part, Slides = page is NotesPage || s.Slides.Contains(page.Part) ? s.Slides : [page.Part], Shapes = [.. ids], Text = null, Cells = null, InsertAt = null });
    }

    /// <summary>The next or previous shape in the order they lie on each other.</summary>
    private bool StepShape(bool back)
    {
        if (_scene is not { } scene) return false;
        var ids = scene.Shapes.Where(static s => !s.Shape.Locks.HasFlag(ShapeLocks.Select)).Select(static s => s.Shape.Id).ToList();
        if (ids.Count == 0) return false;
        var now = SelectedIds.Count > 0 ? ids.IndexOf(SelectedIds[^1]) : -1;
        var to = now < 0 ? back ? ids.Count - 1 : 0 : (now + (back ? -1 : 1) + ids.Count) % ids.Count;
        Choose(ids[to], false);
        Reveal(SelectionBounds);
        return true;
    }

    // ───────────── text on the slide ─────────────

    /// <summary>The text of a shape or cell as it stands on the slide; null for shapes that cannot have any.</summary>
    internal TextPlace? PlaceOf(TextRef text)
    {
        if (_scene is not { } scene || scene.Page.Part != text.Page || scene.Find(text.Shape) is not { } piece) return PlaceWithoutPiece(text);
        if (text.InCell)
        {
            if (piece.Table is not { } t || piece.Shape is not TableShape { Table: var table } || text.Row >= table.Rows.Length || text.Column >= table.Columns.Length) return null;
            var (row, column) = table.Owner(text.Row, text.Column);
            var box = t.CellBox(row, column);
            var to = Matrix.Identity;
            to.Translate(box.X, box.Y);
            return new TextPlace(t.CellText(row, column), to * piece.ToPage);
        }
        if (piece.Shape is not AutoShape shape) return null;
        if (piece.Text is { } flow && shape.Text is { IsEmpty: false }) return new TextPlace(flow, piece.TextToShape * piece.ToPage);
        return Begun(shape, piece.Width, piece.Height, piece.ToPage);
    }

    /// <summary>An empty placeholder has no piece where prompts are not shown.</summary>
    private TextPlace? PlaceWithoutPiece(TextRef text)
    {
        if (_wanted is not { } w || w.Page.Part != text.Page || text.InCell || w.Page.Find(text.Shape) is not AutoShape shape) return null;
        var f = ShapeFrame.Of(PageResolver.Of(w.Presentation, w.Page).BoxOf(shape));
        return Begun(shape, f.Width, f.Height, f.ToPage);
    }

    private (AutoShape Shape, Size Room, ITextFlow Flow)? _begun;

    /// <summary>A text nobody wrote anything in yet: only the caret needs it, so the view lays it out by itself.</summary>
    private TextPlace Begun(AutoShape shape, double width, double height, Matrix toPage)
    {
        var w = _wanted!.Value;
        var look = PageResolver.Of(w.Presentation, w.Page);
        var room = RoomOf(shape, look, width, height);
        if (_begun is not { } b || !ReferenceEquals(b.Shape, shape) || b.Room != room.Size)
        {
            var flow = _services.Layouter.Layout(new TextRequest(shape.Text ?? EmptyBody, look.StylesOf(shape), look.BodyOf(shape), room.Size) { Package = Editor.Package, Part = w.Page.Part, Now = _services.Now() });
            _begun = b = (shape, room.Size, flow);
        }
        var m = Matrix.Identity;
        m.Translate(room.X, room.Y);
        return new TextPlace(b.Flow, m * toPage);
    }

    private static readonly TextBody EmptyBody = TextBody.Read(Fragment.Parse("<p:txBody/>"));

    /// <summary>The rectangle of a shape in which its text stands.</summary>
    private static Rect RoomOf(AutoShape shape, PageResolver look, double width, double height)
    {
        var l = look.LookOf(shape);
        var t = l.Geometry.Compute(width, height, l.Adjusts).Text;
        return new Rect(new Point(t.Left, t.Top), new Point(Math.Max(t.Left, t.Right), Math.Max(t.Top, t.Bottom)));
    }

    /// <summary>The text the caret is in, wherever it is shown.</summary>
    private TextPlace? CaretText => Editor.Selection.Text is not { } t ? null : IsInNotes ? _notes?.Text : PlaceOf(t.Text);

    private static TextPoint PointOf(TextPosition p, bool lineEnd = false) => new(p.Paragraph, p.Offset, lineEnd);

    /// <summary>The caret on the slide, points; empty when it is elsewhere.</summary>
    internal Rect CaretOnPage => IsWriting && Editor.Selection.Text is { } t && PlaceOf(t.Text) is { } p ? Rect.Transform(p.Flow.CaretAt(PointOf(t.Focus, _lineEnd)), p.To) : Rect.Empty;

    private void UpdateCaret()
    {
        if (_disposed) return;
        _notes?.UpdateCaret();
        var brush = CaretBrush;
        if (!IsWriting || Editor.Selection.Text is not { } t || _math is not null || _drag is { HidesCaret: true } || PlaceOf(t.Text) is not { } place)
        {
            _surface.Caret.Hide();
            return;
        }
        var g = _surface.Geometry;
        _surface.Caret.Show(place.Flow.CaretAt(PointOf(t.Focus, _lineEnd)), place.To * new Matrix(g.Scale, 0, 0, g.Scale, g.Origin.X, g.Origin.Y), brush, CanEdit && (_surface.IsKeyboardFocused || ShowsCaretAlways) && (IsVisible || ShowsCaretAlways));
        if (_surface.IsKeyboardFocused) _input.Place(_surface.Caret.Bounds);
    }

    /// <summary>In the color of the text, so that it is seen on a dark slide too.</summary>
    private Brush CaretBrush
    {
        get
        {
            if (!IsWriting || Editor.Selection.Text is not { } t || Editor.TextOf(t.Text) is not { } body || _wanted is not { } w) return Brushes.Black;
            if (t.Text.InCell) return Skin.Solid(w.Page.Find(t.Text.Shape) is TableShape x ? Rgb(PageResolver.Of(w.Presentation, w.Page).LookOf(x.Table)[t.Text.Row, t.Text.Column].Styles.OfEnd(body.Paragraphs[t.Focus.Paragraph]).Color) : Colors.Black);
            return w.Page.Find(t.Text.Shape) is AutoShape s ? Skin.Solid(Rgb(PageResolver.Of(w.Presentation, w.Page).StylesOf(s).OfEnd(body.Paragraphs[Math.Min(t.Focus.Paragraph, body.Paragraphs.Length - 1)]).Color)) : Brushes.Black;

            static Color Rgb(Office.Drawing.Rgba c) => Color.FromRgb(c.R, c.G, c.B);
        }
    }

    /// <summary>Tests without a window have no keyboard focus.</summary>
    internal bool ShowsCaretAlways { get; set; }

    // ───────────── moving the caret ─────────────

    /// <summary>Selects text of the slide or notes and shows the place.</summary>
    internal void Select(TextRange range, bool lineEnd = false)
    {
        _goal = null;
        _lineEnd = lineEnd;
        Editor.Select(range);
        UpdateCaret();
        FollowCaret();
    }

    private void FollowCaret()
    {
        if (IsInNotes) _notes?.FollowCaret();
        else if (CaretOnPage is { IsEmpty: false } c) Reveal(c);
    }

    private void MoveCaret(TextPosition to, bool extend, bool lineEnd = false)
    {
        if (Editor.Selection.Text is not { } t) return;
        Editor.Seal();
        Select(extend ? new TextRange(t.Anchor, to) : new TextRange(to), lineEnd);
    }

    private void MoveUpDown(int lines, bool extend)
    {
        if (Editor.Selection.Text is not { } t || CaretText is not { } place || Editor.TextOf(t.Text) is not { } body) return;
        var from = PointOf(t.Focus, _lineEnd);
        var caret = place.Flow.CaretAt(from);
        var goal = _goal ?? (caret.Width <= caret.Height ? caret.X : caret.Y);
        var next = place.Flow.MoveLine(from, lines, goal);
        if (next is { } n) MoveCaret(new TextPosition(t.Text, n.Paragraph, n.Offset), extend, n.AtLineEnd);
        // beyond the last line to its end, as everywhere
        else if (!StepCell(t, lines, extend)) MoveCaret(lines < 0 ? Input.TextWalk.Start(t.Text) : Input.TextWalk.End(body, t.Text), extend);
        _goal = goal;
    }

    /// <summary>From the last line of a cell into the one below.</summary>
    private bool StepCell(TextRange t, int by, bool extend)
    {
        if (extend || !t.Text.InCell || Front?.Find(t.Text.Shape) is not TableShape { Table: var table }) return false;
        var (row, column) = table.Owner(t.Text.Row, t.Text.Column);
        var to = by < 0 ? row - 1 : row + table[row, column].RowSpan;
        if (to < 0 || to >= table.Rows.Length) return false;
        var (r, c) = table.Owner(to, column);
        var cell = new TextRef(t.Text.Page, t.Text.Shape, r, c);
        Select(new TextRange(by < 0 && Editor.TextOf(cell) is { } body ? new TextPosition(cell, body.Paragraphs.Length - 1, 0) : Input.TextWalk.Start(cell)));
        return true;
    }

    private void MoveToLineEdge(bool end, bool extend)
    {
        if (Editor.Selection.Text is not { } t || CaretText is not { } place) return;
        var lines = place.Flow.Lines.Where(l => l.Paragraph == t.Focus.Paragraph).ToList();
        if (lines.Count == 0) return;
        // where a line wraps, one offset belongs to two lines
        var line = lines.FirstOrDefault(l => t.Focus.Offset >= l.Start && (t.Focus.Offset < l.End || t.Focus.Offset == l.End && _lineEnd)) ?? lines.LastOrDefault(l => t.Focus.Offset >= l.Start) ?? lines[^1];
        var to = end ? line.End : line.Start;
        if (end && to > line.Start && Editor.TextOf(t.Text) is { } body && to <= body.Paragraphs[line.Paragraph].Length && body.Paragraphs[line.Paragraph].Text[to - 1] == TextParagraph.LineBreak) MoveCaret(t.Focus.At(to - 1), extend);
        else MoveCaret(t.Focus.At(to), extend, lineEnd: end && !ReferenceEquals(line, lines[^1]));
    }

    /// <summary>The place in a text under a point of the slide.</summary>
    internal (TextPosition Position, bool LineEnd)? TextAt(TextRef text, Point page)
    {
        if (PlaceOf(text) is not { } place || !place.To.HasInverse) return null;
        var m = place.To;
        m.Invert();
        var hit = place.Flow.HitTest(m.Transform(page));
        return (new TextPosition(text, hit.Paragraph, hit.Offset), hit.AtLineEnd);
    }

    /// <summary>Puts the caret into a shape's text: at its end, or everything selected.</summary>
    internal void WriteIn(int shape, bool all = false)
    {
        if (Front is not { } page) return;
        var text = page.Find(shape) is TableShape ? new TextRef(page.Part, shape, 0, 0) : new TextRef(page.Part, shape);
        if (Editor.TextOf(text) is not { } body)
        {
            // a shape without any text gets some with the first letter
            if (page.Find(shape) is AutoShape) Choose(shape, false);
            return;
        }
        var end = Input.TextWalk.End(body, text);
        Select(all ? new TextRange(Input.TextWalk.Start(text), end) : new TextRange(end));
    }
}
