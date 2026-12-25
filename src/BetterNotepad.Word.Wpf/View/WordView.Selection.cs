using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.Layout;
using BetterNotepad.Word.Wpf.Rendering;
using BetterNotepad.Word.Wpf.View.Input;

namespace BetterNotepad.Word.Wpf.View;

// Caret and selection: where they are drawn and how they move.
public sealed partial class WordView
{
    /// <summary>At a soft wrap: the caret stands at the end of the upper line.</summary>
    private bool _lineEnd;
    /// <summary>The page of the caret (a header shows on many).</summary>
    private int _page;
    /// <summary>The horizontal place arrow up and down keep.</summary>
    private double? _goal;
    /// <summary>Set while the view itself moves the selection and has set the fields above.</summary>
    private bool _selecting;

    private CaretPlace? CaretPlace => Layout is { } l && l.Document == Document ? l.CaretAt(Editor.Caret, _lineEnd, _page) : null;

    private void OnSelectionChanged()
    {
        if (!_selecting)
        {
            _lineEnd = false;
            _goal = null;
        }
        SelectionMoved();
        UpdateCaret();
        _surface.RedrawOver();
        UpdateObjectParts();
        RaiseState();
        RaiseStatus();
    }

    /// <summary>Parts that belong to the caret's place follow it.</summary>
    private void SelectionMoved()
    {
        PlaceRulers();
        if (_busyPage >= 0 && !_edited && CaretPage != _busyPage)
        {
            _busyPage = -1;
            UpdateBlankCards(rebuild: false);
        }
        if (_threads.Count > 0) ChooseComment();
        if (_navigation is not null) UpdateNavigation();
        if (_pasted is { } p && Editor.Caret != p.End) ForgetPaste();
    }

    /// <summary>Places kept over an edit move with the text.</summary>
    private void MapParts(DocumentChange change)
    {
        if (_correction is { } corrected)
        {
            _correction = corrected with { At = Shift(corrected.At) };
            // an undone or overwritten one is not there any more
            if (!HasCorrection) _correction = null;
        }
        // positions of a card being written or of search results only hold for the version they were made for
        if (_draft is not null) _draftRange = new DocRange(Document.Nearest(Shift(_draftRange.Anchor)), Document.Nearest(Shift(_draftRange.Focus)));
        if (_find is not null && _foundIn != Document) Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Background, () =>
        {
            if (_find is not null && _foundIn != Document) SearchAgain(false);
        });

        DocPosition Shift(DocPosition p)
        {
            foreach (var c in change.Stories)
                if (c.Story == p.Story && p.Path.Top >= c.Start + c.OldCount) p = p with { Path = p.Path.Shift(c.NewCount - c.OldCount) };
            return p;
        }
    }

    /// <summary>Moves the caret, or the end of the selection.</summary>
    private void MoveCaret(DocPosition to, bool extend, bool lineEnd = false, int page = -1, double? goal = null)
    {
        if (page >= 0) _page = page;
        Select(new DocRange(extend ? Editor.Selection.Anchor : to, to), lineEnd, goal);
        FollowCaret();
    }

    private void Select(DocRange range, bool lineEnd = false, double? goal = null)
    {
        _selecting = true;
        _lineEnd = lineEnd;
        _goal = goal;
        try
        {
            var before = Editor.Selection;
            Editor.Select(range);
            // the same place, but on the other side of a line end
            if (before == Editor.Selection) UpdateCaret();
        }
        finally
        {
            _selecting = false;
        }
    }

    // ───────────── drawing ─────────────

    private void UpdateCaret()
    {
        if (CaretPlace is { } c) _page = c.Page;
        PlaceCaret();
        PlaceInputWindow();
    }

    /// <summary>For pictures of the view: the caret shows without a window that has the keyboard.</summary>
    internal bool ShowsCaretAlways { get; set; }

    /// <summary>The theme for what is drawn over the pages.</summary>
    private Skin PageSkin => Skin.Of(this).On(_surface.Paper.PaperColor);

    /// <summary>The caret is white on a white page: what it stands in is dark.</summary>
    internal bool CaretIsLight { get; private set; }

    /// <summary>The caret stands in a dark cell, strip or box: by its color, and in a box (which can be filled with anything) by the light text in it.</summary>
    private bool IsOnDark(LineBox line, int offset)
    {
        var t = line.Paragraph.Shaped;
        var f = t.Pieces.Length > 0 ? t.Pieces[t.PieceIndexAt(Math.Max(line.Start, Math.Min(offset, line.CaretEnd) - 1))].Format : null;
        return TextPainter.GroundOf(line.Paragraph, f, Document.Theme) is { } ground ? ground.Luma < 0.4 : line.Paragraph.Story.Kind == StoryKind.TextBox && f?.Color is { Luma: > 0.7 };
    }

    private void PlaceCaret()
    {
        var active = _surface.IsKeyboardFocused && CanEdit && IsVisible || ShowsCaretAlways;
        // text being dragged shows where it would land
        var at = _dropCaret ?? (Editor.Selection.IsEmpty && CaretPlace is { } c ? (c.Page, c.Bounds, c.Line) : null);
        // in a box of fixed size the text may go on out of sight
        if (at is not { } place || place.Page >= _surface.Stack.Count || place.Line.Paragraph.Cut is { } cut && !cut.IntersectsWith(place.Bounds))
        {
            _surface.Caret.Show(Rect.Empty, Brushes.Black, false);
            return;
        }
        var map = place.Line.Paragraph.Map;
        // turned text: around its middle on the page, and turned with the text; ornamental text is stretched too
        var middle = map?.Transform(new Point(place.Bounds.X, place.Bounds.Y + place.Bounds.Height / 2));
        var angle = map is { } m ? Math.Atan2(m.M12, m.M11) * 180 / Math.PI : 0;
        var high = place.Bounds.Height * (map is { } s ? Math.Sqrt(s.M21 * s.M21 + s.M22 * s.M22) : 1);
        var r = _surface.ToSurface(place.Page, middle is { } on ? new Rect(on.X, on.Y - high / 2, 0, high) : place.Bounds);
        var dpi = VisualTreeHelper.GetDpi(this).PixelsPerDip;
        var width = Math.Max(SystemParameters.CaretWidth, Math.Round((_surface.Zoom > 1.6 ? 2 : 1.35) * dpi)) / dpi;
        var bounds = new Rect(Math.Round(r.X * dpi) / dpi, Math.Round(r.Y * dpi) / dpi, width, Math.Max(4, Math.Round(r.Height * dpi) / dpi));
        _surface.Caret.Show(bounds, _dropCaret is not null ? PageSkin.Accent : _surface.Paper.IsDark ? Skin.Of(this).Text : (CaretIsLight = IsOnDark(place.Line, Editor.Caret.Offset)) ? Brushes.White : Brushes.Black, active || _dropCaret is not null, angle);
    }

    /// <summary>Selection, squiggles, marks and the veil over what is not being edited; in points of the page.</summary>
    private void PaintOver(DrawingContext dc, PageLayout page)
    {
        var skin = PageSkin;
        PaintVeil(dc, page);
        PaintCommentAreas(dc, page, skin);
        PaintFinds(dc, page, skin);
        PaintLitNumbers(dc, page, skin);
        PaintSelection(dc, page, skin);
        PaintSpelling(dc, page);
        PaintBroken(dc, page, skin);
        PaintCorrection(dc, page, skin);
        if (_options.Marks) PaintMarks(dc, page, skin);
    }

    private void PaintVeil(DrawingContext dc, PageLayout page)
    {
        var veil = _surface.Paper.Veil;
        if (InHeader)
        {
            dc.DrawRectangle(_hidesBody ? _surface.Paper.Paper : veil, null, page.Body);
            var border = new Pen(PageSkin.Accent, 0.75) { DashStyle = new DashStyle([5, 4], 0) };
            border.Freeze();
            dc.DrawLine(border, new Point(0, page.Body.Top - 1), new Point(page.Width, page.Body.Top - 1));
            dc.DrawLine(border, new Point(0, page.Body.Bottom + 1), new Point(page.Width, page.Body.Bottom + 1));
            return;
        }
        if (page.Header is not null) dc.DrawRectangle(veil, null, new Rect(1, page.HeaderArea.Top, page.Width - 2, Math.Max(0, Math.Min(page.HeaderArea.Bottom, page.Body.Top) - page.HeaderArea.Top)));
        if (page.Footer is not null)
        {
            var top = Math.Max(page.FooterArea.Top, page.Body.Bottom);
            dc.DrawRectangle(veil, null, new Rect(1, top, page.Width - 2, Math.Max(0, page.FooterArea.Bottom - top)));
        }
    }

    private void PaintSelection(DrawingContext dc, PageLayout page, Skin skin)
    {
        var r = Editor.Selection;
        if (r.IsEmpty || Layout is not { } l || l.Document != Document || SelectedObject is not null) return;
        if (InHeader && page.Index != _page) return;
        var active = _surface.IsKeyboardFocusWithin || IsKeyboardFocusWithin || ShowsCaretAlways;
        var c = Skin.ColorOf(active ? skin.Accent : skin.Faint);
        var fill = Skin.Solid(Color.FromArgb(_surface.Paper.IsDark ? (byte)0x5C : (byte)0x46, c.R, c.G, c.B));
        if (Document.CellsOf(r) is { } cells)
        {
            foreach (var box in CellsOn(page, r.Story, cells.Table, cells.Cells))
            {
                if (box.Table.Map is { } map) dc.PushTransform(new MatrixTransform(map));
                dc.DrawRectangle(fill, null, box.Bounds);
                if (box.Table.Map is not null) dc.Pop();
            }
            return;
        }
        // one shape instead of rectangles over each other: no darker stripes where lines touch
        foreach (var part in l.Cover(r.Start, r.End, page.Index, page.Index).GroupBy(static s => (s.Line.Paragraph.Map, s.Line.Paragraph.Cut)))
        {
            var g = new StreamGeometry { FillRule = FillRule.Nonzero };
            using (var sink = g.Open())
                foreach (var s in part)
                {
                    sink.BeginFigure(s.Bounds.TopLeft, true, true);
                    sink.PolyLineTo([s.Bounds.TopRight, s.Bounds.BottomRight, s.Bounds.BottomLeft], false, false);
                }
            g.Freeze();
            In(dc, part.First().Line.Paragraph, () => dc.DrawGeometry(fill, null, g));
        }
    }

    /// <summary>The cells of a block on a page.</summary>
    private static IEnumerable<CellBox> CellsOn(PageLayout page, StoryId story, BlockPath table, CellBlock block)
    {
        var chosen = block.Cells.Select(static c => (c.Row, c.Cell)).ToHashSet();
        foreach (var t in story.Kind == StoryKind.TextBox ? page.AllTables : page.Tables)
            if (t.Story == story && t.Path == table)
                foreach (var row in t.Rows)
                    if (!row.Repeated)
                        foreach (var c in row.Cells)
                            if (chosen.Contains((c.Row, c.Cell))) yield return c;
    }

    // ───────────── keys ─────────────

    private void MoveUpDown(bool down, bool extend)
    {
        if (Layout is not { } l) return;
        var from = !extend && !Editor.Selection.IsEmpty ? down ? Editor.Selection.End : Editor.Selection.Start : Editor.Caret;
        var x = _goal;
        if (l.Vertical(from, down, ref x, _lineEnd, _page) is { } m) MoveCaret(m.Position, extend, m.LineEnd, m.Page, x);
        else if (extend) MoveCaret(down ? CaretWalk.End(Document, Editor.Caret) : Editor.Caret.At(0), true);
    }

    private void MoveByPage(bool down, bool extend)
    {
        if (Layout is not { } l || CaretPlace is not { } at) return;
        // a box is hardly ever higher than the window: to its start or end
        if (InBox)
        {
            MoveCaret(down ? Document.End(Editor.Caret.Story) : Document.Start(Editor.Caret.Story), extend);
            return;
        }
        var by = Math.Max(60, _surface.ActualHeight - 60);
        var screen = _surface.ToSurface(at.Page, at.Bounds);
        var x = _goal ?? at.Bounds.X;
        var target = new Point(_surface.ToSurface(at.Page, new Point(x, 0)).X, screen.Y + screen.Height / 2 + (down ? by : -by));
        var (page, p) = _surface.ToPage(target);
        if (page < 0) return;
        var hit = l.HitTest(page, p, ScopeOf(Editor.Caret.Story));
        if (hit.Kind == HitKind.None) return;
        StopGlide();
        _surface.MoveTo(_surface.OffsetX, _surface.OffsetY + (down ? by : -by));
        MoveCaret(hit.Position, extend, hit.LineEnd, page, x);
    }

    private HitScope ScopeOf(StoryId story) => Document.Outside(story).Kind is StoryKind.Header or StoryKind.Footer ? HitScope.HeaderFooter : HitScope.Body;

    /// <summary>Selects everything in the current text (the body, a header, a note).</summary>
    public void SelectAll()
    {
        var story = Editor.Caret.Story;
        Select(new DocRange(Document.Start(story), Document.End(story)));
    }

    /// <summary>Selects a stretch of the document and scrolls to it.</summary>
    public void GoTo(DocRange range)
    {
        if (Document.Outside(range.Story) is { Kind: StoryKind.Header or StoryKind.Footer } header && Layout is { } l)
            _page = Math.Max(0, l.Pages.ToList().FindIndex(p => p.Header == header || p.Footer == header));
        Select(range);
        FollowCaret();
    }

    public void GoTo(DocPosition at) => GoTo(new DocRange(at));
}
