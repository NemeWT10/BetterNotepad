using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;
using BetterNotepad.Slides.Wpf.View.Objects;

namespace BetterNotepad.Slides.Wpf.View;

// Where this program is easier than others: text never shrinks by itself but says when it does not fit, text too small for the back rows
// is marked, shapes that grow with their text do so together with the typing.
public sealed partial class SlidesView
{
    private Border? _fitChip;
    private int _fitChipFor;

    // ───────────── after an edit ─────────────

    /// <summary>
    /// What the layout finds out about a change: a shape that grows with its text gets its new height, rows of a table theirs. It joins
    /// the step that caused it, so that undo takes both back together.
    /// </summary>
    private void AfterEdit(PresentationChange change)
    {
        if (change.Cause != ChangeCause.Edit || _amending || _scene is not { } scene || Front is not { } page || !ReferenceEquals(scene.Page, page)) return;
        if (change.Pages.FirstOrDefault(p => p.Page == page.Part) is not { } changed || change.Pages.Count > 3) return;
        var look = Editor.Resolver(page);
        var boxes = new Dictionary<int, ShapeBox>();
        var rows = new Dictionary<int, long[]>();
        foreach (var id in changed.Shapes)
        {
            if (scene.Find(id) is not { } piece) continue;
            if (piece is { Shape: AutoShape { Text: not null } s, Text: { } flow } && look.BodyOf(s) is { Autofit: AutofitKind.Grow } body && Grown(s, flow, body, piece, look) is { } box) boxes[id] = box;
            if (piece is { Shape: TableShape t, Table: { } cells } && t.Table.Rows.Select((r, i) => (r, i)).Any(x => ShapeFrame.Emu(cells.RowHeights[x.i]) > x.r.Height + 6000)) rows[id] = [.. t.Table.Rows.Select((r, i) => Math.Max(r.Height, ShapeFrame.Emu(cells.RowHeights[i])))];
        }
        if (boxes.Count + rows.Count == 0) return;
        _amending = true;
        try
        {
            Editor.Amend(() =>
            {
                if (boxes.Count > 0) Editor.SetBoxes(boxes);
                foreach (var (id, heights) in rows) Editor.SetRowHeights(id, heights);
            });
        }
        finally
        {
            _amending = false;
        }
    }

    private bool _amending;

    /// <summary>The box a text needs; null = it has it. The edge the text hangs on stays in place.</summary>
    private static ShapeBox? Grown(AutoShape shape, ITextFlow flow, BodyLook body, IShapePiece piece, PageResolver look)
    {
        var l = look.LookOf(shape);
        var room = l.Geometry.Compute(piece.Width, piece.Height, l.Adjusts).Text;
        var upright = body.Direction is "vert" or "vert270" or "eaVert" or "wordArtVert";
        // what the shape has around its text rectangle stays as it is
        double w = piece.Width, h = piece.Height + flow.NeededHeight - room.Height;
        if (upright) return null; // (such text grows in its own direction, which the shape does not follow here)
        if (!body.Wrap) w = piece.Width + flow.NeededWidth - room.Width;
        if (Math.Abs(h - piece.Height) < 0.5 && Math.Abs(w - piece.Width) < 0.5) return null;
        var f = ShapeFrame.Of(look.BoxOf(shape));
        var align = shape.Text!.Paragraphs.Length > 0 ? look.StylesOf(shape).Of(shape.Text.Paragraphs[0]).Align : TextAlign.Left;
        var sx = align switch { TextAlign.Center => 0, TextAlign.Right => -1, _ => 1 };
        var sy = body.Anchor switch { "ctr" => 0, "b" => -1, _ => 1 };
        // in both directions one by one: the middle may stay in one and an edge in the other
        f = f.WithSize(w, f.Height, sx, 0, centered: sx == 0).WithSize(w, h, 0, sy, centered: sy == 0);
        return f.ToBox();
    }

    // ───────────── text that does not fit ─────────────

    /// <summary>The shapes of the slide in front whose text sticks out, as far as the program may help.</summary>
    internal IEnumerable<int> Overflowing => _scene is not { Page: Slide } scene || _wanted is not { } w ? [] : Deep(scene.Shapes)
        .Where(p => p is { Shape: AutoShape { Text.IsEmpty: false }, Text.Overflows: true } && PageResolver.Of(w.Presentation, w.Page).BodyOf((AutoShape)p.Shape) is { Autofit: not AutofitKind.Grow, Warp: null }).Select(static p => p.Shape.Id);

    private static IEnumerable<IShapePiece> Deep(IEnumerable<IShapePiece> pieces) => pieces.SelectMany(static p => p.Shape is GroupShape ? Deep(p.Children) : [p]);

    /// <summary>Makes the text of shapes small enough, once: the scale is saved as PowerPoint saves it.</summary>
    private void FitTexts(IEnumerable<int> shapes)
    {
        var list = shapes.ToList();
        if (list.Count == 0 || Front is not { } page || !Writable()) return;
        Do(() => Editor.Group(SlideEditKind.Fit, () =>
        {
            foreach (var id in list)
                if (page.Find(id) is AutoShape s) Fit(page, s);
        }));
    }

    private void Fit(SlidePage page, AutoShape s)
    {
        if (s.Text is not { } text) return;
        var look = Editor.Resolver(page);
        var f = FrameOf(s.Id) ?? ShapeFrame.Of(look.BoxOf(s));
        var (scale, spacing) = _services.Layouter.FindFit(new TextRequest(text, look.StylesOf(s), look.BodyOf(s), RoomOf(s, look, f.Width, f.Height).Size) { Package = Editor.Package, Part = page.Part, Now = _services.Now() });
        Editor.FitText(s.Id, scale, spacing);
    }

    /// <summary>The same on every slide; says on how many it was needed.</summary>
    private void FitEverywhere()
    {
        if (!Writable()) return;
        var count = 0;
        var front = Editor.Selection;
        Mouse.OverrideCursor = Cursors.Wait;
        try
        {
            Do(() => Editor.Group(SlideEditKind.Fit, () =>
            {
                foreach (var slide in Document.Slides)
                {
                    if (slide.Problem is not null) continue;
                    var scene = _services.Renderer.Create(Document, slide, new SceneOptions(SceneUse.Print) { PixelsPerPoint = 0.2 });
                    var look = Editor.Resolver(slide);
                    var ids = Deep(scene.Shapes).Where(p => p is { Shape: AutoShape { Text.IsEmpty: false }, Text.Overflows: true } && look.BodyOf((AutoShape)p.Shape) is { Autofit: not AutofitKind.Grow, Warp: null }).Select(static p => (AutoShape)p.Shape).ToList();
                    if (ids.Count == 0) continue;
                    count++;
                    Editor.SelectPage(slide.Part);
                    foreach (var s in ids) Fit(slide, s);
                }
                Editor.Select(front);
            }));
        }
        finally
        {
            Mouse.OverrideCursor = null;
        }
        _services.Notify(count == 0 ? Labels["fit.none"] : Labels.Count("fit.done", count), false);
    }

    /// <summary>The button "Fit" at a text that sticks out; it follows the shape that is worked on.</summary>
    private void PlaceFitChip()
    {
        var id = CanEdit && !_options.Compact && !IsPlaying && _drag is null && _mode is SlidesViewMode.Normal && SelectedIds is [var one] && Overflowing.Contains(one) ? one : 0;
        if (id == 0)
        {
            if (_fitChip is not null) _overlay.Children.Remove(_fitChip);
            _fitChip = null;
            return;
        }
        if (_fitChip is null || _fitChipFor != id)
        {
            if (_fitChip is not null) _overlay.Children.Remove(_fitChip);
            _fitChipFor = id;
            var row = new StackPanel { Orientation = Orientation.Horizontal };
            var text = Look.Text(Labels["fit.over"], Txt.Small, "Brush.TextDim");
            text.Margin = new Thickness(6, 0, 8, 0);
            row.Children.Add(text);
            var b = Look.Button(Labels["fit.button"], () => FitTexts([_fitChipFor]), primary: true);
            b.Focusable = false;
            b.Height = 26;
            row.Children.Add(b);
            _fitChip = Look.Panel(row, 4, 10);
            _overlay.Children.Add(_fitChip);
            ViewMotion.Appear(_fitChip, rise: 5, ms: 180);
        }
        if (FrameOf(id) is not { } f) return;
        var r = _surface.Geometry.ToView(f.Bounds);
        PlaceCard(_fitChip, r.Right + 12, r.Bottom - 40);
    }

    // ───────────── marks on the slide ─────────────

    /// <summary>Quiet signs over the slide: text that sticks out, text too small for the last rows, numbers of animations, comments.</summary>
    private void PaintMarks(DrawingContext dc, Skin skin, TextScale scale)
    {
        if (_drag is not null || IsPlaying || _options.Compact || _scene is not { } scene || _mode == SlidesViewMode.Notes) return;
        var g = _surface.Geometry;
        foreach (var id in Overflowing)
        {
            if (FrameOf(id) is not { } f) continue;
            // a dashed line at the lower edge where the text goes on
            var m = f.ToPage;
            dc.DrawLine(Handles.Dashed(Handles.Amber, 2), g.ToView(m.Transform(new Point(0, f.Height))), g.ToView(m.Transform(new Point(f.Width, f.Height))));
        }
        if (_options.SmallTextMark && CanEdit) PaintSmallTexts(dc, scene, skin, scale);
        PaintPlaceIcons(dc, scene, skin, scale);
        PaintEffectNumbers(dc, skin, scale);
        PaintCommentMarks(dc, skin, scale);
    }

    private readonly List<(Rect Box, int Shape, double Size)> _small = [];
    private (ISlideScene Scene, double Limit, List<(int Shape, double Size)> Texts)? _smallOf;
    private int _nearSmall;

    /// <summary>A small pale "A" in the corner of the text; it gets clear when the pointer comes near or the object is selected.</summary>
    private void PaintSmallTexts(DrawingContext dc, ISlideScene scene, Skin skin, TextScale scale)
    {
        _small.Clear();
        var g = _surface.Geometry;
        foreach (var (id, size) in SmallTexts(scene))
        {
            if (FrameOf(id) is not { } f) continue;
            var corner = g.ToView(f.ToPage.Transform(new Point(f.Width, 0)));
            var box = new Rect(Math.Round(corner.X) - 13, Math.Round(corner.Y) + 2, 11, 13);
            if (IsCovered(scene, id, g.ToPage(new Point(box.X + box.Width / 2, box.Y + box.Height / 2)))) continue;
            _small.Add((box, id, size));
            var clear = _nearSmall == id || SelectedIds.Contains(id);
            // what lies under it may be light or dark
            var ink = scene.Find(id) is { } piece && IsDarkUnder(piece) ? Brushes.White : Brushes.Black;
            dc.PushOpacity(clear ? 0.85 : 0.3);
            var t = Txt.Make("A", 9, ink, scale, semi: true);
            Txt.Line(dc, t, box.X + (box.Width - t.Width) / 2, box.Y + 6, scale);
            dc.DrawRectangle(ink, null, new Rect(box.X + 2, box.Bottom - 2, box.Width - 4, 1));
            dc.Pop();
        }
    }

    /// <summary>Another object hides this one at a point of the slide: a mark there would seem to belong to that one.</summary>
    private bool IsCovered(ISlideScene scene, int shape, Point page)
    {
        var order = Deep(scene.Shapes).Select(static p => p.Shape.Id).ToList();
        var own = order.IndexOf(shape);
        // one sees through a text box without a fill
        return Objects.ShapeHits.At(scene, page, 0).Any(h => order.IndexOf(h.Piece.Shape.Id) > own
            && (h.Piece.Shape is not AutoShape || _wanted is { } w && PageResolver.Of(w.Presentation, w.Page).LookOf(h.Piece.Shape).Fill is not (null or Office.Drawing.NoFill)));
    }

    internal IEnumerable<int> SmallMarks => _small.Select(static s => s.Shape);

    private bool IsDarkUnder(IShapePiece piece) => _wanted is { } w && PageResolver.Of(w.Presentation, w.Page) is var look
        && (look.LookOf(piece.Shape).Fill switch { Office.Drawing.SolidFill s => s.Color, _ => look.BackgroundOf(w.Page).Fill is Office.Drawing.SolidFill b ? b.Color : Office.Drawing.Rgba.White }).Luma < 0.5;

    /// <summary>Shapes with text the back of a room cannot read: small in relation to the slide, footers left out; with the smallest size as on a slide 7.5 inches high.</summary>
    internal List<(int Shape, double Size)> SmallTexts(ISlideScene scene)
    {
        if (_smallOf is { } known && ReferenceEquals(known.Scene, scene) && known.Limit == _options.SmallTextSize) return known.Texts;
        var found = new List<(int, double)>();
        if (_wanted is { } w && scene.Page is Slide)
        {
            var look = PageResolver.Of(w.Presentation, w.Page);
            foreach (var p in Deep(scene.Shapes))
                if (p.Shape is AutoShape { Text: { IsEmpty: false } text, Placeholder: not { IsFooter: true } } s)
                {
                    var styles = look.StylesOf(s);
                    var k = (look.BodyOf(s) is { Autofit: AutofitKind.Shrink } b ? b.FontScale : 1) * 540 / scene.Height;
                    var least = double.MaxValue;
                    foreach (var x in text.Paragraphs)
                        foreach (var r in x.Spans) least = Math.Min(least, styles.Of(x, r.Props).Size * k);
                    if (least < _options.SmallTextSize - 0.01) found.Add((s.Id, least));
                }
        }
        _smallOf = (scene, _options.SmallTextSize, found);
        return found;
    }

    /// <summary>A click on one of the signs; false = there is none.</summary>
    private bool PressMark(Point at, int clicks)
    {
        if (_drag is not null || _options.Compact) return false;
        if (SmallAt(at) is { Shape: > 0 } small)
        {
            Choose(small.Shape, false);
            return true;
        }
        return PressPlaceIcon(at) || PressEffectNumber(at) || PressCommentMark(at, clicks) || PressGuideLine(at);
    }

    private (Rect Box, int Shape, double Size) SmallAt(Point at) => _options.SmallTextMark && CanEdit ? _small.FirstOrDefault(m => m.Box.Contains(at)) : default;

    private Cursor? MarkCursor(Point at)
    {
        // near: about a finger's breadth around the sign
        var near = _options.SmallTextMark && CanEdit ? _small.FirstOrDefault(m => Rect.Inflate(m.Box, 26, 26).Contains(at)).Shape : 0;
        if (near != _nearSmall)
        {
            _nearSmall = near;
            _surface.RedrawTop();
        }
        if (SmallAt(at) is { Shape: > 0 } small)
        {
            _surface.ToolTip = Labels.Format("small.note", Math.Round(small.Size, 1), _options.SmallTextSize);
            return Cursors.Hand;
        }
        if (FollowPlaceIcon(at)) return Cursors.Hand;
        _surface.ToolTip = null;
        return IsOnEffectNumber(at) || IsOnCommentMark(at) ? Cursors.Hand : GuideCursor(at);
    }
}
