using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;
using BetterNotepad.Slides.Wpf.View.Input;
using BetterNotepad.Slides.Wpf.View.Objects;

namespace BetterNotepad.Slides.Wpf.View;

// Handles of selected objects, what they stick to, arrow keys, drawing new ones.
public sealed partial class SlidesView
{
    private const double PointsPerCm = 72 / 2.54;

    private DrawTool? _tool;
    private bool _toolStays;
    private (int Shape, int Site)? _nearSite;
    private int _sitesOf;

    // what drags show, painted by PaintTop
    internal Snap Snapped { get; set; } = Snap.None;
    internal Rect? Marquee { get; set; }
    /// <summary>How far the selected shapes are carried from their place while they are dragged.</summary>
    internal Vector Carried { get; set; }
    /// <summary>The frames of shapes that are being turned.</summary>
    internal Dictionary<int, ShapeFrame>? Turned { get; set; }
    internal (DrawTool Tool, Rect Box, Point From, Point To)? Drawn { get; set; }
    /// <summary>A small label at the pointer: "8.2 × 5.1 cm", "15°".</summary>
    internal (string Text, Point At)? Tip { get; set; }

    /// <summary>For drags: editing is possible; says so when it is not.</summary>
    internal bool MayEdit => Writable();

    internal string SizeText(double width, double height) => string.Format(Labels.Culture, "{0:0.0#} × {1:0.0#} cm", width / PointsPerCm, height / PointsPerCm);

    internal string LengthText(double length) => string.Format(Labels.Culture, "{0:0.0#} cm", length / PointsPerCm);

    // ───────────── for the drags ─────────────

    /// <summary>The selected shapes that may be moved, with their frames.</summary>
    internal Dictionary<int, ShapeFrame> MovableFrames()
    {
        var frames = new Dictionary<int, ShapeFrame>();
        foreach (var s in SelectedShapes)
            if (!s.Locks.HasFlag(ShapeLocks.Move) && FrameOf(s.Id) is { } f) frames[s.Id] = f;
        return frames;
    }

    /// <summary>Something else changes with the moved shapes: a group around them, a connector that sticks to them.</summary>
    internal bool NeedsExactMoves(IEnumerable<int> moved)
    {
        if (Front is not { } page) return true;
        var ids = moved.ToHashSet();
        return ids.Any(id => page.GroupsAround(id).Count > 0) || page.AllShapes().OfType<ConnectorShape>().Any(c => c.Start is { } a && ids.Contains(a.Shape) != ids.Contains(c.Id) || c.End is { } b && ids.Contains(b.Shape) != ids.Contains(c.Id));
    }

    internal bool KeepsProportions(int shape) => Front?.Find(shape) is { } s && (s is PictureShape or DiagramShape or OleShape || s.Locks.HasFlag(ShapeLocks.Aspect));

    /// <summary>What a dragged shape can stick to: everything on the slide except what is dragged with it.</summary>
    internal SmartGuides GuidesWithout(IEnumerable<int> moved)
    {
        var ids = moved.ToHashSet();
        var size = _surface.Geometry.Page;
        List<Rect> others = [];
        if (_scene is { } scene && Front is { } page)
        {
            // members of the same group line up with each other
            var around = ids.Select(page.GroupsAround).FirstOrDefault(static g => g.Count > 0)?[^1];
            var list = around is not null && scene.Find(around.Id) is { } g ? g.Children : scene.Shapes;
            others = [.. list.Where(s => !ids.Contains(s.Shape.Id) && s.Shape is not ConnectorShape).Select(ShapeHits.BoxOf).Where(static r => r is { Width: > 2, Height: > 2 })];
        }
        return new SmartGuides(size, others) { Smart = _options.SmartGuides, Grid = _options.SnapToGrid ? _options.GridSpacing : 0, Guides = _options.Guides ? _guideLines : [] };
    }

    /// <summary>The adjust values of a ready-made shape; null for others.</summary>
    internal (string Preset, IReadOnlyDictionary<string, double> Adjusts)? AdjustsOf(int shape)
    {
        if (_wanted is not { } w || w.Page.Find(shape) is not { } s || s is not (AutoShape or ConnectorShape or PictureShape) || s.Locks.HasFlag(ShapeLocks.Adjust)) return null;
        var l = PageResolver.Of(w.Presentation, w.Page).LookOf(s);
        return l.Preset is { } p ? (p, l.Adjusts) : null;
    }

    /// <summary>The connection point of a shape near a place; the points of the shape under the pointer light up.</summary>
    internal (Glue Glue, Point At)? SiteNear(Point page, int except)
    {
        _sitesOf = 0;
        _nearSite = null;
        if (_scene is not { } scene || _wanted is not { } w) return null;
        var reach = 12 / _surface.Geometry.Scale;
        (Glue, Point)? best = null;
        var least = reach;
        for (var i = scene.Shapes.Count - 1; i >= 0; i--)
        {
            var piece = scene.Shapes[i];
            if (piece.Shape.Id == except || !Rect.Inflate(ShapeHits.BoxOf(piece), reach, reach).Contains(page)) continue;
            var sites = SitesOf(piece);
            if (sites.Count == 0) continue;
            if (_sitesOf == 0) _sitesOf = piece.Shape.Id;
            for (var k = 0; k < sites.Count; k++)
            {
                var away = (sites[k] - page).Length;
                if (away >= least) continue;
                least = away;
                best = (new Glue(piece.Shape.Id, k), sites[k]);
                _sitesOf = piece.Shape.Id;
                _nearSite = (piece.Shape.Id, k);
            }
        }
        return best;
    }

    private List<Point> SitesOf(IShapePiece piece)
    {
        if (piece.Shape is not (AutoShape or PictureShape or ChartShape or TableShape or DiagramShape or OleShape) || _wanted is not { } w) return [];
        IReadOnlyList<ShapeSite> sites;
        if (piece.Shape is AutoShape or PictureShape)
        {
            var l = PageResolver.Of(w.Presentation, w.Page).LookOf(piece.Shape);
            sites = ShapeSites.Of(l.Geometry, l.Preset, piece.Width, piece.Height, l.Adjusts);
        }
        else sites = ShapeSites.Of("rect", piece.Width, piece.Height);
        return [.. sites.Select(s => piece.ToPage.Transform(new Point(s.X, s.Y)))];
    }

    internal void HideSites() => (_sitesOf, _nearSite) = (0, null);

    // ───────────── handles ─────────────

    private static bool IsLine(Shape? s) => s is ConnectorShape;

    /// <summary>Handles belong to every selected shape; what is locked has none.</summary>
    private bool PressHandle(Point at, ModifierKeys mods)
    {
        if (!CanEdit || _crop is not null) return false;
        foreach (var id in SelectedIds)
        {
            if (FrameOf(id) is not { } f || Front?.Find(id) is not { } s) continue;
            if (IsLine(s))
            {
                if (EndUnder(f, at) is not { } end || s.Locks.HasFlag(ShapeLocks.Resize)) continue;
                Begin(new LineEndDrag(this, at, id, end));
                return true;
            }
            if (SelectedIds.Count == 1 && AdjustUnder(id, f, at) is >= 0 and var adjust)
            {
                Begin(new AdjustDrag(this, at, id, adjust));
                return true;
            }
            var h = Handles.At(at, _surface.Geometry.ToView(f.Box), f.Angle, CanTurn(s));
            if (h == Handle.None || h != Handle.Rotate && s.Locks.HasFlag(ShapeLocks.Resize)) continue;
            if (h == Handle.Rotate) Begin(new TurnDrag(this, at, id));
            else Begin(new SizeDrag(this, at, id, h));
            return true;
        }
        return false;
    }

    private static bool CanTurn(Shape s) => s is not (TableShape or ChartShape or OleShape or DiagramShape or UnknownShape) && !s.Locks.HasFlag(ShapeLocks.Rotate);

    /// <summary>The start (false) or end (true) of a line under the pointer.</summary>
    private bool? EndUnder(ShapeFrame f, Point at)
    {
        var g = _surface.Geometry;
        Point a = g.ToView(f.ToPage.Transform(new Point(0, 0))), b = g.ToView(f.ToPage.Transform(new Point(f.Width, f.Height)));
        const double near = 9;
        double da = (a - at).Length, db = (b - at).Length;
        return Math.Min(da, db) > near ? null : db <= da;
    }

    private int AdjustUnder(int id, ShapeFrame f, Point at)
    {
        if (AdjustsOf(id) is not { } look) return -1;
        var handles = ShapeHandles.Of(look.Preset, f.Width, f.Height, look.Adjusts);
        for (var i = 0; i < handles.Count; i++)
            if ((_surface.Geometry.ToView(f.ToPage.Transform(new Point(handles[i].X, handles[i].Y))) - at).Length <= 7) return i;
        return -1;
    }

    // ───────────── cursor ─────────────

    private void ForgetHover()
    {
        if (_drag is not null) return;
        _surface.ToolTip = null;
        if (_sitesOf == 0) return;
        HideSites();
        _surface.RedrawTop();
    }

    /// <summary>The pointer moves without a button.</summary>
    internal void Hover(Point at) => UpdateCursor(at);

    private void UpdateCursor(Point at)
    {
        if (_drag is not null) return;
        if (_scene is not { } scene || !new Rect(_surface.RenderSize).Contains(at))
        {
            ForgetHover();
            return;
        }
        _surface.Cursor = CursorAt(scene, at);
    }

    private Cursor CursorAt(ISlideScene scene, Point at)
    {
        var page = _surface.Geometry.ToPage(at);
        if (_tool is { } tool)
        {
            // where a line may begin
            if (tool.IsLine)
            {
                SiteNear(page, 0);
                _surface.RedrawTop();
            }
            return Cursors.Cross;
        }
        if (_crop?.CursorAt(at) is { } cropping) return cropping;
        if (CanEdit)
            foreach (var id in SelectedIds)
            {
                if (FrameOf(id) is not { } f || Front?.Find(id) is not { } s) continue;
                if (IsLine(s))
                {
                    if (EndUnder(f, at) is not null) return Cursors.Cross;
                    continue;
                }
                if (SelectedIds.Count == 1 && AdjustUnder(id, f, at) >= 0) return Cursors.Hand;
                var h = Handles.At(at, _surface.Geometry.ToView(f.Box), f.Angle, CanTurn(s));
                if (h == Handle.Rotate || h != Handle.None && !s.Locks.HasFlag(ShapeLocks.Resize)) return Handles.CursorOf(h, f.Angle);
            }
        if (MarkCursor(at) is { } mark) return mark;
        var hits = ShapeHits.At(scene, page, 4 / _surface.Geometry.Scale);
        if (hits.Count == 0) return Cursors.Arrow;
        var hit = hits[0];
        if (_painter is not null) return Cursors.Pen;
        if (Keyboard.Modifiers.HasFlag(ModifierKeys.Control) && LinkUnder(hit, page) is not null) return Cursors.Hand;
        if (TableCursor(hit) is { } border) return border;
        var closed = hit.Top.Shape is GroupShape && !SelectedIds.Contains(hit.Id) && !SelectedIds.Any(s => Front!.GroupsAround(s).Any(g => g.Id == hit.Id));
        return !closed && IsOnText(hit) ? Cursors.IBeam : CanEdit ? Cursors.SizeAll : Cursors.Arrow;
    }

    // ───────────── arrow keys ─────────────

    /// <summary>A small step (1 pt), with the grid on one line of it; with Ctrl a fifth of a point. Steps in a row are one undo step.</summary>
    private void Nudge(Key key, bool fine)
    {
        var step = fine ? 0.2 : _options.SnapToGrid ? _options.GridSpacing : 1;
        var (x, y) = Direction(key);
        Edit(() => Editor.MoveShapes(ShapeFrame.Emu(x * step), ShapeFrame.Emu(y * step), joins: true));
    }

    /// <summary>Shift and arrows: → wider, ← narrower, ↑ higher, ↓ lower, around the middle; a tenth at a time, with Ctrl a hundredth.</summary>
    private void Grow(Key key, bool fine)
    {
        var by = (fine ? 0.01 : 0.1) * (key is Key.Right or Key.Up ? 1 : -1);
        var wide = key is Key.Left or Key.Right;
        var boxes = MovableFrames().Where(static f => f.Value is { Width: > 0, Height: > 0 }).ToDictionary(static f => f.Key, f =>
        {
            var keep = KeepsProportions(f.Key);
            return f.Value.WithSize(f.Value.Width * (wide || keep ? 1 + by : 1), f.Value.Height * (!wide || keep ? 1 + by : 1), 0, 0, true).ToBox();
        });
        if (boxes.Count > 0) Edit(() => Editor.SetBoxes(boxes));
    }

    private static (int X, int Y) Direction(Key key) => key switch { Key.Left => (-1, 0), Key.Right => (1, 0), Key.Up => (0, -1), _ => (0, 1) };

    // ───────────── drawing new shapes ─────────────

    /// <summary>The pointer draws now: a cross, until something is drawn or Esc is pressed.</summary>
    internal void StartTool(DrawTool tool, bool stays = false)
    {
        if (!Writable()) return;
        EndTool();
        _tool = tool;
        _toolStays = stays;
        _surface.Cursor = Cursors.Cross;
        RaiseState();
    }

    internal DrawTool? Tool => _tool;

    /// <summary>Puts away what the pointer holds: a shape to draw, the painter, the crop frame. False = it was empty.</summary>
    private bool EndTool()
    {
        if (_tool is null && _painter is null && _crop is null && _effectPainter is null) return false;
        _tool = null;
        (_painter, _painterStays) = (null, false);
        (_effectPainter, _effectPainterStays) = (null, false);
        HideSites();
        FinishCrop(true);
        _surface.Cursor = Cursors.Arrow;
        _surface.RedrawTop();
        RaiseState();
        return true;
    }

    /// <summary>A press while the pointer holds something; false = it holds nothing.</summary>
    private bool PressTool(Point at, ModifierKeys mods)
    {
        if (_tool is { } tool)
        {
            Begin(new DrawDrag(this, at, tool, mods.HasFlag(ModifierKeys.Alt)));
            return true;
        }
        if (_crop is { } crop)
        {
            if (crop.Press(at) is { } drag)
            {
                Begin(drag);
                return true;
            }
            FinishCrop(true);
        }
        return _painter is not null && PaintFormatAt(at) || _effectPainter is not null && PaintEffectsAt(at);
    }

    /// <summary>What was drawn becomes a shape.</summary>
    /// <param name="to">Null = a mere click: the usual size.</param>
    internal void InsertDrawn(DrawTool tool, Point from, Point? to, Rect box, Glue? start, Glue? end)
    {
        if (!_toolStays) _tool = null;
        var size = _surface.Geometry.Page;
        var kind = tool.Kind;
        if (tool.IsLine)
        {
            var other = to ?? from + new Vector(72, 72);
            var line = new LineSpec { Start = kind.Head ? new ArrowHead(ArrowKind.Triangle, 1, 1) : null, End = kind.Tail ? new ArrowHead(ArrowKind.Triangle, 1, 1) : null };
            Edit(() => Editor.AddConnector(kind.Preset, (ShapeFrame.Emu(from.X), ShapeFrame.Emu(from.Y)), (ShapeFrame.Emu(other.X), ShapeFrame.Emu(other.Y)), start, end, line));
        }
        else if (tool.Placeholder is { } placeholder)
        {
            var r = to is null || box.Width < 8 || box.Height < 8 ? new Rect(from.X, from.Y, size.Width / 3, size.Height / 3) : box;
            Edit(() => Editor.AddPlaceholder(placeholder, BoxOf(r)));
        }
        else if (kind.IsTextBox)
        {
            // a click: one line that grows with what is typed; drawn: as wide as it was drawn, only the height grows
            var clicked = to is null || box.Width < 8;
            Edit(() => Editor.AddTextBox(BoxOf(clicked ? new Rect(from.X, from.Y - 14, 0, 0) : new Rect(box.X, box.Y, box.Width, 0))));
            _surface.Focus();
        }
        else
        {
            var r = to is null || box.Width < 3 && box.Height < 3 ? new Rect(from.X, from.Y, 72, 72) : box;
            Edit(() =>
            {
                Editor.Group(SlideEditKind.Insert, () =>
                {
                    Editor.AddShape(kind.Preset, BoxOf(r));
                    if (kind.Jump is { } jump && PresentationEditor.Has(nameof(Editor.SetLink))) Editor.SetLink(new LinkSpec { Jump = jump });
                });
            });
        }
        if (_tool is null) _surface.Cursor = Cursors.Arrow;
        RaiseState();
    }

    internal static ShapeBox BoxOf(Rect r) => new(ShapeFrame.Emu(r.X), ShapeFrame.Emu(r.Y), ShapeFrame.Emu(r.Width), ShapeFrame.Emu(r.Height));

    /// <summary>Starts drawing a shape of the gallery.</summary>
    private void DrawShape(string name) => StartTool(new DrawTool(SlidesShapes.Of(name)));
}
