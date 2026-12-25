using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Sheet.Wpf.Drawing;
using BetterNotepad.Sheet.Wpf.Geometry;

namespace BetterNotepad.Sheet.Wpf.View;

/// <summary>Which part of a drawing the mouse holds.</summary>
internal enum ObjectGrip : byte { None, Body, TopLeft, Top, TopRight, Right, BottomRight, Bottom, BottomLeft, Left, Rotate }

/// <summary>Pictures, shapes and charts over the cells: placed by their anchors, drawn once and then only moved.</summary>
internal sealed partial class SheetSurface
{
    private sealed class ObjectVisual : DrawingVisual
    {
        public SheetDrawing Item = null!;
        public IPiece? Piece;
        public Size Size;
        /// <summary>The dark paper its colors were changed for; null = drawn as in the file.</summary>
        public SheetInk? Paper;
    }

    /// <summary>What was made from a drawing, by its size in points.</summary>
    private readonly Dictionary<SheetDrawing, (Size Size, IPiece? Piece)> _pieces = new(ReferenceEqualityComparer.Instance);
    private readonly HashSet<SheetDrawing> _making = new(ReferenceEqualityComparer.Instance);
    private bool _objectsDirty = true;
    private SheetDrawing? _selectedObject;
    private ObjectFrame? _objectPreview;
    private CropState? _crop;

    /// <summary>Makes pictures, shapes and charts drawable; without one they are outlined boxes.</summary>
    public IDrawingFactory? DrawingFactory
    {
        get;
        set
        {
            if (ReferenceEquals(field, value)) return;
            field = value;
            ReleaseObjects(); // what another factory made is not kept
            InvalidateArrange();
        }
    }

    /// <summary>Draw everything at once instead of in the background (printing, tests).</summary>
    public bool WaitsForObjects { get; set; }

    public SheetDrawing? SelectedObject
    {
        get => _selectedObject;
        set
        {
            if (ReferenceEquals(_selectedObject, value)) return;
            _selectedObject = value;
            ObjectSelected?.Invoke(value);
            _objectPreview = null;
            _crop = null;
            InvalidateOver();
            InvalidateHeadings();
        }
    }

    /// <summary>Another drawing is selected, none, or a new version of the same one.</summary>
    public event Action<SheetDrawing?>? ObjectSelected;

    /// <summary>Where the selected drawing would be if the mouse were let go now, in sheet pixels.</summary>
    public ObjectFrame? ObjectPreview
    {
        get => _objectPreview;
        set
        {
            _objectPreview = value;
            InvalidateOver();
        }
    }

    public void InvalidateObjects()
    {
        _objectsDirty = true;
        InvalidateArrange();
    }

    /// <summary>Cells changed that charts may show: they are made again, and the old ones stay until then.</summary>
    public void RefreshCharts()
    {
        var any = false;
        foreach (var (d, made) in _pieces.ToArray())
        {
            if (d.Kind is not (DrawingKind.Chart or DrawingKind.Group)) continue;
            _pieces[d] = (default, made.Piece);
            any = true;
        }
        if (any) InvalidateArrange();
    }

    private void ReleaseObjects()
    {
        foreach (var p in _panes) p.Objects.Children.Clear();
        _pieces.Clear();
        _objectsDirty = true;
    }

    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<SheetDrawing, ObjectState> States = [];

    /// <summary>Turning, crop, locks of a drawing as its XML says.</summary>
    public static ObjectState StateOf(SheetDrawing d) => States.GetValue(d, static d => d.Element is { } e ? ObjectEditor.StateOf(e) : new ObjectState());

    /// <summary>A drawing upright, with its angle.</summary>
    public ObjectFrame FrameOf(SheetDrawing d)
    {
        var place = PlaceOf(d.Anchor);
        var state = StateOf(d);
        if (d.Kind is DrawingKind.Chart or DrawingKind.Other or DrawingKind.Slicer or DrawingKind.Timeline || state.Rotation == 0) return new ObjectFrame(place, 0);
        return new ObjectFrame(state.LiesIn(place.Width / Scale, place.Height / Scale) ? ObjectFrame.OnItsSide(place) : place, state.Rotation);
    }

    /// <summary>Set while a picture is cropped.</summary>
    public CropState? Crop
    {
        get => _crop;
        set
        {
            _crop = value;
            InvalidateOver();
        }
    }

    /// <summary>The place of a drawing on the sheet in device pixels, counted from the first row and column.</summary>
    public Rect PlaceOf(DrawingAnchor a)
    {
        double Px(long emu) => emu / Units.EmuPerPixel * Scale;
        if (_content?.IsChart == true)
        {
            // as large as the view allows, in its own proportions
            double cw = Math.Max(1, Px(a.Width)), ch = Math.Max(1, Px(a.Height)), edge = 16 * _ppd, k = Math.Max(0.05, Math.Min((Layout.Width - 2 * edge) / cw, (Layout.Height - 2 * edge) / ch));
            return new Rect(Math.Round((Layout.Width - cw * k) / 2), Math.Round((Layout.Height - ch * k) / 2), Math.Round(cw * k), Math.Round(ch * k));
        }
        return ObjectPlace.Of(a, Layout.Rows, Layout.Columns, Scale);
    }

    /// <summary>The anchor for a place on the sheet, in the same kind as before.</summary>
    public DrawingAnchor AnchorAt(DrawingAnchor old, Rect place)
    {
        long Emu(double px) => (long)Math.Round(px / Scale * Units.EmuPerPixel);
        AnchorPoint Point(double x, double y)
        {
            int c = Layout.Columns.IndexAt((long)Math.Max(0, x)), r = Layout.Rows.IndexAt((long)Math.Max(0, y));
            return new AnchorPoint(c, Emu(Math.Max(0, x) - Layout.Columns.Offset(c)), r, Emu(Math.Max(0, y) - Layout.Rows.Offset(r)));
        }
        long w = Emu(place.Width), h = Emu(place.Height);
        if (old.Kind == AnchorKind.Absolute) return old with { From = new AnchorPoint(0, Emu(place.X), 0, Emu(place.Y)), Width = w, Height = h };
        return old with { From = Point(place.X, place.Y), To = old.Kind == AnchorKind.TwoCell ? Point(place.Right, place.Bottom) : old.To, Width = w, Height = h };
    }

    private void DrawObjects()
    {
        var items = _content!.Sheet.Drawings;
        if (items.Count == 0)
        {
            if (_objectsDirty) foreach (var p in _panes) p.Objects.Children.Clear();
            _objectsDirty = false;
            return;
        }
        foreach (var p in _panes)
        {
            if (_objectsDirty) p.Objects.Children.Clear();
            var view = new Rect(p.Columns.Scroll, p.Rows.Scroll, p.Columns.Length, p.Rows.Length);
            var at = 0;
            foreach (var d in items)
            {
                if (d.Hidden) continue;
                var place = PlaceOf(d.Anchor);
                if (place.Width <= 0 || place.Height <= 0 || !place.IntersectsWith(view)) continue;
                // the visuals follow the order of the drawings: later ones lie on top
                var v = at < p.Objects.Children.Count && p.Objects.Children[at] is ObjectVisual o && ReferenceEquals(o.Item, d) ? o : null;
                if (v is null)
                {
                    for (var i = at; i < p.Objects.Children.Count; i++)
                        if (ReferenceEquals(((ObjectVisual)p.Objects.Children[i]).Item, d))
                        {
                            v = (ObjectVisual)p.Objects.Children[i];
                            p.Objects.Children.RemoveAt(i);
                            break;
                        }
                    v ??= new ObjectVisual { Item = d };
                    p.Objects.Children.Insert(at, v);
                }
                at++;
                Paint(v, place.Size, _paper.IsDark && !IsOverObject(items, d, place) ? _paper : null);
                v.Offset = new Vector(MirrorX(p.Columns.ToScreen((long)place.X), place.Width), p.Rows.ToScreen((long)place.Y));
            }
            while (p.Objects.Children.Count > at) p.Objects.Children.RemoveAt(at);
        }
        _objectsDirty = false;
    }

    /// <summary>Whether the middle of an object lies over a picture or a filled shape: its text was made for that then, not for the paper.</summary>
    private bool IsOverObject(IReadOnlyList<SheetDrawing> items, SheetDrawing d, Rect place)
    {
        var at = new Point(place.X + place.Width / 2, place.Y + place.Height / 2);
        foreach (var below in items)
        {
            if (ReferenceEquals(below, d)) return false;
            if (below.Hidden || PlaceOf(below.Anchor) is not { Width: > 0, Height: > 0 } box || !box.Contains(at) || PieceOf(below, box.Size) is not { } piece) continue;
            if (DarkPaper.IsGround(piece, new Point((at.X - box.X) / box.Width * piece.Width, (at.Y - box.Y) / box.Height * piece.Height))) return true;
        }
        return false;
    }

    private void Paint(ObjectVisual v, Size size, SheetInk? paper)
    {
        var piece = PieceOf(v.Item, size);
        if (ReferenceEquals(piece, v.Piece) && size == v.Size && ReferenceEquals(paper, v.Paper) && v.Drawing is not null) return;
        v.Piece = piece;
        v.Paper = paper;
        v.Size = size;
        // its pictures come a moment later: drawn again then
        var listens = false;
        Listen();
        using var dc = v.RenderOpen();
        if (piece is null)
        {
            // on its way (or no one can draw it): a quiet box of the right size
            dc.DrawRectangle(Ink.Brush(Office.Drawing.Rgba.From(0x18, 0x80, 0x80, 0x80)), Theme.Pen(Theme.LineStrong, 1),
                new Rect(0.5, 0.5, Math.Max(0, size.Width - 1), Math.Max(0, size.Height - 1)));
            return;
        }
        // a piece made for another size (being resized) is stretched until the new one is there
        dc.PushTransform(Frozen(new ScaleTransform(size.Width / Math.Max(0.1, piece.Width), size.Height / Math.Max(0.1, piece.Height))));
        if (paper is null) piece.Draw(dc);
        else DarkPaper.Draw(piece, dc, Ink.ToColor(paper.Paper), c => Ink.ToColor(paper.Map(Ink.ToRgba(c))));
        dc.Pop();
        Listen(); // a picture that was in memory a moment ago may have to be decoded again

        void Listen()
        {
            if (listens || piece is not ILoadingPiece { IsLoading: true } loading) return;
            listens = true;
            loading.Ready += Again;

            void Again()
            {
                loading.Ready -= Again;
                v.Piece = null;
                InvalidateArrange();
            }
        }
    }

    /// <summary>Makes slicers and timelines, whose looks change with every click.</summary>
    public Func<SheetDrawing, Size, IPiece?>? SlicerPieces { get; set; }

    /// <summary>The field buttons around a pivot chart.</summary>
    public Func<SheetDrawing, Pivoting.ChartStrips?>? ChartStrips { get; set; }

    private IPiece? PieceOf(SheetDrawing d, Size pixels)
    {
        var points = PointsOf(pixels);
        if (Pivoting.SlicerArt.Is(d)) return SlicerPieces?.Invoke(d, points);
        return d.Kind == DrawingKind.Chart && ChartStrips?.Invoke(d) is { } strips ? strips.Around(MadePiece(d, strips.Inside(points)), points) : MadePiece(d, points);
    }

    private IPiece? MadePiece(SheetDrawing d, Size points)
    {
        if (IsWritten(d)) return WrittenPiece(_written!, points);
        if (_pieces.TryGetValue(d, out var known) && known.Size == points) return known.Piece;
        if (DrawingFactory is not { } factory || d.Element is not { } element) return null;
        // new drawings have no part of their own yet; their relationships live beside the sheet
        var scope = ScopeOf(d);
        if (WaitsForObjects)
        {
            var made = Make();
            _pieces[d] = (points, made);
            return made;
        }
        if (_making.Add(d))
        {
            var content = _content;
            Task.Run(Make).ContinueWith(t =>
            {
                _making.Remove(d);
                // left and shown again meanwhile: the sheet waits for it all the same, and asks once more
                if (ReferenceEquals(content, _content)) _pieces[d] = (points, t.Result);
                InvalidateArrange();
            }, TaskScheduler.FromCurrentSynchronizationContext());
        }
        return known.Piece ?? StandIn(d);

        IPiece? Make() => SheetSurface.Make(factory, element, points, scope);
    }

    /// <summary>On a mirrored sheet objects are not mirrored: seen from the sheet they turn the other way.</summary>
    public ObjectFrame Seen(ObjectFrame f) => Mirrored ? f with { Angle = -f.Angle } : f;

    /// <summary>Seen from the sheet: a point of the surface with the scrolling of its pane.</summary>
    public Point OnSheet(Point p)
    {
        Track rows = Layout.RowTrackAt(p.Y), columns = Layout.ColumnTrackAt(p.X);
        return new Point(p.X - columns.Start + columns.Scroll, p.Y - rows.Start + rows.Scroll);
    }

    /// <summary>The topmost drawing under a point (pixels), and which part of it.</summary>
    public (SheetDrawing? Item, ObjectGrip Grip) ObjectAt(Point p)
    {
        if (_content is null || p.X < Layout.HeadingWidth || p.Y < Layout.HeadingHeight) return default;
        var at = OnSheet(p);
        if (_crop is { } crop)
        {
            var grab = GripAt(crop.Cut, Seen(crop.Frame).Inside(at), null);
            return grab == ObjectGrip.None ? default : (crop.Item, grab);
        }
        if (_selectedObject is { } s && Seen(FrameOf(s)) is var f &&
            GripAt(f.Box, f.Inside(at), !CanTurn(s) ? null : HandleHangs(f) ? f.Box.Bottom + Stalk : f.Box.Y - Stalk) is var grip)
        {
            if (grip != ObjectGrip.None) return (s, grip);
            // inside a text box is text: its edge, to be moved by, is as wide outside as inside
            if (s.Kind == DrawingKind.Shape && Rect.Inflate(f.Box, 4 * _ppd, 4 * _ppd).Contains(f.Inside(at))) return (s, ObjectGrip.Body);
        }
        var items = _content.Sheet.Drawings;
        for (var i = items.Count - 1; i >= 0; i--)
            if (!items[i].Hidden && Seen(FrameOf(items[i])) is var o && o.Box.Contains(o.Inside(at))) return (items[i], ObjectGrip.Body);
        return default;
    }

    public bool CanTurn(SheetDrawing d) => d.Kind is not (DrawingKind.Chart or DrawingKind.Other or DrawingKind.Slicer or DrawingKind.Timeline) && _content?.IsChart != true;

    /// <summary>How far the round handle for turning stands off its object.</summary>
    private double Stalk => Math.Round(24 * _ppd);

    /// <summary>At the upper edge of the sheet there is no room over an object: the handle hangs below it.</summary>
    public bool HandleHangs(ObjectFrame f)
    {
        var top = new RotateTransform(f.Angle, f.Center.X, f.Center.Y).Transform(new Point(f.Center.X, f.Box.Y - Stalk));
        return top.X < 0 || top.Y < 0;
    }

    /// <param name="handle">Where the round handle is, null = there is none.</param>
    private ObjectGrip GripAt(Rect r, Point p, double? handle)
    {
        var g = 6 * _ppd;
        if (handle is { } y && Math.Abs(p.X - (r.X + r.Width / 2)) <= g + 2 && Math.Abs(p.Y - y) <= g + 2) return ObjectGrip.Rotate;
        if (!Rect.Inflate(r, g, g).Contains(p)) return ObjectGrip.None;
        bool left = Math.Abs(p.X - r.Left) <= g, right = Math.Abs(p.X - r.Right) <= g, top = Math.Abs(p.Y - r.Top) <= g, bottom = Math.Abs(p.Y - r.Bottom) <= g;
        bool midX = Math.Abs(p.X - (r.Left + r.Width / 2)) <= g, midY = Math.Abs(p.Y - (r.Top + r.Height / 2)) <= g;
        if (top && left) return ObjectGrip.TopLeft;
        if (top && right) return ObjectGrip.TopRight;
        if (bottom && left) return ObjectGrip.BottomLeft;
        if (bottom && right) return ObjectGrip.BottomRight;
        if (top && midX) return ObjectGrip.Top;
        if (bottom && midX) return ObjectGrip.Bottom;
        if (left && midY) return ObjectGrip.Left;
        if (right && midY) return ObjectGrip.Right;
        return r.Contains(p) ? ObjectGrip.Body : ObjectGrip.None;
    }

    private void DrawObjectHandles(DrawingContext dc, Pane p)
    {
        if (_selectedObject is not { } s) return;
        if (_crop is { } crop)
        {
            DrawCrop(dc, p, crop);
            return;
        }
        var ink = Theme;
        var frame = _objectPreview ?? FrameOf(s);
        var r = OnScreen(p, frame.Box);
        var line = Math.Max(1, Math.Round(_ppd));
        if (frame.Angle != 0) dc.PushTransform(Frozen(new RotateTransform(frame.Angle, r.X + r.Width / 2, r.Y + r.Height / 2)));
        // on a dark or colored ground the line has an edge in the color of the paper
        var around = new Rect(r.X - line / 2, r.Y - line / 2, r.Width + line, r.Height + line);
        dc.DrawRectangle(null, ink.Pen(_paper.PaperBrush, 3 * line), around);
        dc.DrawRectangle(_objectPreview is null ? null : ink.Fill, ink.Pen(ink.Mark, line), around);
        if (_objectPreview is null)
        {
            var pen = ink.Pen(ink.Mark, 1.5 * _ppd);
            if (CanTurn(s) && ShowsHandle)
            {
                var hangs = HandleHangs(Seen(frame));
                var at = new Point(r.X + r.Width / 2, hangs ? r.Bottom + Stalk : r.Y - Stalk);
                dc.DrawLine(ink.Pen(ink.Mark, line), new Point(at.X, at.Y + (hangs ? -5 : 5) * _ppd), new Point(at.X, hangs ? r.Bottom : r.Y));
                dc.DrawEllipse(Brushes.White, pen, at, 5 * _ppd, 5 * _ppd);
                dc.DrawEllipse(ink.Mark, null, at, 1.8 * _ppd, 1.8 * _ppd);
            }
            foreach (var fx in new[] { 0, 0.5, 1 })
                foreach (var fy in new[] { 0, 0.5, 1 })
                    if (fx != 0.5 || fy != 0.5) dc.DrawEllipse(Brushes.White, pen, new Point(r.X + r.Width * fx, r.Y + r.Height * fy), 4 * _ppd, 4 * _ppd);
        }
        if (frame.Angle != 0) dc.Pop();
    }

    /// <summary>A place on the sheet as it is on the surface now, in pixels (mirrored back like all of them).</summary>
    public Rect OnView(Rect r)
    {
        var p = _panes[^1];
        return new Rect(p.Columns.ToScreen((long)Math.Round(r.X)), p.Rows.ToScreen((long)Math.Round(r.Y)), r.Width, r.Height);
    }

    private Rect OnScreen(Pane p, Rect r) => Mirror(new Rect(p.Columns.ToScreen((long)Math.Round(r.X)), p.Rows.ToScreen((long)Math.Round(r.Y)), r.Width, r.Height));

    /// <summary>The whole picture dimmed, the part that stays clear, with thirds that help to place what matters.</summary>
    private void DrawCrop(DrawingContext dc, Pane p, CropState c)
    {
        var ink = Theme;
        Rect frame = OnScreen(p, c.Frame.Box), whole = OnScreen(p, c.Whole), cut = OnScreen(p, c.Cut);
        if (c.Frame.Angle != 0) dc.PushTransform(Frozen(new RotateTransform(c.Frame.Angle, frame.X + frame.Width / 2, frame.Y + frame.Height / 2)));
        dc.DrawRectangle(_paper.PaperBrush, null, whole);
        if (c.Picture is { } piece)
        {
            dc.PushOpacity(0.38);
            Picture();
            dc.Pop();
            dc.PushClip(Frozen(new RectangleGeometry(cut)));
            Picture();
            dc.Pop();

            void Picture()
            {
                dc.PushTransform(Frozen(new MatrixTransform(whole.Width / Math.Max(0.1, piece.Width), 0, 0, whole.Height / Math.Max(0.1, piece.Height), whole.X, whole.Y)));
                piece.Draw(dc);
                dc.Pop();
            }
        }
        var thin = new Pen(Ink.Brush(Office.Drawing.Rgba.From(0x70, 0xFF, 0xFF, 0xFF)), Math.Max(1, Math.Round(_ppd)));
        for (var i = 1; i < 3; i++)
        {
            dc.DrawLine(thin, new Point(cut.X + cut.Width * i / 3, cut.Y), new Point(cut.X + cut.Width * i / 3, cut.Bottom));
            dc.DrawLine(thin, new Point(cut.X, cut.Y + cut.Height * i / 3), new Point(cut.Right, cut.Y + cut.Height * i / 3));
        }
        dc.DrawRectangle(null, ink.Pen(_paper.PaperBrush, 3.5 * _ppd), cut);
        dc.DrawRectangle(null, ink.Pen(ink.Mark, 1.5 * _ppd), cut);
        var arm = 13 * _ppd;
        foreach (var thick in new[] { ink.Pen(_paper.PaperBrush, 6 * _ppd), ink.Pen(ink.Mark, 4 * _ppd) })
            foreach (var x in new[] { -1, 0, 1 })
                foreach (var y in new[] { -1, 0, 1 })
                {
                    var at = new Point(cut.X + cut.Width * (x + 1) / 2, cut.Y + cut.Height * (y + 1) / 2);
                    if (x != 0 && y != 0)
                    {
                        dc.DrawLine(thick, at, new Point(at.X - x * arm, at.Y));
                        dc.DrawLine(thick, at, new Point(at.X, at.Y - y * arm));
                    }
                    else if (y != 0 && cut.Width > 4 * arm) dc.DrawLine(thick, new Point(at.X - arm / 2, at.Y), new Point(at.X + arm / 2, at.Y));
                    else if (x != 0 && cut.Height > 4 * arm) dc.DrawLine(thick, new Point(at.X, at.Y - arm / 2), new Point(at.X, at.Y + arm / 2));
                }
        if (c.Frame.Angle != 0) dc.Pop();
    }
}
