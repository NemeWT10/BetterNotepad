using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Wpf.Rendering;

/// <summary>The picture of a picture shape: which part, how it lies in the frame and what is done to its colors.</summary>
/// <param name="Part">Null = there is none to show; <paramref name="Missing"/> says why.</param>
internal sealed record PictureLook(XElem BlipFill, string? Part, PictureEffects Effects, string? Missing);

/// <summary>Text laid out for a shape and the way from its measures to the shape's.</summary>
internal sealed record PlacedText(ITextFlow Flow, Matrix ToShape)
{
    /// <summary>What is drawn instead of the flow when the text is bent into a form.</summary>
    public WarpedText? Warped { get; init; }
}

/// <summary>What a solid piece is made of.</summary>
internal sealed record SolidLook(ShapeOutline Outline, PaintSource Fill, LineLook Line)
{
    /// <summary>Where the line runs when that is not the outline itself: the frame of a picture lies around it.</summary>
    public ShapeOutline? LineOutline { get; init; }

    /// <summary>Relationships of a picture in the line belong to this part.</summary>
    public string LinePart { get; init; } = "";
    public PictureLook? Picture { get; init; }
    public EffectLook Effects { get; init; } = EffectLook.None;
    public ReliefLook? Relief { get; init; }
    public Stage? Stage { get; init; }
    public PlacedText? Text { get; init; }
    /// <summary>The text is not empty.</summary>
    public bool HasWords { get; init; }
    /// <summary>The outline is the plain box: a picture is drawn as an image, not as a filled area.</summary>
    public bool IsPlainBox { get; init; }
    /// <summary>An empty placeholder on the canvas: a dashed frame.</summary>
    public bool IsPrompt { get; init; }
}

/// <summary>A shape, line or picture: fill, line, effects and text.</summary>
internal sealed class SolidPiece : Piece
{
    private static readonly Pen PromptPen = new Pen(Paint.Solid(new Rgba(0xFF8C8C8C)), 0.75) { DashStyle = new DashStyle([4, 3], 0) }.Frozen();

    private readonly SolidLook _look;
    private readonly (Geometry Geometry, OutlinePath Path)[] _paths;
    private readonly (Geometry Geometry, OutlinePath Path)[] _lines;
    private readonly EffectPainter? _effects;
    private readonly PaintSourceReader _brushes;
    private Geometry? _outline;

    public SolidPiece(SceneHost host, Shape shape, PieceKey key, SolidLook look, PaintSourceReader brushes) : base(host, shape, key)
    {
        (_look, _brushes) = (look, brushes);
        _paths = [.. look.Outline.Paths.Select(static p => (p.ToGeometry(corners: true), p))];
        // the frame's own outline is larger by a line's width: half of it goes on every side
        var around = look.Line.Visible && look.LineOutline is not null ? Math.Max(look.Line.Width, 0.25) / 2 : 0;
        _lines = around == 0 ? _paths : [.. look.LineOutline!.Paths.Select(p => p with { Steps = [.. p.Steps.Select(s => s with { X1 = s.X1 - around, Y1 = s.Y1 - around, X2 = s.X2 - around, Y2 = s.Y2 - around, X3 = s.X3 - around, Y3 = s.Y3 - around })] }).Select(static p => (p.ToGeometry(corners: true), p))];
        // words alone throw a shadow; glow, soft edges and a mirror image are for shapes
        var effects = OnlyText ? new EffectLook { Outer = look.Effects.Outer } : look.Effects;
        if (effects.Any || look.Relief is not null) _effects = new EffectPainter(this, effects, look.Relief);
    }

    private Rect Box => new(0, 0, Width, Height);

    private bool HasFill => _look.Fill.Fill is not NoFill || _look.Picture is not null;

    /// <summary>Nothing but letters: effects are theirs then.</summary>
    private bool OnlyText => !HasFill && !_look.Line.Visible && _look.HasWords;

    private bool WordsShow => _look.HasWords && _look.Picture is null && OpacityOf(_look.Fill.Fill) < 1;

    public override bool IsSolid => _look.HasWords || _look.Picture is not null || HasFill || _look.IsPrompt;

    public override ITextFlow? Text => _look.Text?.Flow;

    public override Matrix TextToShape => _look.Text is not { } t ? Matrix.Identity : _look.Stage is { } s ? t.ToShape * s.Face(Key.Size) : t.ToShape;

    public override IEnumerable<(string Part, PictureEffects Effects)> Pictures
    {
        get
        {
            if (_look.Picture is { Part: { } part } p) yield return (part, p.Effects);
            foreach (var used in new[] { _brushes.PictureOf(_look.Fill), _brushes.PictureOf(new PaintSource(_look.Line.Fill, _look.LinePart)) })
                if (used is { } u) yield return u;
        }
    }

    // ───────────── extent ─────────────

    public override Rect PaintedBox => _look.Stage is { } s ? s.Extent(FaceBox, Key.Size) : FaceBox;

    public override Rect BoxIn(Matrix to)
    {
        if (OnlyText || _look.Stage is not null || to.M12 == 0 && to.M21 == 0) return Rect.Transform(PaintedBox, to);
        // round corners do not reach as far as those of the box
        var all = Rect.Empty;
        foreach (var (g, p) in _paths)
            if (p.Shade != PathShade.None && HasFill) all.Union(Turned(g).Bounds);
        if (_look.Line.Visible)
            foreach (var (g, p) in _lines)
                if (p.Stroke) all.Union(Turned(g.GetWidenedPathGeometry(new Pen(Brushes.Black, Math.Max(_look.Line.Width, 0.25)), 0.1, ToleranceType.Absolute)).Bounds);
        return all.IsEmpty ? Rect.Transform(PaintedBox, to) : all;

        Geometry Turned(Geometry g)
        {
            var t = g.Clone();
            t.Transform = new MatrixTransform((g.Transform?.Value ?? Matrix.Identity) * to);
            return t;
        }
    }

    public override Rect FaceBox
    {
        get
        {
            if (OnlyText) return TextBox();
            var all = Rect.Empty;
            var pen = _look.Line.Visible ? new Pen(Brushes.Black, Math.Max(_look.Line.Width, 0.25)) { LineJoin = PenLineJoin.Round }.Frozen() : null;
            foreach (var (g, p) in _paths)
                if (p.Shade != PathShade.None && HasFill) all.Union(g.Bounds);
            foreach (var (g, p) in _lines)
                if (p.Stroke && pen is not null) all.Union(g.GetRenderBounds(pen));
            return all.IsEmpty ? Box : all;
        }
    }

    private Rect TextBox()
    {
        if (_look.Text is not { } t) return Box;
        if (t.Warped is { } bent) return Rect.Transform(bent.Bounds, t.ToShape);
        var all = Rect.Empty;
        foreach (var l in t.Flow.Lines) all.Union(Rect.Transform(l.Box, t.ToShape));
        return all.IsEmpty || !double.IsFinite(all.Width + all.Height) ? Box : all;
    }

    protected override Rect Extent()
    {
        var all = PaintedBox;
        if (_look.Line.Head.Kind != ArrowKind.None || _look.Line.Tail.Kind != ArrowKind.None)
        {
            var reach = Math.Max(_look.Line.Width, 2) * 3;
            all.Inflate(reach, reach);
        }
        if (_effects is not null) all = _effects.Extent(all);
        if (_look.Text is not null) all.Union(TextBox());
        return all;
    }

    /// <summary>The area when something fills it or stands in it, else the line.</summary>
    public override Geometry Outline
    {
        get
        {
            if (_outline is { } known) return known;
            var all = new GeometryGroup { FillRule = FillRule.Nonzero };
            var area = HasFill || _look.HasWords || _look.IsPrompt;
            foreach (var (g, p) in _paths)
                if (area && p.Shade != PathShade.None) all.Children.Add(g);
            foreach (var (g, p) in _lines)
            {
                if (p.Stroke && (_look.Line.Visible || !area)) all.Children.Add(g.GetWidenedPathGeometry(new Pen(Brushes.Black, Math.Max(_look.Line.Width, 0.75)), 0.1, ToleranceType.Absolute));
            }
            if (all.Children.Count == 0) all.Children.Add(new RectangleGeometry(Box));
            if (_look.Stage is { } stage) all.Transform = new MatrixTransform(stage.Face(Key.Size));
            return _outline = all.Frozen();
        }
    }

    // ───────────── drawing ─────────────

    public override void Prepare() => _effects?.Prepare();

    public override void Draw(DrawingContext dc) => Draw(dc, true);

    public override void DrawWithoutText(DrawingContext dc) => Draw(dc, false);

    private void Draw(DrawingContext dc, bool text)
    {
        if (!OnlyText || text)
        {
            _effects?.DrawBehind(dc);
            _effects?.DrawMirror(dc, d =>
            {
                DrawBody(d);
                if (text) DrawText(d);
            });
        }
        if (_look.Stage is null)
        {
            DrawBody(dc);
            if (text) DrawText(dc);
        }
        else DrawInSpace(dc, text);
    }

    private void DrawInSpace(DrawingContext dc, bool text)
    {
        var stage = _look.Stage!;
        if (stage.HasSides) stage.DrawSides(dc, HasFill ? _paths.Where(static p => p.Path.Shade != PathShade.None).Select(static p => p.Geometry) : _lines.Where(static p => p.Path.Stroke).Select(p => Wide(p.Geometry)), ColorOf(HasFill ? _look.Relief!.Fill : _look.Relief!.Line.Fill), _look.Relief.Lights, Key.Size);
        if (stage.IsFlat)
        {
            dc.PushTransform(new MatrixTransform(stage.Face(Key.Size)).Frozen());
            DrawBody(dc);
            if (text) DrawText(dc);
            dc.Pop();
            return;
        }
        var face = new DrawingGroup();
        using (var d = face.Open())
        {
            DrawBody(d);
            if (text) DrawText(d);
        }
        dc.DrawDrawing(stage.Seen(face, Key.Size));
    }

    private static Rgba ColorOf(Fill fill) => fill switch { SolidFill s => s.Color, GradientFill { Stops.Count: > 0 } g => g.Stops[^1].Color, PatternFill p => p.Foreground, _ => new Rgba(0xFF808080) };

    private void DrawText(DrawingContext dc)
    {
        if (_look.Text is not { } t) return;
        dc.PushTransform(new MatrixTransform(t.ToShape).Frozen());
        if (t.Warped is { } bent) bent.Draw(dc);
        else t.Flow.Draw(dc);
        dc.Pop();
    }

    private void DrawBody(DrawingContext dc)
    {
        var mask = _effects?.SoftMask;
        if (mask is not null) dc.PushOpacityMask(mask);
        if (_look.IsPrompt) dc.DrawRectangle(null, PromptPen, Box);
        if (_look.Relief?.Contour is var (color, width))
            foreach (var (geometry, p) in _paths)
                if (p.Shade != PathShade.None) dc.DrawGeometry(null, new Pen(Paint.Solid(color), 2 * width + (_look.Line.Visible ? _look.Line.Width : 0)) { LineJoin = PenLineJoin.Round }.Frozen(), geometry);
        var line = Strokes.AsShown(_look.Line, Host.PixelGrid);
        var pen = Strokes.Pen(line, Box, (f, b) => _brushes.Brush(new PaintSource(f, _look.LinePart), b, this));
        if (pen is not null && line.Fill is GradientFill or PatternFill && _brushes.Brush(new PaintSource(line.Fill, _look.LinePart), Box, this) is { } own)
        {
            pen = pen.Clone();
            pen.Brush = own;
            pen = pen.Frozen();
        }
        var guides = Strokes.Guides(_lines == _paths || pen is null ? Box : Rect.Inflate(Box, pen.Thickness / 2, pen.Thickness / 2), pen is null ? 0 : pen.Thickness / 2, Key.Standing.Angle, Host.PixelGrid);
        if (guides is not null) dc.PushGuidelineSet(guides);
        for (var i = 0; i < _paths.Length; i++)
        {
            var (geometry, p) = _paths[i];
            if (p.Shade != PathShade.None)
            {
                if (_look.Fill.Fill is not NoFill && _brushes.Brush(_look.Fill, Box, this, p.Shade, geometry) is { } brush) dc.DrawGeometry(brush, null, geometry);
                if (_look.Picture is not null) DrawPicture(dc, geometry);
                if (_look.Effects.Inner is not null && HasFill)
                {
                    dc.PushClip(geometry);
                    _effects!.DrawInner(dc);
                    dc.Pop();
                }
            }
            if (p.Stroke && pen is not null) DrawLine(dc, _lines[i].Geometry, _lines[i].Path, pen);
        }
        if (guides is not null) dc.Pop();
        _effects?.DrawRelief(dc);
        if (mask is not null) dc.Pop();
    }

    private void DrawLine(DrawingContext dc, Geometry geometry, OutlinePath path, Pen pen)
    {
        var open = path.Steps.Count > 1 && path.Steps[^1].Kind != 'Z';
        if (_look.Line.Compound is { } compound && pen.Thickness > 1.5)
        {
            if (open) Strokes.DrawCompound(dc, Strokes.Points(path.Steps), compound, pen);
            else Paint.DrawCompound(dc, geometry, compound, pen);
        }

        else if (open && (_look.Line.Head.Kind != ArrowKind.None || _look.Line.Tail.Kind != ArrowKind.None)) Paint.DrawWithHeads(dc, path.Steps, _look.Line, pen, slide: true);
        else dc.DrawGeometry(null, pen, geometry);
    }

    private void DrawPicture(DrawingContext dc, Geometry geometry)
    {
        var p = _look.Picture!;
        if (p.Part is null)
        {
            Paint.Placeholder(dc, Box, p.Missing);
            return;
        }
        if (!_look.IsPlainBox || p.BlipFill.Child("a:tile") is not null)
        {
            if (PicturePaint.Brush(p.BlipFill, Box, (w, h) => Host.Picture(p.Part, p.Effects, w, h, out _), () => Host.PointsOf(p.Part, p.Effects), Host.PixelGrid) is { } brush) dc.DrawGeometry(brush, null, geometry);
            return;
        }
        var (view, place) = PicturePaint.Placement(p.BlipFill, Box);
        var whole = PicturePaint.Whole(view, place);
        var image = Host.Picture(p.Part, p.Effects, whole.Width, whole.Height, out var failed);
        if (failed) Paint.Placeholder(dc, Box, Host.Labels.Drawing.PictureFailed);
        if (image is null) return;
        var cropped = whole != place;
        if (cropped) dc.PushClip(new RectangleGeometry(place).Frozen());
        dc.DrawImage(image, whole);
        if (cropped) dc.Pop();
    }

    // ───────────── for effects ─────────────

    public override void DrawFlat(DrawingContext dc, Brush brush)
    {
        if (_look.Stage is not { } stage)
        {
            DrawFaceFlat(dc, brush);
            return;
        }
        foreach (var m in stage.Copies(Key.Size).Prepend(stage.Face(Key.Size)))
        {
            dc.PushTransform(new MatrixTransform(m).Frozen());
            DrawFaceFlat(dc, brush);
            dc.Pop();
        }
    }

    private void DrawFaceFlat(DrawingContext dc, Brush brush)
    {
        if (OnlyText)
        {
            foreach (var g in Letters()) dc.DrawGeometry(brush, null, g);
            return;
        }
        var pen = Strokes.Pen(Strokes.AsShown(_look.Line, 0) with { Fill = new SolidFill(((SolidColorBrush)brush).Color is var c ? Rgba.From(c.A, c.R, c.G, c.B) : default) }, Box);
        foreach (var (geometry, p) in _paths)
            if (p.Shade != PathShade.None && HasFill) dc.DrawGeometry(brush, null, geometry);
        foreach (var (geometry, p) in _lines)
            if (p.Stroke && _look.Line.Visible && pen is not null) DrawLine(dc, geometry, p, pen);
        if (WordsShow)
            foreach (var g in Letters()) dc.DrawGeometry(brush, null, g);
    }

    public override bool Cover(AlphaMap map, Matrix to)
    {
        if (_look.Stage is not { } stage) return CoverFace(map, to);
        foreach (var m in stage.Copies(Key.Size)) CoverFace(map, m * to);
        return CoverFace(map, stage.Face(Key.Size) * to);
    }

    // words on nothing, or on something one can look through, throw a shadow too
    public override void CoverWords(AlphaMap map, Matrix to)
    {
        if (!WordsShow || OnlyText) return;
        if (_look.Stage is { } stage) to = stage.Face(Key.Size) * to;
        foreach (var g in Letters()) map.Add(g, to);
    }

    public override bool CoverFace(AlphaMap map, Matrix to)
    {
        if (OnlyText)
        {
            foreach (var g in Letters()) map.Add(g, to);
            return true;
        }
        var complete = true;
        foreach (var (geometry, p) in _paths)
        {
            if (p.Shade != PathShade.None && HasFill)
            {
                if (_look.Picture is { Part: { } part } picture && _look.Fill.Fill is NoFill)
                {
                    var (view, place) = PicturePaint.Placement(picture.BlipFill, Box);
                    var whole = PicturePaint.Whole(view, place);
                    var image = Host.Picture(part, picture.Effects, whole.Width, whole.Height, out _);
                    complete &= image is not null || Host.Has(part, picture.Effects);
                    if (image is not null && AlphaMap.HasAlpha(image))
                    {
                        var within = AlphaMap.Like(map);
                        within.Add(geometry, to);
                        map.Add(image, whole, to, within);
                    }
                    else map.Add(geometry, to);
                }
                else map.Add(geometry, to, OpacityOf(_look.Fill.Fill));
            }
        }
        foreach (var (geometry, p) in _lines)
            if (p.Stroke && _look.Line.Visible) map.Add(Wide(geometry), to, OpacityOf(_look.Line.Fill));
        return complete;
    }

    private Geometry Wide(Geometry g) => g.GetWidenedPathGeometry(Strokes.Pen(Strokes.AsShown(_look.Line, 0) with { Fill = new SolidFill(Rgba.Black) }, Box)!, 0.05, ToleranceType.Absolute);

    private static double OpacityOf(Fill fill) => fill switch
    {
        SolidFill s => s.Color.A / 255.0, GradientFill { Stops.Count: > 0 } g => g.Stops.Average(static s => s.Color.A) / 255, PatternFill p => (p.Foreground.A + p.Background.A) / 510.0, NoFill => 0, _ => 1,
    };

    /// <summary>The outlines of the text, in the shape's measures.</summary>
    private IEnumerable<Geometry> Letters()
    {
        var text = new DrawingGroup();
        using (var dc = text.Open()) DrawText(dc);
        return Areas(text, Matrix.Identity);

        static IEnumerable<Geometry> Areas(DrawingGroup group, Matrix to)
        {
            if (group.Transform is { } t) to = t.Value * to;
            foreach (var d in group.Children)
            {
                var g = d switch { GlyphRunDrawing { GlyphRun: { } run } => run.BuildGeometry(), GeometryDrawing { Brush: not null } a => a.Geometry, _ => null };
                if (g is not null)
                {
                    var moved = PathGeometry.CreateFromGeometry(g);
                    moved.Transform = new MatrixTransform(moved.Transform?.Value * to ?? to);
                    yield return moved.Frozen();
                }
                if (d is DrawingGroup inner)
                    foreach (var x in Areas(inner, to)) yield return x;
            }
        }
    }
}
