using System.Collections.Immutable;
using System.IO;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Resolve;

namespace BetterNotepad.Slides.Wpf.Rendering;

/// <summary>Everything a scene is made from.</summary>
internal sealed record SceneSource(Presentation Presentation, SlidePage Page, SceneOptions Options, SceneHost Host, ITextLayouter Text, DrawingFactory Drawings, ISlideRenderer Renderer);

/// <summary>
/// Turns the shapes of a page (or the ones of its layout and master behind it) into pieces. What the last version of the page had and
/// nothing changed about is taken from there.
/// </summary>
internal sealed class SceneBuilder
{
    private readonly record struct Place(Standing Standing, Size Size);

    /// <summary>The measures members of a group (or the page) are given in: EMU to points of the parent.</summary>
    private readonly record struct Frame(Standing Standing, Size Size, double X, double Y, double ScaleX, double ScaleY)
    {
        public static readonly Frame Page = new(Standing.Page, default, 0, 0, 1 / Units.EmuPerPoint, 1 / Units.EmuPerPoint);
    }

    private readonly SceneSource _source;
    private readonly PageResolver _look;
    private readonly string _part;
    private readonly IReadOnlyDictionary<Shape, Piece> _known;
    private readonly PaintSourceReader _brushes;
    private readonly bool _isLayout;
    private PaintSource? _background;

    /// <param name="part">Where relationships of the shapes belong to.</param>
    public SceneBuilder(SceneSource source, PageResolver look, string part, IReadOnlyDictionary<Shape, Piece> known)
    {
        (_source, _look, _part, _known) = (source, look, part, known);
        _brushes = new PaintSourceReader(source.Host, look.Theme);
        _isLayout = source.Page is SlideLayout or SlideMaster or PrintMaster;
    }

    private SceneHost Host => _source.Host;

    public Size PageSize => SizeOf(_source.Presentation, _source.Page);

    public static Size SizeOf(Presentation p, SlidePage page)
    {
        var (w, h) = page is NotesPage or PrintMaster ? p.NotesSize : p.SlideSize;
        return new Size(Units.EmuToPt(w), Units.EmuToPt(h));
    }

    /// <summary>The page's paint, spread over the page: also what shapes "filled with the background" show.</summary>
    public PaintSource Background
    {
        get
        {
            if (_background is { } known) return known;
            var page = PageResolver.Of(_source.Presentation, _source.Page).BackgroundOf(_source.Page);
            return _background = new PaintSource(page.Fill, page.Part) { Space = (new Rect(PageSize), Matrix.Identity) };
        }
    }

    public List<Piece> Build(IEnumerable<Shape> shapes)
    {
        var list = new List<Piece>();
        foreach (var s in shapes)
            if (Build(s, Frame.Page, null) is { } piece) list.Add(piece);
        return list;
    }

    private Piece? Build(Shape shape, Frame parent, PaintSource? group)
    {
        if (shape.Hidden) return null;
        var (standing, size) = PlaceOf(shape, parent);
        var key = new PieceKey(_look, standing, size, group) { Data = DataOf(shape) };
        if (_known.TryGetValue(shape, out var old) && old.Key == key && IsCurrent(old)) return old;
        try
        {
            return Make(shape, key);
        }
        catch (Exception e) when (e is System.IO.IOException or System.IO.InvalidDataException or FormatException or ArgumentException or InvalidOperationException or OverflowException or KeyNotFoundException or IndexOutOfRangeException or NullReferenceException or NotSupportedException or DivideByZeroException)
        {
            return new FramePiece(Host, shape, key, null, Host.Labels.Drawing.Unsupported);
        }
    }

    /// <summary>The numbers, dates and chart data inside are still the same.</summary>
    private bool IsCurrent(Piece piece)
    {
        if (piece.Number is { } n && n != _source.Options.SlideNumber) return false;
        if (piece.Time is { } t && t != Minute(_source.Options.Now)) return false;
        return piece is not GroupPiece g || g.Members.All(m => Equals(m.Key.Data, DataOf(m.Shape)) && IsCurrent(m));
    }

    private static DateTime Minute(DateTime t) => new(t.Year, t.Month, t.Day, t.Hour, t.Minute, 0);

    /// <summary>What a shape shows that is not in the shape itself.</summary>
    private object? DataOf(Shape shape) => shape switch
    {
        ChartShape c => Host.Package.RelById(_part, c.RelId) is { External: false } r ? Host.Package.VersionOf(r.Target) : null,
        DiagramShape d => DrawingFactory.DiagramDrawing(d.Relations, Host.Package, _part) is { } part ? Host.Package.VersionOf(part) : null,
        AutoShape a when UsesBackground(a) => _source.Page.Background is { } b ? b.Fill ?? b.Reference : null,
        AutoShape { Placeholder.Type: "sldImg" } when _source.Page is NotesPage n => _source.Presentation.OwnerOfNotes(n.Part),
        _ => null,
    };

    private static bool UsesBackground(AutoShape shape) => shape.Element.Bool("useBgFill") == true;

    // ───────────── places ─────────────

    private Place PlaceOf(Shape shape, Frame parent)
    {
        var b = _look.BoxOf(shape);
        double sx = parent.ScaleX, sy = parent.ScaleY;
        // a shape lying on its side is stretched along the sides that are seen
        if (b.IsSideways) (sx, sy) = (sy, sx);
        var size = new Size(Sane(b.Width * sx), Sane(b.Height * sy));
        if (shape is TableShape) size = new Size(Sane(b.Width * sx), Sane(b.Height * sy));
        var middle = new Point((b.CenterX - parent.X) * parent.ScaleX, (b.CenterY - parent.Y) * parent.ScaleY);
        return new Place(parent.Standing.Inside(new Standing(middle, b.Rotation, b.FlipH, b.FlipV), parent.Size), size);

        static double Sane(double v) => double.IsFinite(v) ? Math.Clamp(v, 0, 100000) : 0;
    }

    // ───────────── kinds of shapes ─────────────

    private Piece? Make(Shape shape, PieceKey key)
    {
        switch (shape)
        {
            case AutoShape { Placeholder.Type: "sldImg" } when _source.Page is NotesPage n && _source.Presentation.OwnerOfNotes(n.Part) is { } slide:
                return new FramePiece(Host, shape, key, _source.Renderer.Create(_source.Presentation, slide, _source.Options with { SlideNumber = null, Prompts = false, Use = _source.Options.Use == SceneUse.Edit ? SceneUse.Thumbnail : _source.Options.Use }), null);
            case AutoShape a: return Solid(a, key);
            case ConnectorShape: return Solid(shape, key);
            case PictureShape p:
                if (p.Media is { } media && PictureOf(p).Part is null) return new FramePiece(Host, shape, key, new MediaSign(key.Size, media.IsVideo), null);
                return Picture(p, shape, key);
            case GroupShape g: return Group(g, key);
            case TableShape t: return Table(t, key);
            case ChartShape c:
                return c.IsExtended ? NewChart(c, key) : new FramePiece(Host, shape, key, _source.Drawings.CreateChart(c.Chart, key.Size, new DrawingScope(Host.Package, _part, _look.Theme), onSlide: true), null);
            case DiagramShape d: return Diagram(d, key);
            case OleShape o:
                return o.Element.Descendants().Where(static x => x.Name == "p:oleObj").Select(static x => x.Child("p:pic")).FirstOrDefault(static x => x is not null) is { } pic
                    ? Picture(new PictureShape(ShapeSource.Read(new Fragment(o.Source.Whole.Source, pic))), shape, key)
                    : OldPicture(o) is { } old ? new SolidPiece(Host, shape, key, LookOf(shape, key) with { Picture = new PictureLook(XElem.Around("p:blipFill"), old, PictureEffects.Read(null, _look.Theme), "") }, _brushes)
                    : new FramePiece(Host, shape, key, null, o.ProgId.Length > 0 ? o.ProgId : Host.Labels.Drawing.Unsupported);
            default: return new FramePiece(Host, shape, key, null, Host.Labels.Drawing.Unsupported);
        }
    }

    private SolidLook LookOf(Shape shape, PieceKey key)
    {
        var look = _look.LookOf(shape, key.Group?.Fill);
        var fill = key.Group is { } g && ReferenceEquals(look.Fill, g.Fill) ? g : new PaintSource(look.Fill, look.FillPart == _look.Part ? _part : look.FillPart);
        if (shape is AutoShape a && UsesBackground(a)) fill = Background;
        var stage = Stage.Read(look.Scene, look.Depth, _look.Theme, look.EffectColor, PageSize.Width);
        var relief = ReliefLook.Read(look.Scene, look.Depth, stage, _look.Theme, look.EffectColor);
        if (relief is not null) relief = relief with { Fill = fill.Fill, Line = look.Line };
        return new SolidLook(look.Geometry.Compute(key.Size.Width, key.Size.Height, look.Adjusts), relief is null ? fill : fill with { Fill = relief.Lit(fill.Fill) }, relief is null ? look.Line : look.Line with { Fill = relief.Lit(look.Line.Fill) })
        {
            Relief = relief, Stage = stage,
            LineOutline = shape is PictureShape && look.Line.Visible ? look.Geometry.Compute(key.Size.Width + look.Line.Width, key.Size.Height + look.Line.Width, look.Adjusts) : null,
            LinePart = _part, Effects = EffectLook.Read(look.Effects, _look.Theme, look.EffectColor), IsPlainBox = look.Preset == "rect",
        };
    }

    private Piece? Solid(Shape shape, PieceKey key)
    {
        var empty = shape is AutoShape { Placeholder: not null } p && (p.Text is null || p.Text.IsEmpty);
        var look = LookOf(shape, key);
        // an empty placeholder is only a hint for whoever edits the slide, unless it is painted
        if (empty && !_isLayout && !_source.Options.Prompts && look.Fill.Fill is NoFill && !look.Line.Visible) return null;
        int? number = null;
        DateTime? time = null;
        if (shape is AutoShape a)
        {
            var body = empty && !_isLayout ? _source.Options.Prompts ? Prompt(a) : null : a.Text;
            if (body is not null && (!body.IsEmpty || _source.Options.Use == SceneUse.Edit))
            {
                look = look with { Text = TextOf(a, body, key, look.Outline), HasWords = !body.IsEmpty };
                foreach (var o in body.Paragraphs.SelectMany(static x => x.Objects))
                    if (o.Object is FieldObject { IsSlideNumber: true }) number = _source.Options.SlideNumber;
                    else if (o.Object is FieldObject { IsDate: true }) time = Minute(_source.Options.Now);
            }
            look = look with { IsPrompt = _source.Options.Prompts && a.Placeholder is not null && (empty || _isLayout) };
        }
        return new SolidPiece(Host, shape, key, look, _brushes) { Number = number, Time = time };
    }

    private PictureLook PictureOf(PictureShape p)
    {
        var blip = p.BlipFill?.Child("a:blip");
        var (part, linked) = PicturePaint.PartOf(blip, Host.Package, _part);
        return new PictureLook(p.BlipFill ?? XElem.Around("p:blipFill"), part, PictureEffects.Read(blip, _look.Theme), linked ? Host.Labels.Drawing.LinkedPicture : Host.Labels.Drawing.PictureMissing);
    }

    /// <summary>The picture of an embedded object in a file of PowerPoint 2007: it is in a drawing of the older kind beside the slide.</summary>
    private string? OldPicture(OleShape shape)
    {
        if (shape.Object["spid"] is not { Length: > 0 } id) return null;
        foreach (var drawing in Host.Package.RelsOf(_part).Where(static r => r is { External: false, Kind: "vmlDrawing" }))
        {
            XElem? root;
            try { root = Host.Package.ReadXml(drawing.Target); }
            catch (Exception ex) when (ex is FormatException or InvalidDataException or System.Xml.XmlException) { continue; } // written by hand by old programs, not always XML
            var image = root?.Descendants().FirstOrDefault(e => e["id"] == id || e["o:spid"] == id)?.Descendant("v:imagedata");
            if ((image?["o:relid"] ?? image?["r:id"]) is { } relation && Host.Package.RelById(drawing.Target, relation) is { External: false } picture && Host.Package.Exists(picture.Target)) return picture.Target;
        }
        return null;
    }

    /// <summary>The chart kinds of Office 2016: three are drawn, for the others there is the picture PowerPoint leaves for older programs, or a box that says what it holds.</summary>
    private Piece NewChart(ChartShape c, PieceKey key)
    {
        if (_source.Drawings.CreateNewChart(c.Chart, key.Size, new DrawingScope(Host.Package, _part, _look.Theme)) is { } drawn) return new FramePiece(Host, c, key, drawn, null);
        if (c.Source.Whole.Element is { Name: "mc:AlternateContent" } both && both.Child("mc:Fallback")?.Child("p:pic") is { } pic && new PictureShape(ShapeSource.Read(new Fragment(c.Source.Whole.Source, pic))) is var stand && PictureOf(stand).Part is not null)
            return Picture(stand, c, key);
        return new FramePiece(Host, c, key, null, DrawingFactory.DescribeNewChart(c.Chart, Host.Package, _part) ?? Host.Labels.Drawing.Chart);
    }

    private SolidPiece Picture(PictureShape p, Shape shape, PieceKey key) => new(Host, shape, key, LookOf(p, key) with { Picture = PictureOf(p) }, _brushes);

    private GroupPiece Group(GroupShape g, PieceKey key)
    {
        var inside = g.ChildBox;
        double sx = inside.Width > 0 ? key.Size.Width / inside.Width : 1 / Units.EmuPerPoint, sy = inside.Height > 0 ? key.Size.Height / inside.Height : 1 / Units.EmuPerPoint;
        var props = g.Properties;
        // a group without a fill of its own hands on that of the group around it
        var own = ShapeLook.FillOf(props, _look.Theme, null, key.Group?.Fill);
        var fill = own is null || ReferenceEquals(own, key.Group?.Fill) ? key.Group : new PaintSource(own, _part) { Space = (new Rect(key.Size), key.Standing.ToPage(key.Size)) };
        var frame = new Frame(key.Standing, key.Size, inside.X, inside.Y, sx, sy);
        var members = new List<Piece>(g.Children.Length);
        foreach (var c in g.Children)
            if (Build(c, frame, fill) is { } piece) members.Add(piece);
        return new GroupPiece(Host, g, key, members, EffectLook.Read(props?.Child("a:effectLst") ?? props?.Child("a:effectDag"), _look.Theme, null))
        {
            Number = members.Select(static m => m.Number).FirstOrDefault(static n => n is not null), Time = members.Select(static m => m.Time).FirstOrDefault(static t => t is not null),
        };
    }

    private TablePiece Table(TableShape t, PieceKey key)
    {
        var layout = new TableLayout(t.Table, _look.LookOf(t.Table), Layout);
        // the real size counts from the upper left corner of the frame
        var corner = key.Standing.ToPage(key.Size).Transform(new Point(0, 0));
        var size = new Size(layout.Width, layout.Height);
        var real = key.Standing with { Middle = new Point(corner.X + size.Width / 2, corner.Y + size.Height / 2), Angle = 0, FlipH = false, FlipV = false };
        var number = t.Table.Rows.SelectMany(static r => r.Cells).SelectMany(static c => c.Text.Paragraphs).SelectMany(static p => p.Objects).Select(static o => o.Object).OfType<FieldObject>().ToList();
        return new TablePiece(Host, t, key, real.ToPage(size), size, layout, _brushes, _part)
        {
            Number = number.Exists(static f => f.IsSlideNumber) ? _source.Options.SlideNumber : null, Time = number.Exists(static f => f.IsDate) ? Minute(_source.Options.Now) : null,
        };
    }

    // ───────────── diagrams ─────────────

    /// <summary>SmartArt: Office keeps a ready drawing of it next to its data. Its shapes are written like those of a slide under another prefix.</summary>
    private FramePiece Diagram(DiagramShape d, PieceKey key)
    {
        if (DrawingFactory.DiagramDrawing(d.Relations, Host.Package, _part) is not { } part) return new FramePiece(Host, d, key, null, Host.Labels.Drawing.Unsupported);
        var text = PartNormalizer.Normalize(Host.Package.ReadText(part)).Replace("<dsp:", "<p:", StringComparison.Ordinal).Replace("</dsp:", "</p:", StringComparison.Ordinal)
            .Replace($"xmlns:dsp=\"{Namespaces.UriOf("dsp")}\"", $"xmlns:p=\"{Namespaces.P}\"", StringComparison.Ordinal);
        var root = XmlParser.Parse(text);
        if (root.Child("p:spTree") is not { } tree) return new FramePiece(Host, d, key, null, Host.Labels.Drawing.Unsupported);
        var inner = new SceneBuilder(_source, _look, part, ImmutableDictionary<Shape, Piece>.Empty);
        var frame = new Frame(key.Standing, key.Size, 0, 0, 1 / Units.EmuPerPoint, 1 / Units.EmuPerPoint);
        var members = new List<Piece>();
        foreach (var s in ShapeReader.ReadMembers(new Fragment(text, root), tree))
            if (inner.Build(s, frame, null) is { } piece) members.Add(piece);
        return new FramePiece(Host, d, key, new GroupPiece(Host, d, key, members, EffectLook.None), null);
    }

    // ───────────── text ─────────────

    private ITextFlow Layout(TextBody body, TextStyles styles, BodyLook look, Size room) => Layout(body, styles, look, room, 0, false);

    private ITextFlow Layout(TextBody body, TextStyles styles, BodyLook look, Size room, double angle, bool title, Rect? paintBox = null) => _source.Text.Layout(new TextRequest(body, styles, look, room)
    {
        Package = Host.Package, Part = _part, SlideNumber = _isLayout ? null : _source.Options.SlideNumber, Now = _source.Options.Now, ShapeRotation = angle, IsTitle = title, PaintBox = paintBox,
        ShowsEmptyMath = _source.Options is { Use: SceneUse.Edit, Prompts: true },
    });

    private PlacedText TextOf(AutoShape shape, TextBody body, PieceKey key, ShapeOutline outline)
    {
        var look = _look.BodyOf(shape);
        var t = outline.Text;
        var room = new Rect(t.Left, t.Top, Math.Max(t.Width, 0), Math.Max(t.Height, 0));
        var (angle, flipH, flipV) = (key.Standing.Angle, key.Standing.FlipH, key.Standing.FlipV);
        // writing is never mirrored; a shape turned upside down by mirroring takes its text along, unless that is to stay upright
        double turn = flipV && !look.Upright ? 180 : 0;
        if (DiagramRoom(shape) is var (box, own))
        {
            room = box;
            turn += own;
        }
        var size = ObjectState.IsQuarter(Standing.Whole(turn)) ? new Size(room.Height, room.Width) : room.Size;
        var flow = Layout(body, _look.StylesOf(shape), look, size, angle, shape.Placeholder?.IsTitle == true);
        var m = Matrix.Identity;
        m.Translate(-size.Width / 2, -size.Height / 2);
        m.Rotate(turn);
        m.Scale(flipH ? -1 : 1, flipV ? -1 : 1);
        m.Translate(room.X + room.Width / 2, room.Y + room.Height / 2);
        return new PlacedText(flow, m)
        {
            Warped = look.Warp is { } warp && !body.IsEmpty ? WarpedText.Make(warp, (wraps, box) => Layout(body, _look.StylesOf(shape), wraps ? look : look with { Wrap = false }, size, angle, false, box), new Rect(size),
                p => _look.StylesOf(shape).Of(body.Paragraphs[p]).Align switch { TextAlign.Left or TextAlign.Justify => 0, TextAlign.Right => 1, _ => 0.5 }) : null,
        };
    }

    /// <summary>Shapes of a diagram say themselves where their text goes (and how much it is turned against them).</summary>
    private static (Rect Room, double Turn)? DiagramRoom(AutoShape shape)
    {
        if (shape.Element.Child("p:txXfrm") is not { } t || ShapeBox.Read(t) is not { } room || shape.OwnBox is not { } own) return null;
        return (new Rect(Units.EmuToPt(room.X - own.X), Units.EmuToPt(room.Y - own.Y), Math.Max(Units.EmuToPt(room.Width), 1), Math.Max(Units.EmuToPt(room.Height), 1)), room.Rotation);
    }

    private static readonly ConditionalWeakTable<string, TextBody> Prompts = [];

    /// <summary>What an empty placeholder says: the layout's own words when it has some, else the usual ones.</summary>
    private TextBody Prompt(AutoShape shape)
    {
        var ph = shape.Placeholder!;
        foreach (var below in _look.Chain(shape).Skip(1))
            if (below is AutoShape { Placeholder.HasOwnPrompt: true, Text: { IsEmpty: false } own }) return own;
        return Prompts.GetValue(Host.Labels.PromptOf(ph.Type, _source.Page is NotesPage), static words => TextBody.Read(Fragment.Parse($"<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>{XmlText.Content(words)}</a:t></a:r></a:p></p:txBody>")));
    }
}

/// <summary>What stands for a film or sound without a picture of its own.</summary>
internal sealed class MediaSign(Size size, bool video) : IPiece
{
    public double Width => size.Width;
    public double Height => size.Height;
    public double Baseline => size.Height;

    public void Draw(DrawingContext dc)
    {
        var box = new Rect(size);
        double r = Math.Min(box.Width, box.Height) * 0.28, x = box.Width / 2, y = box.Height / 2;
        if (video) dc.DrawRectangle(Paint.Solid(new Rgba(0xFF1F1F1F)), null, box);
        var ink = Paint.Solid(video ? new Rgba(0xFFF2F2F2) : new Rgba(0xFF595959));
        var pen = new Pen(ink, Math.Max(r * 0.09, 0.5)) { LineJoin = PenLineJoin.Round, StartLineCap = PenLineCap.Round, EndLineCap = PenLineCap.Round }.Frozen();
        if (video)
        {
            dc.DrawEllipse(null, pen, new Point(x, y), r, r);
            dc.DrawGeometry(ink, null, Area(new Point(x - r * 0.32, y - r * 0.45), new Point(x + r * 0.5, y), new Point(x - r * 0.32, y + r * 0.45)));
            return;
        }
        dc.DrawGeometry(ink, pen, Area(new Point(x - r * 1.1, y - r * 0.35), new Point(x - r * 0.6, y - r * 0.35), new Point(x, y - r * 0.85), new Point(x, y + r * 0.85), new Point(x - r * 0.6, y + r * 0.35), new Point(x - r * 1.1, y + r * 0.35)));
        for (var i = 1; i <= 2; i++)
        {
            var wave = new StreamGeometry();
            using (var c = wave.Open())
            {
                c.BeginFigure(new Point(x + r * 0.35 * i, y - r * 0.35 * i), false, false);
                c.ArcTo(new Point(x + r * 0.35 * i, y + r * 0.35 * i), new Size(r * 0.5 * i, r * 0.5 * i), 0, false, SweepDirection.Clockwise, true, true);
            }
            dc.DrawGeometry(null, pen, wave.Frozen());
        }

        static Geometry Area(Point first, params Point[] others)
        {
            var g = new StreamGeometry();
            using (var c = g.Open())
            {
                c.BeginFigure(first, true, true);
                c.PolyLineTo(others, true, true);
            }
            return g.Frozen();
        }
    }
}
