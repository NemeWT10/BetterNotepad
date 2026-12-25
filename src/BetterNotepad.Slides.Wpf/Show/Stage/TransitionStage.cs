using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Slides.Timing;

namespace BetterNotepad.Slides.Wpf.Show.Stage;

/// <summary>
/// The change from one slide to the next: both lie over each other as finished pictures, and every frame only moves, masks or fades
/// them. Times, sizes and edges are those of films PowerPoint made. What this app cannot do (3-D, paper, morph) is a fade.
/// </summary>
internal sealed class TransitionStage : ContainerVisual
{
    /// <summary>What "random" may choose from.</summary>
    private static readonly Transition[] Choices =
    [
        new() { Kind = TransitionKind.Fade }, new() { Kind = TransitionKind.Push, Direction = "u" }, new() { Kind = TransitionKind.Wipe }, new() { Kind = TransitionKind.Split, Vertical = true }, new() { Kind = TransitionKind.Shape, Figure = "circle" },
        new() { Kind = TransitionKind.Cover }, new() { Kind = TransitionKind.Uncover }, new() { Kind = TransitionKind.Blinds, Vertical = true }, new() { Kind = TransitionKind.Checkerboard }, new() { Kind = TransitionKind.RandomBars, Vertical = true }, new() { Kind = TransitionKind.Wheel, Spokes = 1 },
    ];

    /// <summary>The edge is as wide as the slide, or a part of it.</summary>
    private static readonly SoftEdge Wide = new(1, true), Medium = new(1 / 3.0, true), Narrow = new(1 / 9.0, true), Field = new(1 / 7.0, true), Frame = new(1 / 15.0, true);

    private readonly SlideStage? _from;
    private readonly SlideStage _to;
    private readonly Size _size;
    private readonly ContainerVisual _old = new(), _new = new(), _lifted = new();
    private readonly DrawingVisual _black = new(), _over = new();
    private readonly TranslateTransform _oldMove = new(), _newMove = new();
    private readonly MatrixTransform _oldGrow = new(), _newGrow = new();
    private readonly Shutter _shutter = new();
    private readonly Transition _kind;
    private readonly bool _bounces;
    private List<Tile>? _tiles;

    /// <param name="from">Null = from black.</param>
    public TransitionStage(SlideStage? from, SlideStage to, Transition transition)
    {
        (_from, _to, _size) = (from, to, to.Slide.Size);
        _kind = Shown(transition, to.Slide.Slide.Id);
        _bounces = _kind.Source?.Contains("hasBounce=\"1\"", StringComparison.Ordinal) == true;
        using (var dc = _black.RenderOpen()) dc.DrawRectangle(Brushes.Black, null, new Rect(_size));
        Clip = new RectangleGeometry(new Rect(_size)).Frozen();
        Children.Add(_black);
        if (from is not null) _old.Children.Add(from.Root);
        _new.Children.Add(to.Root);
        // what goes away lies over what was there all the time
        var under = _kind.Kind == TransitionKind.Uncover || IsZoom(out var inwards) && !inwards;
        Children.Add(under ? _new : _old);
        Children.Add(under ? _old : _new);
        if (_kind.Kind == TransitionKind.Reveal && !_kind.ThroughBlack || _kind.Element is "p14:pan" or "p14:flythrough")
        {
            // the backgrounds fade into each other, and what stands on them moves over both
            foreach (var s in new[] { from, to })
            {
                if (s is null) continue;
                s.Root.Children.Remove(s.Content);
                _lifted.Children.Add(s.Content);
            }
            Children.Add(_lifted);
        }
        Children.Add(_over);
        if (_kind.Kind == TransitionKind.Flash) Paint(_over, Brushes.White);
    }

    /// <summary>What is played for a transition: itself, one of the simple ones for "random", or a fade.</summary>
    public static Transition Shown(Transition t, uint slide) => t.Kind switch
    {
        TransitionKind.Random => Choices[slide % Choices.Length] with { Duration = t.Duration }, TransitionKind.Other when t.Element is not ("p14:warp" or "p14:flythrough" or "p14:pan") => t with { Kind = TransitionKind.Fade, ThroughBlack = false }, _ => t,
    };

    /// <summary>Points per device pixel: slides that are moved stop on whole pixels, so no line of black shines through between them.</summary>
    public double Pixel { get; set; }

    /// <summary>It is played as PowerPoint does it, or nearly; false = a fade stands for it.</summary>
    public static bool Knows(Transition t) => t.Kind != TransitionKind.Other || t.Element is "p14:warp" or "p14:flythrough" or "p14:pan";

    private bool IsZoom(out bool inwards)
    {
        inwards = _kind.Direction == "in";
        return _kind.Kind == TransitionKind.Other && _kind.Element == "p14:warp";
    }

    /// <summary>Gives the slides back, so that they can be shown elsewhere.</summary>
    public void Release()
    {
        _old.Children.Clear();
        _new.Children.Clear();
        _lifted.Children.Clear();
        _tiles = null;
        Children.Clear();
        foreach (var s in new[] { _from, _to })
        {
            if (s is null) continue;
            if (!s.Root.Children.Contains(s.Content)) s.Root.Children.Add(s.Content);
            s.Content.Transform = null;
            s.Content.Opacity = 1;
            s.Content.OpacityMask = null;
        }
    }

    // ───────────── a moment ─────────────

    /// <summary>Faster in the first half, slower in the second.</summary>
    private static double Even(double p) => p < 0.5 ? 2 * p * p : 1 - 2 * (1 - p) * (1 - p);

    /// <summary>How far a slide that covers or uncovers the other one has come: slow, a quick stretch in the middle, slow for long.</summary>
    internal static double Sweep(double p) => Curve(p, 0.7, 0, 0.35, 1);

    /// <summary>To a corner it goes faster: a slide that comes takes its time only at the end, one that goes away is gone after half of the time.</summary>
    internal static double SweepToCorner(double p, bool comes) => comes ? Math.Min(Curve(p, 0.364, 0.158, 0.163, 1.078), 1) : Sweep(Math.Min(2 * p, 1));

    /// <summary>A Bézier curve from (0, 0) to (1, 1) over two points: its height at p.</summary>
    private static double Curve(double p, double x1, double y1, double x2, double y2)
    {
        double low = 0, high = 1;
        for (var i = 0; i < 24; i++)
        {
            var t = (low + high) / 2;
            if (At(t, x1, x2) < p) low = t;
            else high = t;
        }
        return p >= 1 ? 1 : p <= 0 ? 0 : At(low, y1, y2);

        static double At(double t, double a, double b) => 3 * (1 - t) * (1 - t) * t * a + 3 * (1 - t) * t * t * b + t * t * t;
    }

    /// <summary>From 0 at one time to 1 at another.</summary>
    private static double Between(double p, double from, double to) => Math.Clamp((p - from) / (to - from), 0, 1);

    public void Show(double share)
    {
        var p = Math.Clamp(share, 0, 1);
        double w = _size.Width, h = _size.Height, even = Even(p);
        switch (_kind.Kind)
        {
            case TransitionKind.Cut:
                // through black: the old one stands for half of the time, then there is nothing
                _old.Opacity = _kind.ThroughBlack && p < 0.5 ? 1 : 0;
                _new.Opacity = p >= 1 ? 1 : 0;
                break;
            case TransitionKind.Fade when _kind.ThroughBlack:
                _old.Opacity = 1 - SoftEdge.Round(2 * p);
                _new.Opacity = SoftEdge.Round(2 * p - 1);
                break;
            case TransitionKind.Push:
            {
                var (x, y) = Way(_kind.Direction ?? "l");
                Move(_old, _oldMove, x * w * even, y * h * even);
                Move(_new, _newMove, -x * w * (1 - even), -y * h * (1 - even));
                break;
            }
            case TransitionKind.Cover:
            {
                var (x, y) = Way(_kind.Direction ?? "l");
                var left = 1 - (x != 0 && y != 0 ? SweepToCorner(p, true) : Sweep(p));
                Move(_new, _newMove, -x * w * left, -y * h * left);
                break;
            }
            case TransitionKind.Uncover:
            {
                var (x, y) = Way(_kind.Direction ?? "l");
                var gone = x != 0 && y != 0 ? SweepToCorner(p, false) : Sweep(p);
                Move(_old, _oldMove, x * w * gone, y * h * gone);
                break;
            }
            case TransitionKind.Wipe: Uncover("wipe(" + (_kind.Direction switch { "r" => "left", "u" => "down", "d" => "up", _ => "right" }) + ")", p, Wide); break;
            case TransitionKind.Strips: Uncover("diagonal(" + (_kind.Direction switch { "ru" => "upRight", "ld" => "downLeft", "rd" => "downRight", _ => "upLeft" }) + ")", p, Wide); break;
            case TransitionKind.Split: Uncover($"barn({_kind.Direction ?? "out"}{(_kind.Vertical ? "Vertical" : "Horizontal")})", p, Wide); break;
            case TransitionKind.RandomBars: Uncover(_kind.Vertical ? "randombar(vertical)" : "randombar(horizontal)", p, Wide); break;
            case TransitionKind.Shape: Uncover((_kind.Figure ?? "circle") + "(out)", p, Medium); break;
            case TransitionKind.Wedge: Uncover("wedge", p, Medium); break;
            case TransitionKind.Wheel: Uncover((_kind.Element == "p14:wheelReverse" ? "wheelReverse(" : "wheel(") + _kind.Spokes + ")", p, Narrow); break;
            case TransitionKind.Dissolve: Uncover("dissolve", p, Field); break;
            case TransitionKind.Zoom:
                // inwards it is over after half of the time, outwards it begins then
                if (_kind.Direction == "in") Uncover("box(in)", Math.Min(2 * p, 1), Frame);
                else Uncover("box(out)", Math.Max(2 * p - 1, 0), Frame);
                break;
            case TransitionKind.Blinds or TransitionKind.Checkerboard or TransitionKind.Comb: Tiles(p); break;
            case TransitionKind.Newsflash:
                Grow(_new, _newGrow, Math.Max(p, 0.001), 400 * (1 - p));
                _new.Opacity = 1 - Math.Pow(1 - p, 3);
                break;
            case TransitionKind.Flash:
                // white in an instant and for a while, then the new slide comes out of it
                _over.Opacity = Math.Min(Between(p, 0.04, 0.16), 1 - Between(p, 0.45, 0.92));
                _old.Opacity = p < 0.3 ? 1 : 0;
                _new.Opacity = p < 0.3 ? 0 : 1;
                break;
            case TransitionKind.Reveal: Reveal(p); break;
            case TransitionKind.Other when _kind.Element == "p14:pan":
            {
                var (x, y) = Way(_kind.Direction ?? "l");
                var gone = SoftEdge.Round(1.64 * p - 0.64 * p * p);
                _new.Opacity = gone;
                if (_from is not null) Move(_from.Content, _oldMove, x * w * gone, y * h * gone);
                Move(_to.Content, _newMove, -x * w * (1 - gone), -y * h * (1 - gone));
                break;
            }
            case TransitionKind.Other when _kind.Element == "p14:flythrough":
            {
                // the backgrounds stay where they are
                var inwards = _kind.Direction != "out";
                _new.Opacity = even;
                if (_from is not null)
                {
                    Grow(_from.Content, _oldGrow, inwards ? Near(1 - even) : 1 / (1 + even), 0);
                    _from.Content.Opacity = 1 - even;
                }
                Grow(_to.Content, _newGrow, inwards ? 1 / (2 - even) + (_bounces ? 0.06 * Math.Sin(Math.PI * Between(p, 0.65, 1)) : 0) : Near(even), 0);
                _to.Content.Opacity = even;
                break;
            }
            case TransitionKind.Other when IsZoom(out var inwards):
                // one comes up to the eye or from there, the other one is a smaller picture over it
                _old.Opacity = 1 - even;
                Grow(_old, _oldGrow, inwards ? Near(1 - even) : 1 / (1 + even), 0);
                Grow(_new, _newGrow, inwards ? 1 / (2 - even) : Near(even), 0);
                _new.Opacity = inwards ? even : 1;
                break;
            default: _new.Opacity = SoftEdge.Round(p); break;
        }

        // something that comes up to the eye or from there: twice as large at half of the way
        static double Near(double way) => 1 / Math.Max(way, 0.1);
    }

    private void Uncover(string filter, double p, SoftEdge edge)
    {
        if (p >= 1) _shutter.Open(_new);
        else _shutter.Apply(_new, filter, new Rect(_size), p, true, edge);
    }

    /// <summary>Where a direction of the file goes to: "lu" = to the left and up.</summary>
    private static (double X, double Y) Way(string direction) => (direction.Contains('l') ? -1 : direction.Contains('r') ? 1 : 0, direction.Contains('u') ? -1 : direction.Contains('d') ? 1 : 0);

    private void Move(ContainerVisual v, TranslateTransform t, double x, double y)
    {
        (t.X, t.Y) = (Whole(x), Whole(y));
        v.Transform ??= t;
    }

    private double Whole(double v) => Pixel > 0 ? Math.Round(v / Pixel) * Pixel : v;

    private void Grow(ContainerVisual v, MatrixTransform t, double by, double angle, double right = 0)
    {
        var m = Matrix.Identity;
        m.Translate(-_size.Width / 2, -_size.Height / 2);
        m.Scale(by, by);
        if (angle != 0) m.Rotate(angle);
        m.Translate(_size.Width / 2 + right, _size.Height / 2);
        t.Matrix = m;
        v.Transform ??= t;
    }

    private static void Paint(DrawingVisual v, Brush brush)
    {
        using var dc = v.RenderOpen();
        dc.DrawRectangle(brush, null, new Rect(-1, -1, 10000, 10000));
        v.Opacity = 0;
    }

    // ───────────── reveal ─────────────

    private readonly LinearGradientBrush _leaves = Veil(), _comes = Veil();

    private static LinearGradientBrush Veil()
    {
        var g = new LinearGradientBrush { StartPoint = new Point(0, 0), EndPoint = new Point(1, 0) };
        for (var i = 0; i < 5; i++) g.GradientStops.Add(new GradientStop(Colors.Black, i / 4.0));
        return g;
    }

    /// <summary>What stands on the old slide goes, from the left to the right, before what stands on the new one comes, from the right to the left; both glide a little all the time. The file's direction changes nothing.</summary>
    private void Reveal(double p)
    {
        const double glide = 0.0335, growth = 0.083, lasts = 0.42;
        foreach (var brush in new[] { _leaves, _comes })
            foreach (var stop in brush.GradientStops)
            {
                var seen = ReferenceEquals(brush, _leaves) ? 1 - SoftEdge.Round((p - 0.02 - 0.1 * stop.Offset) / lasts) : SoftEdge.Round((p - 0.58 + 0.11 * stop.Offset) / lasts);
                stop.Color = Color.FromArgb((byte)Math.Round(seen * 255), 0, 0, 0);
            }
        if (_from is not null)
        {
            Grow(_from.Content, _oldGrow, 1 + growth * p, 0, -glide * _size.Width * p);
            (_kind.ThroughBlack ? _old : _from.Content).OpacityMask = p > 0 ? _leaves : null;
        }
        Grow(_to.Content, _newGrow, 1 + growth * (1 - p), 0, glide * _size.Width * (1 - p));
        (_kind.ThroughBlack ? _new : _to.Content).OpacityMask = p < 1 ? _comes : null;
        if (!_kind.ThroughBlack) _new.Opacity = SoftEdge.Round(p);
    }

    // ───────────── the ones with several pieces ─────────────

    /// <summary>A piece of the slides that moves for itself: it turns and shows the new slide, or it is pulled away.</summary>
    /// <param name="Begins">When it starts, as a share of the time.</param>
    /// <param name="Way">Which way it goes: along x or y; pieces that turn become narrower that way.</param>
    private sealed record Tile(Rect Place, double Begins, Vector Way, DrawingVisual Old, DrawingVisual? New)
    {
        public MatrixTransform MoveOld { get; } = new();
        public MatrixTransform MoveNew { get; } = new();
    }

    /// <summary>A turn of a slat or a field, the way of a tooth, as shares of the time.</summary>
    private const double SlatLasts = 0.25, FieldLasts = 0.3, ToothLasts = 0.633, UprightToothLasts = 0.47;

    private List<Tile> CutUp()
    {
        var tiles = new List<Tile>();
        var turns = _kind.Kind != TransitionKind.Comb;
        ImageSource? old = _from is null ? null : Picture(_from), fresh = turns ? Picture(_to) : null;
        double w = _size.Width, h = _size.Height;
        switch (_kind.Kind)
        {
            case TransitionKind.Blinds:
            {
                // the ones in the middle are the first
                var n = _kind.Vertical ? 18 : 14;
                for (var i = 0; i < n; i++) Add(_kind.Vertical ? Cell(i, n, 0, 1) : Cell(0, 1, i, n), 0.168 + 0.307 * Math.Abs(2.0 * i / (n - 1) - 1), _kind.Vertical ? new Vector(1, 0) : new Vector(0, 1));
                break;
            }
            case TransitionKind.Checkerboard:
            {
                // from the left to the right or from the top to the bottom, but not all of a row at once
                const int columns = 7, rows = 5;
                var random = new Random(20100415);
                for (var r = 0; r < rows; r++)
                    for (var c = 0; c < columns; c++) Add(Cell(c, columns, r, rows), 0.13 + 0.25 * (_kind.Vertical ? (double)r / (rows - 1) : (double)c / (columns - 1)) + 0.18 * random.NextDouble(), _kind.Vertical ? new Vector(0, 1) : new Vector(1, 0));
                break;
            }
            case TransitionKind.Comb when _kind.Vertical:
                for (var i = 0; i < 10; i++) Add(Cell(i, 10, 0, 1), 0.174, new Vector(0, i % 2 == 0 ? -1 : 1));
                break;
            case TransitionKind.Comb:
                // the lowest one first
                for (var i = 0; i < 7; i++) Add(Cell(0, 1, i, 7), 0.03 + 0.0477 * (6 - i), new Vector(i % 2 == 0 ? 1 : -1, 0));
                break;
        }
        return tiles;

        Rect Cell(int column, int columns, int row, int rows) => new(new Point(Whole(w * column / columns), Whole(h * row / rows)), new Point(column == columns - 1 ? w : Whole(w * (column + 1) / columns), row == rows - 1 ? h : Whole(h * (row + 1) / rows)));

        void Add(Rect place, double begins, Vector way) => tiles.Add(new Tile(place, begins, way, Piece(old, place), turns ? Piece(fresh, place) : null));

        static DrawingVisual Piece(ImageSource? of, Rect place)
        {
            var v = new DrawingVisual();
            using var dc = v.RenderOpen();
            dc.DrawRectangle(of is null ? Brushes.Black : new ImageBrush(of) { ViewboxUnits = BrushMappingMode.Absolute, Viewbox = place, ViewportUnits = BrushMappingMode.Absolute, Viewport = place, Stretch = Stretch.Fill }.Frozen(), null, place);
            return v;
        }
    }

    /// <summary>A slide as it is now, painted once, so that its pieces cost nothing.</summary>
    private BitmapSource Picture(SlideStage slide)
    {
        const double largest = 2560;
        var sharpness = Math.Min(Pixel > 0 ? 1 / Pixel : 4 / 3.0, largest / Math.Max(_size.Width, _size.Height));
        var b = new RenderTargetBitmap(Math.Max(1, (int)Math.Round(_size.Width * sharpness)), Math.Max(1, (int)Math.Round(_size.Height * sharpness)), 96 * sharpness, 96 * sharpness, PixelFormats.Pbgra32);
        b.Render(slide.Root);
        b.Freeze();
        return b;
    }

    private void Tiles(double p)
    {
        var turns = _kind.Kind != TransitionKind.Comb;
        if (p >= 1)
        {
            _over.Children.Clear();
            (_old.Opacity, _new.Opacity) = (0, 1);
            return;
        }
        _tiles ??= CutUp();
        // the new slide lies still under the teeth of a comb; behind slats that turn there is nothing
        (_old.Opacity, _new.Opacity) = (0, turns ? 0 : 1);
        if (_over.Children.Count == 0)
            foreach (var t in _tiles)
                foreach (var side in new[] { t.Old, t.New })
                {
                    if (side is null) continue;
                    side.Transform = ReferenceEquals(side, t.Old) ? t.MoveOld : t.MoveNew;
                    _over.Children.Add(side);
                }
        foreach (var t in _tiles)
            switch (_kind.Kind)
            {
                case TransitionKind.Blinds:
                {
                    // a slat is a little box with the old slide in front and the new one at its side: a quarter of a turn, both seen beside each other, a bit less than its place
                    var angle = Math.PI / 2 * SoftEdge.Round(Between(p, t.Begins, t.Begins + SlatLasts));
                    double front = Math.Cos(angle), side = Math.Sin(angle), gap = 0.09 * Math.Sin(2 * angle), all = (1 - gap) / (front + side);
                    t.MoveOld.Matrix = Squeezed(t, front * all, gap / 2);
                    t.MoveNew.Matrix = Squeezed(t, side * all, 1 - gap / 2 - side * all);
                    (t.Old.Opacity, t.New!.Opacity) = (front < 0.001 ? 0 : Light(front), side < 0.001 ? 0 : Light(side));
                    break;
                }
                case TransitionKind.Checkerboard:
                {
                    // a field is flat, with the new slide on its back: half a turn
                    var turn = Math.Cos(Math.PI * Between(p, t.Begins, t.Begins + FieldLasts));
                    t.MoveOld.Matrix = t.MoveNew.Matrix = Squeezed(t, Math.Abs(turn), (1 - Math.Abs(turn)) / 2);
                    (t.Old.Opacity, t.New!.Opacity) = (turn > 0 ? Light(turn) : 0, turn > 0 ? 0 : Light(-turn));
                    break;
                }
                default:
                {
                    var way = Between(p, t.Begins, t.Begins + (_kind.Vertical ? UprightToothLasts : ToothLasts));
                    t.MoveOld.Matrix = new Matrix(1, 0, 0, 1, Whole(t.Way.X * _size.Width * way * way), Whole(t.Way.Y * _size.Height * way * way));
                    break;
                }
            }

        // the more it is turned away, the less light falls on it
        static double Light(double towards) => Math.Min(1, 0.35 + 0.8 * towards);

        // narrower along its way, beginning at a share of its place
        static Matrix Squeezed(Tile t, double by, double at) =>
            t.Way.X != 0 ? new Matrix(by, 0, 0, 1, t.Place.X * (1 - by) + at * t.Place.Width, 0) : new Matrix(1, 0, 0, by, 0, t.Place.Y * (1 - by) + at * t.Place.Height);
    }
}
