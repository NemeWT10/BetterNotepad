using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Wpf.Drawing;

namespace BetterNotepad.Slides.Wpf.Show.Stage;

/// <summary>
/// The edge between what has been reached and what has not. PowerPoint's are always soft: on shapes a seventh of the way and even, on slides of
/// a width that depends on the kind and with a slow beginning and end (measured in films it made).
/// </summary>
/// <param name="Width">As a share of the whole way.</param>
/// <param name="IsRound">Slow at both ends.</param>
internal readonly record struct SoftEdge(double Width, bool IsRound)
{
    public static readonly SoftEdge OfShapes = new(1 / 7.0, false);

    /// <summary>How much is seen of a point that is reached at <paramref name="order"/> (0 = first, 1 = last) when a share of the time is over.</summary>
    public double At(double order, double share)
    {
        var t = Math.Clamp((share * (1 + Width) - order) / Width, 0, 1);
        return IsRound ? Round(t) : t;
    }

    /// <summary>From 0 to 1, slow at both ends.</summary>
    public static double Round(double t) => (1 - Math.Cos(Math.PI * Math.Clamp(t, 0, 1))) / 2;
}

/// <summary>
/// The filters of animations and transitions: "wipe(left)", "circle(in)", "blinds(horizontal)"… say in which order the points of a box are
/// reached. The box counts as a square, so a circle on a wide one is an ellipse. The same filters serve a small text and a whole slide.
/// </summary>
internal static class Uncovering
{
    /// <summary>"wheel(4)" → wheel, 4.</summary>
    public static (string Name, string Way) Parse(string filter)
    {
        var open = filter.IndexOf('(');
        return open < 0 ? (filter.Trim(), "") : (filter[..open].Trim(), filter[(open + 1)..].TrimEnd(')', ' '));
    }

    /// <summary>
    /// For filters that no gradient can draw: when a point is reached, 0 … 1. Points are counted from the middle: −1 … 1 from left to right and
    /// from top to bottom. Null = it is none of them.
    /// </summary>
    public static Func<double, double, double>? Order(string filter)
    {
        var (name, way) = Parse(filter);
        var inwards = way.StartsWith("in", StringComparison.Ordinal);
        switch (name)
        {
            case "box": return Turned(static (x, y) => Math.Max(Math.Abs(x), Math.Abs(y)));
            case "diamond": return Turned(static (x, y) => (Math.Abs(x) + Math.Abs(y)) / 2);
            case "plus": return Turned(static (x, y) => Math.Min(Math.Abs(x), Math.Abs(y)));
            case "wedge": return static (x, y) => 1 - Math.Abs(1 - 2 * Angle(x, y));
            case "wheel" or "wheelReverse":
            {
                var n = int.TryParse(way, out var spokes) ? Math.Clamp(spokes, 1, 32) : 4;
                var back = name == "wheelReverse";
                return (x, y) => Part((back ? 1 - Angle(x, y) : Angle(x, y)) * n);
            }
            case "strips":
            {
                // stairs: all of a field at once
                double sx = way.Contains("Left", StringComparison.OrdinalIgnoreCase) ? -1 : 1, sy = way.Contains("up", StringComparison.OrdinalIgnoreCase) ? -1 : 1;
                return (x, y) => (Stair(sx * x) + Stair(sy * y)) / (2 * Stairs - 2);
            }
            default: return null;
        }

        Func<double, double, double> Turned(Func<double, double, double> outwards) => inwards ? (x, y) => 1 - outwards(x, y) : outwards;

        static double Stair(double v) => Math.Clamp(Math.Floor((1 + v) / 2 * Stairs), 0, Stairs - 1);
    }

    /// <summary>Slats of blinds, fields of a checkerboard along its way, rows of it across.</summary>
    public const int Slats = 6;

    public const int Stairs = 16;

    private static double Part(double v) => v - Math.Floor(v);

    /// <summary>Around the middle, clockwise from the top, 0 … 1.</summary>
    private static double Angle(double x, double y) => Part(Math.Atan2(x, -y) / (2 * Math.PI));

    /// <summary>
    /// Fields that are reached in an order that looks random and is always the same: "dissolve" and "randombar". On shapes they are tiny and most of
    /// them come in the middle of the time, on slides they are large and come evenly.
    /// </summary>
    /// <param name="size">Of the box: a single letter needs only a few.</param>
    public static (int Columns, int Rows, double[] Orders)? Noise(string filter, Size size, bool isSlide)
    {
        var (name, way) = Parse(filter);
        var random = new Random(20100415);
        int columns, rows;
        switch (name)
        {
            case "dissolve" or "pixelate":
                (columns, rows) = isSlide ? (54, 42) : (Tiny(size.Width), Tiny(size.Height));
                return (columns, rows, [.. Enumerable.Range(0, columns * rows).Select(_ => isSlide ? random.NextDouble() : Usual(0.18))]);
            case "randombar":
            {
                var upright = way == "vertical";
                if (!isSlide) return upright ? (Tiny(size.Width), 1, Bars(Tiny(size.Width))) : (1, Tiny(size.Height), Bars(Tiny(size.Height)));
                // streaks that change a little along their way
                const int streaks = 102, along = 4;
                var all = new double[streaks * along];
                for (var i = 0; i < streaks; i++)
                {
                    var one = random.NextDouble();
                    for (var k = 0; k < along; k++) all[upright ? k * streaks + i : i * along + k] = Math.Clamp(one + 0.3 * (random.NextDouble() - 0.5), 0, 1);
                }
                return upright ? (streaks, along, all) : (along, streaks, all);
            }
            default: return null;
        }

        // 256, but none smaller than three quarters of a point
        static int Tiny(double length) => (int)Math.Clamp(Math.Ceiling(length / 0.75), 4, 256);

        double[] Bars(int n) => [.. Enumerable.Range(0, n).Select(_ => Usual(0.21))];

        // around the middle, as a bell curve
        double Usual(double spread) => Math.Clamp(0.5 + spread * Math.Sqrt(-2 * Math.Log(1 - random.NextDouble())) * Math.Cos(2 * Math.PI * random.NextDouble()), 0, 1);
    }
}

/// <summary>Lets only a part of a visual be seen, as far as a filter has come. Keeps its brushes from one picture to the next.</summary>
internal sealed class Shutter
{
    private string _filter = "";
    private Rect _box;
    private SoftEdge _edge;
    private Mask? _mask;
    private bool _set;

    /// <summary>Takes everything off again.</summary>
    public void Open(ContainerVisual v)
    {
        if (!_set) return;
        v.OpacityMask = null;
        _set = false;
    }

    /// <param name="box">What the filter runs over, in the visual's own measures.</param>
    /// <param name="enters">What has been reached is seen; else what has not been reached yet.</param>
    public void Apply(ContainerVisual v, string filter, Rect box, double share, bool enters, SoftEdge edge)
    {
        if (_mask is null || _filter != filter || _box != box || _edge != edge)
        {
            (_filter, _box, _edge) = (filter, box, edge);
            _mask = Bands.For(filter, box, edge.IsRound) ?? Fields.For(filter, box, edge.IsRound) ?? (Mask)new Even();
        }
        _set = true;
        _mask.Show(edge, share, enters);
        if (!ReferenceEquals(v.OpacityMask, _mask.Brush)) v.OpacityMask = _mask.Brush;
    }

    private abstract class Mask
    {
        public abstract Brush Brush { get; }

        public abstract void Show(SoftEdge edge, double share, bool enters);
    }

    /// <summary>An unknown filter: a fade says the same.</summary>
    private sealed class Even : Mask
    {
        private readonly SolidColorBrush _brush = new(Colors.Black);

        public override Brush Brush => _brush;

        public override void Show(SoftEdge edge, double share, bool enters) => _brush.Color = Color.FromArgb((byte)Math.Round((enters ? share : 1 - share) * 255), 0, 0, 0);
    }

    /// <summary>Everything that runs along lines and circles: gradients, sharp at any size.</summary>
    private sealed class Bands : Mask
    {
        /// <summary>Enough for a round edge.</summary>
        private const int Steps = 9;

        private readonly GradientBrush[] _all;
        private readonly bool _isTurned;

        private Bands(Brush brush, bool isTurned, params GradientBrush[] all)
        {
            (Brush, _isTurned, _all) = (brush, isTurned, all);
            foreach (var g in all)
                for (var i = 0; i < Steps; i++) g.GradientStops.Add(new GradientStop(Colors.Transparent, 0));
        }

        public override Brush Brush { get; }

        public static Bands? For(string filter, Rect box, bool isSlide)
        {
            var (name, way) = Uncovering.Parse(filter);
            Point middle = new(box.X + box.Width / 2, box.Y + box.Height / 2);
            var inwards = way.StartsWith("in", StringComparison.Ordinal);
            switch (name)
            {
                case "wipe" or "slide":
                    return One(way.ToLowerInvariant() switch
                    {
                        "left" or "fromleft" => Line(box.TopLeft, box.TopRight), "right" or "fromright" => Line(box.TopRight, box.TopLeft), "down" or "frombottom" => Line(box.BottomLeft, box.TopLeft), _ => Line(box.TopLeft, box.BottomLeft),
                    });
                case "diagonal":
                    return One(way switch { "downRight" => Across(box.TopLeft, box.BottomRight), "downLeft" => Across(box.TopRight, box.BottomLeft), "upRight" => Across(box.BottomLeft, box.TopRight), _ => Across(box.BottomRight, box.TopLeft) });
                case "barn":
                {
                    Point edge = way.EndsWith("Vertical", StringComparison.Ordinal) ? new(box.X, middle.Y) : new(middle.X, box.Y);
                    return One(inwards ? Line(edge, middle, GradientSpreadMethod.Reflect) : Line(middle, edge, GradientSpreadMethod.Reflect));
                }
                case "circle":
                {
                    // it ends in the corners: on a shape as an ellipse, on a slide as a true circle
                    var corner = Math.Sqrt(box.Width * box.Width + box.Height * box.Height) / 2;
                    var g = new RadialGradientBrush { MappingMode = BrushMappingMode.Absolute, Center = middle, GradientOrigin = middle, RadiusX = isSlide ? corner : box.Width / Math.Sqrt(2), RadiusY = isSlide ? corner : box.Height / Math.Sqrt(2) };
                    return new Bands(g, inwards, g);
                }
                case "blinds": return One(way == "vertical" ? Line(box.TopLeft, box.TopLeft + new Vector(box.Width / Uncovering.Slats, 0), GradientSpreadMethod.Repeat) : Line(box.TopLeft, box.TopLeft + new Vector(0, box.Height / Uncovering.Slats), GradientSpreadMethod.Repeat));
                case "checkerboard":
                {
                    // two sets of rows, the second one half a field behind
                    var down = way == "down";
                    double field = (down ? box.Height : box.Width) / Uncovering.Slats, row = (down ? box.Width : box.Height) / Uncovering.Slats;
                    var sets = new LinearGradientBrush[2];
                    var all = new DrawingGroup();
                    for (var i = 0; i < 2; i++)
                    {
                        var from = box.TopLeft + (down ? new Vector(0, -field / 2 * i) : new Vector(-field / 2 * i, 0));
                        sets[i] = Line(from, from + (down ? new Vector(0, field) : new Vector(field, 0)), GradientSpreadMethod.Repeat);
                        var rows = new GeometryGroup();
                        for (var k = i; k < Uncovering.Slats; k += 2) rows.Children.Add(new RectangleGeometry(down ? new Rect(box.X + k * row, box.Y, row, box.Height) : new Rect(box.X, box.Y + k * row, box.Width, row)));
                        all.Children.Add(new GeometryDrawing(sets[i], null, rows));
                    }
                    return new Bands(new DrawingBrush(all) { ViewboxUnits = BrushMappingMode.Absolute, Viewbox = box, ViewportUnits = BrushMappingMode.Absolute, Viewport = box, Stretch = Stretch.Fill }, false, sets);
                }
                default: return null;
            }

            static Bands One(GradientBrush g) => new(g, false, g);

            static LinearGradientBrush Line(Point from, Point to, GradientSpreadMethod beyond = GradientSpreadMethod.Pad) => new() { MappingMode = BrushMappingMode.Absolute, StartPoint = from, EndPoint = to, SpreadMethod = beyond };

            // so that both corners beside the way are reached at the same time
            static LinearGradientBrush Across(Point from, Point to)
            {
                double w = to.X - from.X, h = to.Y - from.Y, k = 2 * Math.Abs(w * h) / Math.Max(w * w + h * h, 1e-9);
                return Line(from, new Point(from.X + Math.Abs(h) * k * Math.Sign(w), from.Y + Math.Abs(w) * k * Math.Sign(h)));
            }
        }

        public override void Show(SoftEdge edge, double share, bool enters)
        {
            // where the edge ends and begins along the way; outside of it there is only all or nothing
            double front = share * (1 + edge.Width), from = Math.Clamp(front - edge.Width, 0, 1), to = Math.Clamp(front, 0, 1);
            for (var i = 0; i < Steps; i++)
            {
                var order = from + (to - from) * i / (Steps - 1);
                var seen = edge.At(order, share);
                var color = Color.FromArgb((byte)Math.Round((enters ? seen : 1 - seen) * 255), 0, 0, 0);
                foreach (var g in _all)
                {
                    // gradients are read from the beginning to the end
                    var stop = g.GradientStops[_isTurned ? Steps - 1 - i : i];
                    (stop.Offset, stop.Color) = (_isTurned ? 1 - order : order, color);
                }
            }
        }
    }

    /// <summary>Everything else: a small picture that says for each of its fields when it is reached.</summary>
    private sealed class Fields : Mask
    {
        private const int Levels = 1024, Largest = 480;

        private readonly ushort[] _orders;
        private readonly byte[] _pixels;
        private readonly byte[] _seen = new byte[Levels];
        private readonly WriteableBitmap _picture;
        private readonly TileBrush _brush;

        private Fields(Rect box, int columns, int rows, Func<int, int, double> order, bool smooth)
        {
            // a smooth one has one more field on each side: beyond its last ones a picture fades away
            var more = smooth ? 1 : 0;
            int w = columns + 2 * more, h = rows + 2 * more;
            _orders = new ushort[w * h];
            _pixels = new byte[w * h * 4];
            for (var y = 0; y < h; y++)
                for (var x = 0; x < w; x++) _orders[y * w + x] = (ushort)Math.Round(Math.Clamp(order(Math.Clamp(x - more, 0, columns - 1), Math.Clamp(y - more, 0, rows - 1)), 0, 1) * (Levels - 1));
            _picture = new WriteableBitmap(w, h, 96, 96, PixelFormats.Pbgra32, null);
            double fw = box.Width / columns * more, fh = box.Height / rows * more;
            var place = new Rect(box.X - fw, box.Y - fh, box.Width + 2 * fw, box.Height + 2 * fh);
            if (smooth) _brush = new ImageBrush(_picture);
            else
            {
                // a brush smooths its picture whatever it is told; a drawing does not
                var sharp = new DrawingGroup { Children = { new ImageDrawing(_picture, place) } };
                RenderOptions.SetBitmapScalingMode(sharp, BitmapScalingMode.NearestNeighbor);
                _brush = new DrawingBrush(sharp) { ViewboxUnits = BrushMappingMode.Absolute, Viewbox = place };
            }
            (_brush.ViewportUnits, _brush.Viewport, _brush.Stretch) = (BrushMappingMode.Absolute, place, Stretch.Fill);
        }

        public override Brush Brush => _brush;

        public static Fields? For(string filter, Rect box, bool isSlide)
        {
            if (Uncovering.Noise(filter, box.Size, isSlide) is var (columns, rows, orders)) return new Fields(box, columns, rows, (x, y) => orders[y * columns + x], isSlide && filter.StartsWith("randombar", StringComparison.Ordinal));
            if (Uncovering.Order(filter) is not { } order) return null;
            var stairs = filter.StartsWith("strips", StringComparison.Ordinal);
            // even numbers: a wheel begins between two fields
            int w = stairs ? Uncovering.Stairs : Even(box.Width), h = stairs ? Uncovering.Stairs : Even(box.Height);
            return new Fields(box, w, h, (x, y) => order((x + 0.5) / w * 2 - 1, (y + 0.5) / h * 2 - 1), !stairs);

            int Even(double length) => 2 * (int)Math.Round(Math.Clamp(length * Math.Min(1, Largest / Math.Max(box.Width, box.Height)), 32, Largest) / 2);
        }

        public override void Show(SoftEdge edge, double share, bool enters)
        {
            for (var i = 0; i < Levels; i++)
            {
                var seen = edge.At(i / (Levels - 1.0), share);
                _seen[i] = (byte)Math.Round((enters ? seen : 1 - seen) * 255);
            }
            for (var i = 0; i < _orders.Length; i++) _pixels[i * 4 + 3] = _seen[_orders[i]];
            _picture.WritePixels(new Int32Rect(0, 0, _picture.PixelWidth, _picture.PixelHeight), _pixels, _picture.PixelWidth * 4, 0);
        }
    }
}
