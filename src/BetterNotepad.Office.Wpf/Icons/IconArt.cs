using System.Globalization;
using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;

namespace BetterNotepad.Office.Wpf.Icons;

/// <summary>What a layer of an icon is painted with.</summary>
internal enum IconRole
{
    /// <summary>s: line in the text color.</summary>
    Ink,
    /// <summary>k: heavier line in the text color (a bold letter).</summary>
    Heavy,
    /// <summary>d: line in the text color at half strength.</summary>
    Quiet,
    /// <summary>q: line in the text color that is only just there.</summary>
    Faint,
    /// <summary>K: heavier line in the accent color.</summary>
    AccentHeavy,
    /// <summary>a: line in the accent color.</summary>
    Accent,
    /// <summary>f: soft fill in the text color.</summary>
    Soft,
    /// <summary>b: soft fill in the accent color.</summary>
    AccentSoft,
    /// <summary>F: solid fill in the text color.</summary>
    Solid,
    /// <summary>A: solid fill in the accent color.</summary>
    AccentSolid,
}

/// <summary>
/// Line icons as data: layers of path commands on a 24-unit grid ("s:R4 4 16 16 2|a:M8 12 H16"). Before drawing at a size the
/// straight lines are moved onto device pixels and the rest follows (what hinting does for letters), so icons are sharp at 16, 20
/// and 24 px at every scaling. Besides M L H V A C Q Z (capital = absolute, small = relative) there are R x y w h r = rounded
/// rectangle and O cx cy r = circle.
/// </summary>
public static class IconArt
{
    private sealed record Command(char Op, double[] Args);

    private sealed record Layer(IconRole Role, List<Command> Commands);

    /// <summary>One icon ready for one size and scale.</summary>
    private sealed record Fitted(double Stroke, (IconRole Role, Geometry Geometry)[] Layers);

    private static readonly Dictionary<string, List<Layer>> Parsed = [];
    private static readonly Dictionary<(string Name, double Size, double Dpi), Fitted> Cache = [];

    public static bool Has(string name) => IconSet.All.ContainsKey(name);

    /// <summary>Paints an icon in a square whose top left corner should lie on a device pixel. <paramref name="mono"/> paints everything in that brush (on an accent fill).</summary>
    public static void Draw(DrawingContext dc, string name, Point at, double size, Skin skin, double dpi, Brush? mono = null)
    {
        if (!IconSet.All.TryGetValue(name, out var data)) return;
        Fitted? icon;
        lock (Cache)
        {
            if (!Cache.TryGetValue((name, size, dpi), out icon))
            {
                if (!Parsed.TryGetValue(name, out var layers)) layers = Parsed[name] = Parse(data);
                icon = Cache[(name, size, dpi)] = Fit(layers, size, dpi);
            }
        }
        dc.PushTransform(new TranslateTransform(at.X, at.Y));
        foreach (var (role, g) in icon.Layers)
        {
            var brush = mono ?? (role is IconRole.Accent or IconRole.AccentHeavy or IconRole.AccentSoft or IconRole.AccentSolid ? skin.AccentText : skin.Text);
            var opacity = role switch { IconRole.Quiet => 0.5, IconRole.Faint => 0.28, IconRole.Soft => 0.12, IconRole.AccentSoft => 0.26, _ => 1 };
            if (opacity < 1) dc.PushOpacity(opacity);
            if (role is IconRole.Soft or IconRole.AccentSoft or IconRole.Solid or IconRole.AccentSolid) dc.DrawGeometry(brush, null, g);
            else dc.DrawGeometry(null, skin.Pen(brush, role is IconRole.Heavy or IconRole.AccentHeavy ? icon.Stroke * 1.7 : icon.Stroke), g);
            if (opacity < 1) dc.Pop();
        }
        dc.Pop();
    }

    /// <summary>Line width in units of 1/96 inch for a size: 1.5 at 24, a little more than proportional below, whole pixels where that is close.</summary>
    internal static double StrokeFor(double size, double dpi)
    {
        var px = (size <= 16 ? 1.15 : size <= 20 ? 1.3 : size <= 24 ? 1.5 : 1.5 + (size - 24) * 0.03) * dpi;
        var whole = Math.Round(px);
        return (whole >= 1 && Math.Abs(px - whole) <= 0.31 ? whole : px) / dpi;
    }

    private static List<Layer> Parse(string data)
    {
        var layers = new List<Layer>();
        foreach (var part in data.Split('|', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
        {
            var role = part[0] switch
            {
                's' => IconRole.Ink, 'k' => IconRole.Heavy, 'K' => IconRole.AccentHeavy, 'd' => IconRole.Quiet, 'q' => IconRole.Faint, 'a' => IconRole.Accent, 'f' => IconRole.Soft, 'b' => IconRole.AccentSoft, 'F' => IconRole.Solid, 'A' => IconRole.AccentSolid,
                _ => throw new FormatException("Unknown icon layer in: " + data),
            };
            if (part.Length < 3 || part[1] != ':') throw new FormatException("Bad icon layer in: " + data);
            layers.Add(new Layer(role, Commands(part.AsSpan(2))));
        }
        return layers;
    }

    private static int Arity(char op) => char.ToUpperInvariant(op) switch { 'M' or 'L' => 2, 'H' or 'V' => 1, 'A' => 7, 'C' => 6, 'Q' => 4, 'Z' => 0, 'R' => 5, 'O' => 3, _ => throw new FormatException("Unknown icon command " + op) };

    /// <summary>Reads the commands and makes them absolute.</summary>
    private static List<Command> Commands(ReadOnlySpan<char> s)
    {
        var list = new List<Command>();
        double x = 0, y = 0, sx = 0, sy = 0;
        var op = ' ';
        var i = 0;
        while (true)
        {
            while (i < s.Length && (char.IsWhiteSpace(s[i]) || s[i] == ',')) i++;
            if (i >= s.Length) break;
            if (char.IsLetter(s[i])) op = s[i++];
            else if (op is 'M') op = 'L';
            else if (op is 'm') op = 'l';
            var a = new double[Arity(op)];
            for (var n = 0; n < a.Length; n++) a[n] = Number(s, ref i);
            var rel = char.IsLower(op);
            var up = char.ToUpperInvariant(op);
            double ox = rel ? x : 0, oy = rel ? y : 0;
            switch (up)
            {
                case 'M' or 'L': (x, y) = (a[0] += ox, a[1] += oy); break;
                case 'H': a = [x = a[0] + ox, y]; up = 'L'; break;
                case 'V': a = [x, y = a[0] + oy]; up = 'L'; break;
                case 'A': (x, y) = (a[5] += ox, a[6] += oy); break;
                case 'C': a[0] += ox; a[1] += oy; a[2] += ox; a[3] += oy; (x, y) = (a[4] += ox, a[5] += oy); break;
                case 'Q': a[0] += ox; a[1] += oy; (x, y) = (a[2] += ox, a[3] += oy); break;
                case 'Z': (x, y) = (sx, sy); break;
            }
            if (up == 'M') (sx, sy) = (x, y);
            list.Add(new Command(up, a));
            if (up == 'Z') op = ' ';
        }
        return list;

        static double Number(ReadOnlySpan<char> s, ref int i)
        {
            while (i < s.Length && (char.IsWhiteSpace(s[i]) || s[i] == ',')) i++;
            var start = i;
            if (i < s.Length && s[i] is '-' or '+') i++;
            var dot = false;
            while (i < s.Length && (char.IsAsciiDigit(s[i]) || s[i] == '.' && !dot))
            {
                dot |= s[i] == '.';
                i++;
            }
            return double.Parse(s[start..i], CultureInfo.InvariantCulture);
        }
    }

    private static Fitted Fit(List<Layer> layers, double size, double dpi)
    {
        var stroke = StrokeFor(size, dpi);
        double k = size * dpi / 24, w = stroke * dpi;
        List<double> xs = [], ys = [];
        foreach (var layer in layers) Keys(layer, xs, ys);
        var mx = new Axis(xs, k, w);
        var my = new Axis(ys, k, w);
        var fitted = new (IconRole, Geometry)[layers.Count];
        for (var i = 0; i < layers.Count; i++) fitted[i] = (layers[i].Role, Build(layers[i], mx, my, k, dpi, w));
        return new Fitted(stroke, fitted);
    }

    /// <summary>Collects where straight horizontal and vertical lines run.</summary>
    private static void Keys(Layer layer, List<double> xs, List<double> ys)
    {
        double x = 0, y = 0, sx = 0, sy = 0;
        foreach (var (op, a) in layer.Commands)
        {
            double px = x, py = y;
            switch (op)
            {
                case 'M': (sx, sy) = (x, y) = (a[0], a[1]); continue;
                case 'L': (x, y) = (a[0], a[1]); break;
                case 'Z': (x, y) = (sx, sy); break;
                case 'A': (x, y) = (a[5], a[6]); continue;
                case 'C': (x, y) = (a[4], a[5]); continue;
                case 'Q': (x, y) = (a[2], a[3]); continue;
                case 'R':
                    xs.Add(a[0]);
                    xs.Add(a[0] + a[2]);
                    ys.Add(a[1]);
                    ys.Add(a[1] + a[3]);
                    continue;
                default: continue;
            }
            if (Math.Abs(px - x) < 0.01 && Math.Abs(py - y) >= 1.4) xs.Add(x);
            else if (Math.Abs(py - y) < 0.01 && Math.Abs(px - x) >= 1.4) ys.Add(y);
        }
    }

    private static Geometry Build(Layer layer, Axis mx, Axis my, double k, double dpi, double w)
    {
        var filled = layer.Role is IconRole.Soft or IconRole.AccentSoft or IconRole.Solid or IconRole.AccentSolid;
        var g = new StreamGeometry { FillRule = FillRule.Nonzero };
        using (var c = g.Open())
        {
            var open = false;
            for (var i = 0; i < layer.Commands.Count; i++)
            {
                var (op, a) = layer.Commands[i];
                switch (op)
                {
                    case 'M':
                        // closed when the figure's next Z comes before its next M
                        c.BeginFigure(P(a[0], a[1]), filled, filled || Closes(layer.Commands, i));
                        open = true;
                        break;
                    case 'L' when open: c.LineTo(P(a[0], a[1]), true, true); break;
                    case 'A' when open: c.ArcTo(P(a[5], a[6]), new Size(a[0] * k / dpi, a[1] * k / dpi), a[2], a[3] != 0, a[4] != 0 ? SweepDirection.Clockwise : SweepDirection.Counterclockwise, true, true); break;
                    case 'C' when open: c.BezierTo(P(a[0], a[1]), P(a[2], a[3]), P(a[4], a[5]), true, true); break;
                    case 'Q' when open: c.QuadraticBezierTo(P(a[0], a[1]), P(a[2], a[3]), true, true); break;
                    case 'Z': open = false; break;
                    case 'R': Box(c, P(a[0], a[1]), P(a[0] + a[2], a[1] + a[3]), a[4] * k / dpi, filled); open = false; break;
                    case 'O': Circle(c, a, filled); open = false; break;
                }
            }
        }
        g.Freeze();
        return g;

        Point P(double x, double y) => new(mx.Map(x) / dpi, my.Map(y) / dpi);

        // a circle keeps its shape: the box of its outer edge goes onto whole pixels when it is big enough to have flat-looking sides
        void Circle(StreamGeometryContext c, double[] a, bool fill)
        {
            double cx = mx.Map(a[0]), cy = my.Map(a[1]), r = a[2] * k;
            if (r >= 3)
            {
                var edge = fill ? 0 : w / 2;
                var d = Math.Round(2 * (r + edge));
                cx = Math.Round(cx - d / 2) + d / 2;
                cy = Math.Round(cy - d / 2) + d / 2;
                r = d / 2 - edge;
            }
            var size = new Size(r / dpi, r / dpi);
            c.BeginFigure(new Point((cx - r) / dpi, cy / dpi), fill, true);
            c.ArcTo(new Point((cx + r) / dpi, cy / dpi), size, 0, false, SweepDirection.Clockwise, true, true);
            c.ArcTo(new Point((cx - r) / dpi, cy / dpi), size, 0, false, SweepDirection.Clockwise, true, true);
        }
    }

    private static bool Closes(List<Command> commands, int from)
    {
        for (var i = from + 1; i < commands.Count; i++)
        {
            if (commands[i].Op == 'Z') return true;
            if (commands[i].Op is 'M' or 'R' or 'O') return false;
        }
        return false;
    }

    private static void Box(StreamGeometryContext c, Point a, Point b, double r, bool fill)
    {
        r = Math.Min(r, Math.Min(b.X - a.X, b.Y - a.Y) / 2);
        var s = new Size(r, r);
        c.BeginFigure(new Point(a.X + r, a.Y), fill, true);
        c.LineTo(new Point(b.X - r, a.Y), true, true);
        if (r > 0) c.ArcTo(new Point(b.X, a.Y + r), s, 0, false, SweepDirection.Clockwise, true, true);
        c.LineTo(new Point(b.X, b.Y - r), true, true);
        if (r > 0) c.ArcTo(new Point(b.X - r, b.Y), s, 0, false, SweepDirection.Clockwise, true, true);
        c.LineTo(new Point(a.X + r, b.Y), true, true);
        if (r > 0) c.ArcTo(new Point(a.X, b.Y - r), s, 0, false, SweepDirection.Clockwise, true, true);
        c.LineTo(new Point(a.X, a.Y + r), true, true);
        if (r > 0) c.ArcTo(new Point(a.X + r, a.Y), s, 0, false, SweepDirection.Clockwise, true, true);
    }

    /// <summary>Grid units → device pixels along one axis, bent so that every line's edge lies on a pixel.</summary>
    internal sealed class Axis
    {
        private readonly List<(double From, double To)> _keys = [];
        private readonly double _k;

        public Axis(List<double> keys, double k, double w)
        {
            _k = k;
            keys.Sort();
            var at = new List<double>();
            foreach (var v in keys)
                if (at.Count == 0 || v - at[^1] > 0.05) at.Add(v);
            for (var i = 0; i < at.Count;)
            {
                // three or more lines at equal distances stay at equal distances (text lines, table rules)
                var run = i + 1;
                if (i + 2 < at.Count)
                {
                    var d = at[i + 1] - at[i];
                    while (run < at.Count && Math.Abs(at[run] - at[run - 1] - d) < 0.05) run++;
                    if (run - i >= 3)
                    {
                        var step = Math.Max(Math.Round(d * k), 2);
                        var middle = (at[i] + at[run - 1]) / 2 * k;
                        var first = Low(middle - step * (run - 1 - i) / 2, w);
                        for (var n = i; n < run; n++) _keys.Add((at[n], first + step * (n - i)));
                        i = run;
                        continue;
                    }
                }
                _keys.Add((at[i], at[i] < 12 ? Low(at[i] * k, w) : High(at[i] * k, w)));
                i++;
            }
            for (var i = 1; i < _keys.Count; i++) // never out of order
                if (_keys[i].To <= _keys[i - 1].To) _keys[i] = (_keys[i].From, _keys[i - 1].To + Math.Max(1, (_keys[i].From - _keys[i - 1].From) * k));
        }

        public double Map(double v)
        {
            if (_keys.Count == 0) return v * _k;
            if (v <= _keys[0].From) return _keys[0].To + (v - _keys[0].From) * _k;
            if (v >= _keys[^1].From) return _keys[^1].To + (v - _keys[^1].From) * _k;
            var i = 1;
            while (_keys[i].From < v) i++;
            var (a, b) = (_keys[i - 1], _keys[i]);
            return a.To + (v - a.From) / (b.From - a.From) * (b.To - a.To);
        }

        /// <summary>Left / upper edge of the line on a pixel.</summary>
        private static double Low(double center, double w) => Math.Round(center - w / 2) + w / 2;

        /// <summary>Right / lower edge on a pixel: with fractional widths a box is sharp all round outside.</summary>
        private static double High(double center, double w) => Math.Round(center + w / 2) - w / 2;
    }
}

/// <summary>An icon as an element, for places that are not self-drawn.</summary>
public sealed class IconView : FrameworkElement
{
    public static readonly DependencyProperty NameOfProperty = DependencyProperty.Register(nameof(Icon), typeof(string), typeof(IconView), new FrameworkPropertyMetadata("", FrameworkPropertyMetadataOptions.AffectsRender));

    public IconView() => IsHitTestVisible = false;

    public string Icon
    {
        get => (string)GetValue(NameOfProperty);
        set => SetValue(NameOfProperty, value);
    }

    protected override Size MeasureOverride(Size availableSize) => new(double.IsNaN(Width) ? 20 : Width, double.IsNaN(Height) ? 20 : Height);

    protected override void OnRender(DrawingContext dc) => IconArt.Draw(dc, Icon, default, Math.Min(ActualWidth, ActualHeight), Skin.Of(this), VisualTreeHelper.GetDpi(this).PixelsPerDip);
}
