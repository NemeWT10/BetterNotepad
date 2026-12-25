using System.Globalization;
using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Office.Wpf.Ribbon;

namespace BetterNotepad.Office.Wpf.Controls;

/// <summary>The drawings of the PowerPoint ribbon: every preset shape from its own geometry, slides in the middle of a transition, stars in the middle of an animation, effects, tones of a picture.</summary>
internal static partial class Glances
{
    private static readonly Color White = Colors.White, Black = Colors.Black;

    private static Size? SlideRowSize(string family) => family switch
    {
        "slidesize" => new Size(42, 28), "autofit" => new Size(34, 26), "charspace" => new Size(38, 20), "ends" => new Size(64, 14), "cellmargin" => new Size(38, 28), _ => null,
    };

    private static bool IsSlide(string family) => family is "slidesize" or "autofit" or "charspace" or "ends" or "cellmargin" or "preset" or "shadow" or "reflection" or "soft" or "brightness" or "contrast" or "opacity" or "handout" or "transition" or "anim";

    private static void DrawSlide(Pad p, string family, string what)
    {
        switch (family)
        {
            case "slidesize":
                var wide = what == "16:9";
                double sw = wide ? 40 : 30, sh = 22.5;
                p.Page((p.Box.Width - sw) / 2, (p.Box.Height - sh) / 2, sw, sh);
                p.Text(what, 10, p.Skin.AccentText, p.Box.Width / 2, p.Box.Height / 2, TextAlignment.Center);
                break;
            case "autofit": Autofit(p, what[(what.IndexOf('.') + 1)..]); break;
            case "charspace": CharacterSpacing(p, what); break;
            case "ends": Ends(p, what); break;
            case "cellmargin":
                double m = what switch { "none" => 0, "narrow" => 3, "wide" => 9, _ => 6 }, my = Math.Min(m, 6);
                p.Frame(p.Skin.Dim, 0, 0, p.Box.Width, p.Box.Height, 2);
                p.Fill(p.Skin.AccentSoft, m + 1, my + 1, p.Box.Width - 2 * m - 2, p.Box.Height - 2 * my - 2);
                p.Lines(p.Skin.AccentText, m + 3, my + 4, p.Box.Width - 2 * m - 6, Math.Max(2, (int)((p.Box.Height - 2 * my - 4) / 5)), 5);
                break;
            case "preset": Preset(p, what); break;
            case "shadow" or "reflection" or "soft": Effect(p, family, what); break;
            case "brightness" or "contrast" or "opacity":
                var v = double.Parse(what, CultureInfo.InvariantCulture) / 100;
                var room = SlidePaint.Page(new Rect(p.Box.X + 6, p.Box.Y + 5, Math.Max(4, p.Box.Width - 12), Math.Max(4, p.Box.Height - 10)), 1.45, p.Scale);
                if (family == "opacity") Checks(p.Dc, room);
                if (family == "opacity") p.Dc.PushOpacity(1 - v);
                SlidePaint.Sample(p.Dc, room, family == "brightness" ? c => v < 0 ? TextLook.Mix(c, Black, -v) : TextLook.Mix(c, White, v) : family == "contrast" ? c => Contrasted(c, v) : null);
                if (family == "opacity") p.Dc.Pop();
                break;
            case "handout": Handout(p, what[7..]); break;
            case "transition": Transition(p, what); break;
            case "anim": Animation(p, what); break;
        }
    }

    private static Color Contrasted(Color c, double by)
    {
        return Color.FromRgb(One(c.R), One(c.G), One(c.B));

        byte One(byte v) => (byte)Math.Clamp(127.5 + (v - 127.5) * (by < 0 ? 1 + by : 1 + by * 2), 0, 255);
    }

    /// <summary>The checkered ground that means "transparent".</summary>
    private static void Checks(DrawingContext dc, Rect r)
    {
        dc.DrawRectangle(Brushes.White, null, r);
        dc.PushClip(new RectangleGeometry(r));
        for (var y = 0; y * 5 < r.Height; y++)
            for (var x = y % 2; x * 5 < r.Width; x += 2) dc.DrawRectangle(Brushes.LightGray, null, new Rect(r.X + x * 5, r.Y + y * 5, 5, 5));
        dc.Pop();
    }

    // ── text ──

    private static void Autofit(Pad p, string kind)
    {
        double w = p.Box.Width;
        switch (kind)
        {
            case "none": // the text runs over the frame
                p.Frame(p.Skin.Dim, 0, 0, w, 16, 1.5);
                p.Lines(p.Skin.AccentText, 4, 4, w - 8, 5, 5, 0.7);
                break;
            case "shrink":
                p.Frame(p.Skin.Dim, 0, 2, w, 22, 1.5);
                p.Lines(p.Skin.AccentText, 4, 6, w - 8, 5, 3, 0.7);
                break;
            default: // the frame goes down to the last line
                p.Frame(p.Skin.AccentText, 0, 0, w, 26, 1.5);
                p.Lines(p.Skin.Dim, 4, 4, w - 8, 4, 5, 0.7);
                break;
        }
    }

    private static void CharacterSpacing(Pad p, string kind)
    {
        var gap = kind switch { "tighter" => 6.0, "tight" => 7.5, "loose" => 11, "looser" => 13, _ => 9 };
        string[] letters = ["A", "V", "A"];
        for (var i = 0; i < 3; i++) p.Text(letters[i], 12, p.Skin.AccentText, p.Box.Width / 2 + (i - 1) * gap, p.Box.Height / 2, TextAlignment.Center);
    }

    /// <summary>A line with its arrow heads.</summary>
    private static void Ends(Pad p, string kind)
    {
        double w = p.Box.Width - 6, y = p.Box.Y + p.Box.Height / 2;
        var (head, tail) = kind switch
        {
            "end" => (ArrowKind.None, ArrowKind.Triangle), "start" => (ArrowKind.Triangle, ArrowKind.None), "both" => (ArrowKind.Triangle, ArrowKind.Triangle), "stealth" => (ArrowKind.None, ArrowKind.Stealth), "open" => (ArrowKind.None, ArrowKind.Open),
            "oval" => (ArrowKind.Oval, ArrowKind.Oval), "diamond" => (ArrowKind.Diamond, ArrowKind.Diamond), _ => (ArrowKind.None, ArrowKind.None),
        };
        Line(p, [new('M', p.Box.X + 3, y), new('L', p.Box.X + 3 + w, y)], head, tail, 1.5);
    }

    private static void Line(Pad p, IReadOnlyList<PathStep> steps, ArrowKind head, ArrowKind tail, double width)
    {
        var pen = new Pen(p.Skin.Text, width) { LineJoin = PenLineJoin.Round };
        pen.Freeze();
        if (head == ArrowKind.None && tail == ArrowKind.None) p.Dc.DrawGeometry(null, pen, Paint.ToGeometry(steps, false));
        else Paint.DrawWithHeads(p.Dc, steps, new LineLook(new SolidFill(Rgba.Black), width) { Head = new ArrowHead(head, 1, 1), Tail = new ArrowHead(tail, 1, 1) }, pen);
    }

    // ── shapes ──

    /// <summary>A shape of the gallery, drawn from the geometry it will have on the slide.</summary>
    private static void Preset(Pad p, string name)
    {
        if (name == "textBox")
        {
            Icons.IconArt.Draw(p.Dc, "textbox", new Point(p.X((p.Box.Width - 20) / 2), p.Y((p.Box.Height - 20) / 2)), 20, p.Skin, p.Scale.Dpi);
            return;
        }
        var kind = SlidesShapes.Of(name);
        var (w, h) = Proportion(name);
        double x = Math.Round((p.Box.Width - w) / 2), y = Math.Round((p.Box.Height - h) / 2);
        if (PresetShapes.Get(kind.Preset) is not { } geometry) return;
        var paths = geometry.Compute(w, h).Paths;
        // edges on the middle of pixels, so straight sides are sharp
        p.Dc.PushTransform(new TranslateTransform(p.X(x) + 0.5 / p.Scale.Dpi, p.Y(y) + 0.5 / p.Scale.Dpi));
        if (kind.Connector) Line(p, paths[0].Steps, kind.Head ? ArrowKind.Open : ArrowKind.None, kind.Tail ? ArrowKind.Open : ArrowKind.None, 1.2);
        else
            foreach (var path in paths)
            {
                var g = path.ToGeometry();
                if (path.Shade is PathShade.Darken or PathShade.DarkenLess or PathShade.Lighten or PathShade.LightenLess) p.Dc.DrawGeometry(p.Skin.AccentSoft, null, g);
                if (path.Stroke) p.Dc.DrawGeometry(null, p.Skin.Pen(p.Skin.Text, 1.1), g);
            }
        p.Dc.Pop();
    }

    /// <summary>The proportions people know a shape in.</summary>
    private static (double W, double H) Proportion(string name)
    {
        if (name.StartsWith("star", StringComparison.Ordinal) || name.StartsWith("actionButton", StringComparison.Ordinal) || name.StartsWith("math", StringComparison.Ordinal) || name.StartsWith("gear", StringComparison.Ordinal) || name.StartsWith("chart", StringComparison.Ordinal)) return (18, 18);
        return name switch
        {
            "upArrow" or "downArrow" or "upDownArrow" or "moon" or "can" or "flowChartCollate" or "flowChartSort" => (13, 18),
            "leftBrace" or "rightBrace" or "leftBracket" or "rightBracket" => (7, 18),
            "ellipse" or "diamond" or "pentagon" or "hexagon" or "heptagon" or "octagon" or "decagon" or "dodecagon" or "pie" or "chord" or "teardrop" or "frame" or "halfFrame" or "corner" or "diagStripe" or "plus" or "plaque" or "cube" or "bevel" or "donut" or "noSmoking"
                or "blockArc" or "foldedCorner" or "smileyFace" or "heart" or "lightningBolt" or "sun" or "arc" or "quadArrow" or "leftRightUpArrow" or "bentArrow" or "uturnArrow" or "leftUpArrow" or "bentUpArrow" or "circularArrow" or "leftCircularArrow" or "leftRightCircularArrow" or "swooshArrow"
                or "quadArrowCallout" or "downArrowCallout" or "upArrowCallout" or "upDownArrowCallout" or "flowChartConnector" or "flowChartOffpageConnector" or "flowChartSummingJunction" or "flowChartOr" or "flowChartMagneticTape" or "flowChartMagneticDisk" or "flowChartExtract" or "flowChartMerge"
                or "irregularSeal1" or "irregularSeal2" or "verticalScroll" or "funnel" or "pieWedge" or "cornerTabs" or "squareTabs" or "plaqueTabs" or "curvedRightArrow" or "curvedLeftArrow" or "triangle" or "rtTriangle" or "flowChartOfflineStorage" => (17, 17),
            _ when name.Contains("allout", StringComparison.Ordinal) && !name.Contains("Arrow", StringComparison.Ordinal) => (18, 13),
            _ when SlidesShapes.Of(name).Connector => (17, 15),
            _ => (20, 14),
        };
    }

    // ── effects ──

    private static void Effect(Pad p, string kind, string what)
    {
        // the effect belongs to a white slide: its darkness is not seen on a dark ground
        var paper = new Rect(p.X(4), p.Y(3), p.Scale.Snap(p.Box.Width - 8), p.Scale.Snap(p.Box.Height - 6));
        p.Dc.DrawRoundedRectangle(Brushes.White, null, paper, 4, 4);
        double w = 26, h = kind == "reflection" ? 16 : 20, x = p.Scale.Snap(paper.X + (paper.Width - w) / 2), y = p.Scale.Snap(kind == "reflection" ? paper.Y + 7 : paper.Y + (paper.Height - h) / 2);
        var box = new Rect(x, y, w, h);
        var shape = new RectangleGeometry(box, 2, 2);
        shape.Freeze();
        var fill = p.Skin.AccentFill;
        switch (kind)
        {
            case "shadow":
                var angle = what switch { "bottom" => 90, "bottomLeft" => 135, "right" => 0, "left" => 180, "topRight" => -45, "top" => -90, "topLeft" => -135, _ => 45 };
                SlidePaint.Shadow(p.Dc, shape, new ShadowLook(new Rgba(0x80000000), 5, what == "center" ? 0 : 3.2, angle, what == "center" ? 1.12 : 1, what == "center" ? 1.12 : 1), box);
                p.Dc.DrawGeometry(fill, null, shape);
                break;
            case "reflection":
                p.Dc.DrawGeometry(fill, null, shape);
                var length = what switch { "tight" => 6.0, "half" => 10, _ => 15 };
                var fade = new LinearGradientBrush(Color.FromArgb(0x90, 0, 0, 0), Color.FromArgb(0, 0, 0, 0), 90);
                fade.Freeze();
                p.Dc.PushOpacityMask(fade);
                p.Dc.DrawRectangle(fill, null, new Rect(x, y + h + 1, w, length));
                p.Dc.Pop();
                break;
            default:
                var reach = Math.Min(8, 1 + double.Parse(what, CultureInfo.InvariantCulture) / 4);
                const int steps = 6;
                for (var i = 0; i < steps; i++)
                {
                    var inset = reach * i / (steps - 1);
                    p.Dc.PushOpacity(i == steps - 1 ? 1 : 0.22);
                    p.Dc.DrawRoundedRectangle(fill, null, new Rect(x + inset, y + inset, w - 2 * inset, h - 2 * inset), 3, 3);
                    p.Dc.Pop();
                }
                break;
        }
    }

    // ── handouts ──

    private static void Handout(Pad p, string count)
    {
        double w = 42, h = 56, x = (p.Box.Width - w) / 2, y = (p.Box.Height - h) / 2;
        p.Page(x, y, w, h);
        var (columns, rows) = count switch { "2" => (1, 2), "3" => (1, 3), "4" => (2, 2), "6" => (2, 3), "9" => (3, 3), _ => (1, 1) };
        double left = x + 4, room = count == "3" ? 17 : w - 8, cw = (room - (columns - 1) * 3) / columns, ch = Math.Min((h - 8 - (rows - 1) * 3) / rows, count is "3" ? 13 : 99), slide = Math.Min(ch, cw * 9 / 16 + (columns == 1 ? 2 : 1));
        for (var r = 0; r < rows; r++)
        {
            var top = y + 4 + r * (h - 8 + 3) / rows + ((h - 8 + 3) / rows - 3 - slide) / 2;
            for (var c = 0; c < columns; c++)
            {
                p.Fill(p.Skin.AccentSoft, left + c * (cw + 3), top, cw, slide);
                p.Frame(p.Skin.AccentText, left + c * (cw + 3), top, cw, slide);
            }
            if (count == "3") p.Lines(p.Skin.Faint, left + room + 3, top + 1, w - 8 - room - 3, 3, 4, 1);
        }
    }

    // ── transitions ──

    /// <summary>The slide before is an empty frame, the one that comes is filled: caught half way.</summary>
    private static void Transition(Pad p, string kind)
    {
        var s = SlidePaint.Page(new Rect(p.Box.X, p.Box.Y + 1, p.Box.Width, Math.Max(4, p.Box.Height - 2)), 1.7, p.Scale);
        double x = s.X - p.Box.X, y = s.Y - p.Box.Y, w = s.Width, h = s.Height;
        Brush accent = p.Skin.AccentText, soft = p.Skin.AccentSoft;
        void Part(double px, double py, double pw, double ph) => p.Fill(accent, x + px, y + py, pw, ph);
        p.Fill(p.Skin.Hover, x, y, w, h, 2);
        p.Dc.PushClip(new RectangleGeometry(s, 2, 2));
        p.Dc.PushOpacity(0.72);
        switch (kind)
        {
            case "fade": p.Dc.DrawRectangle(Fading(accent), null, s); break;
            case "push": Part(0, h * 0.5, w, h * 0.5); break;
            case "wipe":
                Part(w * 0.6, 0, w * 0.4, h);
                p.Dc.DrawRectangle(Fading(accent), null, new Rect(s.X + w * 0.3, s.Y, w * 0.3 + 0.5, h));
                break;
            case "split": Part(w * 0.28, 0, w * 0.44, h); break;
            case "reveal":
                p.Dc.DrawRectangle(Fading(accent), null, new Rect(s.X, s.Y, w * 0.75, h));
                break;
            case "cut": p.Dc.DrawGeometry(accent, null, Poly((s.X + w * 0.6, s.Y), (s.Right, s.Y), (s.Right, s.Bottom), (s.X + w * 0.4, s.Bottom))); break;
            case "randomBars":
                double[] bars = [0.04, 0.03, 0.12, 0.07, 0.26, 0.02, 0.33, 0.1, 0.5, 0.04, 0.61, 0.08, 0.77, 0.03, 0.86, 0.09];
                for (var i = 0; i < bars.Length; i += 2) Part(bars[i] * w, 0, Math.Max(1, bars[i + 1] * w), h);
                break;
            case "shape": p.Dc.DrawEllipse(accent, null, new Point(s.X + w / 2, s.Y + h / 2), h * 0.36, h * 0.36); break;
            case "uncover": p.Dc.DrawRectangle(accent, null, s); break;
            case "cover": Part(w * 0.4, h * 0.2, w, h); break;
            case "dissolve":
                const int columns = 12, rows = 7;
                for (var i = 0; i < columns * rows; i++)
                    if (i * 37 % 11 < 2 + i % columns * 0.6) Part(i % columns * w / columns, i / columns * h / rows, w / columns, h / rows);
                break;
            case "checkerboard":
                for (var i = 0; i < 24; i++)
                    if ((i % 6 + i / 6) % 2 == 0) Part(i % 6 * w / 6, i / 6 * h / 4, w / 6, h / 4);
                break;
            case "blinds": for (var i = 0; i < 6; i++) Part(i * w / 6, 0, w / 12, h); break;
            case "clock": p.Dc.DrawGeometry(accent, null, Poly((s.X + w / 2, s.Y + h / 2), (s.X + w / 2, s.Y), (s.Right, s.Y), (s.Right, s.Bottom), (s.X + w * 0.62, s.Bottom))); break;
            case "comb": for (var i = 0; i < 6; i++) Part(i % 2 == 0 ? 0 : w * 0.45, i * h / 6, w * 0.55, h / 6); break;
            case "zoom": Part(w * 0.25, h * 0.25, w * 0.5, h * 0.5); break;
        }
        p.Dc.Pop();
        p.Dc.Pop();
        p.Frame(p.Skin.Dim, x, y, w, h, 2);
        var pen = p.Skin.Pen(p.Skin.Text, 1.3);
        Point At(double ax, double ay) => new(s.X + ax * w, s.Y + ay * h);
        void Arrow(double ax, double ay, double bx, double by)
        {
            Point a = At(ax, ay), b = At(bx, by);
            var v = b - a;
            v.Normalize();
            var n = new Vector(-v.Y, v.X);
            p.Dc.DrawLine(pen, a, b);
            p.Dc.DrawLine(pen, b, b - v * 3 + n * 3);
            p.Dc.DrawLine(pen, b, b - v * 3 - n * 3);
        }
        switch (kind)
        {
            case "none": p.Dc.DrawLine(p.Skin.Pen(p.Skin.Dim, 1.3), At(0.35, 0.72), At(0.65, 0.28)); break;
            case "push": Arrow(0.5, 0.8, 0.5, 0.25); break;
            case "split": Arrow(0.28, 0.5, 0.1, 0.5); Arrow(0.72, 0.5, 0.9, 0.5); break;
            case "uncover":
                // the old slide on its way out
                p.Dc.PushClip(new RectangleGeometry(s, 2, 2));
                p.Dc.DrawRectangle(p.Skin.Strip, p.Skin.Pen(p.Skin.Dim, 1), new Rect(s.X - w * 0.4 + 0.5, s.Y - 1, w, h + 2));
                p.Dc.Pop();
                p.Frame(p.Skin.Dim, x, y, w, h, 2);
                Arrow(0.5, 0.5, 0.18, 0.5);
                break;
            case "cover": Arrow(0.34, 0.5, 0.1, 0.5); break;
            case "flash":
                for (var i = 0; i < 8; i++)
                {
                    var a = i * Math.PI / 4;
                    var c = At(0.5, 0.5);
                    var ray = new Vector(Math.Cos(a), Math.Sin(a));
                    p.Dc.DrawLine(p.Skin.Pen(accent, 1.6), c + ray * h * 0.17, c + ray * h * (i % 2 == 0 ? 0.42 : 0.33));
                }
                break;
            case "random": p.Text("?", Math.Min(18, h * 0.7), accent, p.Box.Width / 2, p.Box.Height / 2, TextAlignment.Center); break;
            case "zoom": Arrow(0.22, 0.24, 0.08, 0.1); Arrow(0.78, 0.76, 0.92, 0.9); break;
        }
    }

    /// <summary>From nothing on the left to the color on the right.</summary>
    private static LinearGradientBrush Fading(Brush to)
    {
        var c = Skin.ColorOf(to);
        var b = new LinearGradientBrush(Color.FromArgb(0, c.R, c.G, c.B), c, 0);
        b.Freeze();
        return b;
    }

    // ── animations ──

    /// <summary>A star that comes (green), changes (yellow) or goes (red), in the theme's tones of these colors.</summary>
    private static void Animation(Pad p, string what)
    {
        var dot = what.IndexOf('.');
        string group = dot < 0 ? "" : what[..dot], kind = what[(dot + 1)..];
        double cx = p.Box.X + p.Box.Width / 2, cy = p.Box.Y + p.Box.Height / 2 + 0.5, r = Math.Min(13, p.Box.Height / 2 - 1);
        var color = group switch { "in" => p.Skin.Success, "emph" => p.Skin.Warning, "out" => p.Skin.Danger, _ => p.Skin.Dim };
        var tone = Skin.ColorOf(color);
        // the theme's yellow is made for dark grounds: on a light one it gets deep enough to be seen
        if (!p.Skin.IsDark) tone = Dark(tone, Skin.ColorOf(p.Skin.Strip));
        Brush ink = Skin.Solid(tone), pale = Skin.Solid(Color.FromArgb(0x48, tone.R, tone.G, tone.B)), faint = Skin.Solid(Color.FromArgb(0x90, tone.R, tone.G, tone.B));
        Pen line = p.Skin.Pen(ink, 1.35), thin = p.Skin.Pen(faint, 1.2);
        var dc = p.Dc;
        var leaving = group == "out";
        void Star(double x, double y, double radius, Brush? fill, Pen? pen, double turn = 0, double squeeze = 1) => dc.DrawGeometry(fill, pen, StarAt(x, y, radius, turn, squeeze));
        void Arrow(double x1, double y1, double x2, double y2)
        {
            Point a = new(cx + x1, cy + y1), b = new(cx + x2, cy + y2);
            var v = b - a;
            v.Normalize();
            var n = new Vector(-v.Y, v.X);
            dc.DrawLine(line, a, b);
            dc.DrawLine(line, b, b - v * 3 + n * 3);
            dc.DrawLine(line, b, b - v * 3 - n * 3);
        }
        void Arc(double x, double y, double radius, double from, double to, Pen pen, bool head = false)
        {
            Point On(double degrees) => new(x + radius * Math.Cos(degrees * Math.PI / 180), y + radius * Math.Sin(degrees * Math.PI / 180));
            var g = new StreamGeometry();
            using (var c = g.Open())
            {
                c.BeginFigure(On(from), false, false);
                c.ArcTo(On(to), new Size(radius, radius), 0, Math.Abs(to - from) > 180, to > from ? SweepDirection.Clockwise : SweepDirection.Counterclockwise, true, true);
            }
            g.Freeze();
            dc.DrawGeometry(null, pen, g);
            if (!head) return;
            var end = On(to);
            var along = (to > from ? 1 : -1) * new Vector(-Math.Sin(to * Math.PI / 180), Math.Cos(to * Math.PI / 180));
            var side = new Vector(-along.Y, along.X);
            dc.DrawLine(pen, end, end - along * 3 + side * 3);
            dc.DrawLine(pen, end, end - along * 3 - side * 3);
        }

        switch (group.Length == 0 ? "none" : group == "emph" ? "emph." + kind : kind)
        {
            case "none":
                Star(cx, cy, r, null, p.Skin.Pen(p.Skin.Dim, 1.3));
                dc.DrawLine(p.Skin.Pen(p.Skin.Dim, 1.3), new Point(cx - r, cy + r), new Point(cx + r, cy - r));
                break;
            case "appear":
                if (leaving)
                {
                    var dashed = new Pen(ink, 1.35) { DashStyle = new DashStyle([1.6, 2], 0), DashCap = PenLineCap.Round };
                    dashed.Freeze();
                    Star(cx, cy, r, null, dashed);
                }
                else Star(cx, cy, r, pale, line);
                break;
            case "fade":
                var veil = new LinearGradientBrush(leaving ? tone : Color.FromArgb(0x18, tone.R, tone.G, tone.B), leaving ? Color.FromArgb(0x18, tone.R, tone.G, tone.B) : tone, 0);
                veil.Freeze();
                Star(cx, cy, r, veil, p.Skin.Pen(faint, 1));
                break;
            case "fly":
                Star(cx, cy - 4, r * 0.78, pale, line);
                foreach (var dx in new[] { -6.0, 0, 6 }) dc.DrawLine(thin, new Point(cx + dx, cy + r * 0.62), new Point(cx + dx, cy + r + (dx == 0 ? 0 : -3)));
                if (leaving) { dc.DrawLine(line, new Point(cx - 3, cy + r - 3), new Point(cx, cy + r)); dc.DrawLine(line, new Point(cx + 3, cy + r - 3), new Point(cx, cy + r)); }
                break;
            case "float":
                Star(cx, cy - 3, r * 0.78, pale, line);
                Arc(cx - 5, cy + r - 1, 5, 180, 360, thin);
                Arc(cx + 5, cy + r - 1, 5, 180, 0, thin);
                if (leaving) Arrow(r + 5, -4, r + 5, 5);
                else Arrow(r + 5, 5, r + 5, -4);
                break;
            case "split":
                Star(cx, cy, r, pale, line);
                Arrow(leaving ? -r - 9 : -r - 2, 0, leaving ? -r - 2 : -r - 9, 0);
                Arrow(leaving ? r + 9 : r + 2, 0, leaving ? r + 2 : r + 9, 0);
                break;
            case "wipe":
                Star(cx, cy, r, null, thin);
                dc.PushClip(new RectangleGeometry(new Rect(cx - r - 2, cy + 1, 2 * r + 4, r + 2)));
                Star(cx, cy, r, pale, line);
                dc.Pop();
                Arrow(r + 4, leaving ? -5 : 5, r + 4, leaving ? 5 : -5);
                break;
            case "shape":
                dc.DrawEllipse(null, thin, new Point(cx, cy), r + 1, r + 1);
                Star(cx, cy, r * 0.66, pale, line);
                break;
            case "wheel":
                Star(cx, cy, r, null, thin);
                dc.PushClip(Poly((cx, cy), (cx, cy - 2 * r), (cx + 2 * r, cy - 2 * r), (cx + 2 * r, cy + 2 * r), (cx, cy + 2 * r)));
                Star(cx, cy, r, pale, line);
                dc.Pop();
                dc.DrawLine(line, new Point(cx, cy - r), new Point(cx, cy + r * 0.6));
                Arc(cx, cy, r + 2.5, -60, 20, line, true);
                break;
            case "randomBars":
                Star(cx, cy, r, null, thin);
                dc.PushClip(StarAt(cx, cy, r));
                double[] bars = [-11, 2, -7.5, 1, -5, 3, 0, 1, 2.5, 2, 6, 1, 8.5, 3];
                for (var i = 0; i < bars.Length; i += 2) dc.DrawRectangle(ink, null, new Rect(cx - r, p.Scale.Snap(cy + bars[i]), 2 * r, bars[i + 1]));
                dc.Pop();
                break;
            case "turn":
                Star(cx - 9, cy + 5, r * 0.42, null, thin, 25);
                Star(cx + 4, cy - 1, r * 0.8, pale, line);
                Arc(cx - 1, cy + 2, r + 1, leaving ? 265 : 185, leaving ? 185 : 265, line, true);
                break;
            case "zoom":
                Star(cx, cy, r, null, thin);
                Star(cx, cy + 0.5, r * 0.5, pale, line);
                break;
            case "swivel":
                Star(cx, cy, r, pale, line, 0, 0.45);
                Arc(cx, cy + 3, r, 160, 20, thin, true);
                break;
            case "bounce":
                Star(cx + 7, cy - 3, r * 0.72, pale, line);
                Arc(cx - 13, cy + r - 1, 5, 180, 360, thin);
                Arc(cx - 5, cy + r - 1, 3.4, 180, 330, thin);
                break;
            case "emph.pulse":
                Star(cx, cy, r * 0.75, pale, line);
                foreach (var d in new[] { 4.0, 8 })
                {
                    Arc(cx, cy, r * 0.75 + d, -28, 28, d > 5 ? thin : line);
                    Arc(cx, cy, r * 0.75 + d, 152, 208, d > 5 ? thin : line);
                }
                break;
            case "emph.teeter":
                Star(cx, cy - 1, r * 0.88, pale, line, 14);
                Arc(cx, cy - 1, r + 1, 60, 120, thin, true);
                Arc(cx, cy - 1, r + 1, 100, 50, thin, true);
                break;
            case "emph.spin":
                Star(cx, cy, r * 0.66, pale, line);
                Arc(cx, cy, r + 1, -70, 200, line, true);
                break;
            case "emph.size":
                Star(cx, cy, r, null, line);
                Star(cx, cy + 0.5, r * 0.5, pale, thin);
                Arrow(r - 1, -r + 6, r + 5, -r);
                break;
            case "emph.desaturate": Halves(Skin.Solid(TextLook.Mix(tone, Color.FromRgb(0x88, 0x88, 0x88), 0.9))); break;
            case "emph.darken": Halves(Skin.Solid(TextLook.Mix(tone, Black, 0.5))); break;
            case "emph.lighten": Halves(Skin.Solid(TextLook.Mix(tone, White, 0.6))); break;
            case "emph.transparency": Halves(null); break;
            case "emph.fillColor": Star(cx, cy, r, ink, line); break;
            case "emph.lineColor":
                Star(cx, cy, r - 0.5, null, p.Skin.Pen(ink, 2.6));
                break;
            case "emph.fontColor":
                p.Text("A", 19, ink, p.Box.Width / 2, p.Box.Height / 2 - 2, TextAlignment.Center);
                p.Fill(ink, p.Box.Width / 2 - 9, p.Box.Height / 2 + r - 3, 18, 3, 1);
                break;
        }

        // the left half as it was, the right one changed
        void Halves(Brush? right)
        {
            dc.PushClip(new RectangleGeometry(new Rect(cx - 2 * r, cy - 2 * r, 2 * r, 4 * r)));
            Star(cx, cy, r, ink, null);
            dc.Pop();
            dc.PushClip(new RectangleGeometry(new Rect(cx, cy - 2 * r, 2 * r, 4 * r)));
            Star(cx, cy, r, right, null);
            dc.Pop();
            Star(cx, cy, r, null, line);
        }
    }

    private static Color Dark(Color c, Color ground)
    {
        var r = c;
        for (var t = 0.0; t < 0.7 && TextLook.Contrast(r, ground) < 3.2; t += 0.05) r = TextLook.Mix(c, Black, t);
        return r;
    }

    private static Geometry StarAt(double x, double y, double radius, double turn = 0, double squeeze = 1)
    {
        var points = new (double X, double Y)[10];
        for (var i = 0; i < 10; i++)
        {
            double a = (-90 + i * 36 + turn) * Math.PI / 180, q = i % 2 == 0 ? radius : radius * 0.46;
            points[i] = (x + Math.Cos(a) * q * squeeze, y + radius * 0.06 + Math.Sin(a) * q);
        }
        return Poly(points);
    }
}
