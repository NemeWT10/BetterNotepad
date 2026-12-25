using System.Globalization;
using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Icons;

namespace BetterNotepad.Office.Wpf.Controls;

/// <summary>
/// Little drawings that show what a choice does before it is made: a page with its margins, a bullet list, a stacked chart, a fraction. Named
/// "family.choice" in the ribbon's data; painted in the theme's colors, except where the choice is a color itself.
/// </summary>
internal static partial class Glances
{
    private static readonly Typeface Plain = new(Txt.Ui, FontStyles.Normal, FontWeights.Normal, FontStretches.Normal);

    /// <summary>What a drawing is made with.</summary>
    private readonly record struct Pad(DrawingContext Dc, Rect Box, Skin Skin, TextScale Scale)
    {
        public double X(double v) => Scale.Snap(Box.X + v);
        public double Y(double v) => Scale.Snap(Box.Y + v);

        /// <summary>A sharp horizontal line.</summary>
        public void H(Brush b, double x, double y, double w, double thick = 1) => Dc.DrawRectangle(b, null, new Rect(X(x), Y(y), Math.Max(0, w), thick));

        public void V(Brush b, double x, double y, double h, double thick = 1) => Dc.DrawRectangle(b, null, new Rect(X(x), Y(y), thick, Math.Max(0, h)));

        public void Fill(Brush b, double x, double y, double w, double h, double r = 0) => Dc.DrawRoundedRectangle(b, null, new Rect(X(x), Y(y), Math.Max(0, w), Math.Max(0, h)), r, r);

        public void Frame(Brush b, double x, double y, double w, double h, double r = 0, double thick = 1) =>
            Dc.DrawRoundedRectangle(null, Skin.Pen(b, thick), new Rect(X(x) + thick / 2, Y(y) + thick / 2, Math.Max(0, w - thick), Math.Max(0, h - thick)), r, r);

        /// <summary>A sheet of paper in the theme's colors.</summary>
        public void Page(double x, double y, double w, double h)
        {
            Fill(Skin.Hover, x, y, w, h, 2.5);
            Frame(Skin.Dim, x, y, w, h, 2.5);
        }

        /// <summary>Text lines; the last one is shorter.</summary>
        public void Lines(Brush b, double x, double y, double w, int count, double step, double last = 0.6)
        {
            for (var i = 0; i < count; i++) H(b, x, y + i * step, i == count - 1 ? w * last : w);
        }

        public void Text(string s, double size, Brush b, double x, double centerY, TextAlignment align = TextAlignment.Left, Typeface? face = null)
        {
            var t = Txt.Make(s, face ?? Plain, size, b, Scale);
            Txt.Line(Dc, t, Box.X + (align == TextAlignment.Center ? x - t.Width / 2 : align == TextAlignment.Right ? x - t.Width : x), Box.Y + centerY, Scale);
        }
    }

    private static string Family(string name) => name.IndexOf('.') is >= 0 and var i ? name[..i] : name;

    /// <summary>Room a drawing takes in a menu row.</summary>
    public static Size RowSize(string name) => Family(name) switch
    {
        "underline" => new Size(86, 14), "line" or "dash" => new Size(86, 12), "margins" => new Size(34, 44), "orientation" => new Size(36, 36), "paper" => new Size(34, 36), "columns" => new Size(34, 42),
        "toc" => new Size(132, 72), "hf" => new Size(132, 34), "rotation" => new Size(24, 24), "numfmt" or "currency" => new Size(34, 24), "spacing" => new Size(20, 22), _ => SlideRowSize(Family(name)) ?? new Size(24, 24),
    };

    public static bool Has(string name) => Family(name) is "underline" or "line" or "dash" or "margins" or "orientation" or "paper" or "columns" or "toc" or "hf" or "rotation" or "numfmt" or "currency" or "spacing" or "highlight" or "bullet" or "number"
        or "multilevel" or "position" or "pagenumber" or "chart" or "cf" || IsSlide(Family(name));

    public static void Draw(DrawingContext dc, string name, Rect box, Skin skin, TextScale scale, object? value = null)
    {
        var p = new Pad(dc, box, skin, scale);
        var what = name[(name.IndexOf('.') + 1)..];
        switch (Family(name))
        {
            case "underline": Underline(p, what); break;
            case "line": LineWidth(p, value is double w ? w : 1); break;
            case "dash": Dash(p, what); break;
            case "margins": Margins(p, what); break;
            case "orientation" when what == "landscape": p.Page(2, 7, 32, 22); p.Lines(skin.Faint, 7, 13, 22, 3, 5); break;
            case "orientation": p.Page(7, 2, 22, 32); p.Lines(skin.Faint, 11, 8, 14, 5, 5); break;
            case "paper": Paper(p, what); break;
            case "columns": Columns(p, what); break;
            case "toc": Contents(p, what == "auto2"); break;
            case "hf": HeaderRow(p, what); break;
            case "rotation": Rotation(p, what); break;
            case "numfmt": Format(p, what); break;
            case "currency": p.Text(what switch { "pln" => "zł", "eur" => "€", "usd" => "$", "gbp" => "£", _ => "CHF" }, what == "chf" ? 11 : 14, skin.AccentText, box.Width / 2, box.Height / 2, TextAlignment.Center); break;
            case "spacing": Spacing(p, value is double s ? s : 1); break;
            case "highlight": Highlight(p, what); break;
            case "bullet": Bullet(p, what); break;
            case "number": Numbers(p, what); break;
            case "multilevel": Multilevel(p, what); break;
            case "position": Position(p, what); break;
            case "pagenumber": PageNumber(p, what); break;
            case "chart": Chart(p, what); break;
            case "cf": Conditional(p, what); break;
            case var slide: DrawSlide(p, slide, what); break;
        }
    }

    // ── lines ──

    private static void Underline(Pad p, string style)
    {
        double w = p.Box.Width, y = 6;
        var b = p.Skin.Text;
        switch (style)
        {
            case "double": p.H(b, 0, y - 1, w); p.H(b, 0, y + 2, w); break;
            case "thick": p.H(b, 0, y - 1, w, 3); break;
            case "dotted": for (double x = 0; x < w; x += 4) p.H(b, x, y, 1.5, 1.5); break;
            case "dash": for (double x = 0; x < w; x += 8) p.H(b, x, y, Math.Min(5, w - x)); break;
            case "dotDash":
                for (double x = 0; x < w; x += 12)
                {
                    p.H(b, x, y, Math.Min(6, w - x));
                    if (x + 9 < w) p.H(b, x + 8.5, y, 1.5);
                }
                break;
            case "wave":
                var g = new StreamGeometry();
                using (var c = g.Open())
                {
                    c.BeginFigure(new Point(p.X(0), p.Y(y)), false, false);
                    for (double x = 0; x + 4 <= w; x += 4) c.QuadraticBezierTo(new Point(p.X(x + 2), p.Y(y) + (x % 8 == 0 ? -4 : 4)), new Point(p.X(x + 4), p.Y(y)), true, true);
                }
                g.Freeze();
                p.Dc.DrawGeometry(null, p.Skin.Pen(b, 1.1), g);
                break;
            case "words": p.H(b, 0, y, w * 0.3); p.H(b, w * 0.36, y, w * 0.22); p.H(b, w * 0.64, y, w * 0.36); break;
            default: p.H(b, 0, y, w); break;
        }
    }

    private static void LineWidth(Pad p, double points)
    {
        var px = Math.Max(1, Math.Round(points * 96 / 72));
        p.H(p.Skin.Text, 0, (p.Box.Height - px) / 2, p.Box.Width, px);
    }

    private static void Dash(Pad p, string style)
    {
        double[] on = style switch { "sysDot" => [2, 2], "sysDash" => [5, 3], "dash" => [8, 5], "dashDot" => [8, 4, 2, 4], "lgDash" => [14, 5], _ => [p.Box.Width, 0] };
        double x = 0;
        for (var i = 0; x < p.Box.Width; i = (i + 1) % on.Length)
        {
            if (i % 2 == 0) p.H(p.Skin.Text, x, 5, Math.Min(on[i], p.Box.Width - x), 2);
            x += on[i];
        }
    }

    // ── pages ──

    private static void Margins(Pad p, string kind)
    {
        var (side, top) = kind switch { "narrow" => (3.5, 3.5), "moderate" => (5.5, 7), "wide" => (10.0, 7), _ => (7.0, 7) };
        double w = p.Box.Width, h = p.Box.Height;
        p.Page(0, 0, w, h);
        p.Fill(p.Skin.AccentSoft, side, top, w - 2 * side, h - 2 * top);
        p.V(p.Skin.AccentText, side, 1, h - 2);
        p.V(p.Skin.AccentText, w - side - 1, 1, h - 2);
        p.H(p.Skin.AccentText, 1, top, w - 2);
        p.H(p.Skin.AccentText, 1, h - top - 1, w - 2);
    }

    private static void Paper(Pad p, string kind)
    {
        // the sheets in proportion to each other, standing on one line
        var (w, h) = kind switch { "a3" => (29.7, 42.0), "a5" => (14.8, 21.0), "b5" => (18.2, 25.7), "letter" => (21.6, 27.9), "legal" => (21.6, 35.6), _ => (21.0, 29.7) };
        var k = p.Box.Height / 42;
        p.Page((p.Box.Width - w * k) / 2, p.Box.Height - h * k, w * k, h * k);
    }

    private static void Columns(Pad p, string kind)
    {
        p.Page(0, 0, p.Box.Width, p.Box.Height);
        (double X, double W)[] cols = kind switch { "two" => [(5, 10), (19, 10)], "three" => [(4, 7), (13.5, 7), (23, 7)], "left" => [(5, 6), (15, 14)], "right" => [(5, 14), (23, 6)], _ => [(5, 24)] };
        foreach (var (x, w) in cols) p.Lines(p.Skin.AccentText, x, 7, w, 8, 4);
    }

    private static void Contents(Pad p, bool dots)
    {
        double w = p.Box.Width;
        p.Page(0, 0, w, p.Box.Height);
        p.H(p.Skin.AccentText, 10, 11, 44, 2);
        for (var i = 0; i < 5; i++)
        {
            double y = 22 + i * 9, x = 10 + (i is 0 or 3 ? 0 : 9), len = i switch { 0 => 38, 1 => 44, 2 => 30, 3 => 46, _ => 34 };
            p.H(p.Skin.Text, x, y, len);
            p.H(p.Skin.Text, w - 16, y, 6);
            if (!dots) continue;
            for (var d = x + len + 4; d < w - 20; d += 3) p.H(p.Skin.Faint, d, y, 1);
        }
    }

    private static void HeaderRow(Pad p, string kind)
    {
        double w = p.Box.Width;
        p.Page(0, 0, w, p.Box.Height + 6);
        var y = 11.0;
        switch (kind)
        {
            case "three":
                p.H(p.Skin.AccentText, 10, y, 24);
                p.H(p.Skin.AccentText, w / 2 - 12, y, 24);
                p.H(p.Skin.AccentText, w - 34, y, 24);
                break;
            case "title":
                p.H(p.Skin.AccentText, 10, y, 50, 2);
                p.H(p.Skin.AccentText, 10, y + 6, w - 20);
                break;
            default: p.H(p.Skin.AccentText, 10, y, 40); break;
        }
        p.Lines(p.Skin.Faint, 10, 24, w - 20, 2, 6, 1);
    }

    private static void Position(Pad p, string kind)
    {
        double x = (p.Box.Width - 42) / 2, y = (p.Box.Height - 54) / 2;
        p.Page(x, y, 42, 54);
        double px, py;
        const double W = 14, H = 12;
        if (kind == "inline") (px, py) = (x + 6, y + 18);
        else
        {
            var parts = kind.Split('.');
            px = x + parts[1] switch { "left" => 6, "center" => 14, _ => 22 };
            py = y + parts[0] switch { "top" => 6, "middle" => 21, _ => 36 };
        }
        for (var i = 0; i < 10; i++)
        {
            double ly = y + 7 + i * 4.5;
            if (ly > y + 49) break;
            // text runs around the picture
            if (ly < py - 2 || ly > py + H + 1) p.H(p.Skin.Faint, x + 6, ly, 30);
            else if (kind == "inline")
            {
                if (ly > py + H - 4) p.H(p.Skin.Faint, px + W + 2, ly, x + 36 - px - W - 2);
            }
            else
            {
                p.H(p.Skin.Faint, x + 6, ly, px - x - 8);
                p.H(p.Skin.Faint, px + W + 2, ly, x + 36 - px - W - 2);
            }
        }
        p.Fill(p.Skin.AccentSoft, px, py, W, H, 1.5);
        p.Frame(p.Skin.AccentText, px, py, W, H, 1.5);
    }

    private static void PageNumber(Pad p, string kind)
    {
        var parts = kind.Split('.');
        double w = 46, h = 58, x = (p.Box.Width - w) / 2, y = (p.Box.Height - h) / 2;
        p.Page(x, y, w, h);
        var top = parts[0] == "top";
        p.Lines(p.Skin.Faint, x + 7, y + (top ? 18 : 8), w - 14, 7, 5);
        var (at, align) = parts[1] switch { "left" => (x + 7, TextAlignment.Left), "center" => (x + w / 2, TextAlignment.Center), _ => (x + w - 7, TextAlignment.Right) };
        p.Text("1", 11, p.Skin.AccentText, at, y + (top ? 9 : h - 8), align);
    }

    // ── text ──

    private static void Rotation(Pad p, string kind)
    {
        double cx = p.Box.X + p.Box.Width / 2, cy = p.Box.Y + p.Box.Height / 2;
        if (kind == "stacked")
        {
            p.Text("a", 11, p.Skin.Text, p.Box.Width / 2, 6, TextAlignment.Center);
            p.Text("b", 11, p.Skin.Text, p.Box.Width / 2, 17, TextAlignment.Center);
            return;
        }
        p.Dc.PushTransform(new RotateTransform(kind switch { "up45" => -45, "down45" => 45, "up90" => -90, "down90" => 90, _ => 0 }, cx, cy));
        p.Text("abc", 13, p.Skin.Text, p.Box.Width / 2, p.Box.Height / 2, TextAlignment.Center);
        p.Dc.Pop();
    }

    private static void Format(Pad p, string kind)
    {
        var icon = kind switch { "date" or "longdate" => "date", "time" => "fn.date", _ => null };
        if (icon == "date")
        {
            IconArt.Draw(p.Dc, icon, new Point(p.X((p.Box.Width - 20) / 2), p.Y(2)), 20, p.Skin, p.Scale.Dpi);
            return;
        }
        var point = CultureInfo.CurrentCulture.NumberFormat.NumberDecimalSeparator;
        var text = kind switch { "general" => "123", "number" => "12" + point + "0", "currency" => "zł", "accounting" => "– zł", "time" => "12:30", "percent" => "%", "fraction" => "½", "scientific" => "10²", _ => "ABC" };
        p.Text(text, text.Length > 4 ? 11 : 13, p.Skin.AccentText, p.Box.Width / 2, p.Box.Height / 2, TextAlignment.Center);
    }

    private static void Spacing(Pad p, double factor)
    {
        var step = 2.5 + factor * 2.5;
        for (var y = 1.0; y < p.Box.Height; y += step) p.H(p.Skin.AccentText, 1, y, p.Box.Width - 2);
    }

    /// <summary>The highlighter colors by their names in the file (w:highlight).</summary>
    internal static Color HighlightColor(string name)
    {
        var c = name switch
        {
            "yellow" => 0xFFFF00u, "green" => 0x00FF00u, "cyan" => 0x00FFFFu, "magenta" => 0xFF00FFu, "blue" => 0x0000FFu, "red" => 0xFF0000u, "darkBlue" => 0x000080u, "darkCyan" => 0x008080u, "darkGreen" => 0x008000u,
            "darkMagenta" => 0x800080u, "darkRed" => 0x800000u, "darkYellow" => 0x808000u, "darkGray" => 0x808080u, "lightGray" => 0xC0C0C0u, _ => 0x000000u,
        };
        return Color.FromRgb((byte)(c >> 16), (byte)(c >> 8), (byte)c);
    }

    private static void Highlight(Pad p, string name)
    {
        p.Fill(Skin.Solid(HighlightColor(name)), 4, 4, p.Box.Width - 8, p.Box.Height - 8, 5);
        p.Frame(p.Skin.PanelBorder, 4, 4, p.Box.Width - 8, p.Box.Height - 8, 5);
    }

    private static void Bullet(Pad p, string kind)
    {
        double cx = p.Box.Width / 2, cy = p.Box.Height / 2;
        if (kind == "none")
        {
            p.H(p.Skin.Dim, cx - 8, cy, 16);
            return;
        }
        p.Text(kind switch { "disc" => "●", "circle" => "○", "square" => "■", "dash" => "–", "arrow" => "➤", "check" => "✓", "diamond" => "◆", "star" => "★", "box" => "❑", "diamonds" => "❖", _ => "▶" }, kind is "disc" or "circle" or "square" or "diamond" ? 13 : 16, p.Skin.Text, cx, cy, TextAlignment.Center);
    }

    private static void Numbers(Pad p, string kind)
    {
        string[] marks = kind switch
        {
            "decimal.dot" => ["1.", "2.", "3."], "decimal.paren" => ["1)", "2)", "3)"], "roman.upper" => ["I.", "II.", "III."], "letter.upper" => ["A.", "B.", "C."], "letter.paren" => ["a)", "b)", "c)"],
            "letter.dot" => ["a.", "b.", "c."], "roman.lower" => ["i.", "ii.", "iii."], _ => ["", "", ""],
        };
        if (marks[0].Length == 0)
        {
            p.H(p.Skin.Dim, p.Box.Width / 2 - 10, p.Box.Height / 2, 20);
            return;
        }
        var top = (p.Box.Height - 48) / 2 + 8;
        for (var i = 0; i < 3; i++)
        {
            p.Text(marks[i], 11, p.Skin.Text, 26, top + i * 16, TextAlignment.Right);
            p.H(p.Skin.Faint, 32, top + i * 16 + 1, p.Box.Width - 42);
        }
    }

    private static void Multilevel(Pad p, string kind)
    {
        string[] marks = kind switch { "paren" => ["1)", "a)", "i)"], "decimal" => ["1.", "1.1.", "1.1.1."], "bullets" => ["●", "○", "■"], "headings" => ["1", "1.1", "1.1.1"], "chapters" => ["I", "1", "a"], _ => ["", "", ""] };
        if (marks[0].Length == 0)
        {
            p.H(p.Skin.Dim, p.Box.Width / 2 - 10, p.Box.Height / 2, 20);
            return;
        }
        var top = (p.Box.Height - 54) / 2 + 9;
        for (var i = 0; i < 3; i++)
        {
            double x = 8 + i * 9, y = top + i * 18;
            var size = kind == "bullets" ? 8 : 11;
            p.Text(marks[i], size, kind == "headings" ? p.Skin.AccentText : p.Skin.Text, x, y);
            var from = x + Txt.Width(marks[i], size, p.Scale) + 6;
            p.H(p.Skin.Faint, from, y + 1, p.Box.Width - 8 - from);
        }
    }

    // ── charts ──

    private static void Chart(Pad p, string what)
    {
        var parts = what.Split('.');
        double w = Math.Min(56, p.Box.Width - 12), h = Math.Min(44, p.Box.Height - 8), x = (p.Box.Width - w) / 2, y = (p.Box.Height - h) / 2;
        Brush a = p.Skin.AccentText, b = p.Skin.Dim, axis = p.Skin.Faint;
        var kind = parts.Length > 1 ? parts[1] : "";
        switch (parts[0])
        {
            case "column" or "bar":
                double[][] data = kind == "percent" ? [[0.6, 0.4], [0.35, 0.65], [0.5, 0.5]] : [[0.5, 0.35], [0.75, 0.2], [0.4, 0.55]];
                var upright = parts[0] == "column";
                double along = upright ? w : h, across = upright ? h - 2 : w - 2, slot = along / 3;
                for (var i = 0; i < 3; i++)
                {
                    if (kind == "clustered")
                    {
                        One(i * slot + 2, slot / 2 - 3, 0, data[i][0] * across, a);
                        One(i * slot + slot / 2, slot / 2 - 3, 0, (data[i][1] + 0.2) * across, b);
                    }
                    else
                    {
                        var k = kind == "percent" ? 1 : 0.95;
                        One(i * slot + 3, slot - 7, 0, data[i][0] * across * k, a);
                        One(i * slot + 3, slot - 7, data[i][0] * across * k, data[i][1] * across * k, b);
                    }
                }
                if (upright) p.H(axis, x, y + h - 1, w);
                else p.V(axis, x, y, h);
                return;

                void One(double at, double thick, double from, double length, Brush brush)
                {
                    if (upright) p.Fill(brush, x + at, y + h - 1 - from - length, thick, length);
                    else p.Fill(brush, x + 1 + from, y + at, length, thick);
                }
            case "pie":
                double r = h / 2 - 1, cx = p.Box.X + p.Box.Width / 2, cy = p.Box.Y + p.Box.Height / 2;
                Slice(0, 0.38, a);
                Slice(0.38, 0.72, b);
                Slice(0.72, 1, axis);
                return;

                void Slice(double from, double to, Brush brush)
                {
                    var inner = kind == "doughnut" ? r * 0.55 : 0;
                    var g = new StreamGeometry();
                    using (var c = g.Open())
                    {
                        // a small gap between the slices
                        double f = from * Math.PI * 2 + 0.05, t = to * Math.PI * 2 - 0.05;
                        Point At(double angle, double radius) => new(cx + Math.Sin(angle) * radius, cy - Math.Cos(angle) * radius);
                        c.BeginFigure(inner > 0 ? At(f, inner) : At((f + t) / 2, 1.2), true, true);
                        c.LineTo(At(f, r), true, false);
                        c.ArcTo(At(t, r), new Size(r, r), 0, t - f > Math.PI, SweepDirection.Clockwise, true, false);
                        if (inner > 0)
                        {
                            c.LineTo(At(t, inner), true, false);
                            c.ArcTo(At(f, inner), new Size(inner, inner), 0, t - f > Math.PI, SweepDirection.Counterclockwise, true, false);
                        }
                    }
                    g.Freeze();
                    p.Dc.DrawGeometry(brush, null, g);
                }
            default:
                p.V(axis, x, y, h);
                p.H(axis, x, y + h - 1, w);
                double[] one = [0.25, 0.6, 0.45, 0.85], two = parts[0] == "area" && kind == "percent" ? [1, 1, 1, 1] : [0.55, 0.8, 0.7, 0.97];
                Point Pt(double[] v, int i) => new(p.Box.X + x + 4 + i * (w - 8) / 3, p.Box.Y + y + h - 3 - v[i] * (h - 7));
                if (parts[0] == "area")
                {
                    if (kind != "plain") Area(two, b, 0.7);
                    Area(one, a, 0.9);
                    return;
                }
                if (parts[0] == "scatter")
                {
                    double[] sx = [0.12, 0.3, 0.48, 0.66, 0.88], sy = [0.2, 0.55, 0.35, 0.75, 0.6];
                    var pts = sx.Select((v, i) => new Point(p.Box.X + x + v * w, p.Box.Y + y + h - sy[i] * h)).ToArray();
                    if (kind != "plain") Path(pts, a, kind == "smooth");
                    foreach (var q in pts) p.Dc.DrawEllipse(a, null, q, 2.4, 2.4);
                    return;
                }
                Path([.. Enumerable.Range(0, 4).Select(i => Pt(one, i))], a, false);
                if (kind == "stacked") Path([.. Enumerable.Range(0, 4).Select(i => Pt(two, i))], b, false);
                if (kind == "markers")
                    for (var i = 0; i < 4; i++) p.Dc.DrawEllipse(a, null, Pt(one, i), 2.6, 2.6);
                return;

                void Area(double[] v, Brush brush, double opacity)
                {
                    var g = new StreamGeometry();
                    using (var c = g.Open())
                    {
                        c.BeginFigure(new Point(Pt(v, 0).X, p.Box.Y + y + h - 2), true, true);
                        for (var i = 0; i < 4; i++) c.LineTo(Pt(v, i), true, false);
                        c.LineTo(new Point(Pt(v, 3).X, p.Box.Y + y + h - 2), true, false);
                    }
                    g.Freeze();
                    p.Dc.PushOpacity(opacity);
                    p.Dc.DrawGeometry(brush, null, g);
                    p.Dc.Pop();
                }

                void Path(Point[] pts, Brush brush, bool smooth)
                {
                    var g = new StreamGeometry();
                    using (var c = g.Open())
                    {
                        c.BeginFigure(pts[0], false, false);
                        for (var i = 1; i < pts.Length; i++)
                        {
                            var mid = (pts[i - 1].X + pts[i].X) / 2;
                            if (smooth) c.BezierTo(new Point(mid, pts[i - 1].Y), new Point(mid, pts[i].Y), pts[i], true, true);
                            else c.LineTo(pts[i], true, true);
                        }
                    }
                    g.Freeze();
                    p.Dc.DrawGeometry(null, p.Skin.Pen(brush, 1.6), g);
                }
        }
    }

    // ── conditional formatting ──

    private static Brush Hue(string name) => Skin.Solid(name switch
    {
        "blue" => Color.FromRgb(0x5B, 0x9B, 0xD5), "green" => Color.FromRgb(0x63, 0xBE, 0x7B), "red" => Color.FromRgb(0xF8, 0x69, 0x6B), "orange" => Color.FromRgb(0xFF, 0xB6, 0x28), "lightblue" => Color.FromRgb(0x00, 0x8A, 0xEF), "purple" => Color.FromRgb(0xD6, 0x00, 0x7B),
        "yellow" => Color.FromRgb(0xFF, 0xEB, 0x84), _ => Colors.White,
    });

    private static void Conditional(Pad p, string what)
    {
        var kind = what[..what.IndexOf('.')];
        var name = what[(what.IndexOf('.') + 1)..];
        double w = p.Box.Width - 12, h = 30, y = (p.Box.Height - h) / 2;
        switch (kind)
        {
            case "bar":
                p.Frame(p.Skin.Faint, 6, y, w, h, 3);
                for (var i = 0; i < 3; i++) p.Fill(Hue(name), 8, y + 3 + i * 8.5, (w - 4) * (i switch { 0 => 0.9, 1 => 0.45, _ => 0.68 }), 7);
                break;
            case "scale":
                var stops = name.Split('-');
                for (var i = 0; i < 4; i++)
                {
                    var t = i / 3.0 * (stops.Length - 1);
                    var at = Math.Min((int)t, stops.Length - 2);
                    var c = ChoiceMix(Skin.ColorOf(Hue(stops[at])), Skin.ColorOf(Hue(stops[at + 1])), t - at);
                    p.Fill(Skin.Solid(c), 6, y + i * 7.5, w, 7.5);
                }
                p.Frame(p.Skin.Faint, 6, y, w, h, 0);
                break;
            default: IconRow(p, name); break;
        }
    }

    private static Color ChoiceMix(Color a, Color b, double t) => TextLook.Mix(a, b, t);

    private static void IconRow(Pad p, string set)
    {
        var count = set[0] - '0';
        Brush good = Hue("green"), warn = Hue("orange"), bad = Hue("red");
        double step = 17, x = (p.Box.Width - (count - 1) * step) / 2, cy = p.Box.Y + p.Box.Height / 2;
        for (var i = 0; i < count; i++)
        {
            var t = count == 1 ? 0 : i / (count - 1.0);
            var brush = t < 0.34 ? good : t < 0.67 ? warn : bad;
            var at = new Point(p.Box.X + x + i * step, cy);
            switch (set[1..])
            {
                case "Arrows":
                    // from straight up over sideways to straight down
                    p.Dc.PushTransform(new RotateTransform(-90 + 180 * t, at.X, at.Y));
                    var pen = p.Skin.Pen(brush, 2);
                    p.Dc.DrawLine(pen, new Point(at.X - 5, at.Y), new Point(at.X + 5, at.Y));
                    p.Dc.DrawLine(pen, new Point(at.X + 1, at.Y - 4), new Point(at.X + 5, at.Y));
                    p.Dc.DrawLine(pen, new Point(at.X + 1, at.Y + 4), new Point(at.X + 5, at.Y));
                    p.Dc.Pop();
                    break;
                case "Flags":
                    p.Dc.DrawLine(p.Skin.Pen(p.Skin.Dim, 1.2), new Point(at.X - 4, at.Y - 6), new Point(at.X - 4, at.Y + 6));
                    p.Dc.DrawGeometry(brush, null, Poly((at.X - 3.5, at.Y - 6), (at.X + 5, at.Y - 2.5), (at.X - 3.5, at.Y + 1)));
                    break;
                case "Signs" when i == 1: p.Dc.DrawGeometry(brush, null, Poly((at.X, at.Y - 5.5), (at.X + 6, at.Y + 5), (at.X - 6, at.Y + 5))); break;
                case "Signs" when i == 2: p.Dc.DrawGeometry(brush, null, Poly((at.X, at.Y - 6), (at.X + 6, at.Y), (at.X, at.Y + 6), (at.X - 6, at.Y))); break;
                case "Symbols":
                    p.Dc.DrawEllipse(brush, null, at, 6.5, 6.5);
                    p.Text(i == 0 ? "✓" : i == 1 ? "!" : "✕", 9, Brushes.White, at.X - p.Box.X, p.Box.Height / 2, TextAlignment.Center);
                    break;
                case "Rating":
                    for (var b = 0; b < 4; b++) p.Fill(b < 4 - i ? p.Skin.AccentText : p.Skin.Separator, at.X - p.Box.X - 6 + b * 3, p.Box.Height / 2 + 5 - (b + 1) * 2.7, 2, (b + 1) * 2.7);
                    break;
                case "Quarters":
                    p.Dc.DrawEllipse(null, p.Skin.Pen(p.Skin.AccentText, 1.2), at, 5.5, 5.5);
                    if (i == 0) p.Dc.DrawEllipse(p.Skin.AccentText, null, at, 5.5, 5.5);
                    else if (i < 4)
                    {
                        var share = (4 - i) / 4.0 * Math.PI * 2;
                        var g = new StreamGeometry();
                        using (var c = g.Open())
                        {
                            c.BeginFigure(at, true, true);
                            c.LineTo(new Point(at.X, at.Y - 5.5), true, false);
                            c.ArcTo(new Point(at.X + Math.Sin(share) * 5.5, at.Y - Math.Cos(share) * 5.5), new Size(5.5, 5.5), 0, share > Math.PI, SweepDirection.Clockwise, true, false);
                        }
                        g.Freeze();
                        p.Dc.DrawGeometry(p.Skin.AccentText, null, g);
                    }
                    break;
                default: p.Dc.DrawEllipse(brush, null, at, 6, 6); break;
            }
        }
    }

    private static Geometry Poly(params (double X, double Y)[] points)
    {
        var g = new StreamGeometry();
        using (var c = g.Open())
        {
            c.BeginFigure(new Point(points[0].X, points[0].Y), true, true);
            foreach (var (x, y) in points[1..]) c.LineTo(new Point(x, y), true, true);
        }
        g.Freeze();
        return g;
    }
}
