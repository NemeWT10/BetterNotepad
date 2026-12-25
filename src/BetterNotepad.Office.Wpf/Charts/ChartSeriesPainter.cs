using System.Globalization;
using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Charts;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Wpf.Charts;

internal sealed partial class ChartRenderer
{
    /// <summary>The x value of a point of a scatter chart: 1, 2, 3… when the chart names none (or texts).</summary>
    private static double? XOf(ChartSeries s, int i) => s.Categories is { IsNumeric: true } c ? c.Number(i) : i + 1;

    /// <summary>Every point of a stacked group with the values it reaches from and to (fractions for 100 % stacks).</summary>
    private static List<(ChartSeries Series, int Point, double From, double To)> Stacked(ChartGroup g)
    {
        var list = new List<(ChartSeries, int, double, double)>();
        var n = g.Series.Select(s => s.Values.Count).DefaultIfEmpty(0).Max();
        for (var i = 0; i < n; i++)
        {
            double up = 0, down = 0, total = g.Grouping == ChartGrouping.PercentStacked ? g.Series.Sum(s => Math.Abs(s.Values.Number(i) ?? 0)) : 1;
            if (total == 0) total = 1;
            foreach (var s in g.Series)
            {
                var v = (s.Values.Number(i) ?? 0) / total;
                // lines and areas add up as they come; columns below zero pile up downwards
                if (v >= 0 || g.Kind is ChartKind.Line or ChartKind.Area) { list.Add((s, i, up, up + v)); up += v; }
                else { list.Add((s, i, down, down + v)); down += v; }
            }
        }
        return list;
    }

    // ───────────── columns and bars ─────────────

    private IEnumerable<(ChartSeries Series, int Point, Rect Box, double Value)> Bars(Frame f, ChartGroup g)
    {
        var stacked = g.Grouping != ChartGrouping.Clustered;
        var across = stacked ? 1 : g.Series.Count;
        double overlap = Math.Clamp(g.Overlap, -100, 100) / 100, gap = Math.Clamp(g.GapWidth, 0, 500) / 100;
        var width = 1.0 / f.Slots / (across - (across - 1) * overlap + gap);
        IEnumerable<(ChartSeries Series, int Point, double From, double To, int Place)> all = stacked
            ? Stacked(g).Select(p => (p.Series, p.Point, p.From, p.To, 0))
            : g.Series.SelectMany((s, k) => Enumerable.Range(0, s.Values.Count).Where(i => s.Values.Number(i) is not null).Select(i =>
            {
                var from = s.Bases is { } bases && i < bases.Count ? bases[i] : (double?)null;
                return (s, i, from ?? f.Base, (from ?? 0) + s.Values.Number(i)!.Value, k);
            }));
        foreach (var (s, i, from, to, k) in all)
        {
            var slot = f.SlotOf is null ? i : i < f.SlotOf.Length ? f.SlotOf[i] : 0;
            var start = (double)slot / f.Slots + width * gap / 2 + k * width * (1 - overlap);
            double a = f.Cat?.Reversed == true ? 1 - start - width : start, low = f.Up(from), high = f.Up(to);
            var box = new Rect(f.At(a, low), f.At(a + width, high));
            // bins stand shoulder to shoulder, with a hair between them
            if (_model.IsNew && gap == 0 && box.Width > 2) box.Width -= 0.5;
            yield return (s, i, box, s.Values.Number(i) ?? 0);
        }
    }

    private void DrawBars(DrawingContext dc, Frame f, ChartGroup g)
    {
        var vary = Varies(g);
        foreach (var (s, i, box, _) in Bars(f, g).OrderBy(b => g.Grouping == ChartGrouping.Clustered ? b.Series.Order : 0))
        {
            if (box.Width <= 0 && box.Height <= 0) continue;
            dc.DrawRectangle(Paint.Brush(PointFill(g, s, i, vary, s.Values.Count), box), PenOf(PointLine(s, i), box), box);
        }
        if (g.Links is { } links && PenOf(LineOr(links.Shape, _autoLine), f.Plot) is { } link)
        {
            var places = Bars(f, g).GroupBy(static b => b.Point).ToDictionary(static b => b.Key, static b => b.First().Box);
            for (var i = 0; i + 1 < links.Ends.Count; i++)
                if (places.TryGetValue(i, out var one) && places.TryGetValue(i + 1, out var next)) dc.DrawLine(link, new Point(one.Right, f.At(0, f.Up(links.Ends[i])).Y), new Point(next.Left, f.At(0, f.Up(links.Ends[i])).Y));
        }
        foreach (var (s, i, box, value) in Bars(f, g))
            foreach (var e in s.ErrorBars)
                if (ErrorRange(e, s, i, value) is var (minus, plus))
                {
                    Point End(double v) => f.Sideways ? new Point(f.At(0, f.Up(v)).X, box.Y + box.Height / 2) : new Point(box.X + box.Width / 2, f.At(0, f.Up(v)).Y);
                    DrawError(dc, e, End(value - minus), End(value + plus), !f.Sideways);
                }
    }

    // ───────────── areas ─────────────

    private void DrawAreas(DrawingContext dc, Frame f, ChartGroup g)
    {
        var stacks = g.Grouping == ChartGrouping.Clustered ? null : Stacked(g).ToLookup(p => p.Series);
        foreach (var s in g.Series)
        {
            var top = new List<Point>();
            var bottom = new List<Point>();
            for (var i = 0; i < s.Values.Count; i++)
            {
                var (from, to) = stacks is null ? (f.Base, s.Values.Number(i) ?? 0) : stacks[s].Where(p => p.Point == i).Select(p => (p.From, p.To)).FirstOrDefault();
                top.Add(f.At(f.AlongPoint(i), f.Up(to)));
                bottom.Add(f.At(f.AlongPoint(i), f.Up(from)));
            }
            if (top.Count == 0) continue;
            var shape = new StreamGeometry();
            using (var c = shape.Open())
            {
                c.BeginFigure(top[0], true, true);
                c.PolyLineTo(top.Skip(1).Concat(bottom.AsEnumerable().Reverse()).ToList(), true, false);
            }
            dc.DrawGeometry(Paint.Brush(PointFill(g, s, -1, false, 1), shape.Bounds), PenOf(LineOr(s.Shape, LineLook.None), shape.Bounds), shape.Frozen());
        }
        if (g.DropLines is { } drop && PenOf(LineOr(drop.Child("c:spPr"), _autoLine), f.Plot) is { } pen)
            for (var i = 0; i < f.Slots; i++)
            {
                var reach = g.Grouping == ChartGrouping.Clustered ? g.Series.Max(s => s.Values.Number(i) ?? 0) : Stacked(g).Where(p => p.Point == i).Select(p => p.To).DefaultIfEmpty(0).Max();
                dc.DrawLine(pen, f.At(f.AlongPoint(i), f.Up(reach)), f.At(f.AlongPoint(i), f.Up(f.Base)));
            }
    }

    // ───────────── lines and scatter ─────────────

    /// <summary>The points of a line, null where it is broken.</summary>
    private List<Point?> LinePoints(Frame f, ChartGroup g, ChartSeries s)
    {
        var stacks = g.Grouping == ChartGrouping.Clustered || f.Numeric ? null : Stacked(g).Where(p => ReferenceEquals(p.Series, s)).ToDictionary(p => p.Point, p => p.To);
        var list = new List<Point?>(s.Values.Count);
        for (var i = 0; i < s.Values.Count; i++)
        {
            // areas always go down to zero at an empty cell
            var v = s.Values.Number(i) is null && (_model.BlanksAs == "zero" || g.Kind == ChartKind.Area) ? stacks?[i] ?? 0 : stacks is not null && s.Values.Number(i) is not null ? stacks[i] : s.Values.Number(i);
            if (v is not { } y || (f.Y.LogBase is not null && y <= 0)) { list.Add(null); continue; }
            if (!f.Numeric) list.Add(f.At(f.AlongPoint(i), f.Up(y)));
            else list.Add(XOf(s, i) is { } x ? f.At(f.AlongX(x), f.Up(y)) : null);
        }
        return list;
    }

    private void DrawLines(DrawingContext dc, Frame f, ChartGroup g)
    {
        if (g.Kind == ChartKind.Stock || g.HighLowLines is not null || g.UpDownBars is not null) DrawStockParts(dc, f, g);
        if (g.DropLines is { } drop && PenOf(LineOr(drop.Child("c:spPr"), _autoLine), f.Plot) is { } dropPen)
            for (var i = 0; i < f.Slots; i++)
                if (g.Series.Select(s => s.Values.Number(i)).Where(v => v is not null).Max() is { } reach) dc.DrawLine(dropPen, f.At(f.AlongPoint(i), f.Up(reach)), f.At(f.AlongPoint(i), f.Up(f.Base)));

        foreach (var s in g.Series)
        {
            var points = LinePoints(f, g, s);
            if (_model.BlanksAs == "span") points = [.. points.Where(p => p is not null)];
            var line = LineOf(g, s);
            if (line.Visible && PenOf(line with { Join = LineJoin.Round }, f.Plot) is { } pen)
            {
                // points with a line of their own color the piece that leads to them
                var varied = Varies(g) ? s.Values.Count : 0;
                var own = varied > 0 ? [.. Enumerable.Range(0, points.Count)] : s.Points.Where(p => p.Value.Shape?.Child("a:ln") is not null).Select(p => p.Key).ToHashSet();
                dc.DrawGeometry(null, pen, Curve(points, s.Smooth, i => !own.Contains(i)));
                foreach (var i in own.Where(i => i > 0 && i < points.Count))
                    if (PenOf(SeriesLine(s, i, varied), f.Plot) is { } single) dc.DrawGeometry(null, single, Curve(points, s.Smooth, k => k == i));
            }
            foreach (var e in s.ErrorBars)
                for (var i = 0; i < s.Values.Count && i < points.Count; i++)
                    if (points[i] is { } p && (e.Vertical ? s.Values.Number(i) : XOf(s, i)) is { } v && ErrorRange(e, s, i, v) is var (minus, plus))
                    {
                        Point End(double at) => e.Vertical ? new Point(p.X, f.At(0, f.Up(at)).Y) : new Point(f.At(f.AlongX(at), 0).X, p.Y);
                        DrawError(dc, e, End(v - minus), End(v + plus), e.Vertical);
                    }
            for (var i = 0; i < points.Count; i++)
                if (points[i] is { } p && MarkerOf(g, s, i) is { } m) DrawMarker(dc, m, p);
        }
    }

    /// <summary>A line through the points; smooth ones bend the way Office bends them (each curve looks at the neighbours on both sides).</summary>
    private static StreamGeometry Curve(List<Point?> points, bool smooth, Func<int, bool> piece)
    {
        var g = new StreamGeometry();
        using (var c = g.Open())
        {
            var open = false;
            for (var i = 1; i < points.Count; i++)
            {
                if (points[i - 1] is not { } a || points[i] is not { } b || !piece(i)) { open = false; continue; }
                if (!open) c.BeginFigure(a, false, false);
                open = true;
                if (!smooth) { c.LineTo(b, true, true); continue; }
                Point before = i > 1 && points[i - 2] is { } p ? p : a, after = i + 1 < points.Count && points[i + 1] is { } n ? n : b;
                c.BezierTo(a + (b - before) / 6, b - (after - a) / 6, b, true, true);
            }
        }
        return g.Frozen();
    }

    /// <summary>High-low lines and up / down bars (stock charts).</summary>
    private void DrawStockParts(DrawingContext dc, Frame f, ChartGroup g)
    {
        if (g.HighLowLines is { } hl && PenOf(LineOr(hl.Child("c:spPr"), _autoLine with { Fill = new SolidFill(_theme.Color("tx1") ?? Rgba.Black) }), f.Plot) is { } pen)
            for (var i = 0; i < f.Slots; i++)
            {
                var v = g.Series.Select(s => s.Values.Number(i)).Where(x => x is not null).ToList();
                if (v.Count > 1) dc.DrawLine(pen, f.At(f.AlongPoint(i), f.Up(v.Min()!.Value)), f.At(f.AlongPoint(i), f.Up(v.Max()!.Value)));
            }
        if (g.UpDownBars is not { } bars || g.Series.Count < 2) return;
        var width = 1.0 / f.Slots / (1 + (bars.Child("c:gapWidth")?.Double("val") ?? 150) / 100);
        XElem? up = bars.Child("c:upBars")?.Child("c:spPr"), down = bars.Child("c:downBars")?.Child("c:spPr");
        var dark = new SolidFill(_theme.Color("tx1") ?? Rgba.Black);
        for (var i = 0; i < f.Slots; i++)
        {
            if (g.Series[0].Values.Number(i) is not { } open || g.Series[^1].Values.Number(i) is not { } close) continue;
            var rises = close >= open;
            var box = new Rect(f.At(f.AlongPoint(i) - width / 2, f.Up(open)), f.At(f.AlongPoint(i) + width / 2, f.Up(close)));
            dc.DrawRectangle(Paint.Brush(FillOr(rises ? up : down, rises ? new SolidFill(_model.Unstyled ? new Rgba(0xFFF9F9F9) : Rgba.White) : _model.Unstyled ? new SolidFill(new Rgba(0xFF3F3F3F)) : dark), box), PenOf(LineOr(rises ? up : down, _autoLine with { Fill = dark }), box), box);
        }
    }

    // ───────────── bubbles ─────────────

    private static IEnumerable<(ChartSeries Series, int Point, Point Center, double Radius)> Bubbles(Frame f, ChartGroup g)
    {
        var largest = g.Series.SelectMany(s => s.BubbleSizes?.Numbers ?? []).Select(v => Math.Abs(v ?? 0)).DefaultIfEmpty(0).Max();
        var full = Math.Min(f.Plot.Width, f.Plot.Height) * 0.278 * g.BubbleScale / 100 / 2;
        foreach (var s in g.Series)
            for (var i = 0; i < s.Values.Count; i++)
            {
                if (s.Values.Number(i) is not { } y || XOf(s, i) is not { } x) continue;
                var size = s.BubbleSizes?.Number(i) ?? 1;
                if (size <= 0) continue;
                var part = largest > 0 ? size / largest : 1;
                yield return (s, i, f.At(f.AlongX(x), f.Up(y)), full * (g.BubbleByWidth ? part : Math.Sqrt(part)));
            }
    }

    private void DrawBubbles(DrawingContext dc, Frame f, ChartGroup g)
    {
        foreach (var (s, i, center, r) in Bubbles(f, g))
        {
            var box = new Rect(center.X - r, center.Y - r, 2 * r, 2 * r);
            dc.DrawEllipse(Paint.Brush(PointFill(g, s, i, Varies(g), s.Values.Count), box), PenOf(PointLine(s, i), box), center, r, r);
        }
    }

    // ───────────── error bars ─────────────

    /// <summary>How far an error bar reaches below and above a value; null = none.</summary>
    private static (double Minus, double Plus)? ErrorRange(ChartErrorBars e, ChartSeries s, int i, double value)
    {
        double minus, plus;
        switch (e.Kind)
        {
            case "cust": (minus, plus) = (e.Minus?.Number(i) ?? 0, e.Plus?.Number(i) ?? 0); break;
            case "percentage": minus = plus = Math.Abs(value) * e.Amount / 100; break;
            case "stdDev" or "stdErr":
            {
                var v = (e.Vertical ? s.Values : s.Categories)?.Numbers.Where(x => x is not null).Select(x => x!.Value).ToList() ?? [];
                if (v.Count < 2) return null;
                var mean = v.Average();
                var deviation = Math.Sqrt(v.Sum(x => (x - mean) * (x - mean)) / (v.Count - 1));
                minus = plus = e.Kind == "stdErr" ? deviation / Math.Sqrt(v.Count) : deviation * e.Amount;
                // the deviation is shown around the mean, not around each value
                if (e.Kind == "stdDev") (minus, plus) = (value - mean + minus, mean - value + plus);
                break;
            }
            default: minus = plus = e.Amount; break;
        }
        return (e.Sides == "plus" ? 0 : minus, e.Sides == "minus" ? 0 : plus);
    }

    /// <param name="from">The ends of the bar in the plot.</param>
    private void DrawError(DrawingContext dc, ChartErrorBars e, Point from, Point to, bool upright)
    {
        if (PenOf(LineOr(e.Shape, _autoLine with { Fill = new SolidFill(_theme.Color("tx1") ?? Rgba.Black) }), default) is not { } pen) return;
        dc.DrawLine(pen, from, to);
        if (e.NoCaps) return;
        var cap = upright ? new Vector(3, 0) : new Vector(0, 3);
        if (e.Sides != "plus") dc.DrawLine(pen, from - cap, from + cap);
        if (e.Sides != "minus") dc.DrawLine(pen, to - cap, to + cap);
    }

    // ───────────── trendlines ─────────────

    private void DrawTrends(DrawingContext dc, Frame f)
    {
        foreach (var g in f.Groups.Where(g => g.Grouping == ChartGrouping.Clustered))
            foreach (var s in g.Series)
                foreach (var t in s.Trendlines)
                {
                    var data = new List<(double X, double Y)>();
                    for (var i = 0; i < s.Values.Count; i++)
                        if (s.Values.Number(i) is { } y && (f.Numeric ? XOf(s, i) : i + 1) is { } x) data.Add((x, y));
                    if (Trend.Fit(t, data) is not { } fit || PenOf(TrendLook(s, t), f.Plot) is not { } pen) continue;
                    double from = data.Min(d => d.X) - t.Backward, to = data.Max(d => d.X) + t.Forward;
                    var points = new List<Point?>();
                    if (fit.Points is { } fixedPoints) foreach (var (x, y) in fixedPoints) points.Add(Spot(x, y));
                    else
                    {
                        var n = t.Type == "linear" ? 1 : 60;
                        for (var i = 0; i <= n; i++) points.Add(Spot(from + (to - from) * i / n, fit.At(from + (to - from) * i / n)));
                    }
                    dc.PushClip(new RectangleGeometry(f.Plot).Frozen());
                    dc.DrawGeometry(null, pen, Curve(points, false, _ => true));
                    dc.Pop();
                    if (!t.ShowEquation && !t.ShowRSquared) continue;
                    var words = string.Join('\n', new[] { t.ShowEquation ? fit.Equation : null, t.ShowRSquared ? "R² = " + Trend.Short(fit.RSquared) : null }.Where(w => w is not null));
                    var label = new ChartLabel(new DrawingTextLayout(_theme).Build(Trend.Rich(words), _w, _text, "ctr"));
                    if (points[^1] is { } last) label.Draw(dc, Math.Min(last.X, f.Plot.Right) - 9 - label.Width, last.Y - label.Height / 2);
                }

        Point? Spot(double x, double y) => double.IsFinite(y) ? f.At(f.Numeric ? f.AlongX(x) : f.Along(x - 1), f.Up(y)) : null;
    }

    // ───────────── data labels ─────────────

    /// <summary>A label keeps this distance from its point, and its words the insets from the edge of its box.</summary>
    private const double LabelDistance = 3, LabelInsetX = 3, LabelInsetY = 1.5;

    private static string ListSeparator => CultureInfo.CurrentCulture.TextInfo.ListSeparator + " ";

    /// <summary>The words of a data label, null when there is none for this point.</summary>
    private (ChartLabel Label, ChartLabels Settings, ChartPlace? Place)? LabelOf(ChartGroup g, ChartSeries s, int i, double? value, double share, double? wholePercent = null)
    {
        var all = s.Labels ?? g.Labels;
        if (all is null) return null;
        var settings = all;
        XElem? rich = null;
        ChartPlace? place = null;
        if (all.Points.TryGetValue(i, out var own)) (settings, rich, place) = own;
        if (settings.Deleted || !(settings.Any || rich is not null)) return null;
        var look = Look(settings.TextLook ?? all.TextLook, _text);
        if (rich is not null && rich.Descendants().Any(d => d.Name == "a:t" && d.Text.Length > 0)) return (new ChartLabel(new DrawingTextLayout(_theme).Build(rich, _w, look, "ctr")), settings, place);

        var format = settings.Format ?? all.Format;
        var fromSource = settings.Format is null ? all.FormatFromSource : settings.FormatFromSource;
        var parts = new List<string>();
        if (settings.Series) parts.Add(NameOf(s));
        if (settings.Category) parts.Add(CategoryText(s, i));
        if (settings.Value && value is { } v) parts.Add(Number(v, fromSource || format is null ? s.Values.Format : format));
        if (settings.Percent)
        {
            var code = !fromSource && format is not null && format.Contains('%') ? format : "0%";
            parts.Add(Number(code == "0%" ? wholePercent ?? share : share, code));
        }
        if (settings.BubbleSize && s.BubbleSizes?.Number(i) is { } b) parts.Add(Number(b, s.BubbleSizes.Format));
        // slices show their name and share below each other unless the file says otherwise
        var between = settings.Separator ?? all.Separator ?? (g.Kind is ChartKind.Pie or ChartKind.Doughnut && settings.Category && settings.Percent ? "\n" : ListSeparator);
        return parts.Count == 0 ? null : (new ChartLabel(string.Join(between, parts), look), settings, place);
    }

    private void DrawLabel(DrawingContext dc, ChartLabel label, ChartLabels settings, double x, double y)
    {
        Box(dc, new Rect(x - LabelInsetX, y - LabelInsetY, label.Width + 2 * LabelInsetX, label.Height + 2 * LabelInsetY), FillOr(settings.Shape, Fill.None), LineOr(settings.Shape, LineLook.None));
        label.DrawTurned(dc, x + label.Width / 2, y + label.Height / 2, Turn(settings.TextLook) ?? 0);
    }

    private void DrawLabels(DrawingContext dc, Frame f, ChartGroup g)
    {
        if (g.Labels is null && g.Series.All(s => s.Labels is null)) return;
        if (g.Kind is ChartKind.Column or ChartKind.Bar)
        {
            foreach (var (s, i, box, value) in Bars(f, g))
            {
                if (s.Values.Number(i) is null || LabelOf(g, s, i, value, 0) is not var (label, settings, place)) continue;
                // a bar of a funnel narrower than its number goes without
                if (_model.IsNew && f.Sideways && label.Width > box.Width) continue;
                double w = label.Width, h = label.Height, cx = box.X + box.Width / 2, cy = box.Y + box.Height / 2, x = cx - w / 2, y = cy - h / 2;
                double gap = LabelDistance + LabelInsetX, gapY = _model.IsNew ? 0 : LabelDistance + LabelInsetY;
                var forward = value >= (_model.IsNew ? 0 : f.Base) != (f.Val?.Reversed == true);
                switch (settings.Position ?? (g.Grouping == ChartGrouping.Clustered ? "outEnd" : "ctr"))
                {
                    case "outEnd" when f.Sideways: x = forward ? box.Right + gap : box.Left - gap - w; break;
                    case "outEnd": y = forward ? box.Top - gapY - h : box.Bottom + gapY; break;
                    case "inEnd" when f.Sideways: x = forward ? box.Right - gap - w : box.Left + gap; break;
                    case "inEnd": y = forward ? box.Top + gapY : box.Bottom - gapY - h; break;
                    case "inBase" when f.Sideways: x = forward ? box.Left + gap : box.Right - gap - w; break;
                    case "inBase": y = forward ? box.Bottom - gapY - h : box.Top + gapY; break;
                }
                Put(label, settings, place, x, y);
            }
            return;
        }
        if (g.Kind == ChartKind.Bubble)
        {
            foreach (var (s, i, center, r) in Bubbles(f, g))
                if (LabelOf(g, s, i, s.Values.Number(i), 0) is var (label, settings, place)) Beside(label, settings, place, center, r + 2.7, "r");
            return;
        }
        // the label of an area stands in the middle of its own band
        var bands = g.Kind == ChartKind.Area && g.Grouping != ChartGrouping.Clustered ? Stacked(g).ToDictionary(p => (p.Series, p.Point), p => p.From) : null;
        foreach (var s in g.Series)
        {
            var points = LinePoints(f, g, s);
            for (var i = 0; i < points.Count; i++)
            {
                if (points[i] is not { } p || LabelOf(g, s, i, s.Values.Number(i) ?? (g.Kind == ChartKind.Area ? 0 : null), 0) is not var (label, settings, place)) continue;
                if (g.Kind == ChartKind.Area) Put(label, settings, place, p.X - label.Width / 2, (p.Y + f.At(0, f.Up(bands is null ? f.Base : bands[(s, i)])).Y) / 2 - label.Height / 2);
                else Beside(label, settings, place, p, (MarkerOf(g, s, i)?.Size ?? 2) / 2, "r");
            }
        }

        void Beside(ChartLabel label, ChartLabels settings, ChartPlace? place, Point p, double r, string normal)
        {
            const double gap = LabelDistance + LabelInsetX, gapY = LabelDistance + LabelInsetY;
            var (x, y) = (settings.Position ?? normal) switch
            {
                "t" => (p.X - label.Width / 2, p.Y - r - gapY - label.Height), "b" => (p.X - label.Width / 2, p.Y + r + gapY), "l" => (p.X - r - gap - label.Width, p.Y - label.Height / 2), "ctr" => (p.X - label.Width / 2, p.Y - label.Height / 2),
                _ => (p.X + r + gap, p.Y - label.Height / 2),
            };
            Put(label, settings, place, x, y);
        }

        // a label moved by hand keeps its distance from the automatic place
        void Put(ChartLabel label, ChartLabels settings, ChartPlace? place, double x, double y) => DrawLabel(dc, label, settings, x + (place?.X ?? 0) * _w, y + (place?.Y ?? 0) * _h);
    }
}

/// <summary>Least-squares fits for trendlines.</summary>
internal static class Trend
{
    public sealed record Result(Func<double, double> At, string Equation, double RSquared, IReadOnlyList<(double X, double Y)>? Points = null);

    public static Result? Fit(ChartTrendline t, List<(double X, double Y)> data)
    {
        if (data.Count < 2) return null;
        switch (t.Type)
        {
            case "movingAvg":
            {
                var n = Math.Max(t.Period, 2);
                return data.Count < n ? null : new Result(_ => 0, "", 0, [.. Enumerable.Range(n - 1, data.Count - n + 1).Select(i => (data[i].X, data.Skip(i - n + 1).Take(n).Average(d => d.Y)))]);
            }
            case "exp" when data.All(d => d.Y > 0):
            {
                var (a, b) = Line(data.Select(d => (d.X, Math.Log(d.Y))), t.Intercept is > 0 and var c ? Math.Log(c) : null);
                return Made(x => Math.Exp(b + a * x), $"y = {Short(Math.Exp(b))}e^{{{Short(a)}x}}");
            }
            case "log" when data.All(d => d.X > 0):
            {
                var (a, b) = Line(data.Select(d => (Math.Log(d.X), d.Y)), null);
                return Made(x => a * Math.Log(x) + b, $"y = {Short(a)}ln(x){Signed(b)}");
            }
            case "power" when data.All(d => d is { X: > 0, Y: > 0 }):
            {
                var (a, b) = Line(data.Select(d => (Math.Log(d.X), Math.Log(d.Y))), null);
                return Made(x => Math.Exp(b) * Math.Pow(x, a), $"y = {Short(Math.Exp(b))}x^{{{Short(a)}}}");
            }
            case "poly" when Polynomial(data, Math.Clamp(t.Order, 2, 6)) is { } k:
                return Made(x => k.Reverse().Aggregate(0.0, (sum, v) => sum * x + v), "y = " + string.Join("", k.Select((v, i) => (v, i)).Reverse().Select(p => (p.i == k.Length - 1 ? Short(p.v) : Signed(p.v)) + (p.i == 0 ? "" : p.i == 1 ? "x" : $"x^{{{p.i}}}"))));
            case "linear":
            {
                var (a, b) = Line(data, t.Intercept);
                return Made(x => a * x + b, $"y = {Short(a)}x{(b == 0 ? "" : Signed(b))}");
            }
            default: return null;
        }

        Result Made(Func<double, double> at, string equation)
        {
            var mean = data.Average(d => d.Y);
            double rest = data.Sum(d => Math.Pow(d.Y - at(d.X), 2)), all = data.Sum(d => Math.Pow(d.Y - mean, 2));
            return new Result(at, equation, all == 0 ? 1 : 1 - rest / all);
        }
    }

    /// <summary>"x^{2}" with the exponents raised.</summary>
    public static XElem Rich(string words)
    {
        var sb = new System.Text.StringBuilder($"<c:rich xmlns:c=\"{Namespaces.C}\" xmlns:a=\"{Namespaces.A}\">");
        foreach (var line in words.Split('\n'))
        {
            sb.Append("<a:p>");
            foreach (var (i, part) in line.Split(["^{", "}"], StringSplitOptions.None).Index())
                if (part.Length > 0) sb.Append($"<a:r><a:rPr{(i % 2 == 1 ? " baseline=\"30000\"" : "")}/><a:t>{XmlText.Content(part)}</a:t></a:r>");
            sb.Append("</a:p>");
        }
        return XmlParser.Parse(sb.Append("</c:rich>").ToString());
    }

    public static string Short(double v) => SimpleNumberFormat.Format(v, Math.Abs(v) is >= 1e5 or < 1e-4 and not 0 ? "0.####E+00" : "0.####");

    private static string Signed(double v) => (v < 0 ? " - " : " + ") + Short(Math.Abs(v));

    private static (double Slope, double Intercept) Line(IEnumerable<(double X, double Y)> data, double? intercept)
    {
        double n = 0, sx = 0, sy = 0, sxx = 0, sxy = 0;
        foreach (var (x, y) in data) { n++; sx += x; sy += y; sxx += x * x; sxy += x * y; }
        if (intercept is { } b) return (sxx == 0 ? 0 : (sxy - b * sx) / sxx, b);
        var d = n * sxx - sx * sx;
        var slope = d == 0 ? 0 : (n * sxy - sx * sy) / d;
        return (slope, (sy - slope * sx) / n);
    }

    /// <summary>Coefficients from the constant up; null when the points do not determine them.</summary>
    private static double[]? Polynomial(List<(double X, double Y)> data, int order)
    {
        var n = order + 1;
        if (data.Count < n) return null;
        var m = new double[n, n + 1];
        foreach (var (x, y) in data)
            for (var r = 0; r < n; r++)
            {
                for (var c = 0; c < n; c++) m[r, c] += Math.Pow(x, r + c);
                m[r, n] += y * Math.Pow(x, r);
            }
        for (var i = 0; i < n; i++)
        {
            var pivot = Enumerable.Range(i, n - i).MaxBy(r => Math.Abs(m[r, i]));
            if (Math.Abs(m[pivot, i]) < 1e-12) return null;
            for (var c = 0; c <= n; c++) (m[i, c], m[pivot, c]) = (m[pivot, c], m[i, c]);
            for (var r = 0; r < n; r++)
            {
                if (r == i) continue;
                var k = m[r, i] / m[i, i];
                for (var c = i; c <= n; c++) m[r, c] -= k * m[i, c];
            }
        }
        return [.. Enumerable.Range(0, n).Select(i => m[i, n] / m[i, i])];
    }
}
