using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Charts;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Drawing;

namespace BetterNotepad.Office.Wpf.Charts;

internal sealed partial class ChartRenderer
{
    // ───────────── pie and doughnut ─────────────

    /// <summary>What labels at or outside the edge leave of a pie on a slide; measured on charts of PowerPoint with labels of 8 to 18 points.</summary>
    private const double BesideLabels = 0.8625;

    private void DrawRound(DrawingContext dc, Rect free, ChartGroup g)
    {
        var area = _model.PlotPlace is { } place ? Place(place, free) : new Rect(free.X, free.Y + TopRoom, free.Width + EdgeRight - EdgeLeft, Math.Max(free.Height - TopRoom - 4.7, 1));
        var rings = g.Kind == ChartKind.Doughnut ? g.Series : g.Series.Take(1).ToList();
        if (rings.Count == 0) return;

        // labels outside need room around the circle
        double aroundX = 0, aroundY = 0;
        if (_model.PlotPlace is null)
        {
            var s = rings[^1];
            var total = Total(s);
            for (var i = 0; i < s.Values.Count; i++)
                if (LabelOf(g, s, i, s.Values.Number(i), Math.Abs(s.Values.Number(i) ?? 0) / total) is var (label, settings, _) && (settings.Position ?? "bestFit") is "outEnd" or "bestFit")
                    (aroundX, aroundY) = (Math.Max(aroundX, label.Width), Math.Max(aroundY, label.Height / label.Lines * 0.87)); // room for one line, more may reach over
        }
        // on a slide a pie whose labels may stand outside is smaller by a fixed share, however large they are
        var share = 1.0;
        if (_onSlide && g.Kind != ChartKind.Doughnut && aroundY > 0) (aroundX, aroundY, share) = (0, 0, BesideLabels);
        // labels of a ring stand in it, and still take their share of the room
        if (_onSlide && g.Kind == ChartKind.Doughnut && aroundY > 0) (aroundX, aroundY) = (0, aroundY / 0.87 * 1.42);
        // on a slide a single slice pulled out leaves the others as large as they were
        var explosion = _onSlide ? rings.Max(static s => s.Explosion) / 100 : rings.Max(s => Math.Max(s.Explosion, s.Points.Values.Select(p => p.Explosion ?? 0).DefaultIfEmpty(0).Max())) / 100;
        var full = Math.Max(Math.Min(area.Width - 2 * aroundX, area.Height - 2 * aroundY) / 2 * share, 4);
        var radius = full / (1 + explosion);
        var middle = new Point(area.X + area.Width / 2, area.Y + area.Height / 2);
        var hole = g.Kind == ChartKind.Doughnut ? radius * Math.Clamp(g.HoleSize, 1, 90) / 100 : 0;
        var thick = (radius - hole) / rings.Count;
        var labels = new List<Action>();

        for (var ring = 0; ring < rings.Count; ring++)
        {
            var s = rings[ring];
            double inner = hole + ring * thick, outer = inner + thick, total = Total(s), at = g.FirstAngle;
            var whole = WholePercents(s, total);
            for (var i = 0; i < s.Values.Count; i++)
            {
                var part = Math.Abs(s.Values.Number(i) ?? 0) / total;
                if (part <= 0) continue;
                double sweep = part * 360, mid = (at + sweep / 2) * Math.PI / 180;
                var pull = (s.Points.TryGetValue(i, out var own) && own.Explosion is { } e ? e : s.Explosion) / 100 * radius;
                var c = middle + new Vector(Math.Sin(mid), -Math.Cos(mid)) * (ring == rings.Count - 1 ? pull : 0);
                var slice = Slice(c, inner, outer, at, sweep);
                dc.DrawGeometry(Paint.Brush(PointFill(g, s, i, g.VaryColors, s.Values.Count), new Rect(c.X - outer, c.Y - outer, 2 * outer, 2 * outer)), PenOf(PointLine(s, i), slice.Bounds), slice);
                at += sweep;
                if (LabelOf(g, s, i, s.Values.Number(i), part, whole[i]) is not var (label, settings, moved)) continue;
                var way = new Vector(Math.Sin(mid), -Math.Cos(mid));
                labels.Add(() => PutLabel(label, settings, moved, c, way, inner, outer, sweep));
            }
        }
        foreach (var l in labels) l();

        // whole percentages are rounded so that together they give 100
        static double[] WholePercents(ChartSeries s, double total)
        {
            var exact = s.Values.Numbers.Select(v => Math.Abs(v ?? 0) / total * 100).ToArray();
            var whole = exact.Select(Math.Floor).ToArray();
            var left = (int)Math.Round(exact.Sum() - whole.Sum());
            foreach (var i in Enumerable.Range(0, exact.Length).OrderByDescending(i => exact[i] - whole[i]).Take(left)) whole[i]++;
            return [.. whole.Select(v => v / 100)];
        }

        static double Total(ChartSeries s) => s.Values.Numbers.Sum(v => Math.Abs(v ?? 0)) is > 0 and var t ? t : 1;

        void PutLabel(ChartLabel label, ChartLabels settings, ChartPlace? moved, Point c, Vector way, double inner, double outer, double sweep)
        {
            var position = settings.Position ?? "bestFit";
            // "best fit": inside when the slice is wide enough
            if (position == "bestFit") position = g.Kind == ChartKind.Doughnut ? "ctr" : label.Width < outer * 0.75 && 2 * Math.PI * outer * 0.75 * sweep / 360 > label.Height * 1.6 && label.Width < 2 * Math.PI * outer * 0.75 * Math.Min(sweep, 180) / 360 ? "inEnd" : "outEnd";
            Point p;
            switch (position)
            {
                case "outEnd":
                    p = c + way * (outer + 3);
                    p.X += way.X * label.Width / 2;
                    p.Y += way.Y * label.Height / 2;
                    break;
                case "inEnd":
                {
                    var reach = Math.Abs(way.X) * label.Width / 2 + Math.Abs(way.Y) * label.Height / 2;
                    p = c + way * Math.Max(outer - reach - 4.6, outer / 2);
                    break;
                }
                default: p = c + way * (inner > 0 ? (inner + outer) / 2 : outer * 0.55); break;
            }
            var automatic = p;
            p.X += (moved?.X ?? 0) * _w;
            p.Y += (moved?.Y ?? 0) * _h;
            if (settings.LeaderLines && moved is not null && (p - automatic).Length > label.Height * 1.5 && PenOf(_autoLine, default) is { } pen) dc.DrawLine(pen, c + way * outer, new Point(p.X - Math.Sign(p.X - c.X) * label.Width / 2, p.Y));
            DrawLabel(dc, label, settings, p.X - label.Width / 2, p.Y - label.Height / 2);
        }
    }

    /// <summary>A slice from an angle (degrees clockwise from the top) over a sweep.</summary>
    private static StreamGeometry Slice(Point c, double inner, double outer, double from, double sweep)
    {
        var g = new StreamGeometry();
        using (var ctx = g.Open())
        {
            if (sweep >= 359.999)
            {
                Circle(outer);
                if (inner > 0) Circle(inner);
            }
            else
            {
                Point a = On(outer, from), b = On(outer, from + sweep);
                ctx.BeginFigure(inner > 0 ? On(inner, from) : c, true, true);
                ctx.LineTo(a, true, true);
                ctx.ArcTo(b, new Size(outer, outer), 0, sweep > 180, SweepDirection.Clockwise, true, true);
                if (inner > 0)
                {
                    ctx.LineTo(On(inner, from + sweep), true, true);
                    ctx.ArcTo(On(inner, from), new Size(inner, inner), 0, sweep > 180, SweepDirection.Counterclockwise, true, true);
                }
            }

            void Circle(double r)
            {
                ctx.BeginFigure(new Point(c.X, c.Y - r), true, true);
                ctx.ArcTo(new Point(c.X, c.Y + r), new Size(r, r), 0, false, SweepDirection.Clockwise, true, true);
                ctx.ArcTo(new Point(c.X, c.Y - r), new Size(r, r), 0, false, SweepDirection.Clockwise, true, true);
            }
        }
        return g.Frozen();

        Point On(double r, double degrees)
        {
            var a = degrees * Math.PI / 180;
            return new Point(c.X + r * Math.Sin(a), c.Y - r * Math.Cos(a));
        }
    }

    // ───────────── radar ─────────────

    private void DrawRadar(DrawingContext dc, Rect free, ChartGroup g)
    {
        var area = _model.PlotPlace is { } place ? Place(place, free) : new Rect(free.X, free.Y, free.Width + EdgeRight - EdgeLeft, free.Height);
        ChartAxis? cat = _model.Axes.FirstOrDefault(a => a.Kind != ChartAxisKind.Value), val = _model.Axes.FirstOrDefault(a => a.Kind == ChartAxisKind.Value);
        var n = g.Series.Select(s => s.Values.Count).DefaultIfEmpty(0).Max();
        if (n < 1) return;
        var look = Look(cat?.TextLook, _text);
        var names = Enumerable.Range(0, n).Select(i => new ChartLabel(cat?.LabelPosition == "none" ? "" : CategoryText(g.Series[0], i), look, _w * 0.3)).ToList();
        double line = look.Face.LineHeight * look.Size, side = names.Max(l => l.Width) + 3;
        var radius = Math.Max(Math.Min(area.Width / 2 - side, (area.Height - 2 * line - 6) / 2), 6);
        var c = new Point(area.X + area.Width / 2, area.Y + area.Height / 2 + (n % 2 == 1 ? radius * (1 - Math.Cos(Math.PI / n)) / 2 : 0));

        var values = g.Series.SelectMany(s => s.Values.Numbers).Where(v => v is not null).Select(v => v!.Value).DefaultIfEmpty(0).ToList();
        var valueLook = Look(val?.TextLook, _text);
        var scale = AxisScale.Automatic(values.Min(), values.Max(), val?.Min, val?.Max, val?.Major, val?.Minor, Math.Max((int)(radius / (valueLook.Face.LineHeight * valueLook.Size * (_onSlide ? 1 : 1.1))), 1), null, 0);
        Point At(int i, double v)
        {
            double a = 2 * Math.PI * i / n, r = Math.Max(scale.Position(v), 0) * radius;
            return new Point(c.X + r * Math.Sin(a), c.Y - r * Math.Cos(a));
        }

        if (val?.MajorGrid is { } grid && PenOf(LineOr(grid.Child("c:spPr"), _autoLine), area) is { } gridPen)
            foreach (var v in scale.Steps().Skip(1)) dc.DrawGeometry(null, gridPen, Web(i => At(i, v)));
        if (val is not { Deleted: true } && PenOf(LineOr(val?.Shape, _autoLine), area) is { } axisPen)
            for (var i = 0; i < n; i++) dc.DrawLine(axisPen, c, At(i, scale.Max));

        foreach (var s in g.Series)
        {
            var web = Web(i => At(i, s.Values.Number(i) ?? scale.Min));
            if (g.Style == "filled") dc.DrawGeometry(Paint.Brush(PointFill(g, s, -1, false, 1), web.Bounds), PenOf(LineOr(s.Shape, LineLook.None), web.Bounds), web);
            else if (s.Values.Count == n && s.Values.Numbers.All(v => v is not null) || _model.BlanksAs == "zero") dc.DrawGeometry(null, PenOf(SeriesLine(s), web.Bounds), web);
            else
            {
                // empty cells break the line; it still closes when both ends have values
                Point? Spot(int i) => s.Values.Number(i % n) is { } v ? At(i % n, v) : null;
                dc.DrawGeometry(null, PenOf(SeriesLine(s), area), Curve([.. Enumerable.Range(0, n + 1).Select(Spot)], false, _ => true));
            }
            for (var i = 0; i < s.Values.Count; i++)
            {
                if (s.Values.Number(i) is not { } v) continue;
                if (g.Markers && MarkerOf(g, s, i) is { } m) DrawMarker(dc, m, At(i, v));
                if (LabelOf(g, s, i, v, 0) is var (label, settings, _)) DrawLabel(dc, label, settings, At(i, v).X - label.Width / 2, At(i, v).Y - label.Height - 3);
            }
        }
        if (val is { Deleted: false } && val.LabelPosition != "none")
            foreach (var v in scale.Steps())
            {
                var label = new ChartLabel(ValueText(val, v, false), valueLook);
                label.Draw(dc, c.X - label.Width - 9, At(0, v).Y - label.Height / 2);
            }
        for (var i = 0; i < n; i++)
        {
            var a = 2 * Math.PI * i / n;
            var p = new Point(c.X + (radius + 2.8) * Math.Sin(a), c.Y - (radius + 2.8) * Math.Cos(a));
            names[i].Draw(dc, p.X - names[i].Width / 2 + Math.Sin(a) * names[i].Width / 2, p.Y - names[i].Height / 2 - Math.Cos(a) * names[i].Height / 2);
        }

        StreamGeometry Web(Func<int, Point> at)
        {
            var w = new StreamGeometry();
            using (var ctx = w.Open())
            {
                ctx.BeginFigure(at(0), true, true);
                for (var i = 1; i < n; i++) ctx.LineTo(at(i), true, true);
            }
            return w.Frozen();
        }
    }
}
