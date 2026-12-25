using System.Globalization;
using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Charts;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Wpf.Charts;

/// <summary>Shows a number with an Excel format code; the sheet core has the full engine.</summary>
public delegate string NumberFormatter(double value, string formatCode);

/// <summary>
/// Lays a chart out and draws it the way Office does: title, legend and axes take their space, the plot gets the rest. Used once
/// per chart and size; the result is a frozen drawing.
/// </summary>
internal sealed partial class ChartRenderer
{
    // distances measured on charts printed by Office, in points
    private const double EdgeLeft = 6.5, EdgeTop = 5.5, EdgeRight = 10.7, EdgeBottom = 7;
    private const double TitleTop = 8, TitleGap = 6.5;

    /// <summary>The kinds of 2016 keep six points everywhere: at the edges, and between an axis and its labels. Measured on PowerPoint.</summary>
    private const double NewEdge = 6, NewTitleTop = 5, NewTitleGap = 5.1, NewLegendTop = 4.4, NewPlotGap = 10;

    private readonly ChartModel _model;
    private readonly Theme _theme;
    private readonly NumberFormatter? _format;
    private readonly DrawingLabels _labels;
    private readonly double _w, _h;
    private readonly TextLook _text;
    private readonly LineLook _autoLine;
    /// <summary>The thinnest line of the theme: axes, grids and frames without a width of their own; lines of series are three times as wide.</summary>
    private readonly double _thin;
    private readonly int _seriesCount;
    private readonly bool _onSlide;

    private ChartRenderer(ChartModel model, Size size, Theme theme, NumberFormatter? format, DrawingLabels labels, bool onSlide)
    {
        (_model, _theme, _format, _labels, _w, _h, _onSlide) = (model, theme, format, labels, size.Width, size.Height, onSlide);
        _text = Look(model.TextLook, new TextLook { Family = theme.MinorLatin, Size = 10, Fill = new SolidFill(theme.Color("tx1") ?? Rgba.Black) });
        _thin = theme.FormatScheme?.Child("a:lnStyleLst")?.Child("a:ln")?.Int("w") is > 0 and var w ? w / 12700.0 : 0.75;
        _autoLine = new LineLook(new SolidFill(model.Unstyled ? theme.Color("tx1") ?? Rgba.Black : ChartColors.Lines(theme)), _thin);
        _seriesCount = model.AllSeries.Select(s => s.Series.Index + 1).DefaultIfEmpty(1).Max();
    }

    /// <summary>The chart as a frozen drawing, (0, 0) = its top left corner, in points.</summary>
    public static DrawingGroup Render(ChartModel model, Size size, Theme theme, NumberFormatter? format, DrawingLabels labels, bool onSlide = false)
    {
        var group = new DrawingGroup();
        using (var dc = group.Open())
            if (size is { Width: > 2, Height: > 2 }) new ChartRenderer(model, size, theme, format, labels, onSlide).Draw(dc);
        return group.Frozen();
    }

    // ───────────── looks ─────────────

    /// <summary>The text look of a c:txPr over the one it inherits.</summary>
    private TextLook Look(XElem? txPr, TextLook under) => under.With(txPr?.Path("a:p", "a:pPr", "a:defRPr"), _theme);

    private Fill FillOr(XElem? spPr, Fill automatic) => ShapeLook.FillOf(spPr, _theme) ?? automatic;

    private LineLook LineOr(XElem? spPr, LineLook automatic) => spPr?.Child("a:ln") is { } ln ? ShapeLook.ReadLine(ln, _theme, null, automatic) : automatic;

    private string Number(double v, string? code)
    {
        code = string.IsNullOrEmpty(code) ? "General" : code;
        try
        {
            return _format is not null ? _format(v, code) : SimpleNumberFormat.Format(v, code, null, _model.Date1904);
        }
        catch (FormatException)
        {
            return SimpleNumberFormat.General(v, CultureInfo.CurrentCulture);
        }
    }

    // the kinds of 2016 round the width of lines down
    private Pen? PenOf(LineLook line, Rect bounds) => Paint.Pen(_onSlide ? Paint.EndsInDashes(_model.IsNew ? line with { Width = line.Width * 0.98 } : line) : line, bounds);

    private static void Box(DrawingContext dc, Rect r, Fill fill, LineLook line, double radius = 0)
    {
        if (r.Width <= 0 || r.Height <= 0) return;
        dc.DrawRoundedRectangle(Paint.Brush(fill, r), Paint.Pen(line, r), r, radius, radius);
    }

    /// <summary>A title: typed text with its own looks, or plain words.</summary>
    private ChartLabel Words(ChartText text, string plain, TextLook look, double maxWidth) =>
        text.Rich is null ? new ChartLabel(plain, look, maxWidth) : new ChartLabel(new DrawingTextLayout(_theme).Build(text.Rich, maxWidth, look, "ctr"));

    // ───────────── the whole chart ─────────────

    private void Draw(DrawingContext dc)
    {
        var frame = LineOr(_model.Shape, _onSlide ? LineLook.None : new LineLook(new SolidFill(ChartColors.Lines(_theme)), _thin));
        var half = Paint.Reach(frame);
        Box(dc, new Rect(half, half, Math.Max(_w - 2 * half, 1), Math.Max(_h - 2 * half, 1)), FillOr(_model.Shape, _onSlide ? Fill.None : new SolidFill(_theme.Color("bg1") ?? Rgba.White)), frame, _model.RoundedCorners ? Math.Min(_w, _h) * 0.05 : 0);
        if (!_model.AllSeries.Any()) return;

        var free = _model.IsNew ? new Rect(NewEdge, NewEdge, Math.Max(_w - 2 * NewEdge - 0.75, 1), Math.Max(_h - 2 * NewEdge, 1)) : new Rect(EdgeLeft, EdgeTop, Math.Max(_w - EdgeLeft - EdgeRight, 1), Math.Max(_h - EdgeTop - EdgeBottom, 1));
        if (Title() is var (label, text))
        {
            var at = text.Place is { X: { } px, Y: { } py } ? new Point(px * _w, py * _h) : new Point((_w - label.Width) / 2, _model.IsNew ? NewTitleTop : TitleTop);
            Box(dc, new Rect(at.X - 2, at.Y - 1, label.Width + 4, label.Height + 2), FillOr(text.Shape, Fill.None), LineOr(text.Shape, LineLook.None));
            label.Draw(dc, at.X, at.Y);
            if (!text.Overlay)
            {
                var below = _model.IsNew ? NewTitleTop + label.Height + NewTitleGap : TitleTop + label.Height + TitleGap;
                free = new Rect(free.X, below, free.Width, Math.Max(free.Bottom - below, 1));
            }
        }

        var legend = _model.Legend is { } l ? new Legend(this, l, free) : null;
        if (legend is not null && !_model.Legend!.Overlay) free = legend.Rest;
        DrawPlot(dc, free);
        legend?.Draw(dc);
    }

    private (ChartLabel Label, ChartText Text)? Title()
    {
        var only = _model.AllSeries.Take(2).ToList() is [var one] ? one.Series.Name : null;
        // a chart of a single series is named after it unless the title was deleted
        var text = _model.Title ?? (_model.AutoTitleDeleted || only is null ? null : new ChartText());
        if (text is null) return null;
        // without a look of its own a title is 1.8 times the text and bold (the older charts); new ones say what they want
        var look = Look(text.TextLook, _text with { Size = _text.Size * 1.8, Bold = true });
        // typed words without any formatting around them are not even bold, and not in the theme's font
        if (text.Rich is { } rich && rich.Descendant("a:defRPr") is null) look = look with { Bold = false, Family = "Arial" };
        return (Words(text, text.Plain ?? only ?? _labels.ChartTitle, look, _w * 0.8), text);
    }

    private Rect Place(ChartPlace place, Rect automatic) => new(
        place.X is { } x ? x * _w : automatic.X, place.Y is { } y ? y * _h : automatic.Y, Math.Max(place.Width is { } w ? w * _w : automatic.Width, 1), Math.Max(place.Height is { } h ? h * _h : automatic.Height, 1));

    private void DrawPlot(DrawingContext dc, Rect free)
    {
        var round = _model.Groups.Where(g => g.Kind is ChartKind.Pie or ChartKind.Doughnut).ToList();
        if (round.Count > 0) DrawRound(dc, free, round[0]);
        else if (_model.Groups.FirstOrDefault(g => g.Kind == ChartKind.Radar) is { } radar) DrawRadar(dc, free, radar);
        else if (_model.Groups.All(g => g.Kind == ChartKind.Surface)) Paint.Placeholder(dc, free, _labels.Chart);
        else DrawCartesian(dc, free);
    }

    // ───────────── colors of series and points ─────────────

    private Rgba AutoColor(int index, int count) => ChartColors.Series(_theme, _model.Style, index, count);

    /// <summary>The fill of a bar, slice, area or bubble; <paramref name="point"/> -1 = the series as a whole.</summary>
    private Fill PointFill(ChartGroup g, ChartSeries s, int point, bool vary, int points)
    {
        var own = s.Points.TryGetValue(point, out var p) ? ShapeLook.FillOf(p.Shape, _theme) : null;
        if (own is not null) return own;
        var fill = FillOr(s.Shape, new SolidFill(vary ? AutoColor(Math.Max(point, 0), points) : AutoColor(s.Index, _seriesCount)));
        return Inverted(s, point) && fill is SolidFill ? new SolidFill(_theme.Color("bg1") ?? Rgba.White) : fill;
    }

    /// <summary>"Invert if negative": columns below zero turn white, with a thin outline.</summary>
    private static bool Inverted(ChartSeries s, int point) => s.InvertIfNegative && s.Values.Number(point) < 0;

    private LineLook PointLine(ChartSeries s, int point) =>
        LineOr(s.Points.TryGetValue(point, out var p) && p.Shape?.Child("a:ln") is not null ? p.Shape : s.Shape, Inverted(s, point) ? new LineLook(new SolidFill(_theme.Color("tx1") ?? Rgba.Black), 0.75) { Join = LineJoin.Miter } : LineLook.None);

    /// <param name="varied">The point has its own automatic color: 0 = no, else the number of points.</param>
    private LineLook SeriesLine(ChartSeries s, int point = -1, int varied = 0)
    {
        var line = LineOr(s.Shape, new LineLook(new SolidFill(varied > 0 && point >= 0 ? AutoColor(point, varied) : AutoColor(s.Index, _seriesCount)), 3 * _thin) { Cap = LineCap.Round });
        return point >= 0 && s.Points.TryGetValue(point, out var p) ? LineOr(p.Shape, line) : line;
    }

    /// <summary>The line through the points of a series; scatter and stock charts may have none.</summary>
    private LineLook LineOf(ChartGroup g, ChartSeries s) =>
        s.Shape?.Child("a:ln") is null && (g.Kind == ChartKind.Stock || (g.Kind == ChartKind.Scatter && g.Style is "marker" or "none")) ? LineLook.None : SeriesLine(s);

    /// <summary>Every point has its own color: slices, and charts of one series that ask for it.</summary>
    private static bool Varies(ChartGroup g) => g.VaryColors && (g.Kind is ChartKind.Pie or ChartKind.Doughnut || (g.Series.Count == 1 && g.Kind is ChartKind.Column or ChartKind.Bar or ChartKind.Bubble or ChartKind.Line));

    private string NameOf(ChartSeries s) => s.Name ?? string.Format(CultureInfo.CurrentCulture, _labels.Series, s.Index + 1);

    private LineLook TrendLook(ChartSeries s, ChartTrendline t) => LineOr(t.Shape, new LineLook(new SolidFill(_theme.Color("tx1") ?? Rgba.Black), _thin));

    // ───────────── markers ─────────────

    /// <summary>The marker of a series or point, null without one.</summary>
    private (string Symbol, double Size, Fill Fill, LineLook Line)? MarkerOf(ChartGroup g, ChartSeries s, int point = -1)
    {
        if (!g.Markers || (g.Kind == ChartKind.Scatter && g.Style is "line" or "smooth" && s.Marker is null)) return null;
        var m = point >= 0 && s.Points.TryGetValue(point, out var p) && p.Marker is not null ? p.Marker : s.Marker;
        var varied = point >= 0 && Varies(g) && g.Kind == ChartKind.Line;
        var symbol = m?.Symbol ?? ChartColors.Symbol(varied ? point : s.Index);
        if (symbol == "none") return null;
        var color = new SolidFill(varied ? AutoColor(point, s.Values.Count) : AutoColor(s.Index, _seriesCount));
        return (symbol, m?.Size ?? 2.9 + 6 * _thin, FillOr(m?.Shape, color), LineOr(m?.Shape, new LineLook(color, _thin)));
    }

    private static void DrawMarker(DrawingContext dc, (string Symbol, double Size, Fill Fill, LineLook Line) m, Point p)
    {
        var r = m.Size / 2;
        var box = new Rect(p.X - r, p.Y - r, m.Size, m.Size);
        Brush? fill = Paint.Brush(m.Fill, box);
        Pen? pen = Paint.Pen(m.Line, box);
        switch (m.Symbol)
        {
            case "square": dc.DrawRectangle(fill, pen, box); break;
            case "diamond": Polygon(new Point(p.X, p.Y - r), new Point(p.X + r, p.Y), new Point(p.X, p.Y + r), new Point(p.X - r, p.Y)); break;
            case "triangle": Polygon(new Point(p.X, p.Y - r), new Point(p.X + r, p.Y + r), new Point(p.X - r, p.Y + r)); break;
            case "x": Lines((-1, -1, 1, 1), (-1, 1, 1, -1)); break;
            case "star": Lines((-1, -1, 1, 1), (-1, 1, 1, -1), (0, -1, 0, 1)); break;
            case "plus": Lines((0, -1, 0, 1), (-1, 0, 1, 0)); break;
            case "dash": dc.DrawRectangle(fill, pen, new Rect(p.X - r, p.Y - r / 4, m.Size, r / 2)); break;
            case "dot": dc.DrawRectangle(fill, pen, new Rect(p.X, p.Y - r / 4, r, r / 2)); break;
            default: dc.DrawEllipse(fill, pen, p, r, r); break;
        }

        void Polygon(params ReadOnlySpan<Point> pts)
        {
            var g = new StreamGeometry();
            using (var c = g.Open())
            {
                c.BeginFigure(pts[0], true, true);
                foreach (var q in pts[1..]) c.LineTo(q, true, true);
            }
            dc.DrawGeometry(fill, pen, g.Frozen());
        }

        void Lines(params ReadOnlySpan<(double X1, double Y1, double X2, double Y2)> lines)
        {
            var stroke = pen ?? new Pen(fill, 0.75).Frozen();
            foreach (var (x1, y1, x2, y2) in lines) dc.DrawLine(stroke, new Point(p.X + x1 * r, p.Y + y1 * r), new Point(p.X + x2 * r, p.Y + y2 * r));
        }
    }

    // ───────────── legend ─────────────

    /// <summary>The list of series (or slices) with their colors.</summary>
    private sealed class Legend
    {
        private const double Pad = 5, PlotGap = 11, BottomGap = 2;

        private readonly record struct Entry(ChartLabel Label, Action<DrawingContext, Rect> Key);

        private readonly ChartRenderer _r;
        private readonly ChartLegend _model;
        private readonly List<Entry> _entries = [];
        private readonly double _key, _keyGap, _side, _row, _column, _entryGap;
        /// <summary>0 = all entries in one row, each as wide as it is.</summary>
        private readonly int _columns;
        private readonly Rect _box;

        /// <summary>What is left for the plot.</summary>
        public Rect Rest { get; }

        private bool Beside => _model.Position is "r" or "l" or "tr";

        public Legend(ChartRenderer r, ChartLegend model, Rect free)
        {
            (_r, _model, Rest) = (r, model, free);
            var look = r.Look(model.TextLook, r._text);
            var lines = Collect(look);
            if (_entries.Count == 0) return;

            _side = look.Size * 0.57;
            (_key, _keyGap, _entryGap) = lines ? (look.Size * 2.14, 1.5, 11.3) : (_side, 2.5, r._model.Groups[0].Kind switch { ChartKind.Pie or ChartKind.Doughnut => 6.4, ChartKind.Scatter or ChartKind.Bubble => 4.6, _ => 8.6 });
            _row = _entries.Max(e => e.Label.Height);
            _column = _entries.Max(e => e.Label.Width) + _key + _keyGap;
            double w, h;
            if (Beside)
            {
                _columns = 1;
                _row += look.Size * (r._model.IsNew ? 0.33 : 0.63);
                (w, h) = (Math.Min(_column + Pad, free.Width * 0.5), _entries.Count * _row + Pad);
            }
            else
            {
                // one row when everything fits, else columns of equal width
                var total = _entries.Sum(e => e.Label.Width + _key + _keyGap) + (_entries.Count - 1) * _entryGap;
                _columns = total <= free.Width ? 0 : Math.Max(1, (int)((free.Width + _entryGap) / (_column + _entryGap)));
                var rows = _columns == 0 ? 1 : (_entries.Count + _columns - 1) / _columns;
                (w, h) = (_columns == 0 ? total : _columns * (_column + _entryGap) - _entryGap, rows * _row);
            }
            var auto = model.Position switch
            {
                "l" => new Rect(free.X, free.Y + (free.Height - h) / 2, w, h),
                "tr" => new Rect(free.Right - w, free.Y, w, h),
                "t" => new Rect((r._w - w) / 2 + 1.5, free.Y + (r._model.IsNew ? NewLegendTop : 0), w, h),
                "b" => new Rect((r._w - w) / 2 + 1.5, free.Bottom - h - (r._model.IsNew ? 4.4 : BottomGap), w, h),
                _ => new Rect(free.Right - w - (r._model.IsNew ? 4.5 : 0), free.Y + (free.Height - h) / 2, w, h),
            };
            _box = model.Place is { } place ? r.Place(place, auto) : auto;
            if (Beside && model.Place is not null) _row = Math.Min(_row, _box.Height / _entries.Count);
            Rest = model.Position switch
            {
                "l" => new Rect(auto.Right + PlotGap, free.Y, Math.Max(free.Right - auto.Right - PlotGap, 1), free.Height),
                "t" => r._model.IsNew ? new Rect(free.X, auto.Bottom + NewPlotGap, free.Width, Math.Max(free.Bottom - auto.Bottom - NewPlotGap, 1)) : new Rect(free.X, auto.Bottom + PlotGap, free.Width, Math.Max(free.Bottom - auto.Bottom - PlotGap, 1)),
                "b" => new Rect(free.X, free.Y, free.Width, Math.Max(auto.Y - PlotGap + 2 - free.Y, 1)),
                _ => new Rect(free.X, free.Y, Math.Max(auto.X - PlotGap - free.X, 1), free.Height),
            };
        }

        /// <summary>Fills the list; true when some entries are lines (their keys are longer).</summary>
        private bool Collect(TextLook look)
        {
            var lines = false;
            var index = 0;
            foreach (var g in _r._model.Groups)
            {
                if (Varies(g) && g.Kind != ChartKind.Line)
                {
                    var s = g.Series.FirstOrDefault();
                    for (var i = 0; s is not null && i < s.Values.Count; i++, index++)
                    {
                        if (_model.Hidden.Contains(index)) continue;
                        Fill fill = _r.PointFill(g, s, i, true, s.Values.Count);
                        var line = _r.PointLine(s, i);
                        Add(_r.CategoryText(s, i), (dc, k) => Square(dc, k, fill, line));
                    }
                    continue;
                }
                // the list follows the picture from the top: stacked columns when it stands beside them, side-by-side bars always
                var fromTop = (Beside && g.Kind == ChartKind.Column && g.Grouping != ChartGrouping.Clustered) || (g.Kind == ChartKind.Bar && g.Grouping == ChartGrouping.Clustered);
                for (var n = 0; n < g.Series.Count; n++)
                {
                    var at = fromTop ? g.Series.Count - 1 - n : n;
                    var s = g.Series[at];
                    if (_model.Hidden.Contains(index + at)) continue;
                    if (g.Kind is ChartKind.Line or ChartKind.Scatter or ChartKind.Stock || (g.Kind == ChartKind.Radar && g.Style != "filled"))
                    {
                        var line = _r.LineOf(g, s);
                        lines |= line.Visible;
                        var marker = _r.MarkerOf(g, s);
                        Add(_r.NameOf(s), (dc, k) =>
                        {
                            Stroke(dc, k, line);
                            if (marker is { } m) DrawMarker(dc, m with { Size = Math.Min(m.Size, 6) }, new Point(k.Left + k.Width / 2, k.Top + k.Height / 2));
                        });
                    }
                    else
                    {
                        Fill fill = _r.PointFill(g, s, -1, false, 1);
                        var line = _r.LineOr(s.Shape, LineLook.None);
                        if (g.Kind == ChartKind.Bubble) Add(_r.NameOf(s), (dc, k) => dc.DrawEllipse(Paint.Brush(fill, k), Paint.Pen(line, k), new Point(k.X + k.Width / 2, k.Y + k.Height / 2), _side / 2, _side / 2));
                        else Add(_r.NameOf(s), (dc, k) => Square(dc, k, fill, line));
                    }
                }
                index += g.Series.Count;
            }
            foreach (var (_, s) in _r._model.AllSeries)
                foreach (var t in s.Trendlines)
                {
                    if (_model.Hidden.Contains(index++)) continue;
                    lines = true;
                    var line = _r.TrendLook(s, t);
                    Add(t.Name ?? string.Format(CultureInfo.CurrentCulture, _r._labels.TrendName(t.Type), _r.NameOf(s), t.Period), (dc, k) => Stroke(dc, k, line));
                }
            return lines;

            void Add(string text, Action<DrawingContext, Rect> key) => _entries.Add(new Entry(new ChartLabel(text, look), key));
        }

        private void Stroke(DrawingContext dc, Rect k, LineLook line)
        {
            if (_r.PenOf(line, k) is { } pen) dc.DrawLine(pen, new Point(k.Left, k.Top + k.Height / 2), new Point(k.Right, k.Top + k.Height / 2));
        }

        private void Square(DrawingContext dc, Rect k, Fill fill, LineLook line)
        {
            // next to lines the key of a column is as wide as theirs
            var q = new Rect(k.X, k.Y + (k.Height - Math.Min(_side, k.Height)) / 2, k.Width, Math.Min(_side, k.Height));
            dc.DrawRectangle(Paint.Brush(fill, q), Paint.Pen(line with { Width = Math.Min(line.Width, _side / 3) }, q), q);
        }

        public void Draw(DrawingContext dc)
        {
            if (_entries.Count == 0) return;
            Box(dc, _box, _r.FillOr(_model.Shape, Fill.None), _r.LineOr(_model.Shape, LineLook.None));
            double left = _box.X + (Beside ? Pad : 0), x = left, y = _box.Y + (Beside ? Math.Max((_box.Height - _entries.Count * _row) / 2, 0) : 0);
            for (var i = 0; i < _entries.Count; i++)
            {
                var e = _entries[i];
                if (_columns > 0 && i > 0 && i % _columns == 0)
                {
                    x = left;
                    y += _row;
                }
                var keyHeight = Math.Min(_key, _row);
                e.Key(dc, new Rect(x, y + (_row - keyHeight) / 2, _key, keyHeight));
                e.Label.Draw(dc, x + _key + _keyGap, y + (_row - e.Label.Height) / 2);
                x += (_columns == 0 ? e.Label.Width + _key + _keyGap : _column) + _entryGap;
            }
        }
    }
}
