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
    /// <summary>Groups on the same pair of axes, with the scales computed for them.</summary>
    private sealed class Frame
    {
        public required ChartAxis? Cat { get; init; }
        public required ChartAxis? Val { get; init; }
        public required List<ChartGroup> Groups { get; init; }
        /// <summary>Horizontal bars: categories go up, values to the right.</summary>
        public bool Sideways { get; init; }
        /// <summary>Scatter and bubble charts: both axes are value axes.</summary>
        public bool Numeric { get; init; }
        /// <summary>Points sit in the middle of their slot, not on its edge.</summary>
        public bool Between { get; init; }
        public int Slots { get; set; } = 1;
        /// <summary>The slot of every point on a date axis; null = one after another.</summary>
        public int[]? SlotOf { get; set; }
        public (string Unit, int First) Dates { get; set; }
        public AxisScale Y { get; set; } = new(0, 1, 0.2, 0.04);
        public AxisScale X { get; set; } = new(0, 1, 0.2, 0.04);
        public Rect Plot { get; set; }
        /// <summary>What turned or many-lined labels take more than a single line would. Office chooses the steps of the values before it knows.</summary>
        public double ExtraDepth { get; set; }

        public ChartSeries? Source => Groups.SelectMany(g => g.Series).FirstOrDefault(s => s.Categories is not null) ?? Groups.SelectMany(g => g.Series).FirstOrDefault();

        /// <summary>Where a slot's point lies along the category axis, 0…1 from its low end.</summary>
        public double Along(double slot)
        {
            var f = Between ? (slot + 0.5) / Slots : Slots > 1 ? slot / (Slots - 1) : 0.5;
            return Cat?.Reversed == true ? 1 - f : f;
        }

        public double AlongPoint(int i) => Along(SlotOf is null ? i : i < SlotOf.Length ? SlotOf[i] : 0);

        public double AlongX(double x) => Cat?.Reversed == true ? 1 - X.Position(x) : X.Position(x);

        public double Up(double v) => Val?.Reversed == true ? 1 - Y.Position(v) : Y.Position(v);

        /// <summary>A place in the plot from the fractions along the category and the value axis.</summary>
        public Point At(double along, double up) => Sideways ? new Point(Plot.Left + up * Plot.Width, Plot.Bottom - along * Plot.Height) : new Point(Plot.Left + along * Plot.Width, Plot.Bottom - up * Plot.Height);

        /// <summary>The value the category axis stands on: columns grow from it.</summary>
        public double Base
        {
            get
            {
                var zero = Y.LogBase is null ? Math.Clamp(0, Y.Min, Y.Max) : Y.Min;
                return Cat is null ? zero : Cat.CrossesAt is { } at ? Math.Clamp(at, Y.Min, Y.Max) : Cat.Crosses switch { "min" => Y.Min, "max" => Y.Max, _ => zero };
            }
        }
    }

    /// <summary>An axis measured for the current size of the plot.</summary>
    private sealed class AxisView
    {
        public required ChartAxis Axis { get; init; }
        public required bool Horizontal { get; init; }
        /// <summary>Labels and their places along the axis, 0…1 from its low end on the page (left, bottom).</summary>
        public List<(double At, ChartLabel Label)> Labels { get; } = [];
        public List<double> Marks { get; set; } = [];
        public List<double> MinorMarks { get; set; } = [];
        /// <summary>Outer rows of a category axis with several levels: text over a span of slots.</summary>
        public List<List<(double From, double To, ChartLabel Label)>> Levels { get; } = [];
        public double Angle { get; set; }
        /// <summary>Where the axis line crosses the plot, 0…1 from the low side of the other direction.</summary>
        public double Cross { get; set; }
        public double LabelAt { get; set; }
        /// <summary>Labels stand on the high side (top, right) of their line.</summary>
        public bool High { get; set; }
        public double Depth { get; set; }
        public ChartLabel? Title { get; set; }
        public double TitleAngle { get; set; }
        public double TitleDepth => Title is null ? 0 : (Horizontal ? Title.Turned(TitleAngle).Height : Title.Turned(TitleAngle).Width) + (IsNew ? NewEdge : TitleInside + TitleOutside);
        public bool IsNew { get; init; }
        /// <summary>How far the outermost labels reach over the ends of the plot.</summary>
        public double OverStart { get; set; }
        public double OverEnd { get; set; }
    }

    private const double TickLength = 3.5, TitleInside = 3.2, TitleOutside = 5.6, TopRoom = 5.75;

    /// <summary>Office keeps the steps of a horizontal value axis at least 0.45 inch apart.</summary>
    private const double WidestSteps = 32.4;

    /// <summary>From an axis line to its labels.</summary>
    private double GapOf(AxisView v)
    {
        var ticks = v.Axis.MajorTicks is "out" or "cross";
        if (_model.IsNew) return v.Horizontal ? NewEdge - 0.4 : NewEdge;
        if (!_onSlide) return ticks ? TickLength + (v.Horizontal ? 3 : 6) * OffsetOf(v.Axis) : (v.Horizontal ? 6 : 8.1) * OffsetOf(v.Axis);
        // measured at 10, 12 and 18 points
        var size = Look(v.Axis.TextLook, _text).Size;
        return ticks ? TickLength + (v.Horizontal ? 3 : 6) * size / 9 * OffsetOf(v.Axis) : (v.Horizontal ? 0.62 * size + 0.5 : 0.94 * size - 0.4) * OffsetOf(v.Axis);
    }

    private static double OffsetOf(ChartAxis a) => a.Kind == ChartAxisKind.Value ? 1 : a.LabelOffset / 100;

    private void DrawCartesian(DrawingContext dc, Rect free)
    {
        var frames = Frames();
        if (frames.Count == 0) return;
        var outer = _model.PlotPlace is { Inner: false } op ? Place(op, free) : free;
        Rect? fixedInner = _model.PlotPlace is { Inner: true } ip ? Place(ip, free) : null;
        var inner = fixedInner ?? new Rect(outer.X + 24, outer.Y + 6, Math.Max(outer.Width - 34, 8), Math.Max(outer.Height - 24, 8));
        List<AxisView> views = [];
        // scales depend on the room for labels, the room on the labels: settled after a few rounds
        for (var round = 0; round < 3; round++)
        {
            views = [];
            foreach (var f in frames)
            {
                f.Plot = inner;
                Scale(f, inner);
                if (Measure(f, true, inner) is { } c)
                {
                    views.Add(c);
                    var one = Look(c.Axis.TextLook, _text);
                    f.ExtraDepth = c.Horizontal && c.Labels.Count > 0 && c.LabelAt == 0 ? Math.Max(c.Depth - GapOf(c) - one.Face.LineHeight * one.Size, 0) : 0;
                }
                if (Measure(f, false, inner) is { } v) views.Add(v);
            }
            if (fixedInner is not null) break;
            double left = 0, right = 0, top = !_model.IsNew ? TopRoom : views.Exists(static v => v.Axis.Kind == ChartAxisKind.Value) ? NewEdge : 0, bottom = 0, over = _model.PlotPlace is { Inner: false } ? 0 : 1;
            foreach (var v in views)
            {
                var room = v.Horizontal ? inner.Height : inner.Width;
                var need = Math.Max(v.Depth - (v.High ? 1 - v.LabelAt : v.LabelAt) * room, 0) + v.TitleDepth * over;
                if (v.Horizontal) { if (v.High) top += need; else bottom += need; }
                // numbers on the right stand as close to the edge as those on the left
                else if (v.High) right += _onSlide && need > 0 && right == 0 ? Math.Max(need - (EdgeRight - EdgeLeft) + 0.5, 0) : need;
                else left += need;
            }
            foreach (var v in views)
                if (v.Horizontal)
                {
                    // PowerPoint keeps names that reach over the plot as far from the left edge as from the right one
                    left = Math.Max(left, v.OverStart > 0 && _onSlide && !_model.IsNew ? v.OverStart + EdgeRight - EdgeLeft : v.OverStart);
                    right = Math.Max(right, v.OverEnd);
                }
                else
                {
                    bottom = Math.Max(bottom, v.OverStart);
                    if (!_model.IsNew) top = Math.Max(top, v.OverEnd);
                }
            inner = new Rect(outer.X + left, outer.Y + top, Math.Max(outer.Width - left - right, 4), Math.Max(outer.Height - top - bottom, 4));
        }
        foreach (var f in frames) f.Plot = inner;

        Box(dc, inner, FillOr(_model.PlotShape, Fill.None), LineLook.None);
        foreach (var f in frames) DrawGrid(dc, f, views);
        dc.PushClip(new RectangleGeometry(Rect.Inflate(inner, 0.5, 0.5)).Frozen());
        foreach (var f in frames) foreach (var g in f.Groups.Where(g => g.Kind == ChartKind.Area)) DrawAreas(dc, f, g);
        foreach (var f in frames) foreach (var g in f.Groups.Where(g => g.Kind is ChartKind.Column or ChartKind.Bar)) DrawBars(dc, f, g);
        foreach (var f in frames) foreach (var g in f.Groups.Where(g => g.Kind == ChartKind.Bubble)) DrawBubbles(dc, f, g);
        dc.Pop();
        Box(dc, inner, Fill.None, LineOr(_model.PlotShape, LineLook.None));
        foreach (var v in views) DrawAxis(dc, v, inner, free);
        foreach (var f in frames) foreach (var g in f.Groups.Where(g => g.Kind is ChartKind.Line or ChartKind.Stock or ChartKind.Scatter)) DrawLines(dc, f, g);
        foreach (var f in frames) DrawTrends(dc, f);
        foreach (var f in frames) foreach (var g in f.Groups) DrawLabels(dc, f, g);
    }

    private List<Frame> Frames()
    {
        var list = new List<Frame>();
        foreach (var pair in _model.Groups.Where(g => g.Kind != ChartKind.Surface && g.Series.Count > 0).GroupBy(g => string.Join('|', g.AxisIds.Order(StringComparer.Ordinal))))
        {
            var groups = pair.ToList();
            var ids = groups[0].AxisIds;
            ChartAxis? a = Find(ids.ElementAtOrDefault(0)), b = Find(ids.ElementAtOrDefault(1));
            if (a?.Kind == ChartAxisKind.Value && b is not null && b.Kind != ChartAxisKind.Value) (a, b) = (b, a);
            var numeric = groups[0].Kind is ChartKind.Scatter or ChartKind.Bubble;
            list.Add(new Frame
            {
                Cat = a, Val = b, Groups = groups, Numeric = numeric, Sideways = groups.Any(g => g.Kind == ChartKind.Bar),
                Between = b?.Between != false || groups.Any(g => g.Kind is ChartKind.Column or ChartKind.Bar or ChartKind.Stock),
            });
        }
        return list;

        ChartAxis? Find(string? id) => _model.Axes.FirstOrDefault(x => x.Id == id);
    }

    // ───────────── scales ─────────────

    private void Scale(Frame f, Rect plot)
    {
        double low = double.PositiveInfinity, high = double.NegativeInfinity;
        void Take(double? v)
        {
            if (v is not { } x || !double.IsFinite(x)) return;
            low = Math.Min(low, x);
            high = Math.Max(high, x);
        }
        var percent = false;
        foreach (var g in f.Groups)
        {
            if (g.Grouping == ChartGrouping.Clustered || f.Numeric)
                foreach (var s in g.Series)
                {
                    if (s.Bases is not { } bases)
                        foreach (var v in s.Values.Numbers) Take(v);
                    else
                        for (var i = 0; i < Math.Min(s.Values.Count, bases.Count); i++)
                            if (s.Values.Number(i) is { } v) { Take(bases[i]); Take(bases[i] + v); }
                    foreach (var e in s.ErrorBars.Where(e => e.Vertical))
                        for (var i = 0; i < s.Values.Count; i++)
                            if (s.Values.Number(i) is { } v && ErrorRange(e, s, i, v) is var (minus, plus)) { Take(v - minus); Take(v + plus); }
                }
            else
            {
                percent |= g.Grouping == ChartGrouping.PercentStacked;
                foreach (var (_, _, from, to) in Stacked(g)) { Take(from); Take(to); }
            }
        }
        var valueLook = Look(f.Val?.TextLook, _text);
        var size = valueLook.Face.LineHeight * valueLook.Size * 1.06;
        var length = f.Sideways ? plot.Width : plot.Height + f.ExtraDepth;
        if (percent) (low, high) = (Math.Min(low, 0), Math.Max(high, 0));
        var headroom = f.Groups.Any(g => g.Kind == ChartKind.Bubble) ? 0.15 : 0.05;
        f.Y = Fit(f.Val, low, high, length, f.Sideways, size, percent, headroom);
        if (f.Numeric)
        {
            (low, high) = (double.PositiveInfinity, double.NegativeInfinity);
            foreach (var s in f.Groups.SelectMany(g => g.Series))
                for (var i = 0; i < s.Values.Count; i++) Take(XOf(s, i));
            f.X = Fit(f.Cat, low, high, plot.Width, true, size, false, headroom);
            return;
        }
        Slots(f);
    }

    /// <summary>The automatic scale with as many steps as there is room for labels.</summary>
    private AxisScale Fit(ChartAxis? axis, double low, double high, double length, bool horizontal, double size, bool percent, double headroom = 0.05)
    {
        // never more than ten steps, and no closer than the labels need
        var steps = horizontal ? 10 : Math.Clamp((int)(length / size), 1, 10);
        double? max = axis?.Max ?? (percent && high >= 1 - 1e-9 ? 1 : null), min = axis?.Min ?? (percent && low <= -1 + 1e-9 ? -1 : null);
        var scale = AxisScale.Automatic(low, high, min, max, axis?.Major, axis?.Minor, steps, axis?.LogBase, headroom, _onSlide);
        if (!horizontal || axis?.Major is not null || axis is null || axis.LogBase is not null) return scale;
        // across the page there is a least distance, more for wide labels
        var look = Look(axis.TextLook, _text);
        for (; steps > 1; steps--)
        {
            scale = AxisScale.Automatic(low, high, min, max, null, axis.Minor, steps, null, headroom, _onSlide);
            var widest = scale.Steps().Select(v => TextLine.Measure(ValueText(axis, v, percent), look.Face, look.Size)).DefaultIfEmpty(0).Max();
            if (length / ((scale.Max - scale.Min) / scale.Major) >= Math.Max(WidestSteps, widest + 8)) break;
        }
        return scale;
    }

    private string ValueText(ChartAxis axis, double v, bool percent)
    {
        var code = axis.FormatFromSource ? percent ? "0%" : SourceFormat(axis) ?? axis.Format : axis.Format;
        return Number(v / axis.DisplayUnit, code);
    }

    /// <summary>The number format of the cells the first series on an axis reads.</summary>
    private string? SourceFormat(ChartAxis axis)
    {
        var g = _model.Groups.FirstOrDefault(g => g.AxisIds.Contains(axis.Id));
        var s = g?.Series.FirstOrDefault();
        return g?.Kind is ChartKind.Scatter or ChartKind.Bubble && g.AxisIds.Count > 0 && g.AxisIds[0] == axis.Id ? s?.Categories?.Format : s?.Values.Format;
    }

    /// <summary>Fills the slots of a category axis: one per point, or one per day, month or year.</summary>
    private void Slots(Frame f)
    {
        f.Slots = Math.Max(1, f.Groups.SelectMany(g => g.Series).Select(s => Math.Max(s.Values.Count, s.Categories?.Count ?? 0)).DefaultIfEmpty(1).Max());
        f.SlotOf = null;
        if (f.Source?.Categories is not { IsNumeric: true } dates || dates.Numbers.All(n => n is null)) return;
        if (f.Cat?.Kind != ChartAxisKind.Date && !(f.Cat is { Kind: ChartAxisKind.Category, Automatic: true } && dates.Format is { } code && SimpleNumberFormat.IsDate(code))) return;
        var days = dates.Numbers.Select(n => (int)Math.Clamp(n ?? 0, 0, 2958465)).ToArray();
        var known = dates.Numbers.Where(n => n is not null).Select(n => (int)n!.Value).Distinct().Order().ToArray();
        var closest = known.Length > 1 ? known.Zip(known.Skip(1), (a, b) => b - a).Min() : 1;
        var unit = f.Cat.BaseUnit ?? (closest >= 365 ? "years" : closest >= 28 ? "months" : "days");
        int Of(int day)
        {
            var d = DateOf(day);
            return unit switch { "months" => d.Year * 12 + d.Month - 1, "years" => d.Year, _ => day };
        }
        var slots = days.Select(Of).ToArray();
        int first = known.Select(Of).Min(), last = known.Select(Of).Max();
        if (last - first > 200000) return;
        f.Dates = (unit, first);
        f.Slots = last - first + 1;
        f.SlotOf = [.. slots.Select(s => Math.Clamp(s - first, 0, last - first))];
    }

    private DateTime DateOf(int day) => _model.Date1904 ? new DateTime(1904, 1, 1).AddDays(day) : DateTime.FromOADate(day < 61 ? day + 1 : day);

    private double DayOf(DateTime d) => _model.Date1904 ? (d - new DateTime(1904, 1, 1)).TotalDays : d.ToOADate() is var v && v < 61 ? v - 1 : d.ToOADate();

    // ───────────── category texts ─────────────

    private string CategoryText(ChartSeries s, int i)
    {
        if (s.Categories is not { } c || i >= c.Count) return (i + 1).ToString(CultureInfo.CurrentCulture);
        if (!c.IsNumeric) return c.Texts[i] ?? "";
        return c.Numbers[i] is { } v ? Number(v, c.Format) : "";
    }

    private string CategoryText(Frame f, int slot)
    {
        var axis = f.Cat;
        if (f.SlotOf is not null)
        {
            var (unit, first) = f.Dates;
            var n = first + slot;
            var day = unit switch { "months" => DayOf(new DateTime(Math.Clamp(n / 12, 1, 9999), n % 12 + 1, 1)), "years" => DayOf(new DateTime(Math.Clamp(n, 1, 9999), 1, 1)), _ => n };
            return Number(day, axis is { FormatFromSource: false, Format: { } own } ? own : f.Source?.Categories?.Format ?? axis?.Format);
        }
        if (f.Source is not { } s) return "";
        if (axis is { FormatFromSource: false, Format: { } code } && s.Categories is { IsNumeric: true } c && c.Number(slot) is { } v) return Number(v, code);
        // levels asked to stand in one line: the outer names follow the first inner one
        return axis?.SingleLevel == true && s.Categories is { OuterLevels.Count: > 0 } levels
            ? string.Join('\n', levels.OuterLevels.Select(l => l.GetValueOrDefault(slot)).Prepend(CategoryText(s, slot)).Where(t => !string.IsNullOrEmpty(t))) : CategoryText(s, slot);
    }

    // ───────────── measuring an axis ─────────────

    private AxisView? Measure(Frame f, bool category, Rect plot)
    {
        var axis = category ? f.Cat : f.Val;
        if (axis is null || axis.Deleted) return null;
        var other = category ? f.Val : f.Cat;
        var view = new AxisView { Axis = axis, Horizontal = category != f.Sideways, IsNew = _model.IsNew };
        var look = Look(axis.TextLook, _text);
        double length = view.Horizontal ? plot.Width : plot.Height, line = look.Face.LineHeight * look.Size;

        // where the line stands
        if (category) view.Cross = f.Up(f.Base);
        else if (f.Numeric) view.Cross = f.AlongX(axis.CrossesAt is { } x ? Math.Clamp(x, f.X.Min, f.X.Max) : axis.Crosses switch { "min" => f.X.Min, "max" => f.X.Max, _ => f.X.LogBase is null ? Math.Clamp(0, f.X.Min, f.X.Max) : f.X.Min });
        else
        {
            var from = axis.CrossesAt is { } n ? Math.Clamp((n - 1) / Math.Max(f.Between ? f.Slots : f.Slots - 1, 1), 0, 1) : axis.Crosses == "max" ? 1.0 : 0;
            view.Cross = other?.Reversed == true ? 1 - from : from;
        }
        view.High = view.Cross > 0.999;
        view.LabelAt = view.Cross;
        if (axis.LabelPosition is "low" or "high")
        {
            view.High = axis.LabelPosition == "high" != (other?.Reversed == true);
            view.LabelAt = view.High ? 1 : 0;
        }

        if (category && !f.Numeric) MeasureCategories(f, view, look, length, line);
        else
        {
            var scale = category ? f.X : f.Y;
            double Along(double v) => category ? f.AlongX(v) : f.Up(v);
            view.Marks = [.. scale.Steps().Select(Along)];
            if (axis.MinorTicks != "none" || axis.MinorGrid is not null) view.MinorMarks = [.. scale.MinorSteps().Select(Along)];
            var percent = f.Groups.Any(g => g.Grouping == ChartGrouping.PercentStacked);
            if (axis.LabelPosition != "none")
                foreach (var v in scale.Steps()) view.Labels.Add((Along(v), new ChartLabel(ValueText(axis, v, percent), look)));
            view.Angle = Turn(axis.TextLook) ?? 0;
        }

        if (view.Labels.Count > 0)
        {
            var sizes = view.Labels.Select(l => l.Label.Turned(view.Angle)).ToList();
            view.Depth = (view.Horizontal ? sizes.Max(s => s.Height) : sizes.Max(s => s.Width)) + GapOf(view) + view.Levels.Count * line * 1.15;
            if (!category || f.Numeric || (!f.Between && view.Angle == 0))
            {
                // the first and last label stand in the middle of the plot's corners
                var ends = view.Horizontal ? sizes.Max(s => s.Width) / 2 : line / 2;
                (view.OverStart, view.OverEnd) = (ends, ends);
                // in PowerPoint each end has the room its own label needs
                if (_onSlide && view.Horizontal)
                {
                    var along = view.Labels.Select(static (l, i) => (l.At, Index: i)).ToList();
                    (view.OverStart, view.OverEnd) = (sizes[along.MinBy(static l => l.At).Index].Width / 2, sizes[along.MaxBy(static l => l.At).Index].Width / 2);
                }
            }
            else if (view.Horizontal && Math.Abs(view.Angle) is > 0 and < 80)
                // slanted names reach to the left of their marks (to the right when they fall)
                for (var i = 0; i < sizes.Count; i++)
                {
                    var at = view.Labels[i].At * length;
                    if (view.Angle < 0) view.OverStart = Math.Max(view.OverStart, sizes[i].Width - at);
                    else view.OverEnd = Math.Max(view.OverEnd, sizes[i].Width - (length - at));
                }
        }
        else view.Depth = axis.MajorTicks is "out" or "cross" ? TickLength : 0;

        if (axis.Title is { } title)
        {
            var own = title.Rich?.Child("a:bodyPr") ?? title.TextLook?.Child("a:bodyPr");
            view.TitleAngle = own?.Double("rot") is { } r and not -60000000 ? r / 60000 : view.Horizontal ? 0 : -90;
            var titleLook = Look(title.TextLook, _text with { Bold = true });
            view.Title = Words(title, title.Plain ?? _labels.AxisTitle, titleLook, Math.Max(length, 60));
        }
        return view;
    }

    /// <summary>The rotation a text asks for in degrees; null = automatic.</summary>
    private static double? Turn(XElem? txPr) => txPr?.Child("a:bodyPr") is not { } b ? null : b["vert"] switch { "vert" => 90, "vert270" => -90, _ => b.Double("rot") is { } r and not -60000000 ? r / 60000 : null };

    private void MeasureCategories(Frame f, AxisView view, TextLook look, double length, double line)
    {
        var axis = view.Axis;
        var slot = length / Math.Max(f.Between ? f.Slots : f.Slots - 1, 1);
        // marks between the slots (or on the points)
        var every = Math.Max(axis.TickSkip ?? 1, 1);
        while (axis.TickSkip is null && slot * every < 2) every *= 2;
        for (var i = 0; i <= (f.Between ? f.Slots : f.Slots - 1); i += every)
        {
            var m = f.Between ? (double)i / f.Slots : f.Slots > 1 ? (double)i / (f.Slots - 1) : 0.5;
            if (f.SlotOf is not null)
            {
                // a date axis: small marks on every unit, the large ones come with the labels
                view.MinorMarks.Add(axis.Reversed ? 1 - m : m);
                continue;
            }
            view.Marks.Add(axis.Reversed ? 1 - m : m);
            var half = m + 0.5 * every / Math.Max(f.Between ? f.Slots : f.Slots - 1, 1);
            if (axis.MinorTicks != "none" && half < 1) view.MinorMarks.Add(axis.Reversed ? 1 - half : half);
        }
        if (axis.LabelPosition == "none" || f.Slots > 100000) return;

        // a step of the axis given by the file, in slots
        var fixedStep = axis.LabelSkip ?? (f.SlotOf is null || axis.Major is not { } major ? 0 : (int)Math.Max(1, axis.MajorUnit is null || axis.MajorUnit == f.Dates.Unit ? major : (axis.MajorUnit, f.Dates.Unit) switch { ("months", "days") => major * 30.44, ("years", "days") => major * 365.25, ("years", "months") => major * 12, _ => major }));
        var sample = Enumerable.Range(0, Math.Min(f.Slots, 2000)).Select(i => CategoryText(f, i)).ToList();
        var angle = Turn(axis.TextLook);

        if (!view.Horizontal)
        {
            // names beside horizontal bars: broken when long, left out when there is no room above each other
            var step = fixedStep;
            if (step == 0) for (step = 1; slot * step < line * 0.95; step++) { }
            view.Angle = angle ?? 0;
            Labels(Every(step), t => new ChartLabel(t.IndexOf('\n') is > 0 and var end ? t[..end] + "…" : t, look, Math.Max(_w * 0.33, 30)));
        }
        else
        {
            var step = Math.Max(fixedStep, 1);
            if (angle is null && !Upright(Every(step), slot * step))
            {
                // names too long for their slots are turned by 45, then by 90 degrees; when that is not enough some are left out
                if (slot * step >= line * 1.7) angle = -45;
                else if (slot * step >= line * 1.2) angle = -90;
                else
                {
                    if (fixedStep == 0) step = NiceStep(f, (int)Math.Ceiling(line * 1.25 / slot));
                    angle = Upright(Every(step), slot * step) ? 0 : -45;
                }
            }
            else if (angle is not null && fixedStep == 0)
            {
                var needs = angle == 0 ? sample.Max(t => t.Split(' ').Max(w => TextLine.Measure(w, look.Face, look.Size))) : line * (Math.Abs(angle.Value) > 60 ? 1 : 1.25);
                step = NiceStep(f, Math.Max(1, (int)Math.Ceiling(needs / slot)));
            }
            view.Angle = angle ?? 0;
            // long turned names are cut so that the plot keeps most of the height
            Labels(Every(step), t => view.Angle == 0 ? new ChartLabel(t, look, Math.Max(slot * step - 1, 1)) : new ChartLabel(Shortened(t, look, _h * 0.46), look));
        }

        // whether every word fits its slot in at most four lines
        bool Upright(IEnumerable<int> slots, double room) => slots.Select(i => i < sample.Count ? sample[i] : CategoryText(f, i)).All(t => t.Split(' ', '\n').All(w => TextLine.Measure(w, look.Face, look.Size) <= room - 0.4) && new ChartLabel(t, look, room - 0.4).Lines <= 4);

        IEnumerable<int> Every(int step)
        {
            // steps of about a month begin with the same day of each month
            if (f.SlotOf is not null && f.Dates.Unit == "days" && step >= 28)
            {
                var first = DateOf(f.Dates.First);
                for (int m = 0, months = Math.Max(1, (int)Math.Round(step / 30.44)); ; m += months)
                {
                    var i = (int)DayOf(first.AddMonths(m)) - f.Dates.First;
                    if (i >= f.Slots) yield break;
                    yield return i;
                }
            }
            for (var i = 0; i < f.Slots; i += step) yield return i;
        }

        void Labels(IEnumerable<int> slots, Func<string, ChartLabel> make)
        {
            var all = slots.ToList();
            if (f.SlotOf is not null)
                foreach (var i in f.Between ? all.Append(f.Slots) : all)
                {
                    var m = f.Between ? (double)i / f.Slots : f.Slots > 1 ? (double)i / (f.Slots - 1) : 0.5;
                    view.Marks.Add(axis.Reversed ? 1 - m : m);
                }
            foreach (var i in all) view.Labels.Add((f.Along(i), make(i < sample.Count ? sample[i] : CategoryText(f, i))));
        }

        if (f.Source?.Categories is { OuterLevels.Count: > 0 } levels && !axis.SingleLevel)
            foreach (var level in levels.OuterLevels)
            {
                var row = new List<(double, double, ChartLabel)>();
                var starts = level.Keys.ToList();
                for (var i = 0; i < starts.Count; i++)
                {
                    double from = (double)starts[i] / f.Slots, to = i + 1 < starts.Count ? (double)starts[i + 1] / f.Slots : 1;
                    if (axis.Reversed) (from, to) = (1 - to, 1 - from);
                    row.Add((from, to, new ChartLabel(level[starts[i]], look)));
                }
                view.Levels.Add(row);
            }
    }

    /// <summary>The steps of a date axis are those of a calendar; plain categories take any.</summary>
    private static int NiceStep(Frame f, int step)
    {
        if (f.SlotOf is null || step <= 1) return Math.Max(step, 1);
        int[] nice = f.Dates.Unit switch { "days" => [1, 2, 7, 14, 30, 61, 91, 183, 365, 730, 1826, 3652], "months" => [1, 2, 3, 6, 12, 24, 60, 120], _ => [1, 2, 5, 10, 20, 50, 100] };
        return nice.FirstOrDefault(n => n >= step, step);
    }

    /// <summary>A name cut to a width with an ellipsis, at a blank when it has one.</summary>
    private static string Shortened(string t, TextLook look, double width)
    {
        if (TextLine.Measure(t, look.Face, look.Size) <= width) return t;
        var n = t.Length;
        while (n > 1 && TextLine.Measure(t.AsSpan(0, n), look.Face, look.Size) + TextLine.Measure("…", look.Face, look.Size) > width) n--;
        var blank = t.LastIndexOf(' ', n - 1);
        return t[..(blank > 0 ? blank : n)].TrimEnd() + "…";
    }

    // ───────────── drawing an axis ─────────────

    private void DrawGrid(DrawingContext dc, Frame f, List<AxisView> views)
    {
        foreach (var axis in new[] { f.Cat, f.Val })
        {
            if (axis is null || (axis.MajorGrid is null && axis.MinorGrid is null)) continue;
            // a deleted axis keeps its gridlines
            var view = views.FirstOrDefault(v => ReferenceEquals(v.Axis, axis));
            var horizontal = ReferenceEquals(axis, f.Cat) != f.Sideways;
            List<double> major = view?.Marks ?? [], minor = view?.MinorMarks ?? [];
            if (view is null && ReferenceEquals(axis, f.Val)) major = [.. f.Y.Steps().Select(f.Up)];
            if (axis.MinorGrid is { } mg) Lines(minor, LineOr(mg.Child("c:spPr"), _autoLine with { Width = 0.5 }));
            if (axis.MajorGrid is { } g) Lines(major, LineOr(g.Child("c:spPr"), _autoLine));

            void Lines(List<double> at, LineLook look)
            {
                if (PenOf(look, f.Plot) is not { } pen) return;
                foreach (var m in at)
                    if (horizontal) dc.DrawLine(pen, new Point(f.Plot.Left + m * f.Plot.Width, f.Plot.Top), new Point(f.Plot.Left + m * f.Plot.Width, f.Plot.Bottom));
                    else dc.DrawLine(pen, new Point(f.Plot.Left, f.Plot.Bottom - m * f.Plot.Height), new Point(f.Plot.Right, f.Plot.Bottom - m * f.Plot.Height));
            }
        }
    }

    private void DrawAxis(DrawingContext dc, AxisView v, Rect plot, Rect free)
    {
        var line = LineOr(v.Axis.Shape, _autoLine);
        var pen = PenOf(line, plot);
        // "up" from the axis line towards the labels
        double side = v.High ? 1 : -1;
        Point On(double along, double across, double offset) => v.Horizontal
            ? new Point(plot.Left + along * plot.Width, plot.Bottom - across * plot.Height - offset * side)
            : new Point(plot.Left + across * plot.Width + offset * side, plot.Bottom - along * plot.Height);

        if (pen is not null)
        {
            dc.DrawLine(pen, On(0, v.Cross, 0), On(1, v.Cross, 0));
            Marks(v.Marks, v.Axis.MajorTicks, TickLength);
            Marks(v.MinorMarks, v.Axis.MinorTicks, TickLength * 0.6);
        }
        var look = Look(v.Axis.TextLook, _text);
        var gap = GapOf(v);
        double deepest = gap;
        foreach (var (at, label) in v.Labels)
        {
            var size = label.Turned(v.Angle);
            var p = On(at, v.LabelAt, gap);
            deepest = Math.Max(deepest, gap + (v.Horizontal ? size.Height : size.Width));
            if (!v.Horizontal) label.DrawTurned(dc, p.X + side * size.Width / 2, p.Y, v.Angle);
            else if (v.Angle == 0 || Math.Abs(v.Angle) > 80) label.DrawTurned(dc, p.X, p.Y - side * size.Height / 2, v.Angle);
            else
            {
                // a slanted name ends (or begins) at its tick mark
                var a = v.Angle * Math.PI / 180;
                var toEnd = (v.Angle < 0) != v.High;
                double dx = Math.Cos(a) * label.Width / 2 * (toEnd ? -1 : 1), dy = Math.Abs(Math.Sin(a)) * label.Width / 2 + label.Height / 2 * Math.Cos(a);
                label.DrawTurned(dc, p.X + dx, p.Y - side * dy, v.Angle);
            }
        }
        // outer levels with lines between their groups
        var row = look.Face.LineHeight * look.Size * 1.15;
        var levelPen = pen ?? PenOf(_autoLine, plot);
        for (var i = 0; i < v.Levels.Count; i++)
            foreach (var (from, to, label) in v.Levels[i])
            {
                var depth = deepest + (i + 0.5) * row;
                label.DrawTurned(dc, On((from + to) / 2, v.LabelAt, depth).X, On((from + to) / 2, v.LabelAt, depth).Y, v.Horizontal ? 0 : -90);
                if (levelPen is null) continue;
                foreach (var edge in new[] { from, to }) dc.DrawLine(levelPen, On(edge, v.LabelAt, 0), On(edge, v.LabelAt, deepest + (i + 1) * row));
            }

        if (v.Title is not { } title) return;
        var turned = title.Turned(v.TitleAngle);
        Point center;
        if (v.Axis.Title!.Place is { X: { } x, Y: { } y }) center = new Point(x * _w + turned.Width / 2, y * _h + turned.Height / 2);
        else
        {
            var outside = v.Depth - (v.High ? 1 - v.LabelAt : v.LabelAt) * (v.Horizontal ? plot.Height : plot.Width);
            var off = Math.Max(outside, 0) + (_model.IsNew ? NewEdge : TitleInside) + (v.Horizontal ? turned.Height : turned.Width) / 2;
            center = v.Horizontal ? new Point(plot.X + plot.Width / 2, v.High ? plot.Top - off : plot.Bottom + off) : new Point(v.High ? plot.Right + off : plot.Left - off, plot.Y + plot.Height / 2);
            center.X = Math.Clamp(center.X, Math.Min(free.X + turned.Width / 2, _w / 2), Math.Max(_w - turned.Width / 2, _w / 2));
        }
        Box(dc, new Rect(center.X - turned.Width / 2 - 2, center.Y - turned.Height / 2 - 1, turned.Width + 4, turned.Height + 2), FillOr(v.Axis.Title.Shape, Fill.None), LineOr(v.Axis.Title.Shape, LineLook.None));
        title.DrawTurned(dc, center.X, center.Y, v.TitleAngle);

        void Marks(List<double> at, string kind, double length)
        {
            if (kind == "none") return;
            double outward = kind is "out" or "cross" ? length : 0, inward = kind is "in" or "cross" ? length : 0;
            foreach (var m in at) dc.DrawLine(pen, On(m, v.Cross, -inward), On(m, v.Cross, outward));
        }
    }
}
