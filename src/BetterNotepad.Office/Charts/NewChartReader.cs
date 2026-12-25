using System.Globalization;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Charts;

/// <summary>The names a waterfall chart gives its three kinds of columns in the legend.</summary>
public sealed record WaterfallNames(string Increase, string Decrease, string Total);

/// <summary>
/// Reads the chart kinds of Office 2016 (cx:chartSpace). Waterfall, funnel and histogram become an ordinary <see cref="ChartModel"/>: columns
/// and bars that begin at a value of their own. The others are only described.
/// </summary>
public static class NewChartReader
{
    /// <param name="space">cx:chartSpace.</param>
    /// <param name="style">cs:chartStyle, the look of everything that has none of its own; null as in files of other programs.</param>
    /// <returns>Null for the other kinds and when the data is missing.</returns>
    public static ChartModel? Read(XElem space, XElem? style, WaterfallNames names, CultureInfo culture)
    {
        var region = space.Path("cx:chart", "cx:plotArea", "cx:plotAreaRegion");
        // a second series is another chart laid over the first: a Pareto line
        if (region?.ChildrenNamed("cx:series").ToList() is not [var series] || NumbersOf(space, series) is not { Length: > 0 } values) return null;
        var reader = new Building(space, style, series, culture);
        return series["layoutId"] switch
        {
            "waterfall" => reader.Waterfall(values, names), "funnel" => reader.Funnel(values),
            "clusteredColumn" when series.Path("cx:layoutPr", "cx:binning") is { } bins => reader.Histogram(values, bins), _ => null,
        };
    }

    /// <summary>Title and data of a chart in two lines, for kinds that are not drawn: "North 75 · South 60 · West 30".</summary>
    public static string? Describe(XElem space, CultureInfo culture)
    {
        var title = WordsOf(space.Descendant("cx:title"));
        var lines = new List<string>();
        if (title.Length > 0) lines.Add(title);
        if (space.Descendant("cx:series") is { } series && NumbersOf(space, series) is { } values)
        {
            var (inner, outer) = CategoriesOf(space, series);
            // parts of the same whole are added up under its name
            var parts = new List<(string Name, double Sum)>();
            for (var i = 0; i < values.Length; i++)
            {
                if (values[i] is not { } v) continue;
                var name = (outer.Length > i ? outer[i] : null) ?? (outer.Length > 0 && parts.Count > 0 ? parts[^1].Name : inner.Length > i ? inner[i] : null) ?? "";
                if (parts.FindIndex(p => p.Name == name) is >= 0 and var at && name.Length > 0) parts[at] = (name, parts[at].Sum + v);
                else parts.Add((name, v));
            }
            var words = parts.Take(8).Select(p => $"{p.Name} {p.Sum.ToString("#,0.##", culture)}".Trim()).ToList();
            if (parts.Count > words.Count) words.Add("…");
            if (words.Count > 0) lines.Add(string.Join(" · ", words));
        }
        return lines.Count > 0 ? string.Join('\n', lines) : null;
    }

    // ───────────── data ─────────────

    private static XElem? DataOf(XElem space, XElem series)
    {
        var id = series.Child("cx:dataId")?["val"] ?? "0";
        var all = space.Child("cx:chartData")?.ChildrenNamed("cx:data").ToList() ?? [];
        return all.FirstOrDefault(d => d["id"] == id) ?? all.FirstOrDefault();
    }

    private static double?[]? NumbersOf(XElem space, XElem series)
    {
        if (DataOf(space, series)?.ChildrenNamed("cx:numDim").FirstOrDefault(static d => d["type"] is "val" or "size")?.Child("cx:lvl") is not { } level) return null;
        var texts = Level(level);
        return [.. texts.Select(static t => double.TryParse(t, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) && double.IsFinite(v) ? v : (double?)null)];
    }

    /// <summary>The names of the points, and those of the outermost level where one begins.</summary>
    private static (string?[] Inner, string?[] Outer) CategoriesOf(XElem space, XElem series)
    {
        var levels = DataOf(space, series)?.ChildrenNamed("cx:strDim").FirstOrDefault(static d => d["type"] == "cat")?.ChildrenNamed("cx:lvl").Select(Level).ToList() ?? [];
        return (levels.Count > 0 ? levels[0] : [], levels.Count > 1 ? levels[^1] : []);
    }

    private static string?[] Level(XElem level)
    {
        const int most = 100000;
        var points = level.ChildrenNamed("cx:pt").ToList();
        var count = Math.Clamp((int)(level.Double("ptCount") ?? points.Count), 0, most);
        var texts = new string?[count];
        foreach (var p in points)
            if (p.Double("idx") is >= 0 and var i && i < count) texts[(int)i] = p.Text;
        return texts;
    }

    private static string WordsOf(XElem? title)
    {
        if (title is null) return "";
        var rich = string.Join('\n', title.Descendants().Where(static e => e.Name == "a:p").Select(static p => string.Concat(p.Descendants().Where(static e => e.Name == "a:t").Select(static t => t.Text))));
        return rich.Trim().Length > 0 ? rich.Trim() : (title.Path("cx:tx", "cx:txData", "cx:v")?.Text ?? "").Trim();
    }

    // ───────────── the three kinds ─────────────

    private sealed class Building(XElem space, XElem? style, XElem series, CultureInfo culture)
    {
        private readonly XElem _chart = space.Child("cx:chart")!;

        public ChartModel Waterfall(double?[] values, WaterfallNames names)
        {
            var totals = series.Path("cx:layoutPr", "cx:subtotals")?.ChildrenNamed("cx:idx").Select(static i => (int)(i.Double("val") ?? -1)).ToHashSet() ?? [];
            int n = values.Length;
            var bases = new double[n];
            var ends = new double[n];
            // three series in one place: up, down and totals, each with only its own points
            double?[][] own = [new double?[n], new double?[n], new double?[n]];
            double at = 0;
            for (var i = 0; i < n; i++)
            {
                var v = values[i] ?? 0;
                // a total stands on the ground, and the next columns go on from it
                bases[i] = totals.Contains(i) ? 0 : at;
                at = ends[i] = bases[i] + v;
                if (values[i] is not null) own[totals.Contains(i) ? 2 : v < 0 ? 1 : 0][i] = v;
            }
            var links = series.Path("cx:layoutPr", "cx:visibility")?["connectorLines"] is not ("0" or "false");
            var looks = PointLooks();
            var all = own.Select((v, k) => new ChartSeries
            {
                Index = k, Order = k, Name = k switch { 0 => names.Increase, 1 => names.Decrease, _ => names.Total }, Categories = Categories(n), Values = Numbers(v), Bases = bases, Shape = series.Child("cx:spPr"), Points = looks,
            }).ToList();
            return Model(new ChartGroup
            {
                Kind = ChartKind.Column, Series = all, AxisIds = ["0", "1"], Overlap = 100, GapWidth = Gap(0.5), Labels = Labels("outEnd"), Links = links ? new ChartLinks(ends, LineOf("seriesLine")) : null,
            }, totals.Count == 0 ? new HashSet<int> { 2 } : new HashSet<int>());
        }

        public ChartModel Funnel(double?[] values)
        {
            var most = values.Max(static v => Math.Abs(v ?? 0));
            if (most == 0) most = 1;
            var bar = new ChartSeries { Name = NameOf(), Categories = Categories(values.Length), Values = Numbers(values), Bases = [.. values.Select(static v => -Math.Abs(v ?? 0) / 2)], Shape = series.Child("cx:spPr"), Points = PointLooks() };
            return Model(new ChartGroup { Kind = ChartKind.Bar, Series = [bar], AxisIds = ["0", "1"], GapWidth = Gap(0.06), Labels = Labels("ctr") }, new HashSet<int>(), most / 2);
        }

        public ChartModel Histogram(double?[] values, XElem binning)
        {
            var data = values.OfType<double>().Order().ToList();
            var bins = Bins(data, binning);
            var column = new ChartSeries
            {
                Name = NameOf(), Categories = new ChartData { Texts = [.. bins.Select(static b => b.Name)] }, Values = Numbers([.. bins.Select(static b => (double?)b.Count)]), Shape = series.Child("cx:spPr"), Points = PointLooks(),
            };
            return Model(new ChartGroup { Kind = ChartKind.Column, Series = [column], AxisIds = ["0", "1"], GapWidth = Gap(0), Labels = Labels("outEnd") }, new HashSet<int>());
        }

        private List<(string Name, int Count)> Bins(List<double> data, XElem binning)
        {
            var list = new List<(string, int)>();
            if (data.Count == 0) return list;
            var left = binning["intervalClosed"] == "l";
            double low = data[0], high = data[^1];
            double? under = Limit("underflow"), over = Limit("overflow");
            var from = under ?? low;
            var to = over ?? high;
            const int most = 1000;
            double width;
            int count;
            if (binning.Child("cx:binCount")?.Double("val") is >= 1 and var asked)
            {
                count = (int)Math.Min(asked, most);
                width = (to - from) / Math.Max(count - (under is null ? 0 : 1) - (over is null ? 0 : 1), 1);
                count = Math.Max(count - (under is null ? 0 : 1) - (over is null ? 0 : 1), 0);
            }
            else
            {
                width = binning.Child("cx:binSize")?.Double("val") is > 0 and var size ? size : Automatic(data);
                count = (int)Math.Clamp(Math.Ceiling((to - from) / width - 1e-9), 1, most);
            }
            if (width <= 0 || !double.IsFinite(width)) (width, count) = (1, 1);

            if (under is { } u) list.Add(($"{(left ? "<" : "≤")} {Say(u)}", data.Count(v => left ? v < u : v <= u)));
            for (var i = 0; i < count; i++)
            {
                double a = from + i * width, b = from + (i + 1) * width;
                // the first bin takes its lower end too, or the last one its upper end
                bool withA = left || i == 0 && under is null, withB = !left || i == count - 1 && over is null;
                list.Add(($"{(withA ? "[" : "(")}{Say(a)}, {Say(b)}{(withB ? "]" : ")")}", data.Count(v => (withA ? v >= a - 1e-9 : v > a + 1e-9) && (withB ? v <= b + 1e-9 : v < b - 1e-9))));
            }
            if (over is { } o) list.Add(($"{(left ? "≥" : ">")} {Say(o)}", data.Count(v => left ? v >= o : v > o)));
            return list;

            double? Limit(string name) => binning.Double(name) is { } v && double.IsFinite(v) ? v : null;

            string Say(double v) => Math.Round(v, 10).ToString("G10", culture);
        }

        /// <summary>Scott's rule, in two digits.</summary>
        private static double Automatic(List<double> data)
        {
            if (data.Count < 2) return 1;
            var mean = data.Average();
            var width = 3.5 * Math.Sqrt(data.Sum(v => (v - mean) * (v - mean)) / (data.Count - 1)) / Math.Cbrt(data.Count);
            if (width <= 0) return 1;
            var unit = Math.Pow(10, Math.Floor(Math.Log10(width)) - 1);
            return Math.Round(width / unit) * unit;
        }

        // ───────────── what they have in common ─────────────

        /// <param name="reach">For a funnel: how far the axis of values goes to both sides; it is not shown.</param>
        private ChartModel Model(ChartGroup group, IReadOnlySet<int> hidden, double? reach = null)
        {
            var axes = _chart.Child("cx:plotArea")?.ChildrenNamed("cx:axis").ToList() ?? [];
            XElem? across = axes.FirstOrDefault(static a => a.Child("cx:catScaling") is not null), up = axes.FirstOrDefault(static a => a.Child("cx:valScaling") is not null);
            var sideways = group.Kind == ChartKind.Bar;
            var scaling = up?.Child("cx:valScaling");
            var title = _chart.Child("cx:title");
            var words = WordsOf(title);
            var legend = _chart.Child("cx:legend");
            return new ChartModel
            {
                Root = space, IsNew = true, Groups = [group], AutoTitleDeleted = true,
                Title = title is null ? null : new ChartText { CellText = words.Length > 0 ? words : null, Overlay = title["overlay"] is "1" or "true", Shape = title.Child("cx:spPr"), TextLook = TextOf(title, "title", 1862) },
                Legend = legend is null ? null : new ChartLegend { Position = legend["pos"] ?? "t", Overlay = legend["overlay"] is "1" or "true", Shape = legend.Child("cx:spPr"), TextLook = TextOf(legend, "legend", 1197), Hidden = hidden },
                Shape = space.Child("cx:spPr"), PlotShape = _chart.Path("cx:plotArea", "cx:spPr"),
                Axes =
                [
                    new ChartAxis
                    {
                        Id = "0", CrossId = "1", Kind = ChartAxisKind.Category, Position = sideways ? "l" : "b", Reversed = sideways, Deleted = across is null || across["hidden"] is "1" or "true", MajorTicks = "none", LabelPosition = across?.Child("cx:tickLabels") is null ? "none" : "low", Crosses = "min",
                        Title = AxisTitle(across), Shape = across?.Child("cx:spPr") ?? LineOf("categoryAxis"), TextLook = TextOf(across, "categoryAxis", 1197),
                    },
                    new ChartAxis
                    {
                        Id = "1", CrossId = "0", Kind = ChartAxisKind.Value, Position = sideways ? "b" : "l", Deleted = sideways || up is null || up["hidden"] is "1" or "true", MajorTicks = "none", LabelPosition = up?.Child("cx:tickLabels") is null ? "none" : "nextTo",
                        Min = reach is { } r ? -r : Fixed("min"), Max = reach ?? Fixed("max"), Major = Fixed("majorUnit"), Minor = Fixed("minorUnit"), MajorGrid = Grid("cx:majorGridlines", "gridlineMajor"), MinorGrid = Grid("cx:minorGridlines", "gridlineMinor"),
                        Title = AxisTitle(up), Format = up?.Child("cx:numFmt")?["formatCode"], FormatFromSource = up?.Child("cx:numFmt") is null, Shape = up?.Child("cx:spPr") ?? LineOf("categoryAxis"), TextLook = TextOf(up, "valueAxis", 1197),
                    },
                ],
            };

            double? Fixed(string name) => scaling?[name] is { } v && double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : null;

            XElem? Grid(string name, string kind) => sideways || up?.Child(name) is not { } g ? null : XElem.Around("c:majorGridlines", g.Child("cx:spPr") is { } look ? XElem.Around("c:spPr", [.. look.Children]) : Named(LineOf(kind)));

            ChartText? AxisTitle(XElem? axis) => axis?.Child("cx:title") is { } t ? new ChartText { CellText = WordsOf(t) is { Length: > 0 } said ? said : null, Shape = t.Child("cx:spPr"), TextLook = TextOf(t, "axisTitle", 1197) } : null;
        }

        private static XElem Named(XElem look) => XElem.Around("c:spPr", [.. look.Children]);

        private ChartData Categories(int count)
        {
            var (inner, _) = CategoriesOf(space, series);
            return new ChartData { Texts = inner.Length > 0 ? inner : [.. Enumerable.Range(1, count).Select(i => i.ToString(culture))] };
        }

        private ChartData Numbers(double?[] values) => new() { IsNumeric = true, Numbers = values, Format = DataOf(space, series)?.ChildrenNamed("cx:numDim").FirstOrDefault()?.Child("cx:lvl")?["formatCode"] };

        private string? NameOf() => series.Path("cx:tx", "cx:txData", "cx:v")?.Text;

        /// <summary>The space between columns: here a share of a column, in the older charts percent.</summary>
        private double Gap(double usual) => 100 * (_chart.Child("cx:plotArea")?.ChildrenNamed("cx:axis").Select(static a => a.Child("cx:catScaling")).FirstOrDefault(static s => s is not null)?.Double("gapWidth") ?? usual);

        private Dictionary<int, (XElem? Shape, ChartMarker? Marker, double? Explosion)> PointLooks()
        {
            var looks = new Dictionary<int, (XElem?, ChartMarker?, double?)>();
            foreach (var p in series.ChildrenNamed("cx:dataPt"))
                if (p.Double("idx") is >= 0 and var i && p.Child("cx:spPr") is { } look) looks[(int)i] = (look, null, null);
            return looks;
        }

        private ChartLabels? Labels(string usual)
        {
            if (series.Child("cx:dataLabels") is not { } l) return null;
            var shows = l.Child("cx:visibility");
            return new ChartLabels
            {
                Value = shows?["value"] is not ("0" or "false"), Category = On("categoryName"), Series = On("seriesName"), Position = l["pos"] ?? usual, Separator = l.Child("cx:separator")?.Text, Format = l.Child("cx:numFmt")?["formatCode"],
                FormatFromSource = l.Child("cx:numFmt") is null, Shape = l.Child("cx:spPr"), TextLook = TextOf(l, "dataLabel", 1197, usual == "ctr"),
            };

            bool On(string name) => shows?[name] is "1" or "true";
        }

        /// <summary>The look of words: their own, else that of the style part, else what PowerPoint gives such charts.</summary>
        /// <param name="inside">Words on a colored bar are light.</param>
        private XElem TextOf(XElem? of, string kind, int size, bool inside = false)
        {
            var look = style?.Child("cs:" + kind);
            var color = inside ? "<a:schemeClr val=\"bg1\"/>" : "<a:schemeClr val=\"tx1\"><a:lumMod val=\"65000\"/><a:lumOff val=\"35000\"/></a:schemeClr>";
            var sized = look?.Child("cs:defRPr")?["sz"] is { } s && XElem.ParseInt(s) is > 0 and var given ? given : size;
            var fill = !inside && look?.Child("cs:fontRef")?.Children.FirstOrDefault() is { } own ? XElem.Around("a:solidFill", own) : XmlParser.Parse($"<a:solidFill xmlns:a=\"{Namespaces.A}\">{color}</a:solidFill>");
            var usual = XmlParser.Parse($"<a:defRPr xmlns:a=\"{Namespaces.A}\" sz=\"{sized}\" b=\"{look?.Child("cs:defRPr")?["b"] ?? "0"}\"/>");
            var props = of?.Child("cx:txPr")?.Descendants().Where(static e => e.Name is "a:defRPr" or "a:rPr" or "a:endParaRPr").OrderBy(static e => e.Name == "a:defRPr" ? 0 : 1).FirstOrDefault(static e => e["sz"] is not null || e.Children.Count > 0);
            // what the words say themselves goes over the style, piece by piece
            var merged = XmlParser.Parse($"<a:defRPr xmlns:a=\"{Namespaces.A}\" sz=\"{props?["sz"] ?? usual["sz"]}\" b=\"{props?["b"] ?? usual["b"]}\" i=\"{props?["i"] ?? "0"}\"/>");
            merged.ChildList = [props?.Child("a:solidFill") ?? fill, .. props?.Children.Where(static c => c.Name is "a:latin" or "a:ea" or "a:cs") ?? []];
            return XElem.Around("c:txPr", of?.Child("cx:txPr")?.Child("a:bodyPr") ?? XElem.Around("a:bodyPr"), XElem.Around("a:p", XElem.Around("a:pPr", merged)));
        }

        /// <summary>c:spPr with the line the style part gives something.</summary>
        private XElem LineOf(string kind)
        {
            if (style?.Child("cs:" + kind)?.Child("cs:spPr") is { } look) return look;
            const string light = "<a:schemeClr val=\"tx1\"><a:lumMod val=\"15000\"/><a:lumOff val=\"85000\"/></a:schemeClr>", dark = "<a:schemeClr val=\"tx1\"><a:lumMod val=\"65000\"/><a:lumOff val=\"35000\"/></a:schemeClr>";
            var line = $"<a:ln w=\"9525\"><a:solidFill>{(kind == "seriesLine" ? dark : light)}</a:solidFill></a:ln>";
            return XmlParser.Parse($"<c:spPr xmlns:c=\"{Namespaces.UriOf("c")}\" xmlns:a=\"{Namespaces.A}\">{line}</c:spPr>");
        }
    }
}
