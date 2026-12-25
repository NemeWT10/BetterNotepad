using System.Globalization;
using System.Text;
using BetterNotepad.Office.Legacy.Drawing;

namespace BetterNotepad.Office.Legacy.Excel;

/// <summary>Turns the records of a chart into a chart part: its series with their last values, axes, titles, legend and look.</summary>
internal sealed class XlsChart
{
    private const int Chart = 0x1002, Series = 0x1003, DataFormat = 0x1006, LineFormat = 0x1007, MarkerFormat = 0x1009, AreaFormat = 0x100A, PieFormat = 0x100B, AttachedLabel = 0x100C, SeriesText = 0x100D,
        ChartFormat = 0x1014, Legend = 0x1015, Bar = 0x1017, LineType = 0x1018, Pie = 0x1019, Area = 0x101A, Scatter = 0x101B, ChartLine = 0x101C, Axis = 0x101D, Tick = 0x101E, ValueRange = 0x101F,
        CategoryRange = 0x1020, AxisLine = 0x1021, DefaultText = 0x1024, Text = 0x1025, FontX = 0x1026, ObjectLink = 0x1027, Frame = 0x1032, Begin = 0x1033, End = 0x1034, PlotArea = 0x1035, Chart3d = 0x103A,
        DropBar = 0x103D, Radar = 0x103E, Surface = 0x103F, RadarArea = 0x1040, AxisParent = 0x1041, SheetProperties = 0x1044, SeriesGroup = 0x1045, SeriesParent = 0x104A, Trend = 0x104B, NumberFormat = 0x104E,
        Source = 0x1051, ErrorBar = 0x105B, SeriesLook = 0x105D, PieOfPie = 0x1061, CategoryExtra = 0x1062, CacheKind = 0x1065, FillEffect = 0x1066;

    /// <summary>Not a record: a scatter chart with a switch for bubbles.</summary>
    private const int Bubble = -1;

    private static readonly string[] Markers = ["none", "square", "diamond", "triangle", "x", "star", "dot", "dash", "circle", "plus"];

    /// <summary>A record and the ones between its Begin and End.</summary>
    private sealed class Node(int type, BiffRecord record)
    {
        public readonly int Type = type;
        public readonly BiffRecord Record = record;
        public readonly List<Node> Children = [];

        public Node? Child(int kind) => Children.Find(c => c.Type == kind);

        public IEnumerable<Node> All(int kind) => Children.Where(c => c.Type == kind);
    }

    private sealed record Group(Node Node, Node Kind, int Index, int Axes);

    private readonly XlsBook _book;
    private readonly ShapeLook _look;
    private readonly List<Node> _top = [];
    private readonly List<Node> _series = [];
    private readonly Dictionary<(int Kind, int Series), SortedDictionary<int, (string Text, bool IsText)>> _cache = [];

    private XlsChart(XlsBook book, int first, int last)
    {
        _book = book;
        _look = new ShapeLook(book.Styles.PaletteColor, _ => null);
        var open = new Stack<List<Node>>();
        open.Push(_top);
        var cache = 0;
        for (var i = first + 1; i < last; i++)
        {
            var record = book.Records[i];
            switch (record.Type)
            {
                case Begin when open.Peek().Count > 0 && open.Count < 32: open.Push(open.Peek()[^1].Children); break;
                case End when open.Count > 1: open.Pop(); break;
                case CacheKind: cache = book.Reader(record).U16(); break;
                case Biff.Number or Biff.Label when cache > 0:
                    var r = book.Reader(record);
                    int row = r.U16(), column = r.U16();
                    r.Skip(2);
                    if (!_cache.TryGetValue((cache, column), out var values)) _cache[(cache, column)] = values = [];
                    values[row] = record.Type == Biff.Number ? (XlsXml.Number(r.F64()), false) : (r.LongText(), true);
                    break;
                default: open.Peek().Add(new Node(record.Type, record)); break;
            }
        }
    }

    /// <summary>The part, or null when the records hold no chart that can be drawn.</summary>
    public static string? ToXml(XlsBook book, int first, int last)
    {
        try
        {
            return new XlsChart(book, first, last).Write();
        }
        catch (Exception e) when (e is InvalidDataException or InvalidOperationException or FormatException or OverflowException)
        {
            return null; // a damaged chart must not take the workbook with it
        }
    }

    private BiffReader Reader(Node n) => _book.Reader(n.Record);

    private int First(Node n, int at = 0)
    {
        var r = Reader(n);
        r.Skip(at);
        return r.U16();
    }

    private static string N(double d) => d.ToString("R", CultureInfo.InvariantCulture);

    // ───────────── whole ─────────────

    private string? Write()
    {
        if (_top.Find(n => n.Type == Chart) is not { } chart) return null;
        _series.AddRange(chart.All(Series));
        var groups = new List<Group>();
        foreach (var parent in chart.All(AxisParent))
            foreach (var g in parent.All(ChartFormat))
                if (g.Children.Find(c => c.Type is Bar or LineType or Pie or Area or Scatter or Radar or RadarArea or Surface or PieOfPie) is { } kind) groups.Add(new Group(g, kind, First(g, 18), First(parent)));
        if (groups.Count == 0) return null;
        var is3d = groups.Select(g => g.Node.Child(Chart3d)).FirstOrDefault(n => n is not null);

        var sb = new StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" "
            + "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">");
        if (_book.Date1904) sb.Append("<c:date1904 val=\"1\"/>");
        sb.Append("<c:roundedCorners val=\"0\"/><c:chart>");
        var title = chart.All(Text).FirstOrDefault(t => Linked(t) == 1);
        var titleXml = title is null ? "" : TitleXml(title);
        sb.Append(titleXml).Append(titleXml.Length == 0 ? "<c:autoTitleDeleted val=\"1\"/>" : "<c:autoTitleDeleted val=\"0\"/>");
        if (is3d is not null)
        {
            var r = Reader(is3d);
            int turn = r.U16(), rise = r.I16(), distance = r.U16(), height = r.U16(), depth = r.U16();
            r.Skip(2);
            var flags = r.U16();
            sb.Append($"<c:view3D><c:rotX val=\"{Math.Clamp(rise, -90, 90)}\"/>{((flags & 4) == 0 && height is >= 5 and <= 500 ? $"<c:hPercent val=\"{height}\"/>" : "")}<c:rotY val=\"{turn % 360}\"/>"
                + $"<c:depthPercent val=\"{Math.Clamp(depth, 20, 2000)}\"/><c:rAngAx val=\"{((flags & 1) == 0 ? 1 : 0)}\"/>{((flags & 1) != 0 ? $"<c:perspective val=\"{Math.Clamp(distance * 2, 0, 240)}\"/>" : "")}</c:view3D>");
        }
        sb.Append("<c:plotArea><c:layout/>");
        foreach (var g in groups) GroupXml(sb, g, is3d is not null);
        foreach (var axes in groups.Where(g => g.Kind.Type is not (Pie or PieOfPie)).Select(g => g.Axes).Distinct().Order()) AxesXml(sb, chart, groups, axes, is3d is not null);
        var primary = chart.All(AxisParent).FirstOrDefault(p => First(p) == 0);
        // the frame of the plot stands right behind the record of the plot
        if (primary is not null && primary.Children.FindIndex(c => c.Type == PlotArea) is >= 0 and var at && at + 1 < primary.Children.Count && primary.Children[at + 1].Type == Frame) sb.Append(BoxXml(primary.Children[at + 1]));
        sb.Append("</c:plotArea>");
        if (groups.Select(g => g.Node.Child(Legend)).FirstOrDefault(l => l is not null) is { } legend) sb.Append(LegendXml(legend));
        var blanks = chart.Child(SheetProperties) is { } p && Reader(p) is var pr ? (pr.U16(), pr.U8()) : (0, 0);
        sb.Append($"<c:plotVisOnly val=\"{blanks.Item1 >> 1 & 1}\"/><c:dispBlanksAs val=\"{blanks.Item2 switch { 1 => "zero", 2 => "span", _ => "gap" }}\"/></c:chart>");
        if (chart.Child(Frame) is { } frame) sb.Append(BoxXml(frame));
        // the text everything without its own look uses
        var usual = chart.Children.Zip(chart.Children.Skip(1)).FirstOrDefault(n => n.First.Type == DefaultText && n.Second.Type == Text).Second;
        if (usual?.Child(FontX) is { } font) sb.Append(TextLook(First(font), 0));
        return sb.Append("</c:chartSpace>").ToString();
    }

    private int Linked(Node text) => text.Child(ObjectLink) is { } link ? First(link) : 0;

    // ───────────── looks ─────────────

    /// <param name="exact">The true color of the series, where newer versions keep it.</param>
    private string LineXml(Node? line, uint? exact = null)
    {
        if (line is null) return "";
        var r = Reader(line);
        var color = Exact(r, exact);
        int style = r.U16(), weight = r.I16();
        if (style == 5) return "<a:ln><a:noFill/></a:ln>";
        var width = weight switch { -1 => 3175, 1 => 25400, 2 => 38100, _ => 9525 };
        var dash = style switch { 1 => "dash", 2 => "sysDot", 3 => "dashDot", 4 => "lgDashDotDot", _ => "" };
        return $"<a:ln w=\"{width}\"><a:solidFill><a:srgbClr val=\"{color:X6}\"/></a:solidFill>{(dash.Length > 0 ? $"<a:prstDash val=\"{dash}\"/>" : "")}</a:ln>";
    }

    /// <summary>
    /// Reads a color. Lines and markers have only those of the palette; the color they were chosen for stands with the filling of
    /// the series, even when nothing is filled. It counts as long as the one of the palette is the closest to it.
    /// </summary>
    private uint Exact(BiffReader r, uint? exact)
    {
        var color = (uint)(r.U8() << 16 | r.U8() << 8 | r.U8());
        r.Skip(1);
        if (exact is not { } wanted) return color;
        static int Distance(uint a, uint b)
        {
            int red = (int)(a >> 16 & 255) - (int)(b >> 16 & 255), green = (int)(a >> 8 & 255) - (int)(b >> 8 & 255), blue = (int)(a & 255) - (int)(b & 255);
            return red * red + green * green + blue * blue;
        }
        var closest = Enumerable.Range(8, 56).Select(i => _book.Styles.PaletteColor(i) ?? 0).MinBy(c => Distance(c, wanted));
        return Distance(closest, wanted) == Distance(color, wanted) ? wanted : color;
    }

    private uint? ExactOf(Node? format) => format?.Child(FillEffect) is { } effect && Effect(effect) is { } options && options.Has(0x181) ? _look.Rgb(options.Get(0x181)) : null;

    private EscherOptions Effect(Node effect)
    {
        var shape = new EscherRecord();
        shape.Children.AddRange(EscherRecord.Read(_book.Data.AsMemory(effect.Record.At, effect.Record.Length)));
        return new EscherOptions(shape);
    }

    private string FillXml(Node? area, Node? effect)
    {
        if (area is null) return "";
        var r = Reader(area);
        int red = r.U8(), green = r.U8(), blue = r.U8();
        r.Skip(1);
        int red2 = r.U8(), green2 = r.U8(), blue2 = r.U8();
        r.Skip(1);
        var pattern = r.U16();
        if (pattern == 0) return "<a:noFill/>";
        if (effect is not null)
        {
            var options = Effect(effect);
            if (options.Has(0x180) || options.Has(0x181)) return _look.Fill(options);
        }
        if (pattern == 1) return $"<a:solidFill><a:srgbClr val=\"{red:X2}{green:X2}{blue:X2}\"/></a:solidFill>";
        var name = pattern switch { 2 => "pct50", 3 => "pct75", 4 => "pct25", 5 => "dkHorz", 6 => "dkVert", 7 => "dkDnDiag", 8 => "dkUpDiag", 9 => "smCheck", 10 => "trellis", 11 => "ltHorz", 12 => "ltVert", 13 => "ltDnDiag",
            14 => "ltUpDiag", 15 => "smGrid", 16 => "openDmnd", 17 => "pct10", _ => "pct5" };
        return $"<a:pattFill prst=\"{name}\"><a:fgClr><a:srgbClr val=\"{red:X2}{green:X2}{blue:X2}\"/></a:fgClr><a:bgClr><a:srgbClr val=\"{red2:X2}{green2:X2}{blue2:X2}\"/></a:bgClr></a:pattFill>";
    }

    private string BoxXml(Node frame) => $"<c:spPr>{FillXml(frame.Child(AreaFormat), frame.Child(FillEffect))}{LineXml(frame.Child(LineFormat))}</c:spPr>";

    private string FontXml(int number, string element) => _book.Styles.DrawingFont(number) is { } f
        ? $"<a:{element} sz=\"{(int)Math.Round(f.Size * 100)}\" b=\"{(f.Bold ? 1 : 0)}\" i=\"{(f.Italic ? 1 : 0)}\"{(f.Underline ? " u=\"sng\"" : "")}>{(f.Color is { } c ? $"<a:solidFill><a:srgbClr val=\"{c:X6}\"/></a:solidFill>" : "")}<a:latin typeface=\"{XlsXml.Attr(f.Name)}\"/></a:{element}>"
        : $"<a:{element}/>";

    private string TextLook(int font, int turn) => $"<c:txPr><a:bodyPr{TurnXml(turn)}/><a:lstStyle/><a:p><a:pPr>{FontXml(font, "defRPr")}</a:pPr><a:endParaRPr lang=\"en-US\"/></a:p></c:txPr>";

    /// <summary>The stored angle counts up to 90, then from there down again; 255 stands for letters one below another.</summary>
    private static string TurnXml(int turn) => turn switch { > 0 and <= 90 => $" rot=\"{-turn * 60000}\"", > 90 and <= 180 => $" rot=\"{(turn - 90) * 60000}\"", 255 => " vert=\"wordArtVert\"", _ => "" };

    private string TitleXml(Node text)
    {
        var words = text.Child(SeriesText) is { } t ? NameOf(t) : "";
        if (words.Length == 0) return "";
        var turn = text.Record.Length >= 32 ? First(text, 30) : 0;
        var font = text.Child(FontX) is { } f ? First(f) : 0;
        var lines = string.Concat(words.Replace("\r\n", "\n").Split('\n', '\r').Select(l => $"<a:p><a:pPr>{FontXml(font, "defRPr")}</a:pPr><a:r>{FontXml(font, "rPr")}<a:t>{XlsXml.Text(l)}</a:t></a:r></a:p>"));
        return $"<c:title><c:tx><c:rich><a:bodyPr{TurnXml(turn)}/><a:lstStyle/>{lines}</c:rich></c:tx><c:overlay val=\"0\"/></c:title>";
    }

    private string NameOf(Node text)
    {
        var r = Reader(text);
        r.Skip(2);
        return r.ShortText();
    }

    private string LegendXml(Node legend)
    {
        var r = Reader(legend);
        int x = r.I32(), y = r.I32();
        r.Skip(8);
        // where it is docked; a legend put somewhere by hand goes to the nearest side
        var place = r.U8() switch { 0 => "b", 1 => "tr", 2 => "t", 3 => "r", 4 => "l", _ => x > 2600 ? "r" : y > 2600 ? "b" : y < 600 && x > 600 ? "t" : x < 600 ? "l" : "r" };
        var text = legend.Child(Text)?.Child(FontX) is { } f ? TextLook(First(f), 0) : "";
        return $"<c:legend><c:legendPos val=\"{place}\"/><c:overlay val=\"0\"/>{(legend.Child(Frame) is { } frame ? BoxXml(frame) : "")}{text}</c:legend>";
    }

    // ───────────── series ─────────────

    private void GroupXml(StringBuilder sb, Group g, bool is3d)
    {
        var varied = (First(g.Node, 16) & 1) != 0 ? 1 : 0;
        var kind = Reader(g.Kind);
        var axes = $"<c:axId val=\"{AxisId(g.Axes, 0)}\"/><c:axId val=\"{AxisId(g.Axes, 1)}\"/>";
        var ending = is3d ? "3DChart" : "Chart";
        static string Grouping(bool stacked, bool percent, string usual) => $"<c:grouping val=\"{(percent ? "percentStacked" : stacked ? "stacked" : usual)}\"/>";
        var extra = g.Node.All(ChartLine).Select(l => First(l)).ToList();
        switch (g.Kind.Type)
        {
            case Bar:
                int overlap = kind.I16(), gap = kind.U16(), look = kind.U16();
                var cluster = !is3d || (g.Node.Child(Chart3d) is { } view && (First(view, 12) & 2) != 0);
                sb.Append($"<c:bar{ending}><c:barDir val=\"{((look & 1) != 0 ? "bar" : "col")}\"/>{Grouping((look & 2) != 0, (look & 4) != 0, cluster ? "clustered" : "standard")}<c:varyColors val=\"{varied}\"/>");
                SeriesOf(sb, g, Bar);
                sb.Append($"<c:gapWidth val=\"{Math.Clamp(gap, 0, 500)}\"/>");
                if (!is3d && overlap != 0) sb.Append($"<c:overlap val=\"{Math.Clamp(-overlap, -100, 100)}\"/>");
                if (extra.Contains(2) && !is3d) sb.Append("<c:serLines/>");
                sb.Append(axes).Append(is3d && !cluster ? $"<c:axId val=\"{AxisId(g.Axes, 2)}\"/>" : is3d ? "<c:axId val=\"0\"/>" : "").Append($"</c:bar{ending}>");
                break;
            case LineType:
                var line = kind.U16();
                sb.Append($"<c:line{ending}>{Grouping((line & 1) != 0, (line & 2) != 0, "standard")}<c:varyColors val=\"{varied}\"/>");
                SeriesOf(sb, g, LineType);
                if (extra.Contains(0)) sb.Append("<c:dropLines/>");
                if (extra.Contains(1) && !is3d) sb.Append("<c:hiLowLines/>");
                if (g.Node.All(DropBar).ToList() is { Count: 2 } bars && !is3d)
                    sb.Append($"<c:upDownBars><c:gapWidth val=\"{Math.Min(First(bars[0]), 500)}\"/><c:upBars>{BoxXml(bars[0])}</c:upBars><c:downBars>{BoxXml(bars[1])}</c:downBars></c:upDownBars>");
                if (!is3d) sb.Append("<c:marker val=\"1\"/>");
                sb.Append(axes).Append(is3d ? $"<c:axId val=\"{AxisId(g.Axes, 2)}\"/>" : "").Append($"</c:line{ending}>");
                break;
            case Area:
                var area = kind.U16();
                sb.Append($"<c:area{ending}>{Grouping((area & 1) != 0, (area & 2) != 0, "standard")}<c:varyColors val=\"{varied}\"/>");
                SeriesOf(sb, g, Area);
                if (extra.Contains(0)) sb.Append("<c:dropLines/>");
                sb.Append(axes).Append(is3d ? $"<c:axId val=\"{AxisId(g.Axes, 2)}\"/>" : "").Append($"</c:area{ending}>");
                break;
            case Pie:
                int start = kind.U16(), hole = kind.U16();
                var name = hole > 0 ? "doughnutChart" : is3d ? "pie3DChart" : "pieChart";
                sb.Append($"<c:{name}><c:varyColors val=\"{varied}\"/>");
                SeriesOf(sb, g, Pie);
                if (hole > 0 || !is3d) sb.Append($"<c:firstSliceAng val=\"{start % 360}\"/>");
                if (hole > 0) sb.Append($"<c:holeSize val=\"{Math.Clamp(hole, 10, 90)}\"/>");
                sb.Append($"</c:{name}>");
                break;
            case PieOfPie:
                int second = kind.U8(), auto = kind.U8(), split = kind.U16(), points = kind.U16(), percent = kind.U16(), size = kind.U16(), space = kind.U16();
                sb.Append($"<c:ofPieChart><c:ofPieType val=\"{(second == 2 ? "bar" : "pie")}\"/><c:varyColors val=\"{varied}\"/>");
                SeriesOf(sb, g, Pie);
                sb.Append($"<c:gapWidth val=\"{Math.Min(space, 500)}\"/>");
                if (auto == 0 && split is 0 or 2) sb.Append($"<c:splitType val=\"{(split == 0 ? "pos" : "percent")}\"/><c:splitPos val=\"{(split == 0 ? points : percent)}\"/>");
                sb.Append($"<c:secondPieSize val=\"{Math.Clamp(size, 5, 200)}\"/><c:serLines/></c:ofPieChart>");
                break;
            case Scatter:
                int ratio = kind.U16(), sizes = kind.U16(), bubbles = kind.U16();
                if ((bubbles & 1) != 0)
                {
                    sb.Append($"<c:bubbleChart><c:varyColors val=\"{varied}\"/>");
                    SeriesOf(sb, g, Bubble);
                    sb.Append($"<c:bubbleScale val=\"{Math.Min(ratio, 300)}\"/><c:showNegBubbles val=\"{bubbles >> 1 & 1}\"/>{(sizes == 2 ? "<c:sizeRepresents val=\"w\"/>" : "")}{axes}</c:bubbleChart>");
                    break;
                }
                sb.Append($"<c:scatterChart><c:scatterStyle val=\"lineMarker\"/><c:varyColors val=\"{varied}\"/>");
                SeriesOf(sb, g, Scatter);
                sb.Append(axes).Append("</c:scatterChart>");
                break;
            case Radar or RadarArea:
                var marked = Members(g).Any(s => s.All(DataFormat).Any(d => d.Child(MarkerFormat) is { } m && First(m, 8) != 0));
                sb.Append($"<c:radarChart><c:radarStyle val=\"{(g.Kind.Type == RadarArea ? "filled" : marked ? "marker" : "standard")}\"/><c:varyColors val=\"{varied}\"/>");
                SeriesOf(sb, g, Radar);
                sb.Append(axes).Append("</c:radarChart>");
                break;
            case Surface:
                var filled = (kind.U16() & 1) != 0;
                sb.Append($"<c:surface{ending}><c:wireframe val=\"{(filled ? 0 : 1)}\"/>");
                SeriesOf(sb, g, Surface);
                sb.Append(axes).Append($"<c:axId val=\"{AxisId(g.Axes, 2)}\"/></c:surface{ending}>");
                break;
        }
    }

    /// <summary>The series drawn by a group; trend lines and error bars are series too, but belong to another one.</summary>
    private IEnumerable<Node> Members(Group g) => _series.Where(s => s.Child(SeriesParent) is null && (s.Child(SeriesGroup) is { } to ? First(to) : 0) == g.Index);

    private void SeriesOf(StringBuilder sb, Group g, int type)
    {
        foreach (var s in Members(g))
        {
            var index = _series.IndexOf(s);
            var format = s.All(DataFormat).FirstOrDefault(d => First(d) == 0xFFFF);
            var order = format is null ? index : First(format, 4);
            format ??= g.Node.Child(DataFormat);
            sb.Append($"<c:ser><c:idx val=\"{index}\"/><c:order val=\"{order}\"/>{NameXml(s)}");
            var lines = type is LineType or Scatter or Radar;
            var automatic = format is null || (format.Child(LineFormat) is null && format.Child(AreaFormat) is null);
            if (type is not Pie) sb.Append(automatic ? AutomaticLook(order, lines) : $"<c:spPr>{(lines ? "" : FillXml(format!.Child(AreaFormat), format.Child(FillEffect)))}{LineXml(format!.Child(LineFormat), lines ? ExactOf(format) : null)}</c:spPr>");
            else if (format?.Child(PieFormat) is { } apart && First(apart) is > 0 and var distance) sb.Append($"<c:explosion val=\"{distance}\"/>");
            if (type is Bar or Bubble) sb.Append("<c:invertIfNegative val=\"0\"/>");
            if (lines) sb.Append(format?.Child(MarkerFormat) is { } marker ? MarkerXml(marker, ExactOf(format)) : type == Radar ? "" : AutomaticMarker(order));
            foreach (var point in s.All(DataFormat).Where(d => First(d) != 0xFFFF).OrderBy(d => First(d)))
            {
                if (point.Child(LineFormat) is null && point.Child(AreaFormat) is null && point.Child(PieFormat) is null) continue;
                var out2 = point.Child(PieFormat) is { } p && First(p) is > 0 and var d2 ? $"<c:explosion val=\"{d2}\"/>" : "";
                sb.Append($"<c:dPt><c:idx val=\"{First(point)}\"/>{(lines && point.Child(MarkerFormat) is { } m ? MarkerXml(m, ExactOf(point)) : "")}<c:bubble3D val=\"0\"/>{out2}<c:spPr>{(lines ? "" : FillXml(point.Child(AreaFormat), point.Child(FillEffect)))}{LineXml(point.Child(LineFormat), lines ? ExactOf(point) : null)}</c:spPr></c:dPt>");
            }
            sb.Append(LabelsXml(s, index, format, type));
            if (type is Bar or LineType or Area or Scatter or Bubble) AddedLines(sb, index, type);
            var bubble = type == Bubble;
            sb.Append(DataXml(s, index, 2, type == Scatter || bubble ? "xVal" : "cat")).Append(DataXml(s, index, 1, type == Scatter || bubble ? "yVal" : "val"));
            if (bubble) sb.Append(DataXml(s, index, 3, "bubbleSize")).Append("<c:bubble3D val=\"0\"/>");
            if (type is LineType or Scatter) sb.Append($"<c:smooth val=\"{(format?.Child(SeriesLook) is { } soft ? First(soft) & 1 : 0)}\"/>");
            sb.Append("</c:ser>");
        }
    }

    /// <summary>Where a file leaves the colors to Excel, they come from two rows of the palette.</summary>
    private string AutomaticLook(int order, bool line)
    {
        var color = (_book.Styles.PaletteColor((line ? 32 : 24) + order % 8) ?? 0).ToString("X6", CultureInfo.InvariantCulture);
        return line ? $"<c:spPr><a:ln w=\"9525\"><a:solidFill><a:srgbClr val=\"{color}\"/></a:solidFill></a:ln></c:spPr>"
            : $"<c:spPr><a:solidFill><a:srgbClr val=\"{color}\"/></a:solidFill><a:ln w=\"9525\"><a:solidFill><a:srgbClr val=\"000000\"/></a:solidFill></a:ln></c:spPr>";
    }

    private string AutomaticMarker(int order)
    {
        var color = $"<a:solidFill><a:srgbClr val=\"{_book.Styles.PaletteColor(32 + order % 8) ?? 0:X6}\"/></a:solidFill>";
        return $"<c:marker><c:symbol val=\"{Markers[(order + 1) % 9 + 1]}\"/><c:size val=\"5\"/><c:spPr>{color}<a:ln w=\"9525\">{color}</a:ln></c:spPr></c:marker>";
    }

    private string MarkerXml(Node marker, uint? exact)
    {
        var r = Reader(marker);
        string line = $"<a:solidFill><a:srgbClr val=\"{Exact(r, exact):X6}\"/></a:solidFill>", fill = $"<a:solidFill><a:srgbClr val=\"{Exact(r, exact):X6}\"/></a:solidFill>";
        int kind = r.U16(), flags = r.U16();
        r.Skip(4);
        var size = r.Left >= 4 ? r.I32() / 20 : 5;
        if (kind == 0) return "<c:marker><c:symbol val=\"none\"/></c:marker>";
        return $"<c:marker><c:symbol val=\"{Markers.ElementAtOrDefault(kind) ?? "square"}\"/><c:size val=\"{Math.Clamp(size, 2, 72)}\"/><c:spPr>{((flags & 0x10) != 0 ? "<a:noFill/>" : fill)}<a:ln w=\"9525\">{((flags & 0x20) != 0 ? "<a:noFill/>" : line)}</a:ln></c:spPr></c:marker>";
    }

    private string NameXml(Node s)
    {
        var at = s.Children.FindIndex(c => c.Type == Source && Reader(c).U8() == 0);
        if (at < 0) return "";
        var text = at + 1 < s.Children.Count && s.Children[at + 1].Type == SeriesText ? NameOf(s.Children[at + 1]) : "";
        if (Reference(s.Children[at]) is { } formula) return $"<c:tx><c:strRef><c:f>{XlsXml.Text(formula)}</c:f>{(text.Length > 0 ? $"<c:strCache><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>{XlsXml.Text(text)}</c:v></c:pt></c:strCache>" : "")}</c:strRef></c:tx>";
        return text.Length > 0 ? $"<c:tx><c:v>{XlsXml.Text(text)}</c:v></c:tx>" : "";
    }

    /// <summary>The cells a piece of a chart is taken from; null when it holds its data itself.</summary>
    private string? Reference(Node source)
    {
        var r = Reader(source);
        r.Skip(1);
        if (r.U8() != 2) return null;
        r.Skip(4);
        var length = r.U16();
        return length == 0 ? null : XlsFormula.ToText(_book, r.Bytes(length), length);
    }

    private string DataXml(Node s, int index, int kind, string element)
    {
        var values = _cache.GetValueOrDefault((kind, index)) ?? [];
        var formula = s.All(Source).FirstOrDefault(c => Reader(c).U8() == kind) is { } source ? Reference(source) : null;
        if (formula is null && values.Count == 0) return "";
        var isText = kind == 2 && element == "cat" && values.Values.Any(v => v.IsText);
        var count = values.Count == 0 ? 0 : values.Keys.Max() + 1;
        var points = string.Concat(values.Where(v => isText || !v.Value.IsText).Select(v => $"<c:pt idx=\"{v.Key}\"><c:v>{XlsXml.Text(v.Value.Text)}</c:v></c:pt>"));
        var inner = (isText ? "" : "<c:formatCode>General</c:formatCode>") + $"<c:ptCount val=\"{count}\"/>{points}";
        var type = isText ? "str" : "num";
        // names of points are texts even where they are written as numbers of a list of its own
        return formula is null ? $"<c:{element}><c:{type}Lit>{inner}</c:{type}Lit></c:{element}>"
            : $"<c:{element}><c:{type}Ref><c:f>{XlsXml.Text(formula)}</c:f>{(count > 0 ? $"<c:{type}Cache>{inner}</c:{type}Cache>" : "")}</c:{type}Ref></c:{element}>";
    }

    private string LabelsXml(Node s, int index, Node? format, int type)
    {
        bool value = false, name = false, percent = false, series = false, size = false;
        var font = "";
        if (format?.Child(AttachedLabel) is { } attached && First(attached) is var flags)
            (value, percent, name, size, series) = ((flags & 1) != 0, (flags & 6) != 0, (flags & 0x14) != 0, (flags & 0x20) != 0, (flags & 0x40) != 0);
        foreach (var text in _top.Where(n => n.Type == Chart).SelectMany(c => c.All(Text)))
        {
            if (text.Child(ObjectLink) is not { } link || First(link) != 4 || First(link, 2) != index) continue;
            var look = First(text, 24);
            if (First(link, 4) == 0xFFFF)
            {
                (value, percent, name, size) = (value || (look & 4) != 0, percent || (look & 0x1800) != 0, name || (look & 0x4800) != 0, size || (look & 0x2000) != 0);
                if (text.Child(FontX) is { } f) font = TextLook(First(f), 0);
            }
        }
        if (!(value || name || percent || series || size)) return "";
        return $"<c:dLbls>{font}<c:showLegendKey val=\"0\"/><c:showVal val=\"{(value ? 1 : 0)}\"/><c:showCatName val=\"{(name ? 1 : 0)}\"/><c:showSerName val=\"{(series ? 1 : 0)}\"/><c:showPercent val=\"{(percent && type == Pie ? 1 : 0)}\"/><c:showBubbleSize val=\"{(size ? 1 : 0)}\"/></c:dLbls>";
    }

    /// <summary>Trend lines and error bars of a series.</summary>
    private void AddedLines(StringBuilder sb, int index, int type)
    {
        var added = _series.Where(s => s.Child(SeriesParent) is { } parent && First(parent) == index + 1).ToList();
        foreach (var s in added.Where(s => s.Child(Trend) is not null))
        {
            var r = Reader(s.Child(Trend)!);
            int kind = r.U8(), order = r.U8();
            var cross = r.F64();
            int equation = r.U8(), fit = r.U8();
            double ahead = r.F64(), back = r.F64();
            var name = kind switch { 1 => "exp", 2 => "log", 3 => "power", 4 => "movingAvg", _ => order <= 1 ? "linear" : "poly" };
            sb.Append($"<c:trendline><c:spPr>{LineXml(s.All(DataFormat).FirstOrDefault()?.Child(LineFormat))}</c:spPr><c:trendlineType val=\"{name}\"/>");
            if (name == "poly") sb.Append($"<c:order val=\"{Math.Clamp(order, 2, 6)}\"/>");
            if (name == "movingAvg") sb.Append($"<c:period val=\"{Math.Max(2, order)}\"/>");
            if (ahead > 0) sb.Append($"<c:forward val=\"{N(ahead)}\"/>");
            if (back > 0) sb.Append($"<c:backward val=\"{N(back)}\"/>");
            if (double.IsFinite(cross)) sb.Append($"<c:intercept val=\"{N(cross)}\"/>");
            sb.Append($"<c:dispRSqr val=\"{fit & 1}\"/><c:dispEq val=\"{equation & 1}\"/></c:trendline>");
        }
        // both directions of the bars are kept as series of their own
        foreach (var pair in added.Where(s => s.Child(ErrorBar) is not null).GroupBy(s => Reader(s.Child(ErrorBar)!).U8() <= 2))
        {
            var r = Reader(pair.First().Child(ErrorBar)!);
            var direction = r.U8();
            int source = r.U8(), end = r.U8();
            r.Skip(1);
            var value = r.F64();
            if (source is not (1 or 2 or 3 or 5)) continue; // bars with a value for each point
            var sides = pair.Select(s => Reader(s.Child(ErrorBar)!).U8() % 2).Distinct().Count() > 1 ? "both" : direction % 2 == 1 ? "plus" : "minus";
            sb.Append($"<c:errBars>{(type is Scatter or Bubble ? $"<c:errDir val=\"{(pair.Key ? "x" : "y")}\"/>" : "")}<c:errBarType val=\"{sides}\"/><c:errValType val=\"{source switch { 1 => "percentage", 2 => "fixedVal", 3 => "stdDev", _ => "stdErr" }}\"/>"
                + $"<c:noEndCap val=\"{(end == 0 ? 1 : 0)}\"/>{(source == 5 ? "" : $"<c:val val=\"{N(value)}\"/>")}<c:spPr>{LineXml(pair.First().All(DataFormat).FirstOrDefault()?.Child(LineFormat))}</c:spPr></c:errBars>");
        }
    }

    // ───────────── axes ─────────────

    private static int AxisId(int parent, int axis) => 50000 + parent * 10 + axis;

    private void AxesXml(StringBuilder sb, Node chart, List<Group> groups, int which, bool is3d)
    {
        if (chart.All(AxisParent).FirstOrDefault(p => First(p) == which) is not { } parent) return;
        var mine = groups.Where(g => g.Axes == which).ToList();
        var points = mine.Exists(g => g.Kind.Type == Scatter);
        var lying = mine.Exists(g => g.Kind.Type == Bar && (First(g.Kind, 4) & 1) != 0);
        var axes = parent.All(Axis).ToDictionary(a => First(a));
        string?[] sides = lying ? ["l", which == 0 ? "b" : "t"] : ["b", which == 0 ? "l" : "r"];
        var depth = is3d && mine.Exists(g => g.Kind.Type is LineType or Area or Surface || (g.Kind.Type == Bar && g.Node.Child(Chart3d) is { } v && (First(v, 12) & 2) == 0));
        AxisXml(sb, parent, axes.GetValueOrDefault(0), axes.GetValueOrDefault(1), which, 0, sides[0]!, points, mine);
        AxisXml(sb, parent, axes.GetValueOrDefault(1), axes.GetValueOrDefault(0), which, 1, sides[1]!, true, mine);
        if (depth) AxisXml(sb, parent, axes.GetValueOrDefault(2), axes.GetValueOrDefault(0), which, 2, "b", false, mine);
    }

    private void AxisXml(StringBuilder sb, Node parent, Node? axis, Node? other, int which, int number, string side, bool isValue, List<Group> groups)
    {
        int max = 0, min = 0;
        string scale = "", units = "", between = "between";
        var element = number == 2 ? "serAx" : isValue ? "valAx" : "catAx";
        var reversed = false;
        var labels = "";
        if (axis?.Child(ValueRange) is { } range)
        {
            var r = Reader(range);
            double low = r.F64(), high = r.F64(), major = r.F64(), minor = r.F64();
            r.Skip(8);
            var flags = r.U16();
            var log = (flags & 0x20) != 0;
            double Real(double v) => log ? Math.Pow(10, v) : v; // limits of a logarithmic axis are kept as powers
            reversed = (flags & 0x40) != 0;
            (min, max) = (flags & 1, flags & 2);
            scale = (log ? "<c:logBase val=\"10\"/>" : "") + $"<c:orientation val=\"{(reversed ? "maxMin" : "minMax")}\"/>" + (max == 0 ? $"<c:max val=\"{N(Real(high))}\"/>" : "") + (min == 0 ? $"<c:min val=\"{N(Real(low))}\"/>" : "");
            units = ((flags & 4) == 0 && major > 0 ? $"<c:majorUnit val=\"{N(Real(major))}\"/>" : "") + ((flags & 8) == 0 && minor > 0 ? $"<c:minorUnit val=\"{N(Real(minor))}\"/>" : "");
        }
        else if (axis?.Child(CategoryRange) is { } categories)
        {
            var r = Reader(categories);
            r.Skip(2);
            int every = r.U16(), mark = r.U16(), flags = r.U16();
            reversed = (flags & 4) != 0;
            labels = (every > 1 ? $"<c:tickLblSkip val=\"{every}\"/>" : "") + (mark > 1 ? $"<c:tickMarkSkip val=\"{mark}\"/>" : "");
        }
        if (scale.Length == 0) scale = $"<c:orientation val=\"{(reversed ? "maxMin" : "minMax")}\"/>";
        if (isValue && other?.Child(CategoryRange) is { } beside && (First(beside, 6) & 1) == 0) between = "midCat";
        if (isValue && groups.Exists(g => g.Kind.Type == Scatter)) between = "midCat";
        // the place where this axis crosses the other one is kept with the other one
        var cross = "<c:crosses val=\"autoZero\"/>";
        if (other?.Child(ValueRange) is { } values)
        {
            var r = Reader(values);
            r.Skip(32);
            var at = r.F64();
            var flags = r.U16();
            if ((flags & 0x80) != 0) cross = "<c:crosses val=\"max\"/>";
            else if ((flags & 0x10) == 0) cross = $"<c:crossesAt val=\"{N((flags & 0x20) != 0 ? Math.Pow(10, at) : at)}\"/>";
        }
        else if (other?.Child(CategoryRange) is { } place)
        {
            if ((First(place, 6) & 2) != 0) cross = "<c:crosses val=\"max\"/>";
            else if (First(place) > 1) cross = $"<c:crossesAt val=\"{First(place)}\"/>";
        }
        string line = "", grid = "", fine = "";
        for (var i = 0; axis is not null && i < axis.Children.Count; i++)
        {
            if (axis.Children[i].Type != AxisLine || axis.Children.Skip(i + 1).TakeWhile(c => c.Type != AxisLine).FirstOrDefault(c => c.Type == LineFormat) is not { } look) continue;
            var xml = $"<c:spPr>{LineXml(look)}</c:spPr>";
            switch (First(axis.Children[i]))
            {
                case 0: line = xml; break;
                case 1: grid = $"<c:majorGridlines>{xml}</c:majorGridlines>"; break;
                case 2: fine = $"<c:minorGridlines>{xml}</c:minorGridlines>"; break;
            }
        }
        string major2 = "out", minor2 = "none", position = "nextTo";
        var turn = 0;
        if (axis?.Child(Tick) is { } tick)
        {
            var r = Reader(tick);
            static string Mark(int t) => t switch { 0 => "none", 1 => "in", 2 => "out", _ => "cross" };
            (major2, minor2) = (Mark(r.U8()), Mark(r.U8()));
            position = r.U8() switch { 0 => "none", 1 => "low", 2 => "high", _ => "nextTo" };
            if (tick.Record.Length >= 30) turn = First(tick, 28);
        }
        var title = parent.All(Text).FirstOrDefault(t => Linked(t) == (number == 0 ? 3 : number == 1 ? 2 : 7));
        var format = axis?.Child(NumberFormat) is { } f && _book.Styles.NumberFormatCode(First(f)) is { } code ? $"<c:numFmt formatCode=\"{XlsXml.Attr(code)}\" sourceLinked=\"0\"/>" : "<c:numFmt formatCode=\"General\" sourceLinked=\"1\"/>";
        var font = axis?.Child(FontX) is { } fx ? First(fx) : -1;
        // the second pair of axes has a hidden one more often than not
        var gone = axis is null || (which == 1 && number == 0 && line.Contains("noFill", StringComparison.Ordinal));
        sb.Append($"<c:{element}><c:axId val=\"{AxisId(which, number)}\"/><c:scaling>{scale}</c:scaling><c:delete val=\"{(gone ? 1 : 0)}\"/><c:axPos val=\"{side}\"/>{grid}{fine}{(title is null ? "" : TitleXml(title))}{format}"
            + $"<c:majorTickMark val=\"{major2}\"/><c:minorTickMark val=\"{minor2}\"/><c:tickLblPos val=\"{position}\"/>{line}{(font >= 0 ? TextLook(font, turn) : "")}<c:crossAx val=\"{AxisId(which, number == 0 ? 1 : 0)}\"/>{cross}");
        sb.Append(element switch { "valAx" => $"<c:crossBetween val=\"{between}\"/>{units}", "catAx" => $"<c:auto val=\"1\"/><c:lblAlgn val=\"ctr\"/><c:lblOffset val=\"100\"/>{labels}<c:noMultiLvlLbl val=\"0\"/>", _ => labels });
        sb.Append($"</c:{element}>");
    }
}
