using System.Globalization;
using System.Text;

namespace SlidesCorpus.Xml;

/// <summary>One series: its kind (null = the kind of the chart) lets a chart mix columns and lines.</summary>
public sealed record Series(string Name, double[] Values)
{
    public string? Kind { get; init; }

    /// <summary>On the second value axis.</summary>
    public bool Second { get; init; }

    public string? Color { get; init; }

    /// <summary>x values of a scatter chart; the bubble sizes of a bubble chart are <see cref="Sizes"/>.</summary>
    public double[]? X { get; init; }

    public double[]? Sizes { get; init; }

    public bool Smooth { get; init; }

    public string Extra { get; init; } = "";
}

/// <summary>
/// A chart with its data as an embedded workbook. Kinds: col, colStacked, col100, bar, barStacked, line, lineMarkers, area, areaStacked,
/// pie, doughnut, scatter, scatterLines, bubble, radar.
/// </summary>
public sealed record ChartSpec(string Kind, string? Title, string[] Categories, params Series[] Series)
{
    public string Legend { get; init; } = "b";

    public string? Labels { get; init; }

    public string Format { get; init; } = "General";

    public string? AxisTitle { get; init; }

    public string? CategoryTitle { get; init; }

    public int GapWidth { get; init; } = 150;

    public double? Min { get; init; }

    public double? Max { get; init; }

    public string TextColor { get; init; } = "tx1 lumMod=65000 lumOff=35000";

    public string? LabelColor { get; init; }

    /// <summary>Pie slice pulled out.</summary>
    public int Exploded { get; init; } = -1;

    public bool Trendline { get; init; }

    private static string F(double v) => v.ToString("R", CultureInfo.InvariantCulture);

    private static string Col(int i) => ((char)('A' + i)).ToString();

    private bool IsXy => Kind is "scatter" or "scatterLines" or "bubble";

    private static string Line(double w, string color) => $"<a:ln w=\"{Xt.Emu(w)}\" cap=\"rnd\">{Dml.Solid(color)}<a:round/></a:ln>";

    private string Text(double size, bool bold = false, int rot = int.MinValue) => $"<c:txPr><a:bodyPr{(rot == int.MinValue ? "" : $" rot=\"{rot}\" vert=\"horz\"")}/><a:lstStyle/><a:p><a:pPr><a:defRPr sz=\"{(int)(size * 100)}\" b=\"{(bold ? 1 : 0)}\">{Dml.Solid(TextColor)}<a:latin typeface=\"+mn-lt\"/></a:defRPr></a:pPr><a:endParaRPr lang=\"{Txt.Lang}\"/></a:p></c:txPr>";

    private string TitleXml(string text, double size, bool turned = false) => $"<c:title><c:tx><c:rich><a:bodyPr{(turned ? " rot=\"-5400000\" vert=\"horz\"" : "")}/><a:lstStyle/><a:p><a:pPr><a:defRPr sz=\"{(int)(size * 100)}\" b=\"0\">{Dml.Solid(TextColor)}</a:defRPr></a:pPr><a:r><a:rPr lang=\"{Txt.Lang}\" sz=\"{(int)(size * 100)}\" b=\"0\">{Dml.Solid(TextColor)}</a:rPr><a:t>{Xt.Esc(text)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val=\"0\"/></c:title>";

    private static string NumRef(string formula, double[] values, string format) => $"<c:numRef><c:f>{formula}</c:f><c:numCache><c:formatCode>{Xt.Esc(format)}</c:formatCode><c:ptCount val=\"{values.Length}\"/>{string.Concat(values.Select((v, i) => double.IsNaN(v) ? "" : $"<c:pt idx=\"{i}\"><c:v>{F(v)}</c:v></c:pt>"))}</c:numCache></c:numRef>";

    private string SeriesXml(int i, string kind)
    {
        var s = Series[i];
        var n = Categories.Length;
        var color = s.Color ?? "accent" + (i % 6 + 1);
        var round = kind is "pie" or "doughnut";
        var line = kind is "line" or "lineMarkers" or "scatterLines" or "radar";
        // Scatter data take two columns each: x and y; a bubble chart three.
        var step = kind == "bubble" ? 3 : 2;
        var yCol = IsXy ? Col(i * step + 1) : Col(i + 1);
        var rows = IsXy ? s.Values.Length : n;
        var sb = new StringBuilder($"<c:ser><c:idx val=\"{i}\"/><c:order val=\"{i}\"/><c:tx><c:strRef><c:f>Sheet1!${yCol}$1</c:f><c:strCache><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>{Xt.Esc(s.Name)}</c:v></c:pt></c:strCache></c:strRef></c:tx>");
        if (!round)
            sb.Append("<c:spPr>").Append(line ? Line(2.25, color) : kind == "scatter" ? "<a:ln w=\"25400\" cap=\"rnd\"><a:noFill/><a:round/></a:ln>" : kind == "bubble" ? Dml.Solid(color + " alpha=70000") + Dml.NoLine : Dml.Solid(color) + Dml.NoLine).Append("</c:spPr>");
        var marker = kind is "lineMarkers" or "scatter" or "scatterLines" ? $"<c:marker><c:symbol val=\"circle\"/><c:size val=\"6\"/><c:spPr>{Dml.Solid(color)}<a:ln w=\"9525\">{Dml.Solid(color)}</a:ln></c:spPr></c:marker>" : "<c:marker><c:symbol val=\"none\"/></c:marker>";
        if (kind.StartsWith("col", StringComparison.Ordinal) || kind.StartsWith("bar", StringComparison.Ordinal) || kind == "bubble") sb.Append("<c:invertIfNegative val=\"0\"/>");
        else if (kind.StartsWith("line", StringComparison.Ordinal) || kind.StartsWith("scatter", StringComparison.Ordinal) || kind == "radar") sb.Append(marker);
        if (round)
            for (var p = 0; p < n; p++)
                sb.Append($"<c:dPt><c:idx val=\"{p}\"/><c:bubble3D val=\"0\"/>{(p == Exploded ? "<c:explosion val=\"12\"/>" : "")}<c:spPr>{Dml.Solid("accent" + (p % 6 + 1) + (p > 5 ? " lumMod=60000" : ""))}<a:ln w=\"19050\">{Dml.Solid("bg1")}</a:ln></c:spPr></c:dPt>");
        if (Labels is not null) sb.Append(LabelsXml(kind));
        if (Trendline && kind is "scatter" or "lineMarkers" && Trendline) sb.Append($"<c:trendline><c:spPr><a:ln w=\"19050\" cap=\"rnd\">{Dml.Solid(color)}<a:prstDash val=\"sysDot\"/></a:ln></c:spPr><c:trendlineType val=\"linear\"/><c:dispRSqr val=\"0\"/><c:dispEq val=\"0\"/></c:trendline>");
        sb.Append(s.Extra);
        if (IsXy)
        {
            sb.Append($"<c:xVal>{NumRef($"Sheet1!${Col(i * step)}$2:${Col(i * step)}${rows + 1}", s.X!, "General")}</c:xVal><c:yVal>{NumRef($"Sheet1!${yCol}$2:${yCol}${rows + 1}", s.Values, Format)}</c:yVal>");
            sb.Append(kind == "bubble" ? $"<c:bubbleSize>{NumRef($"Sheet1!${Col(i * step + 2)}$2:${Col(i * step + 2)}${rows + 1}", s.Sizes!, "General")}</c:bubbleSize><c:bubble3D val=\"0\"/>" : $"<c:smooth val=\"{(s.Smooth ? 1 : 0)}\"/>");
        }
        else
        {
            sb.Append($"<c:cat><c:strRef><c:f>Sheet1!$A$2:$A${n + 1}</c:f><c:strCache><c:ptCount val=\"{n}\"/>{string.Concat(Categories.Select((c, p) => $"<c:pt idx=\"{p}\"><c:v>{Xt.Esc(c)}</c:v></c:pt>"))}</c:strCache></c:strRef></c:cat><c:val>{NumRef($"Sheet1!${yCol}$2:${yCol}${n + 1}", s.Values, Format)}</c:val>");
            if (kind.StartsWith("line", StringComparison.Ordinal)) sb.Append($"<c:smooth val=\"{(s.Smooth ? 1 : 0)}\"/>");
        }
        return sb.Append("</c:ser>").ToString();
    }

    /// <summary>Labels are given as the things they show and where: "val outEnd", "cat percent bestFit".</summary>
    private string LabelsXml(string kind)
    {
        var words = Labels!.Split(' ');
        var place = words.LastOrDefault(w => w is "outEnd" or "inEnd" or "ctr" or "inBase" or "bestFit" or "t" or "r");
        if (kind == "doughnut" || kind.StartsWith("area", StringComparison.Ordinal) || (kind.StartsWith("line", StringComparison.Ordinal) && place is not ("t" or "r"))) place = null;
        string Show(string name, string word) => $"<c:show{name} val=\"{(words.Contains(word) ? 1 : 0)}\"/>";
        var round = kind is "pie" or "doughnut";
        return $"<c:dLbls>{(words.Contains("percent") ? "<c:numFmt formatCode=\"0%\" sourceLinked=\"0\"/>" : "")}<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>{Text(11).Replace(Dml.Clr(TextColor), Dml.Clr(LabelColor ?? TextColor))}{(place is null ? "" : $"<c:dLblPos val=\"{place}\"/>")}<c:showLegendKey val=\"0\"/>{Show("Val", "val")}{Show("CatName", "cat")}{Show("SerName", "ser")}{Show("Percent", "percent")}<c:showBubbleSize val=\"0\"/>{(round ? "<c:separator>\n</c:separator><c:showLeaderLines val=\"1\"/>" : "")}</c:dLbls>";
    }

    public string ToXml(string workbookRid)
    {
        var plot = new StringBuilder();
        // One group per kind and axis pair.
        var groups = Series.Select((s, i) => (Kind: s.Kind ?? Kind, s.Second, Index: i)).GroupBy(g => (g.Kind, g.Second)).ToArray();
        foreach (var g in groups)
        {
            var kind = g.Key.Kind;
            var axes = g.Key.Second ? "<c:axId val=\"500000003\"/><c:axId val=\"500000004\"/>" : "<c:axId val=\"500000001\"/><c:axId val=\"500000002\"/>";
            var all = string.Concat(g.Select(s => SeriesXml(s.Index, kind)));
            var grouping = kind.EndsWith("Stacked", StringComparison.Ordinal) ? "stacked" : kind.EndsWith("100", StringComparison.Ordinal) ? "percentStacked" : null;
            plot.Append(kind switch
            {
                "pie" => $"<c:pieChart><c:varyColors val=\"1\"/>{all}<c:firstSliceAng val=\"0\"/></c:pieChart>",
                "doughnut" => $"<c:doughnutChart><c:varyColors val=\"1\"/>{all}<c:firstSliceAng val=\"0\"/><c:holeSize val=\"60\"/></c:doughnutChart>",
                "scatter" or "scatterLines" => $"<c:scatterChart><c:scatterStyle val=\"lineMarker\"/><c:varyColors val=\"0\"/>{all}{axes}</c:scatterChart>",
                "bubble" => $"<c:bubbleChart><c:varyColors val=\"0\"/>{all}<c:bubbleScale val=\"60\"/><c:showNegBubbles val=\"0\"/>{axes}</c:bubbleChart>",
                "radar" => $"<c:radarChart><c:radarStyle val=\"marker\"/><c:varyColors val=\"0\"/>{all}{axes}</c:radarChart>",
                "line" or "lineMarkers" => $"<c:lineChart><c:grouping val=\"standard\"/><c:varyColors val=\"0\"/>{all}<c:marker val=\"1\"/>{axes}</c:lineChart>",
                "area" or "areaStacked" => $"<c:areaChart><c:grouping val=\"{grouping ?? "standard"}\"/><c:varyColors val=\"0\"/>{all}{axes}</c:areaChart>",
                _ => $"<c:barChart><c:barDir val=\"{(kind.StartsWith("bar", StringComparison.Ordinal) ? "bar" : "col")}\"/><c:grouping val=\"{grouping ?? "clustered"}\"/><c:varyColors val=\"0\"/>{all}<c:gapWidth val=\"{GapWidth}\"/>{(grouping is null ? "" : "<c:overlap val=\"100\"/>")}{axes}</c:barChart>",
            });
        }
        if (Kind is not ("pie" or "doughnut"))
        {
            var bar = Kind.StartsWith("bar", StringComparison.Ordinal);
            var grid = $"<c:majorGridlines><c:spPr><a:ln w=\"9525\">{Dml.Solid("tx1 lumMod=15000 lumOff=85000")}</a:ln></c:spPr></c:majorGridlines>";
            var axisLine = $"<c:spPr><a:noFill/><a:ln w=\"9525\">{Dml.Solid("tx1 lumMod=25000 lumOff=75000")}</a:ln></c:spPr>";
            var format = Kind == "col100" ? "0%" : Format;
            string Value(string id, string cross, string side, string crosses, bool lines, string? title, bool limits) => $"<c:valAx><c:axId val=\"{id}\"/><c:scaling><c:orientation val=\"minMax\"/>{(limits && Max is { } mx ? $"<c:max val=\"{F(mx)}\"/>" : "")}{(limits && Min is { } mn ? $"<c:min val=\"{F(mn)}\"/>" : "")}</c:scaling><c:delete val=\"0\"/><c:axPos val=\"{side}\"/>{(lines ? grid : "")}{(title is null ? "" : TitleXml(title, 12, side is "l" or "r"))}<c:numFmt formatCode=\"{Xt.Esc(format)}\" sourceLinked=\"0\"/><c:majorTickMark val=\"none\"/><c:minorTickMark val=\"none\"/><c:tickLblPos val=\"nextTo\"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>{Text(12)}<c:crossAx val=\"{cross}\"/><c:crosses val=\"{crosses}\"/><c:crossBetween val=\"{(IsXy || Kind.StartsWith("area", StringComparison.Ordinal) ? "midCat" : "between")}\"/></c:valAx>";
            string Category(string id, string cross, bool gone) => $"<c:catAx><c:axId val=\"{id}\"/><c:scaling><c:orientation val=\"{(bar ? "maxMin" : "minMax")}\"/></c:scaling><c:delete val=\"{(gone ? 1 : 0)}\"/><c:axPos val=\"{(bar ? "l" : "b")}\"/>{(Kind == "radar" ? grid : "")}{(CategoryTitle is null || gone ? "" : TitleXml(CategoryTitle, 12))}<c:numFmt formatCode=\"General\" sourceLinked=\"1\"/><c:majorTickMark val=\"none\"/><c:minorTickMark val=\"none\"/><c:tickLblPos val=\"{(bar ? "low" : "nextTo")}\"/>{axisLine}{Text(12)}<c:crossAx val=\"{cross}\"/><c:crosses val=\"autoZero\"/><c:auto val=\"1\"/><c:lblAlgn val=\"ctr\"/><c:lblOffset val=\"100\"/><c:noMultiLvlLbl val=\"0\"/></c:catAx>";
            plot.Append(IsXy ? Value("500000001", "500000002", "b", "autoZero", true, CategoryTitle, false) : Category("500000001", "500000002", false));
            // With the categories from top to bottom the value axis would land on top.
            plot.Append(Value("500000002", "500000001", bar ? "b" : "l", bar ? "max" : "autoZero", true, AxisTitle, true));
            if (Series.Any(s => s.Second)) plot.Append(Value("500000004", "500000003", "r", "max", false, null, false).Replace($"formatCode=\"{Xt.Esc(format)}\"", "formatCode=\"0%\"")).Append(Category("500000003", "500000004", true));
        }
        var legend = Legend.Length == 0 ? "" : $"<c:legend><c:legendPos val=\"{Legend}\"/><c:overlay val=\"0\"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>{Text(12)}</c:legend>";
        return $"{Ns.Head}<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:a=\"{Ns.A}\" xmlns:r=\"{Ns.R}\"><c:date1904 val=\"0\"/><c:lang val=\"{Txt.Lang}\"/><c:roundedCorners val=\"0\"/><mc:AlternateContent xmlns:mc=\"{Ns.Mc}\"><mc:Choice Requires=\"c14\" xmlns:c14=\"http://schemas.microsoft.com/office/drawing/2007/8/2/chart\"><c14:style val=\"102\"/></mc:Choice><mc:Fallback><c:style val=\"2\"/></mc:Fallback></mc:AlternateContent>"
            + $"<c:chart>{(Title is null ? "" : TitleXml(Title, 18))}<c:autoTitleDeleted val=\"{(Title is null ? 1 : 0)}\"/><c:plotArea><c:layout/>{plot}<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:plotArea>{legend}<c:plotVisOnly val=\"1\"/><c:dispBlanksAs val=\"gap\"/></c:chart><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr/></a:pPr><a:endParaRPr lang=\"{Txt.Lang}\"/></a:p></c:txPr><c:externalData r:id=\"{workbookRid}\"><c:autoUpdate val=\"0\"/></c:externalData></c:chartSpace>";
    }

    /// <summary>The data as a small workbook: names in the first row, categories in the first column (x beside y for scatter charts).</summary>
    public byte[] Workbook()
    {
        var cells = new List<string?[]>();
        if (IsXy)
        {
            var step = Kind == "bubble" ? 3 : 2;
            cells.Add(Series.SelectMany(s => step == 3 ? new[] { "sX", "s" + s.Name, "sSize" } : ["sX", "s" + s.Name]).ToArray());
            for (var r = 0; r < Series.Max(s => s.Values.Length); r++)
                cells.Add(Series.SelectMany(s => r >= s.Values.Length ? new string?[step] : step == 3 ? [F(s.X![r]), F(s.Values[r]), F(s.Sizes![r])] : [F(s.X![r]), F(s.Values[r])]).ToArray());
        }
        else
        {
            cells.Add(Series.Select(s => (string?)("s" + s.Name)).Prepend("s ").ToArray());
            for (var r = 0; r < Categories.Length; r++) cells.Add(Series.Select(s => double.IsNaN(s.Values[r]) ? null : F(s.Values[r])).Prepend("s" + Categories[r]).ToArray());
        }
        var strings = new List<string>();
        var rows = new StringBuilder();
        for (var r = 0; r < cells.Count; r++)
        {
            rows.Append($"<row r=\"{r + 1}\">");
            for (var c = 0; c < cells[r].Length; c++)
            {
                if (cells[r][c] is not { } v) continue;
                if (v.StartsWith('s'))
                {
                    var at = strings.IndexOf(v[1..]);
                    if (at < 0) { at = strings.Count; strings.Add(v[1..]); }
                    rows.Append($"<c r=\"{Col(c)}{r + 1}\" t=\"s\"><v>{at}</v></c>");
                }
                else rows.Append($"<c r=\"{Col(c)}{r + 1}\"{(Format == "General" ? "" : " s=\"1\"")}><v>{v}</v></c>");
            }
            rows.Append("</row>");
        }
        const string x = "http://schemas.openxmlformats.org/spreadsheetml/2006/main", type = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
        var parts = new Parts();
        var root = new Links();
        root.Add("officeDocument", "xl/workbook.xml");
        parts.AddLinks("", root);
        var book = new Links();
        var sheet = book.Add("worksheet", "xl/worksheets/sheet1.xml");
        book.Add("styles", "xl/styles.xml");
        book.Add("sharedStrings", "xl/sharedStrings.xml");
        parts.Add("xl/workbook.xml", $"{Ns.Head}<workbook xmlns=\"{x}\" xmlns:r=\"{Ns.R}\"><sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"{sheet}\"/></sheets></workbook>", type + "sheet.main+xml", book);
        parts.Add("xl/worksheets/sheet1.xml", $"{Ns.Head}<worksheet xmlns=\"{x}\"><dimension ref=\"A1:{Col(cells[0].Length - 1)}{cells.Count}\"/><sheetData>{rows}</sheetData></worksheet>", type + "worksheet+xml");
        var numbers = Format == "General" ? "" : $"<numFmts count=\"1\"><numFmt numFmtId=\"164\" formatCode=\"{Xt.Esc(Format)}\"/></numFmts>";
        parts.Add("xl/styles.xml", $"{Ns.Head}<styleSheet xmlns=\"{x}\">{numbers}<fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/><family val=\"2\"/></font></fonts><fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills><borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs><cellXfs count=\"2\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/><xf numFmtId=\"{(Format == "General" ? 0 : 164)}\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/></cellXfs><cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles></styleSheet>", type + "styles+xml");
        parts.Add("xl/sharedStrings.xml", $"{Ns.Head}<sst xmlns=\"{x}\" count=\"{strings.Count}\" uniqueCount=\"{strings.Count}\">{string.Concat(strings.Select(s => $"<si><t xml:space=\"preserve\">{Xt.Esc(s)}</t></si>"))}</sst>", type + "sharedStrings+xml");
        return parts.ToZip();
    }
}
