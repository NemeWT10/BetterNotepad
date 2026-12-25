using System.Globalization;
using System.Text;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Charts;

/// <summary>The data of one series of a new chart: the ranges it reads and their current values.</summary>
public sealed record ChartSeriesData
{
    public string? NameFormula { get; init; }
    public string? Name { get; init; }
    public string? CategoriesFormula { get; init; }
    /// <summary>Texts or numbers (x values of scatter and bubble charts), null for empty cells.</summary>
    public IReadOnlyList<object?> Categories { get; init; } = [];
    public string? CategoriesFormat { get; init; }
    public string? ValuesFormula { get; init; }
    public IReadOnlyList<double?> Values { get; init; } = [];
    public string? ValuesFormat { get; init; }
    public string? SizesFormula { get; init; }
    public IReadOnlyList<double?> Sizes { get; init; } = [];
}

/// <summary>What a new chart looks like.</summary>
public sealed record ChartSpec
{
    public ChartKind Kind { get; init; } = ChartKind.Column;
    public ChartGrouping Grouping { get; init; }
    /// <summary>Line, scatter and radar charts.</summary>
    public bool Markers { get; init; }
    public bool Smooth { get; init; }
    /// <summary>Null = the automatic title ("Chart title", or the name of the only series).</summary>
    public string? Title { get; init; }
    public bool HasTitle { get; init; } = true;
    /// <summary>"b", "r", "t", "l"; null = no legend.</summary>
    public string? Legend { get; init; } = "b";
    public string? CategoryTitle { get; init; }
    public string? ValueTitle { get; init; }
    public bool Labels { get; init; }
    public IReadOnlyList<ChartSeriesData> Series { get; init; } = [];
}

/// <summary>Makes charts with the look Office gives new ones since 2013, for sheets and for Word.</summary>
public static class ChartBuilder
{
    public const string ContentType = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";

    /// <summary>The size of a new chart in Excel and in Word, in points.</summary>
    public static readonly (double Width, double Height) SheetSize = (360, 216), WordSize = (432, 252);

    private const string Gray65 = "<a:solidFill><a:schemeClr val=\"tx1\"><a:lumMod val=\"65000\"/><a:lumOff val=\"35000\"/></a:schemeClr></a:solidFill>";
    private const string Gray15 = "<a:solidFill><a:schemeClr val=\"tx1\"><a:lumMod val=\"15000\"/><a:lumOff val=\"85000\"/></a:schemeClr></a:solidFill>";
    private const string Gray25 = "<a:solidFill><a:schemeClr val=\"tx1\"><a:lumMod val=\"25000\"/><a:lumOff val=\"75000\"/></a:schemeClr></a:solidFill>";
    private const string ThinGray = "<a:ln w=\"9525\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\">" + Gray15 + "<a:round/></a:ln>";
    private const string NoShape = "<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>";

    /// <summary>The mark of a chart by Office 2010 or later: what is added to it without a look of its own then gets the usual one.</summary>
    private const string StyleMark = "<mc:AlternateContent xmlns:mc=\"" + Namespaces.Mc + "\"><mc:Choice Requires=\"c14\" xmlns:c14=\"http://schemas.microsoft.com/office/drawing/2007/8/2/chart\"><c14:style val=\"102\"/></mc:Choice><mc:Fallback><c:style val=\"2\"/></mc:Fallback></mc:AlternateContent>";

    // ───────────── from cells ─────────────

    /// <summary>
    /// Reads a selected table the way Excel does: a first row or column of texts gives the names, series run along the longer side.
    /// </summary>
    /// <param name="row">Zero-based position of the top left cell.</param>
    /// <param name="cells">Rows × columns: string, double or null.</param>
    /// <param name="format">The number format of a cell (row and column inside the table), null = General.</param>
    /// <param name="byRows">Series in rows; null = decided by the shape of the table.</param>
    public static IReadOnlyList<ChartSeriesData> FromTable(string sheet, int row, int column, object?[,] cells, ChartKind kind, Func<int, int, string?>? format = null, bool? byRows = null)
    {
        int rows = cells.GetLength(0), columns = cells.GetLength(1);
        if (rows == 0 || columns == 0) return [];
        // names: a corner left empty, or texts where the rest are numbers
        var headRow = rows > 1 && Enumerable.Range(0, columns).Skip(columns > 1 ? 1 : 0).All(c => cells[0, c] is string) && Enumerable.Range(0, columns).Any(c => cells[1, c] is double);
        var numericX = kind is ChartKind.Scatter or ChartKind.Bubble && columns > 1;
        var headColumn = columns > 1 && (numericX || Enumerable.Range(headRow ? 1 : 0, rows - (headRow ? 1 : 0)).All(r => cells[r, 0] is string or null) || (cells[0, 0] is null && headRow));
        int r0 = headRow ? 1 : 0, c0 = headColumn ? 1 : 0, dataRows = rows - r0, dataColumns = columns - c0;
        if (dataRows <= 0 || dataColumns <= 0) return [];
        var across = byRows ?? (!numericX && dataColumns > dataRows);

        var series = new List<ChartSeriesData>();
        int count = across ? dataRows : dataColumns, points = across ? dataColumns : dataRows, step = kind == ChartKind.Bubble && count > 1 ? 2 : 1;
        for (var s = 0; s + step <= count; s += step)
        {
            (int R, int C) First(int k) => across ? (r0 + k, c0) : (r0, c0 + k);
            string Line(int k) => across ? Ref(sheet, row + r0 + k, column + c0, row + r0 + k, column + columns - 1) : Ref(sheet, row + r0, column + c0 + k, row + rows - 1, column + c0 + k);
            double?[] Numbers(int k) => [.. Enumerable.Range(0, points).Select(i => (across ? cells[r0 + k, c0 + i] : cells[r0 + i, c0 + k]) as double?)];
            var hasName = across ? headColumn : headRow;
            var hasCategories = across ? headRow : headColumn;
            series.Add(new ChartSeriesData
            {
                NameFormula = !hasName ? null : across ? Ref(sheet, row + r0 + s, column, row + r0 + s, column) : Ref(sheet, row, column + c0 + s, row, column + c0 + s),
                Name = !hasName ? null : Convert.ToString(across ? cells[r0 + s, 0] : cells[0, c0 + s], CultureInfo.CurrentCulture),
                CategoriesFormula = !hasCategories ? null : across ? Ref(sheet, row, column + c0, row, column + columns - 1) : Ref(sheet, row + r0, column, row + rows - 1, column),
                Categories = !hasCategories ? [] : [.. Enumerable.Range(0, points).Select(i => across ? cells[0, c0 + i] : cells[r0 + i, 0])],
                CategoriesFormat = !hasCategories ? null : across ? format?.Invoke(0, c0) : format?.Invoke(r0, 0),
                ValuesFormula = Line(s), Values = Numbers(s), ValuesFormat = format?.Invoke(First(s).R, First(s).C),
                SizesFormula = step == 2 ? Line(s + 1) : null, Sizes = step == 2 ? Numbers(s + 1) : [],
            });
        }
        return kind == ChartKind.Pie ? [.. series.Take(1)] : series;
    }

    /// <summary>"Sheet1!$A$2:$A$5", the sheet's name quoted when it has to be.</summary>
    public static string Ref(string sheet, int row1, int column1, int row2, int column2)
    {
        var plain = sheet.Length > 0 && !char.IsDigit(sheet[0]) && sheet.All(c => char.IsLetterOrDigit(c) || c is '_' or '.') && !LooksLikeCell(sheet);
        var name = plain ? sheet : "'" + sheet.Replace("'", "''", StringComparison.Ordinal) + "'";
        var first = $"${Letters(column1)}${row1 + 1}";
        return row1 == row2 && column1 == column2 ? $"{name}!{first}" : $"{name}!{first}:${Letters(column2)}${row2 + 1}";

        static string Letters(int c)
        {
            var s = "";
            for (c++; c > 0; c = (c - 1) / 26) s = (char)('A' + (c - 1) % 26) + s;
            return s;
        }

        // "A1", "R1C1", "RC" would be read as cells
        static bool LooksLikeCell(string s)
        {
            var letters = s.TakeWhile(char.IsAsciiLetter).Count();
            return (letters is > 0 and <= 3 && letters < s.Length && s[letters..].All(char.IsAsciiDigit)) || (s[0] is 'R' or 'r' or 'C' or 'c' && s.All(c => c is 'R' or 'r' or 'C' or 'c' || char.IsAsciiDigit(c)));
        }
    }

    // ───────────── the chart part ─────────────

    /// <summary>The whole chart part.</summary>
    public static string Build(ChartSpec spec)
    {
        var sb = new StringBuilder();
        sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<c:chartSpace xmlns:c=\"").Append(Namespaces.C).Append("\" xmlns:a=\"").Append(Namespaces.A).Append("\" xmlns:r=\"").Append(Namespaces.R).Append("\">")
            .Append("<c:date1904 val=\"0\"/><c:roundedCorners val=\"0\"/>").Append(StyleMark).Append("<c:chart>");
        if (spec.HasTitle) sb.Append(Title(spec.Title));
        sb.Append("<c:autoTitleDeleted val=\"").Append(spec.HasTitle ? '0' : '1').Append("\"/>").Append(PlotArea(spec));
        if (spec.Legend is { } legend) sb.Append(Legend(legend));
        return sb.Append("<c:plotVisOnly val=\"1\"/><c:dispBlanksAs val=\"gap\"/></c:chart><c:spPr><a:solidFill><a:schemeClr val=\"bg1\"/></a:solidFill>").Append(ThinGray)
            .Append("</c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr/></a:pPr><a:endParaRPr lang=\"en-US\"/></a:p></c:txPr></c:chartSpace>").ToString();
    }

    internal static string Title(string? text)
    {
        const string look = "sz=\"1400\" b=\"0\" i=\"0\" u=\"none\" strike=\"noStrike\" kern=\"1200\" spc=\"0\" baseline=\"0\"";
        return Words("c:title", text, look, "rot=\"0\"");
    }

    internal static string AxisTitle(string? text, bool upright) =>
        Words("c:title", text, "sz=\"1000\" b=\"0\" i=\"0\" u=\"none\" strike=\"noStrike\" kern=\"1200\" baseline=\"0\"", upright ? "rot=\"0\"" : "rot=\"-5400000\"");

    /// <summary>A title: typed words, or without them the automatic text with the same look.</summary>
    private static string Words(string element, string? text, string look, string turn)
    {
        var body = $"<a:bodyPr {turn} spcFirstLastPara=\"1\" vertOverflow=\"ellipsis\" vert=\"horz\" wrap=\"square\" anchor=\"ctr\" anchorCtr=\"1\"/><a:lstStyle/>";
        var props = $"<a:defRPr {look}>{Gray65}<a:latin typeface=\"+mn-lt\"/><a:ea typeface=\"+mn-ea\"/><a:cs typeface=\"+mn-cs\"/></a:defRPr>";
        if (text is null) return $"<{element}><c:overlay val=\"0\"/>{NoShape}<c:txPr>{body}<a:p><a:pPr>{props}</a:pPr><a:endParaRPr lang=\"en-US\"/></a:p></c:txPr></{element}>";
        var paragraphs = string.Concat(text.Replace("\r\n", "\n", StringComparison.Ordinal).Split('\n').Select(l => $"<a:p><a:pPr>{props}</a:pPr><a:r><a:rPr lang=\"en-US\"/><a:t>{XmlText.Content(l)}</a:t></a:r></a:p>"));
        return $"<{element}><c:tx><c:rich>{body}{paragraphs}</c:rich></c:tx><c:overlay val=\"0\"/>{NoShape}</{element}>";
    }

    internal static string Legend(string position) => $"<c:legend><c:legendPos val=\"{position}\"/><c:overlay val=\"0\"/>{NoShape}{TextLook("rot=\"0\"")}</c:legend>";

    /// <summary>Nine point gray text: axis labels, legend, data labels.</summary>
    private static string TextLook(string turn) =>
        $"<c:txPr><a:bodyPr {turn} spcFirstLastPara=\"1\" vertOverflow=\"ellipsis\" vert=\"horz\" wrap=\"square\" anchor=\"ctr\" anchorCtr=\"1\"/><a:lstStyle/><a:p><a:pPr><a:defRPr sz=\"900\" b=\"0\" i=\"0\" u=\"none\" strike=\"noStrike\" kern=\"1200\" baseline=\"0\">{Gray65}<a:latin typeface=\"+mn-lt\"/><a:ea typeface=\"+mn-ea\"/><a:cs typeface=\"+mn-cs\"/></a:defRPr></a:pPr><a:endParaRPr lang=\"en-US\"/></a:p></c:txPr>";

    internal static string PlotArea(ChartSpec spec)
    {
        const string categoryId = "500000001", valueId = "500000002";
        var sb = new StringBuilder("<c:plotArea><c:layout/>").Append(Group(spec, categoryId, valueId));
        if (spec.Kind is not (ChartKind.Pie or ChartKind.Doughnut)) sb.Append(Axes(spec, categoryId, valueId));
        return sb.Append(NoShape).Append("</c:plotArea>").ToString();
    }

    private static string Group(ChartSpec spec, string categoryId, string valueId)
    {
        var grouping = spec.Grouping switch { ChartGrouping.Stacked => "stacked", ChartGrouping.PercentStacked => "percentStacked", _ => spec.Kind is ChartKind.Column or ChartKind.Bar ? "clustered" : "standard" };
        var element = Element(spec.Kind);
        var sb = new StringBuilder($"<{element}>");
        switch (spec.Kind)
        {
            case ChartKind.Column or ChartKind.Bar: sb.Append($"<c:barDir val=\"{(spec.Kind == ChartKind.Bar ? "bar" : "col")}\"/><c:grouping val=\"{grouping}\"/><c:varyColors val=\"0\"/>"); break;
            case ChartKind.Line or ChartKind.Area: sb.Append($"<c:grouping val=\"{grouping}\"/><c:varyColors val=\"0\"/>"); break;
            case ChartKind.Pie or ChartKind.Doughnut: sb.Append("<c:varyColors val=\"1\"/>"); break;
            case ChartKind.Scatter: sb.Append("<c:scatterStyle val=\"lineMarker\"/><c:varyColors val=\"0\"/>"); break;
            case ChartKind.Radar: sb.Append($"<c:radarStyle val=\"{(spec.Markers ? "marker" : "standard")}\"/><c:varyColors val=\"0\"/>"); break;
            default: sb.Append("<c:varyColors val=\"0\"/>"); break;
        }
        for (var i = 0; i < spec.Series.Count; i++) sb.Append(Series(spec, i));
        sb.Append(Labels(spec.Labels, spec.Kind));
        switch (spec.Kind)
        {
            case ChartKind.Column or ChartKind.Bar when spec.Grouping != ChartGrouping.Clustered: sb.Append("<c:gapWidth val=\"150\"/><c:overlap val=\"100\"/>"); break;
            case ChartKind.Column: sb.Append("<c:gapWidth val=\"219\"/><c:overlap val=\"-27\"/>"); break;
            case ChartKind.Bar: sb.Append("<c:gapWidth val=\"182\"/>"); break;
            case ChartKind.Line: sb.Append("<c:marker val=\"1\"/>"); break;
            case ChartKind.Pie: sb.Append("<c:firstSliceAng val=\"0\"/>"); break;
            case ChartKind.Doughnut: sb.Append("<c:firstSliceAng val=\"0\"/><c:holeSize val=\"75\"/>"); break;
            case ChartKind.Bubble: sb.Append("<c:bubbleScale val=\"100\"/><c:showNegBubbles val=\"0\"/>"); break;
        }
        if (spec.Kind is not (ChartKind.Pie or ChartKind.Doughnut)) sb.Append($"<c:axId val=\"{categoryId}\"/><c:axId val=\"{valueId}\"/>");
        return sb.Append($"</{element}>").ToString();
    }

    internal static string Element(ChartKind kind) => kind switch
    {
        ChartKind.Line => "c:lineChart", ChartKind.Area => "c:areaChart", ChartKind.Pie => "c:pieChart", ChartKind.Doughnut => "c:doughnutChart", ChartKind.Scatter => "c:scatterChart", ChartKind.Bubble => "c:bubbleChart", ChartKind.Radar => "c:radarChart",
        ChartKind.Column or ChartKind.Bar => "c:barChart", _ => throw new ArgumentException("This chart type cannot be created."),
    };

    /// <summary>c:dLbls of a group: values (shares for pies) or nothing.</summary>
    internal static string Labels(bool on, ChartKind kind)
    {
        var share = kind is ChartKind.Pie or ChartKind.Doughnut;
        var look = on ? NoShape + TextLook("rot=\"0\"") : "";
        return $"<c:dLbls>{look}<c:showLegendKey val=\"0\"/><c:showVal val=\"{(on && !share ? 1 : 0)}\"/><c:showCatName val=\"0\"/><c:showSerName val=\"0\"/><c:showPercent val=\"{(on && share ? 1 : 0)}\"/><c:showBubbleSize val=\"0\"/>{(share ? "<c:showLeaderLines val=\"1\"/>" : "")}</c:dLbls>";
    }

    /// <summary>The theme color of series <paramref name="i"/>: six accents, then their variations.</summary>
    internal static string AutoColor(int i)
    {
        var change = (i / 6 % 9) switch
        {
            1 => "<a:lumMod val=\"60000\"/>", 2 => "<a:lumMod val=\"80000\"/><a:lumOff val=\"20000\"/>", 3 => "<a:lumMod val=\"80000\"/>", 4 => "<a:lumMod val=\"60000\"/><a:lumOff val=\"40000\"/>", 5 => "<a:lumMod val=\"50000\"/>",
            6 => "<a:lumMod val=\"70000\"/><a:lumOff val=\"30000\"/>", 7 => "<a:lumMod val=\"70000\"/>", 8 => "<a:lumMod val=\"50000\"/><a:lumOff val=\"50000\"/>", _ => "",
        };
        return $"<a:solidFill><a:schemeClr val=\"accent{i % 6 + 1}\"{(change.Length == 0 ? "/>" : ">" + change + "</a:schemeClr>")}</a:solidFill>";
    }

    /// <summary>The c:spPr of a series with its color as the kind of chart shows it.</summary>
    internal static string SeriesShape(ChartKind kind, string fill, bool line = true) => kind switch
    {
        ChartKind.Line or ChartKind.Radar => $"<c:spPr><a:ln w=\"28575\" cap=\"rnd\">{fill}<a:round/></a:ln></c:spPr>",
        ChartKind.Scatter => line ? $"<c:spPr><a:ln w=\"19050\" cap=\"rnd\">{fill}<a:round/></a:ln></c:spPr>" : "<c:spPr><a:ln w=\"25400\" cap=\"rnd\"><a:noFill/><a:round/></a:ln></c:spPr>",
        ChartKind.Pie or ChartKind.Doughnut => $"<c:spPr>{fill}<a:ln w=\"19050\"><a:solidFill><a:schemeClr val=\"lt1\"/></a:solidFill></a:ln></c:spPr>",
        // bubbles are a little transparent: they overlap
        ChartKind.Bubble => $"<c:spPr>{(fill.Contains("<a:schemeClr", StringComparison.Ordinal) && fill.EndsWith("\"/></a:solidFill>", StringComparison.Ordinal) && !fill.Contains("</a:schemeClr>", StringComparison.Ordinal) ? fill.Replace("\"/></a:solidFill>", "\"><a:alpha val=\"75000\"/></a:schemeClr></a:solidFill>", StringComparison.Ordinal) : fill)}<a:ln><a:noFill/></a:ln></c:spPr>",
        _ => $"<c:spPr>{fill}<a:ln><a:noFill/></a:ln></c:spPr>",
    };

    internal static string Marker(bool on, string fill) => on ? $"<c:marker><c:symbol val=\"circle\"/><c:size val=\"5\"/><c:spPr>{fill}<a:ln w=\"9525\">{fill}</a:ln></c:spPr></c:marker>" : "<c:marker><c:symbol val=\"none\"/></c:marker>";

    private static string Series(ChartSpec spec, int i)
    {
        var s = spec.Series[i];
        var fill = AutoColor(i);
        var sb = new StringBuilder($"<c:ser><c:idx val=\"{i}\"/><c:order val=\"{i}\"/>").Append(NameOf(s));
        if (spec.Kind is not (ChartKind.Pie or ChartKind.Doughnut)) sb.Append(SeriesShape(spec.Kind, fill, spec.Smooth || !spec.Markers));
        if (spec.Kind is ChartKind.Column or ChartKind.Bar or ChartKind.Bubble) sb.Append("<c:invertIfNegative val=\"0\"/>");
        if (spec.Kind is ChartKind.Line or ChartKind.Scatter or ChartKind.Radar) sb.Append(Marker(spec.Markers, fill));
        if (spec.Kind is ChartKind.Pie or ChartKind.Doughnut)
            for (var p = 0; p < s.Values.Count; p++) sb.Append($"<c:dPt><c:idx val=\"{p}\"/><c:bubble3D val=\"0\"/>{SeriesShape(spec.Kind, AutoColor(p))}</c:dPt>");
        sb.Append(DataOf(s, spec.Kind));
        if (spec.Kind is ChartKind.Line or ChartKind.Scatter) sb.Append($"<c:smooth val=\"{(spec.Smooth ? 1 : 0)}\"/>");
        if (spec.Kind == ChartKind.Bubble) sb.Append("<c:bubble3D val=\"0\"/>");
        return sb.Append("</c:ser>").ToString();
    }

    internal static string NameOf(ChartSeriesData s)
    {
        if (s.NameFormula is null) return s.Name is null ? "" : $"<c:tx><c:v>{XmlText.Content(s.Name)}</c:v></c:tx>";
        return $"<c:tx><c:strRef><c:f>{XmlText.Content(s.NameFormula)}</c:f><c:strCache><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>{XmlText.Content(s.Name ?? "")}</c:v></c:pt></c:strCache></c:strRef></c:tx>";
    }

    /// <summary>c:cat and c:val, or c:xVal, c:yVal and c:bubbleSize.</summary>
    internal static string DataOf(ChartSeriesData s, ChartKind kind)
    {
        var xy = kind is ChartKind.Scatter or ChartKind.Bubble;
        var sb = new StringBuilder();
        if (s.Categories.Count > 0 || s.CategoriesFormula is not null)
        {
            var numeric = s.Categories.Any(c => c is double) && s.Categories.All(c => c is double or null);
            var inner = numeric ? Numbers(s.CategoriesFormula, [.. s.Categories.Select(c => c as double?)], s.CategoriesFormat)
                : Texts(s.CategoriesFormula, [.. s.Categories.Select(c => Convert.ToString(c, CultureInfo.CurrentCulture))]);
            sb.Append(xy ? $"<c:xVal>{inner}</c:xVal>" : $"<c:cat>{inner}</c:cat>");
        }
        var values = Numbers(s.ValuesFormula, s.Values, s.ValuesFormat);
        sb.Append(xy ? $"<c:yVal>{values}</c:yVal>" : $"<c:val>{values}</c:val>");
        if (kind == ChartKind.Bubble) sb.Append("<c:bubbleSize>").Append(Numbers(s.SizesFormula, s.Sizes.Count > 0 ? s.Sizes : [.. s.Values.Select(_ => (double?)1)], null)).Append("</c:bubbleSize>");
        return sb.ToString();
    }

    internal static string Numbers(string? formula, IReadOnlyList<double?> values, string? format)
    {
        var cache = new StringBuilder($"<c:formatCode>{XmlText.Content(format ?? "General")}</c:formatCode><c:ptCount val=\"{values.Count}\"/>");
        for (var i = 0; i < values.Count; i++)
            if (values[i] is { } v && double.IsFinite(v)) cache.Append(CultureInfo.InvariantCulture, $"<c:pt idx=\"{i}\"><c:v>{v:R}</c:v></c:pt>");
        return formula is null ? $"<c:numLit>{cache}</c:numLit>" : $"<c:numRef><c:f>{XmlText.Content(formula)}</c:f><c:numCache>{cache}</c:numCache></c:numRef>";
    }

    internal static string Texts(string? formula, IReadOnlyList<string?> values)
    {
        var cache = new StringBuilder($"<c:ptCount val=\"{values.Count}\"/>");
        for (var i = 0; i < values.Count; i++)
            if (!string.IsNullOrEmpty(values[i])) cache.Append($"<c:pt idx=\"{i}\"><c:v>{XmlText.Content(values[i]!)}</c:v></c:pt>");
        return formula is null ? $"<c:strLit>{cache}</c:strLit>" : $"<c:strRef><c:f>{XmlText.Content(formula)}</c:f><c:strCache>{cache}</c:strCache></c:strRef>";
    }

    private static string Axes(ChartSpec spec, string categoryId, string valueId)
    {
        const string grid = "<c:majorGridlines><c:spPr>" + ThinGray + "</c:spPr></c:majorGridlines>";
        var sideways = spec.Kind == ChartKind.Bar;
        var xy = spec.Kind is ChartKind.Scatter or ChartKind.Bubble;
        var format = spec.Grouping == ChartGrouping.PercentStacked ? "0%" : "General";
        const string axisLine = "<c:spPr><a:noFill/>" + ThinGray + "</c:spPr>", scatterLine = "<c:spPr><a:noFill/><a:ln w=\"9525\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\">" + Gray25 + "<a:round/></a:ln></c:spPr>";
        string One(string element, string id, string other, string position, string grids, string? title, bool upright, string number, string shape, string rest) =>
            $"<{element}><c:axId val=\"{id}\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling><c:delete val=\"0\"/><c:axPos val=\"{position}\"/>{grids}{(title is null ? "" : AxisTitle(title, upright))}<c:numFmt formatCode=\"{number}\" sourceLinked=\"1\"/><c:majorTickMark val=\"none\"/><c:minorTickMark val=\"none\"/><c:tickLblPos val=\"nextTo\"/>{shape}{TextLook("rot=\"-60000000\"")}<c:crossAx val=\"{other}\"/><c:crosses val=\"autoZero\"/>{rest}</{element}>";

        var category = xy ? One("c:valAx", categoryId, valueId, "b", grid, spec.CategoryTitle, true, "General", scatterLine, "<c:crossBetween val=\"midCat\"/>")
            : One("c:catAx", categoryId, valueId, sideways ? "l" : "b", spec.Kind == ChartKind.Radar ? grid : "", spec.CategoryTitle, !sideways, "General", axisLine, "<c:auto val=\"1\"/><c:lblAlgn val=\"ctr\"/><c:lblOffset val=\"100\"/><c:noMultiLvlLbl val=\"0\"/>");
        var value = One("c:valAx", valueId, categoryId, sideways ? "b" : "l", grid, spec.ValueTitle, sideways, format, xy ? scatterLine : NoShape, $"<c:crossBetween val=\"{(xy || spec.Kind == ChartKind.Area ? "midCat" : "between")}\"/>");
        return category + value;
    }

    // ───────────── into a document ─────────────

    /// <summary>Stores a chart part and links it from a drawing part (sheets) or a document part (Word). Returns the relationship id.</summary>
    public static string AddTo(OfficePackage package, string ownerPart, string chartXml)
    {
        var folder = ownerPart.StartsWith("word/", StringComparison.Ordinal) ? "word/charts/chart" : "xl/charts/chart";
        var part = package.FreePartName(folder, ".xml");
        package.SetText(part, chartXml, ContentType);
        return package.AddRel(ownerPart, "chart", part);
    }

    /// <summary>The xdr:graphicFrame of a chart (goes into an anchor of the sheet's drawing part).</summary>
    public static string SheetFrame(string relationshipId, int id, string name) =>
        $"<xdr:graphicFrame xmlns:xdr=\"{Namespaces.Xdr}\" xmlns:a=\"{Namespaces.A}\" macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"{id}\" name=\"{XmlText.Attr(name)}\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm>{Graphic(relationshipId)}</xdr:graphicFrame>";

    /// <summary>The w:drawing of a chart in the line of the text.</summary>
    public static string WordInline(string relationshipId, int id, string name, double width, double height)
    {
        long cx = Units.PtToEmu(width), cy = Units.PtToEmu(height);
        return $"<w:drawing xmlns:w=\"{Namespaces.W}\"><wp:inline xmlns:wp=\"{Namespaces.Wp}\" distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\"><wp:extent cx=\"{cx}\" cy=\"{cy}\"/><wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/><wp:docPr id=\"{id}\" name=\"{XmlText.Attr(name)}\"/><wp:cNvGraphicFramePr/>{Graphic(relationshipId)}</wp:inline></w:drawing>";
    }

    private static string Graphic(string relationshipId) =>
        $"<a:graphic xmlns:a=\"{Namespaces.A}\"><a:graphicData uri=\"{Namespaces.C}\"><c:chart xmlns:c=\"{Namespaces.C}\" xmlns:r=\"{Namespaces.R}\" r:id=\"{XmlText.Attr(relationshipId)}\"/></a:graphicData></a:graphic>";
}
