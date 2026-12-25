using System.Windows;
using BetterNotepad.Office;
using BetterNotepad.Office.Charts;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Sheet.Formats;
using BetterNotepad.Sheet.Wpf.Controls;
using BetterNotepad.Sheet.Wpf.Selecting;

namespace BetterNotepad.Sheet.Wpf;

/// <summary>New charts from the selected cells, changing charts, new shapes and text boxes.</summary>
public sealed partial class WorkbookView
{
    /// <summary>A chart of the selected table (one cell: the block around it) in the middle of the view.</summary>
    /// <param name="type">As the ribbon names it: "column.clustered", "line.markers", "pie.doughnut", "scatter.smooth"…</param>
    public void InsertChart(string type)
    {
        if (_state is null || Refuses()) return;
        var sheet = Sheet!;
        var a = Selection!.Active;
        var range = Selection.IsSingleCell ? WorkbookEditor.CurrentRegion(sheet, a.Row, a.Column) : Selection.Current;
        if (UsedArea is { } used) range = new CellRange(range.Top, range.Left, Math.Min(range.Bottom, Math.Max(range.Top, used.Bottom)), Math.Min(range.Right, Math.Max(range.Left, used.Right)));
        if ((long)range.Rows * range.Columns > 200_000) range = range with { Bottom = range.Top + 200_000 / range.Columns };
        var (kind, grouping, markers, smooth) = ChartType(type);
        var values = ValuesOf(sheet, range);
        var series = ChartBuilder.FromTable(sheet.Name, range.Top, range.Left, values, kind, (r, c) => FormatCode(sheet, range.Top + r, range.Left + c));
        if (series.Count == 0 || !values.OfType<double>().Any())
        {
            Say("error.chart");
            return;
        }
        var xml = ChartBuilder.Build(new ChartSpec { Kind = kind, Grouping = grouping, Markers = markers, Smooth = smooth, Series = series });
        var (w, h) = ChartBuilder.SheetSize;
        SheetDrawing? made = null;
        if (Try(() => made = Editor.AddChart(sheet, xml, InTheMiddle(w, h), _l["newChart"] + " " + (sheet.Drawings.Count + 1))) && made is not null) SelectObject(made);
    }

    private static string? FormatCode(Worksheet sheet, int row, int column) => sheet.Workbook.Styles.CodeOf(sheet.Style(row, column)) is var code && code != "General" ? code : null;

    private static object?[,] ValuesOf(Worksheet sheet, CellRange range)
    {
        var values = new object?[range.Rows, range.Columns];
        sheet.ForEachCell(range, (in SheetCell c) => values[c.Row - range.Top, c.Column - range.Left] = c.Value switch { { Kind: ValueKind.Number } v => v.Number,
            { Kind: ValueKind.Text } v => v.Text, { Kind: ValueKind.Bool } v => v.Bool ? 1.0 : 0.0, _ => null });
        return values;
    }

    private static (ChartKind Kind, ChartGrouping Grouping, bool Markers, bool Smooth) ChartType(string type)
    {
        var parts = type.Split('.');
        var how = parts.Length > 1 ? parts[1] : "";
        var kind = how == "doughnut" ? ChartKind.Doughnut : Enum.TryParse<ChartKind>(parts[0], ignoreCase: true, out var k) ? k : ChartKind.Column;
        return (kind, how switch { "stacked" => ChartGrouping.Stacked, "percent" => ChartGrouping.PercentStacked, _ => ChartGrouping.Clustered }, how == "markers", how == "smooth");
    }

    /// <summary>A place of this size (points) in the middle of what is seen.</summary>
    private DrawingAnchor InTheMiddle(double width, double height)
    {
        var l = _surface.Layout;
        double w = width * 96 / 72 * _surface.Scale, h = height * 96 / 72 * _surface.Scale;
        Geometry.Track rows = l.MainRows, columns = l.MainColumns;
        // not exactly on top of what was put there a moment ago
        var step = 16 * _surface.Scale * (Sheet!.Drawings.Count % 8);
        var place = new Rect(Math.Round(step + columns.Scroll + Math.Max(8, (columns.Length - w) / 2)), Math.Round(step + rows.Scroll + Math.Max(8, (rows.Length - h) / 2)), w, h);
        return _surface.AnchorAt(new DrawingAnchor(AnchorKind.TwoCell, default, default, 0, 0), place);
    }

    /// <summary>Changes the selected chart (kind, title, legend, labels…); what the editor does not know stays as it was.</summary>
    public void ChangeChart(Func<ChartEditor, ChartEditor> change)
    {
        if (_surface.SelectedObject is not { Kind: DrawingKind.Chart, Target: { } part } d || Refuses(d)) return;
        Try(() =>
        {
            var next = change(new ChartEditor(_book!.ChartXml(part)));
            var made = Editor.ReplaceChart(Sheet!, d, next.Xml);
            _surface.SelectedObject = made;
        }, cells: false);
        SelectionChanged?.Invoke();
    }

    /// <summary>The selected chart as it is, for the state of the ribbon's buttons; null = none is selected.</summary>
    public ChartModel? SelectedChart
    {
        get
        {
            if (_surface.SelectedObject is not { Kind: DrawingKind.Chart, Target: { } part } d) return null;
            if (ReferenceEquals(_chartOf.Drawing, d)) return _chartOf.Model;
            try
            {
                _chartOf = (d, new ChartEditor(_book!.ChartXml(part)).Read());
            }
            catch (Exception ex) when (ex is System.IO.InvalidDataException or KeyNotFoundException or InvalidOperationException or FormatException)
            {
                _chartOf = (d, null);
            }
            return _chartOf.Model;
        }
    }

    private (SheetDrawing? Drawing, ChartModel? Model) _chartOf;

    /// <summary>A shape by its DrawingML name ("rect", "ellipse", "star5", "line"), or "textbox", in the middle of the view.</summary>
    public void InsertShape(string preset)
    {
        if (_state is null || Refuses()) return;
        var kind = preset switch
        {
            "textbox" => NewShape.TextBox, "line" => NewShape.Line, "straightConnector1" or "bentConnector3" or "curvedConnector3" => NewShape.Arrow, "roundRect" => NewShape.RoundedRectangle,
                "ellipse" => NewShape.Ellipse, _ => NewShape.Rectangle,
        };
        var (w, h) = kind switch { NewShape.TextBox => (150.0, 60.0), NewShape.Line or NewShape.Arrow => (110.0, 60.0), _ => (96.0, 72.0) };
        var place = InTheMiddle(w, h);
        var name = _l[kind == NewShape.TextBox ? "newTextBox" : "newShape"];
        SheetDrawing? made = null;
        if (Try(() => made = Editor.AddShape(Sheet!, id =>
            {
                var xml = ShapeBuilder.SheetShape(kind, 0, 0, Units.PtToEmu(w), Units.PtToEmu(h), id, $"{name} {id - 1}", language: TypingLanguage);
                // every other preset differs only in its geometry
                return kind is NewShape.Rectangle && preset != "rect" || preset is "bentConnector3" or "curvedConnector3"
                    ? xml.Replace(kind == NewShape.Rectangle ? "prst=\"rect\"" : "prst=\"straightConnector1\"", $"prst=\"{preset}\"", StringComparison.Ordinal) : xml;
            }, place)) && made is not null)
        {
            SelectObject(made);
            if (kind == NewShape.TextBox) BeginText(made);
        }
    }

    // ───────────── the form of a chart ─────────────

    /// <summary>Something in a chart that has a color of its own: a series, or a slice of the only series.</summary>
    private readonly record struct ColoredPart(int Series, int? Point, string Name, ObjectColor Now);

    /// <summary>Series, or the slices of a pie, with their colors as they are drawn; no more than anybody would go through by hand.</summary>
    private List<ColoredPart> PartsOf(ChartModel chart)
    {
        const int most = 12;
        var theme = _book!.Theme;
        var all = chart.AllSeries.ToArray();
        var parts = new List<ColoredPart>();
        ObjectColor Color(BetterNotepad.Office.Xml.XElem? shape, bool line, int index, int count) =>
            new((ShapeLook.FillOf(line ? shape?.Child("a:ln") : shape, theme) as SolidFill)?.Color ?? ChartColors.Series(theme, chart.Style, index, count));
        if (all is [{ Group.Kind: ChartKind.Pie or ChartKind.Doughnut } only])
        {
            var names = only.Series.Categories?.Texts ?? [];
            var count = only.Series.Values.Numbers.Length;
            for (var i = 0; i < Math.Min(most, count); i++)
            {
                var name = i < names.Length && names[i] is { Length: > 0 } n ? n : (i + 1).ToString(_l.Culture);
                parts.Add(new ColoredPart(0, i, name, Color(only.Series.Points.TryGetValue(i, out var own) ? own.Shape : only.Series.Shape, false, i, count)));
            }
            return parts;
        }
        for (var i = 0; i < Math.Min(most, all.Length); i++)
        {
            var line = all[i].Group.Kind is ChartKind.Line or ChartKind.Radar or ChartKind.Scatter;
            parts.Add(new ColoredPart(i, null, all[i].Series.Name ?? _l.Format("chart.seriesName", i + 1), Color(all[i].Series.Shape, line, all[i].Series.Index, all.Length)));
        }
        return parts;
    }

    /// <param name="page">Data, axes, colors; a chart without axes has no page for them.</param>
    private void OpenChartData(int page)
    {
        if (SelectedChart is not { } chart) return;
        var source = ChartSource(chart);
        var axes = chart.Axes.Where(static a => !a.Deleted).ToArray();
        var x = axes.FirstOrDefault(static a => a.Kind != ChartAxisKind.Value) ?? axes.FirstOrDefault(static a => a.Position is "b" or "t");
        var y = axes.FirstOrDefault(a => a.Kind == ChartAxisKind.Value && a != x);
        string Number(double? n) => n is { } d ? InputText.Number(d, _book!.Culture) : "";
        List<FormField> ofAxes = [];
        if (x is not null) ofAxes.Add(new FormText("x", _l["chart.x"], x.Title?.Plain ?? ""));
        if (y is not null)
        {
            ofAxes.Add(new FormText("y", _l["chart.y"], y.Title?.Plain ?? ""));
            foreach (var (key, now) in new[] { ("min", y.Min), ("max", y.Max), ("step", y.Major) }) ofAxes.Add(new FormText(key, _l["chart." + key], Number(now)));
            ofAxes.Add(new FormNote(_l["chart.scale.note"]));
            ofAxes.Add(new FormCheck("grid", _l["chart.grid"], y.MajorGrid is not null));
        }
        var parts = PartsOf(chart);
        var colors = parts.Select(p => new ColorField(new RibbonColor(p.Now.Color), "color.auto", Forms.Labels, Forms.Memory, _book!.Theme)).ToArray();

        double? Read(IReadOnlyDictionary<string, object> v, string key, out bool bad)
        {
            var text = ((string)v[key]).Trim();
            var n = text.Length == 0 ? null : InputParser.Parse(text, NumberFormats.Get("General"), _book!.Culture, _book.Date1904).Value is { Kind: ValueKind.Number } r ? r.Number : (double?)null;
            bad = text.Length > 0 && n is null;
            return n;
        }
        List<FormPage> pages =
        [
            new(_l["chart.page.data"], [new FormText("title", _l["chart.title"], chart.Title?.Plain ?? ""), new FormText("range", _l["chart.range"], source),
                new FormChoice("rows", _l["chart.series"], [_l["chart.auto"], _l["chart.columns"], _l["chart.rows"]], 0)]),
        ];
        if (ofAxes.Count > 0) pages.Add(new FormPage(_l["chart.page.axes"], ofAxes));
        if (parts.Count > 0) pages.Add(new FormPage(_l["chart.page.colors"],
                [.. parts.Select((p, i) => new FormCustom("color" + i, p.Name.Length > 28 ? p.Name[..28] + "…" : p.Name, colors[i], () => colors[i].Value))]));
        OpenForm(new FormSpec(_l["chart.data"], [], _l["ok"], v => ChangeChart(c =>
        {
            string? Text(string key) => ((string)v[key]).Trim() is { Length: > 0 } t ? t : null;
            if (Text("title") != chart.Title?.Plain) c = c.SetTitle(Text("title"));
            if (x is not null && Text("x") != x.Title?.Plain) c = c.SetAxisTitle(x.Id, Text("x"));
            if (y is not null)
            {
                if (Text("y") != y.Title?.Plain) c = c.SetAxisTitle(y.Id, Text("y"));
                double? min = Read(v, "min", out _), max = Read(v, "max", out _), step = Read(v, "step", out _);
                if (min != y.Min || max != y.Max || step != y.Major) c = c.SetScale(y.Id, min, max, step);
                if ((bool)v["grid"] != (y.MajorGrid is not null)) c = c.SetGridlines(y.Id, (bool)v["grid"]);
            }
            for (var i = 0; i < parts.Count; i++)
                if (colors[i].Touched && v["color" + i] is RibbonColor { Color: not null } k)
                    c = parts[i].Point is { } point ? c.SetPointColor(parts[i].Series, point, new ObjectColor(k.Color, k.ThemeSlot, k.Tint))
                        : c.SetSeriesColor(parts[i].Series, new ObjectColor(k.Color, k.ThemeSlot, k.Tint));
            if ((string)v["range"] == source && (int)v["rows"] == 0 || Typed(v["range"]) is not { } at) return c;
            var series = SeriesOf(at.Sheet, at.Range, chart.Groups.Count > 0 ? chart.Groups[0].Kind : ChartKind.Column, (int)v["rows"] switch { 1 => false, 2 => true, _ => null });
            return series.Count > 0 ? c.SetData(series) : c;
        }))
        {
            Pages = pages, Page = ofAxes.Count == 0 && page > 0 ? page - 1 : page,
            Check = v =>
            {
                if ((string)v["range"] != source && Typed(v["range"]) is null) return _l["error.name"];
                if (y is null) return null;
                double? min = Read(v, "min", out var badMin), max = Read(v, "max", out var badMax), step = Read(v, "step", out var badStep);
                return badMin || badMax || badStep || min >= max || step <= 0 ? _l["chart.scale.bad"] : null;
            },
        });
    }
}
