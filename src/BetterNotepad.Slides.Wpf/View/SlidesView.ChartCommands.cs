using System.Globalization;
using System.Windows;
using BetterNotepad.Office.Charts;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Wpf.View;

// Commands for charts, and the grid their data are typed into.
public sealed partial class SlidesView
{
    private ChartDataPanel? _chartData;
    private (string Part, ChartModel Model)? _chartModel;

    /// <summary>The selected chart; the model is read once per version.</summary>
    private (ChartShape Shape, ChartModel Model)? ChartHere
    {
        get
        {
            if (OnlyShape is not ChartShape s || Editor.ChartPart(s.Id) is not { } part) return null;
            if (_chartModel is not { } m || m.Part != part) _chartModel = m = (part, new ChartEditor(Editor.Package.ReadText(part)).Read());
            return (s, m.Model);
        }
    }

    private void ConnectCharts(RibbonCommands c)
    {
        bool Chart() => OnlyShape is ChartShape s && Editor.ChartPart(s.Id) is not null;
        Set<string>("slides.chart.insert", v => Editor.AddChart(new ChartSpec { Kind = KindOf(v), Markers = v is "line" or "radar" }), can: () => Front is not null);
        Set<string>("slides.chart.type.set", v => Change(e => e.SetKind(KindOf(v), markers: v is "line" or "radar")), () => ChartHere?.Model.Groups is [var g, ..] ? g.Kind.ToString().ToLowerInvariant() : null, Chart);
        Open("slides.chart.data", OpenChartData, Chart);
        Act("slides.chart.switch", SwitchRows, Chart);
        Set<string>("slides.chart.title.set", v => Change(e => e.SetTitle(v == "none" ? null : ChartHere?.Model.Title?.Plain is { Length: > 0 } t ? t : Labels["chart.newtitle"], v == "overlay")),
            () => ChartHere?.Model is { } m ? m.Title is null ? "none" : m.Title.Overlay ? "overlay" : "above" : null, Chart);
        Set<string>("slides.chart.legend.set", v => Change(e => e.SetLegend(v == "none" ? null : v[..1])), () => ChartHere?.Model is { } m ? m.Legend?.Position switch { null => "none", "t" => "top", "l" => "left", "b" => "bottom", _ => "right" } : null, Chart);
        Mark("slides.chart.labels", v => Change(e => e.SetLabels(v)), () => ChartHere?.Model.Groups.Any(static g => g.Labels?.Any == true || g.Series.Any(static s => s.Labels?.Any == true)) == true, Chart);
        Mark("slides.chart.grid", v => Change(e => Axes(static a => a.Kind == ChartAxisKind.Value).Aggregate(e, (x, a) => x.SetGridlines(a.Id, v))), () => Axes(static a => a.MajorGrid is not null).Any(), () => Chart() && Axes(static a => a.Kind == ChartAxisKind.Value).Any());
        Mark("slides.chart.axes", v => Change(e => Axes(static _ => true).Aggregate(e, (x, a) => x.SetAxisShown(a.Id, v))), () => Axes(static a => !a.Deleted).Any(), () => Chart() && Axes(static _ => true).Any());

        void Change(ChartChange change)
        {
            if (OnlyShape is ChartShape s) Editor.ChangeChart(s.Id, change);
        }

        IEnumerable<ChartAxis> Axes(Func<ChartAxis, bool> which) => ChartHere?.Model.Axes.Where(which) ?? [];
    }

    internal static ChartKind KindOf(string v) => Enum.TryParse<ChartKind>(v, true, out var k) ? k : ChartKind.Column;

    /// <summary>What were series become categories and the other way around.</summary>
    private void SwitchRows()
    {
        if (OnlyShape is not ChartShape s) return;
        var cells = Editor.ChartCells(s.Id);
        var turned = new object?[cells.GetLength(1), cells.GetLength(0)];
        for (var r = 0; r < cells.GetLength(0); r++)
            for (var c = 0; c < cells.GetLength(1); c++) turned[c, r] = cells[r, c];
        Editor.SetChartCells(s.Id, turned);
    }

    internal ChartDataPanel? ChartData => _chartData;

    private void OpenChartData()
    {
        if (OnlyShape is not ChartShape s || !Writable()) return;
        CloseChartData();
        object?[,] cells;
        try
        {
            cells = Editor.ChartCells(s.Id);
        }
        catch (SlideEditException)
        {
            _services.Notify(Labels["problem.noChartData"], true);
            return;
        }
        int rows = cells.GetLength(0) - 1, columns = cells.GetLength(1) - 1;
        var values = new double?[Math.Max(0, rows), Math.Max(0, columns)];
        for (var r = 0; r < rows; r++)
            for (var c = 0; c < columns; c++) values[r, c] = cells[r + 1, c + 1] as double?;
        string? Shown(object? v) => v is double d ? d.ToString("0.######", Labels.Culture) : v?.ToString();
        var numbers = rows > 0 && Enumerable.Range(1, rows).All(r => cells[r, 0] is double);
        var made = Document;
        _chartData = new ChartDataPanel([.. Enumerable.Range(1, Math.Max(0, columns)).Select(c => Shown(cells[0, c]))], [.. Enumerable.Range(1, Math.Max(0, rows)).Select(r => Shown(cells[r, 0]))], values, Labels, () =>
        {
            var p = _chartData!;
            var kept = Enumerable.Range(0, p.Rows).Where(p.HasRow).ToList();
            var series = Enumerable.Range(0, p.Columns).Where(p.HasColumn).ToList();
            var now = new object?[kept.Count + 1, series.Count + 1];
            now[0, 0] = cells.Length > 0 ? cells[0, 0] : null;
            for (var c = 0; c < series.Count; c++) now[0, c + 1] = p.SeriesName(series[c]);
            for (var r = 0; r < kept.Count; r++)
            {
                now[r + 1, 0] = numbers && double.TryParse(p.Category(kept[r]), NumberStyles.Any, Labels.Culture, out var n) ? n : p.Category(kept[r]);
                for (var c = 0; c < series.Count; c++) now[r + 1, c + 1] = p.Value(kept[r], series[c]);
            }
            CloseChartData();
            if (series.Count > 0 && kept.Count > 0 && ReferenceEquals(made, Document) && Writable()) Edit(() => Editor.SetChartCells(s.Id, now));
            FocusDocument();
        }, () =>
        {
            CloseChartData();
            FocusDocument();
        });
        _overlay.Children.Add(_chartData);
        PlaceCard(_chartData, (_surface.ActualWidth - 520) / 2, 18);
        ViewMotion.Appear(_chartData);
        _chartData.FocusFirst();
    }

    private void CloseChartData()
    {
        if (_chartData is null) return;
        _overlay.Children.Remove(_chartData);
        _chartData = null;
    }
}
