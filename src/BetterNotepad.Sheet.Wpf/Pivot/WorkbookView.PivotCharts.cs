using System.Windows;
using BetterNotepad.Office.Charts;
using BetterNotepad.Sheet.Pivots;
using BetterNotepad.Sheet.Wpf.Pivoting;

namespace BetterNotepad.Sheet.Wpf;

/// <summary>Charts whose data is a report: they follow it, and their field buttons open the same lists as the arrows of the report.</summary>
public sealed partial class WorkbookView
{
    /// <summary>The report a chart names as its source, and whether it shows field buttons; read once from its XML.</summary>
    private sealed record ChartLink(string? Source, bool Buttons)
    {
        public (object Table, ChartStrips Strips)? Made;
    }

    private readonly System.Runtime.CompilerServices.ConditionalWeakTable<SheetDrawing, ChartLink> _chartLinks = [];

    private ChartLink LinkOf(SheetDrawing d) => _chartLinks.GetValue(d, d =>
    {
        try
        {
            if (d.Kind != DrawingKind.Chart || d.Target is not { } part) return new ChartLink(null, false);
            var (source, buttons) = ChartEditor.PivotOf(_book!.ChartXml(part));
            return new ChartLink(source, buttons);
        }
        catch (Exception ex) when (ex is System.IO.InvalidDataException or System.Xml.XmlException or FormatException or KeyNotFoundException or System.IO.FileNotFoundException)
        {
            return new ChartLink(null, false); // a damaged chart is shown as a box and belongs to nothing
        }
    });

    /// <summary>The report of a pivot chart; null for other charts, and when the report is gone.</summary>
    internal PivotPlace? PivotOfChart(SheetDrawing d)
    {
        if (LinkOf(d).Source is not { } name) return null;
        // "[Book.xlsx]Sheet1!PivotTable1", with quotes around names that need them
        var text = name[(name.LastIndexOf(']') + 1)..];
        var at = text.LastIndexOf('!');
        if (at < 0) return null;
        var sheet = text[..at].Trim('\'').Replace("''", "'");
        return _book!.PivotTables.FirstOrDefault(p => string.Equals(p.Sheet.Name, sheet, StringComparison.OrdinalIgnoreCase) && string.Equals(p.Table.Name, text[(at + 1)..], StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>The strips with field buttons around a chart; null for a chart without them.</summary>
    private ChartStrips? StripsOf(SheetDrawing d)
    {
        if (d.Kind != DrawingKind.Chart || LinkOf(d) is not { Source: not null, Buttons: true } link || PivotOfChart(d)?.Table is not { } t) return null;
        if (link.Made is { } made && ReferenceEquals(made.Table, t)) return made.Strips;
        List<ChartButton> buttons = [.. ((IEnumerable<PivotPageField>)t.PageFields).Select(p => new ChartButton(t.NameOf(p.Field), PivotAxis.Page, p.Field, -1, t.IsFiltered(p.Field)))];
        buttons.AddRange(((IEnumerable<PivotValueField>)t.ValueFields).Select(static (v, i) => new ChartButton(v.Name, PivotAxis.Value, v.Field, i, false)));
        foreach (var (axis, fields) in new[] { (PivotAxis.Row, t.RowFields), (PivotAxis.Column, t.ColumnFields) })
            foreach (var f in fields)
                if (f != PivotTable.Values) buttons.Add(new ChartButton(t.NameOf(f), axis, f, -1, t.IsFiltered(f)));
        if (buttons.Count == 0) return null;
        var strips = new ChartStrips(buttons, "Segoe UI");
        link.Made = (t, strips);
        return strips;
    }

    /// <summary>A press on a field button of a chart, which is selected already.</summary>
    private bool PressChartButton(SheetDrawing d, Point pixels)
    {
        if (StripsOf(d) is not { } strips || strips.At(InSlicer(d, pixels), PointsOf(d)) is not { } hit) return false;
        if (hit.Button.Value >= 0)
        {
            if (!_readOnly) OpenPivotValue(hit.Button.Value);
            return true;
        }
        var box = _surface.PlaceOf(d.Anchor);
        var k = _surface.Scale * 96 / 72;
        OpenPivotFilter([hit.Button.Field], _surface, _surface.ToDips(_surface.OnView(new Rect(box.X + hit.Place.X * k, box.Y + hit.Place.Y * k, hit.Place.Width * k, hit.Place.Height * k))));
        return true;
    }

    /// <summary>"PivotChart": over the report of the active cell, else a new report with a chart.</summary>
    public void InsertPivotChart()
    {
        if (_state is null || Refuses()) return;
        if (PanePivot is not { } t || _book!.Pivot(t.Key) is not { } place)
        {
            OpenPivotCreate(chart: true);
            return;
        }
        SheetDrawing? made = null;
        if (EditPivot(null, () => made = Editor.AddPivotChart(t, place.Sheet, ChartPlace(place))) is null && made is not null && ReferenceEquals(place.Sheet, Sheet)) SelectObject(made);
    }

    /// <summary>The selected chart belongs to a report.</summary>
    public bool IsPivotChart => _surface.SelectedObject is { Kind: DrawingKind.Chart } d && LinkOf(d).Source is not null;

    public bool ShowsChartButtons
    {
        get => _surface.SelectedObject is { Kind: DrawingKind.Chart } d && LinkOf(d) is { Source: not null, Buttons: true };
        set
        {
            if (IsPivotChart) ChangeChart(c => c.SetFieldButtons(value));
        }
    }
}
