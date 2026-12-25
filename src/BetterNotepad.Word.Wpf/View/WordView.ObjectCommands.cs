using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using BetterNotepad.Office.Charts;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.View.Objects;
using BetterNotepad.Word.Wpf.View.Parts;

namespace BetterNotepad.Word.Wpf.View;

// The picture, shape and chart tabs of the ribbon; new shapes and charts.
public sealed partial class WordView
{
    private ChartDataPanel? _chartData;

    private bool HasObject => SelectedObject is { Object: DrawingObject };

    private DrawingLayout? ObjectLayout => ActiveObject is { Object: DrawingObject } o ? LayoutOf(o.At) : null;

    private void ConnectObjects(RibbonCommands c)
    {
        bool Any() => ObjectLayout is not null;
        // what stands in a box stands in the line of its text
        bool Free() => Any() && ActiveObject?.At.Story.Kind != StoryKind.TextBox;
        bool Picture() => SelectedObject is { Object: DrawingObject d } && ObjectKinds.Of(d) == ObjectKind.Picture;
        foreach (var (id, spot) in new[] { ("inline", ObjectSpot.Inline), ("left", ObjectSpot.Left), ("center", ObjectSpot.Center), ("right", ObjectSpot.Right), ("free", ObjectSpot.Free) })
            c.Toggle("word.picture." + id, () => PlaceObject(spot), () => ActiveObject is { } o && SpotOf(o.At) == spot, () => CanEdit && (spot is ObjectSpot.Inline or ObjectSpot.Center ? Any() : Free()));
        Open("word.picture.edit", EditPicture, () => Picture() && _services.EditPicture is not null);
        Open("word.picture.replace", PickReplacement, Picture);
        Open("word.picture.reset", ResetPicture, Picture);
        Open("word.picture.crop", StartCrop, Picture);
        Open("word.object.alt", OpenAltText, Any);
        c.Add<double>("word.object.size", v => { if (Writable()) SizeObject(v); }, () => new RibbonState(CanEdit && Any()));
        Open("word.object.size.dialog", OpenObjectSize, Any);
        Set<double>("word.object.width", w => Resize(w, null), () => ObjectLayout?.Width, Any);
        Set<double>("word.object.height", h => Resize(null, h), () => ObjectLayout?.Height, Any);
        Check("word.object.lock", v => _keepRatio = v, () => _keepRatio, Any);
        Set<string>("word.object.wrap.set", SetWrap, () => WrapName(ObjectLayout), Free);
        Set<string>("word.object.position.set", SetPosition, () => ObjectLayout is { Wrap: WrapKind.Inline } ? "inline" : null, Free);
        Set<string>("word.object.align", AlignObject, null, Any);
        Do("word.object.anchor.move", () => Anchor(false), Free);
        Do("word.object.anchor.fixed", () => Anchor(true), Free);
        Do("word.object.front", () => Reorder(1, false), Any);
        Do("word.object.front.all", () => Reorder(1, true), Any);
        Do("word.object.back", () => Reorder(-1, false), Any);
        Do("word.object.back.all", () => Reorder(-1, true), Any);
        Do("word.object.rotate", () => Turn(90), Any);
        Do("word.object.rotate.right", () => Turn(90), Any);
        Do("word.object.rotate.left", () => Turn(-90), Any);
        Do("word.object.flip.v", () => Rewrite(d => DrawingXml.Mirrored(d, true)), Any);
        Do("word.object.flip.h", () => Rewrite(d => DrawingXml.Mirrored(d, false)), Any);
        Set<RibbonColor>("word.object.fill", v => Rewrite(d => DrawingXml.WithFill(d, v)), null, Any);
        Set<RibbonColor>("word.object.outline", v => Rewrite(d => DrawingXml.WithOutline(d, color: v)), null, Any);
        Set<double>("word.object.outline.width", v => Rewrite(d => DrawingXml.WithOutline(d, width: v)), null, Any);
        Set<string>("word.object.outline.dash", v => Rewrite(d => DrawingXml.WithOutline(d, dash: v)), null, Any);

        bool Chart() => ChartHere is not null;
        Set<string>("word.chart.type.set", v => ChangeChart(e => e.SetKind(KindOf(v))), () => ChartHere is { } h && h.Editor.Read().Groups is [var g, ..] ? g.Kind.ToString().ToLowerInvariant() : null, Chart);
        Open("word.chart.data", OpenChartData, Chart);
        Check("word.chart.title", v => { if (Writable()) Edit(() => ChangeChart(e => e.SetTitle(v ? Labels["chart.newtitle"] : null))); }, () => ChartHere?.Editor.Read().Title is not null, () => CanEdit && Chart());
        Check("word.chart.legend", v => { if (Writable()) Edit(() => ChangeChart(e => e.SetLegend(v ? "b" : null))); }, () => ChartHere?.Editor.Read().Legend is not null, () => CanEdit && Chart());
        Check("word.chart.labels", v => { if (Writable()) Edit(() => ChangeChart(e => e.SetLabels(v))); }, () => ChartHere?.Editor.Read().AllSeries.Any(static s => s.Series.Labels is not null) == true, () => CanEdit && Chart());
    }

    /// <summary>Another XML for the selected drawing; null from the change = it does not apply here.</summary>
    private void Rewrite(Func<DrawingObject, string?> change)
    {
        if (ActiveObject is { Object: DrawingObject d } o && change(d) is { } raw && raw != d.Raw) Editor.ReplaceDrawing(o.At, raw);
    }

    /// <summary>A change of the box around the text that is being written leaves the caret where it is.</summary>
    private void Staying(Action change)
    {
        var was = Editor.Selection;
        change();
        if (Document.IsValid(was.Anchor) && Document.IsValid(was.Focus)) Editor.Select(was);
    }

    private void SetLayout(DrawingLayout l)
    {
        if (ActiveObject is { } o) Editor.SetDrawing(o.At, l);
    }

    private void Resize(double? width, double? height)
    {
        if (ObjectLayout is not { } l) return;
        double w = width ?? l.Width, h = height ?? l.Height;
        if (_keepRatio && l is { Width: > 0, Height: > 0 })
            if (width is not null) h = l.Height * w / l.Width;
            else w = l.Width * h / l.Height;
        SetLayout(l with { Width = w, Height = h });
    }

    private void Turn(double by)
    {
        if (ObjectLayout is { } l) SetLayout(l with { Rotation = ((l.Rotation + by) % 360 + 360) % 360 });
    }

    private static string? WrapName(DrawingLayout? l) => l?.Wrap switch { WrapKind.Inline => "inline", WrapKind.Square => "square", WrapKind.Tight or WrapKind.Through => "tight", WrapKind.TopAndBottom => "topbottom", WrapKind.Behind => "behind", WrapKind.InFront => "infront", _ => null };

    private void SetWrap(string v)
    {
        if (ActiveObject is not { } o || ObjectLayout is not { } l || LocateObject() is not { } place) return;
        if (v is "inline" or "infront" or "behind")
        {
            Editor.Group(EditKind.Image, () => Staying(() => Put(Editor, o.At, l, v switch { "inline" => ObjectSpot.Inline, "infront" => ObjectSpot.Free, _ => ObjectSpot.Behind }, place)));
            return;
        }
        var wrap = v switch { "tight" => WrapKind.Tight, "topbottom" => WrapKind.TopAndBottom, _ => WrapKind.Square };
        // out of the line it stays where it was seen, measured from its paragraph
        SetLayout(l.Wrap == WrapKind.Inline ? l with { Wrap = wrap, XFrom = "column", XAlign = null, X = Math.Max(0, place.Bounds.X - ColumnAt(place).X), YFrom = "paragraph", YAlign = null, Y = 0, DistanceLeft = 9, DistanceRight = 9 } : l with { Wrap = wrap });
    }

    /// <summary>"top.left" … "bottom.right": a corner, side or the middle between the margins, with the text around.</summary>
    private void SetPosition(string v)
    {
        if (ObjectLayout is not { } l) return;
        if (v == "inline")
        {
            SetWrap("inline");
            return;
        }
        var p = v.Split('.');
        if (p.Length != 2) return;
        SetLayout(l with { Wrap = l.Wrap == WrapKind.Inline ? WrapKind.Square : l.Wrap, XFrom = "margin", XAlign = p[1], X = 0, YFrom = "margin", YAlign = p[0] switch { "middle" => "center", var y => y }, Y = 0, DistanceLeft = 9, DistanceRight = 9 });
    }

    private void AlignObject(string v)
    {
        if (ObjectLayout is not { } l || ActiveObject is not { } o) return;
        if (l.Wrap == WrapKind.Inline)
        {
            // in the line only its paragraph can be aligned
            if (v is not ("left" or "center" or "right")) return;
            Editor.Group(EditKind.Image, () => Staying(() =>
            {
                Editor.Select(o.At);
                Editor.SetAlign(v switch { "center" => ParaAlign.Center, "right" => ParaAlign.Right, _ => ParaAlign.Left });
            }));
            return;
        }
        SetLayout(v is "left" or "center" or "right" ? l with { XFrom = "margin", XAlign = v, X = 0 } : l with { YFrom = "margin", YAlign = v == "middle" ? "center" : v, Y = 0 });
    }

    /// <summary>Fixed: measured from the page; otherwise from the paragraph it goes with.</summary>
    private void Anchor(bool page)
    {
        if (ObjectLayout is not { } l || LocateObject() is not { } place || l.Wrap == WrapKind.Inline) return;
        if (page)
        {
            SetLayout(l with { XFrom = "page", XAlign = null, X = place.Bounds.X, YFrom = "page", YAlign = null, Y = place.Bounds.Y });
            return;
        }
        var column = ColumnAt(place);
        var top = Layout?.Find(place.At, false, place.Page) is { } line && line.Page == place.Page && line.Line.Paragraph.Lines.Count > 0 ? line.Line.Paragraph.Lines[0].Top : place.Bounds.Y;
        SetLayout(l with { XFrom = "column", XAlign = null, X = place.Bounds.X - column.X, YFrom = "paragraph", YAlign = null, Y = place.Bounds.Y - top });
    }

    private void Reorder(int by, bool all)
    {
        if (ActiveObject is not { Object: DrawingObject d } o || DrawingXml.OrderOf(d.Raw) is not { } mine) return;
        var others = Document.AllStories().SelectMany(static s => BlockTree.Paragraphs(s.Blocks, BlockPath.Root)).SelectMany(static p => p.Paragraph.Objects).Select(static x => x.Object).OfType<DrawingObject>()
            .Where(x => !ReferenceEquals(x, d)).Select(static x => DrawingXml.OrderOf(x.Raw)).OfType<long>().Order().ToList();
        if (others.Count == 0) return;
        long to;
        if (all) to = by > 0 ? others[^1] + 1024 : Math.Max(0, others[0] - 1024);
        else
        {
            var next = by > 0 ? others.FirstOrDefault(x => x >= mine, -1) : others.LastOrDefault(x => x <= mine, -1);
            if (next < 0) return;
            to = Math.Max(0, next + by);
        }
        if (to != mine) Editor.ReplaceDrawing(o.At, DrawingXml.WithOrder(d.Raw, to));
    }

    // ───────────── new shapes ─────────────

    private void InsertShape(string preset)
    {
        var box = preset == "textBox";
        var line = preset is "line" or "straightConnector1" or "bentConnector3" or "curvedConnector3";
        double w = line ? 130 : box ? 200 : preset is "rightArrow" or "leftArrow" or "leftRightArrow" or "homePlate" or "chevron" ? 130 : 100, h = line ? preset == "line" ? 0.1 : 60 : box ? 70 : preset is "rect" or "roundRect" ? 70 : preset is "rightArrow" or "leftArrow" or "leftRightArrow" ? 60 : 100;
        if (preset is "upArrow" or "downArrow") (w, h) = (60, 130);
        var kind = box ? NewShape.TextBox : preset == "line" ? NewShape.Line : line ? NewShape.Arrow : preset == "roundRect" ? NewShape.RoundedRectangle : preset == "ellipse" ? NewShape.Ellipse : NewShape.Rectangle;
        var raw = ShapeBuilder.WordInline(kind, w, h, 1, Labels[box ? "shape.box" : "shape.name"]);
        // it grows with what is written, as Word's simple text box does
        if (box) raw = raw.Replace("<a:noAutofit/>", "<a:spAutoFit/>", StringComparison.Ordinal);
        if (!box && kind is NewShape.Rectangle or NewShape.Arrow) raw = System.Text.RegularExpressions.Regex.Replace(raw, "prst=\"\\w+\"", "prst=\"" + (preset == "straightConnector1" ? "straightConnector1" : preset) + "\"");
        // new shapes lie free on the page beside the caret, as in Word; one box cannot stand in another
        OutOfBox();
        var place = CaretPlace;
        var story = Editor.Caret.Story;
        DocPosition at = default;
        Editor.Group(EditKind.Insert, () =>
        {
            if (!Editor.Selection.IsEmpty) Editor.Select(new DocRange(Editor.Selection.Start));
            var layout = place is { } p
                ? new DrawingLayout { Wrap = box ? WrapKind.Square : WrapKind.InFront, Width = w, Height = h, XFrom = "column", X = Math.Max(0, Math.Min(p.Bounds.X - p.Line.Paragraph.ColumnLeft, p.Line.Paragraph.ColumnWidth - w)), YFrom = "paragraph", Y = Math.Max(0, p.Line.Bottom - p.Line.Paragraph.Lines[0].Top + 4) }
                : new DrawingLayout { Wrap = WrapKind.Inline, Width = w, Height = h };
            at = Editor.InsertDrawing(raw, layout);
            Editor.Select(new DocRange(at, at.At(at.Offset + 1)));
        });
        // a text box is there to be written in; a shape is selected, and typing goes into it as well
        if (box) EditTextBox(at);
    }

    // ───────────── charts ─────────────

    private static ChartKind KindOf(string v) => Enum.TryParse<ChartKind>(v, true, out var k) ? k : ChartKind.Column;

    private void InsertChart(string v)
    {
        var kind = KindOf(v);
        var round = kind is ChartKind.Pie or ChartKind.Doughnut;
        double?[][] numbers = kind == ChartKind.Scatter ? [[2.7, 3.2, 0.8]] : round ? [[8.2, 3.2, 1.4, 1.2]] : [[4.3, 2.5, 3.5, 4.5], [2.4, 4.4, 1.8, 2.8], [2, 2, 3, 5]];
        object?[] categories = kind == ChartKind.Scatter ? [0.7, 1.8, 2.6] : [.. Enumerable.Range(1, 4).Select(i => (object?)Labels.Format("chart.category", i))];
        var spec = new ChartSpec { Kind = kind, Title = Labels["chart.newtitle"], Series = [.. numbers.Select((n, i) => new ChartSeriesData { Name = Labels.Format("chart.series", i + 1), Categories = categories, Values = n })] };
        Editor.Group(EditKind.Insert, () =>
        {
            var (w, h) = ChartBuilder.WordSize;
            var room = Math.Min(1, RoomHere / w);
            var rel = ChartBuilder.AddTo(Editor.Package, Document.Get(Editor.Caret.Story)!.Part, ChartBuilder.Build(spec));
            var at = Editor.InsertDrawing(ChartBuilder.WordInline(rel, 1, Labels["chart.name"], w * room, h * room));
            Editor.Select(new DocRange(at, at.At(at.Offset + 1)));
        });
    }

    /// <summary>The selected chart: its part and an editor over it.</summary>
    private (DocPosition At, DrawingObject Drawing, string RelId, string Part, ChartEditor Editor)? ChartHere
    {
        get
        {
            if (SelectedObject is not { Object: DrawingObject d } o || ObjectKinds.Of(d) != ObjectKind.Chart) return null;
            if (_chart is { } known && ReferenceEquals(known.Drawing, d)) return known with { At = o.At };
            if (DrawingXml.Find(d.Xml, static e => e.Name == "c:chart")?["r:id"] is not { } id || Document.Get(o.At.Story) is not { } story || Editor.Package.RelById(story.Part, id) is not { External: false } rel || !Editor.Package.Exists(rel.Target)) return null;
            try
            {
                _chart = (o.At, d, id, rel.Target, new ChartEditor(Editor.Package.ReadText(rel.Target)));
            }
            catch (System.IO.InvalidDataException)
            {
                return null;
            }
            return _chart;
        }
    }

    private (DocPosition At, DrawingObject Drawing, string RelId, string Part, ChartEditor Editor)? _chart;

    /// <summary>Every change is a new chart part: undo goes back to the drawing that leads to the old one.</summary>
    private void ChangeChart(Func<ChartEditor, ChartEditor> change)
    {
        if (ChartHere is not { } h) return;
        var now = change(h.Editor);
        if (now.Xml == h.Editor.Xml) return;
        var story = Document.Get(h.At.Story)!.Part;
        var part = Editor.Package.FreePartName(h.Part[..(h.Part.LastIndexOf('/') + 1)] + "chart", ".xml");
        Editor.Package.SetText(part, now.Xml, ChartBuilder.ContentType);
        // colors, styles and the workbook behind it go with it, under the ids the text uses
        foreach (var r in Editor.Package.RelsOf(h.Part)) Editor.Package.AddRel(part, r.Type, r.Target, r.External, r.Id);
        var rel = Editor.Package.AddRel(story, "chart", part);
        Editor.ReplaceDrawing(h.At, h.Drawing.Raw.Replace("r:id=\"" + h.RelId + "\"", "r:id=\"" + rel + "\"", StringComparison.Ordinal), EditKind.Image);
    }

    private void OpenChartData()
    {
        if (ChartHere is not { } h) return;
        CloseChartData();
        var model = h.Editor.Read();
        var series = model.AllSeries.Select(static s => s.Series).ToList();
        var categories = series.FirstOrDefault(static s => s.Categories is not null)?.Categories;
        var rows = Math.Max(categories?.Count ?? 0, series.Count == 0 ? 0 : series.Max(static s => s.Values.Count));
        var values = new double?[rows, series.Count];
        for (var r = 0; r < rows; r++)
            for (var c = 0; c < series.Count; c++) values[r, c] = series[c].Values.Number(r);
        _chartData = new ChartDataPanel([.. series.Select(static s => s.Name)], [.. Enumerable.Range(0, rows).Select(r => categories is null ? null : categories.Texts.ElementAtOrDefault(r) ?? categories.Number(r)?.ToString("0.######", Labels.Culture))], values, Labels, () =>
        {
            var p = _chartData!;
            var kept = Enumerable.Range(0, p.Rows).Where(p.HasRow).ToList();
            var number = model.Groups.Count > 0 && model.Groups[0].Kind is ChartKind.Scatter or ChartKind.Bubble;
            object? Category(int r) => number && double.TryParse(p.Category(r), NumberStyles.Any, Labels.Culture, out var v) ? v : p.Category(r);
            var data = Enumerable.Range(0, p.Columns).Where(p.HasColumn).Select(c => new ChartSeriesData { Name = p.SeriesName(c), Categories = [.. kept.Select(Category)], Values = [.. kept.Select(r => p.Value(r, c))] }).ToList();
            CloseChartData();
            if (data.Count > 0 && Writable()) Edit(() => ChangeChart(e => e.SetData(data)));
            FocusDocument();
        }, () =>
        {
            CloseChartData();
            FocusDocument();
        });
        _overlay.Children.Add(_chartData);
        _chartData.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
        Canvas.SetLeft(_chartData, Math.Max(8, (_surface.ActualWidth - _chartData.DesiredSize.Width) / 2));
        Canvas.SetTop(_chartData, 18);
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
