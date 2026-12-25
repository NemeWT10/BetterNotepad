using BetterNotepad.Office.Charts;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Writing;

namespace BetterNotepad.Slides.Editing;

// Charts. A chart lives in a part of its own: every change makes a new part and lets the shape refer to it, so undo only has to put the
// old shape back. Parts nothing refers to in the end are left out on saving.
public sealed partial class PresentationEditor
{
    private const string Sheet = "Sheet1";

    private static readonly string[] ChartSpaceOrder =
    [
        "c:date1904", "c:lang", "c:roundedCorners", "mc:AlternateContent", "c:style", "c:clrMapOvr", "c:pivotSource", "c:protection", "c:chart", "c:spPr", "c:txPr", "c:externalData", "c:printSettings", "c:userShapes", "c:extLst",
    ];

    /// <summary>A chart with the data given (or sample data), with a workbook to edit them in.</summary>
    public int AddChart(ChartSpec chart, ShapeBox? box = null)
    {
        var page = FrontPage;
        var (target, place) = PlaceFor(page, box, "chart");
        var cells = Named(chart.Series.Count > 0 ? CellsOf(chart.Series, chart.Kind) : SampleCells(chart.Kind), chart.Kind);
        var text = ChartBuilder.Build(chart with { Series = SeriesOf(Sheet, 0, 0, cells, chart.Kind) });
        // letters as large as PowerPoint makes them on a slide, and no box around: the slide is the ground
        text = text.Replace("sz=\"900\"", "sz=\"1197\"", StringComparison.Ordinal).Replace("sz=\"1000\"", "sz=\"1330\"", StringComparison.Ordinal).Replace("sz=\"1400\"", "sz=\"1862\"", StringComparison.Ordinal);
        text = new ChartEditor(text).SetArea(new ObjectColor(null), new ObjectColor(null)).Xml;
        var part = Package.FreePartName("ppt/charts/chart", ".xml");
        StoreChart(part, text, ChartWorkbook.Create(Sheet, cells));
        var relId = Package.AddRel(page.Part, "chart", part);
        var id = target?.Id ?? page.FreeId();
        var name = target?.Name is { Length: > 0 } n ? n : $"{Names.Chart} {id - 1}";
        var ph = target?.Placeholder is { } own ? $"<p:nvPr>{PageXml.Ph(own.Type, own.Index, own.Size, own.Vertical)}</p:nvPr>" : "<p:nvPr/>";
        var shape = ShapeReader.Read($"<p:graphicFrame><p:nvGraphicFramePr>{PageXml.Names(id, name)}{(target is null ? "<p:cNvGraphicFramePr/>" : "<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp=\"1\"/></p:cNvGraphicFramePr>")}{ph}</p:nvGraphicFramePr>{PageXml.Transform(place, "p:xfrm")}"
            + $"<a:graphic><a:graphicData uri=\"{Namespaces.C}\"><c:chart xmlns:c=\"{Namespaces.C}\" r:id=\"{XmlText.Attr(relId)}\"/></a:graphicData></a:graphic></p:graphicFrame>");
        page = target is null ? page.With(page.Shapes.Add(shape)) : page.WithShape(id, _ => shape);
        Apply(SlideEditKind.Chart, page, Shapes(id));
        return id;
    }

    /// <summary>Writes a chart part; a workbook is stored and linked with it.</summary>
    private void StoreChart(string part, string text, byte[]? workbook)
    {
        Package.SetText(part, text, ChartBuilder.ContentType);
        if (workbook is null) return;
        var book = Package.FreePartName("ppt/embeddings/Microsoft_Excel_Worksheet", ".xlsx");
        Package.SetPart(book, workbook, ContentTypes.Workbook);
        var relId = Package.AddRel(part, "package", book);
        var root = XmlParser.Parse(text);
        var edit = new XmlEdit(new Fragment(text, root));
        edit.Set(root, "c:externalData", $"<c:externalData xmlns:c=\"{Namespaces.C}\" xmlns:r=\"{Namespaces.R}\" r:id=\"{XmlText.Attr(relId)}\"><c:autoUpdate val=\"0\"/></c:externalData>", ChartSpaceOrder);
        Package.SetText(part, edit.Apply(0, text.Length), ChartBuilder.ContentType);
    }

    private object?[,] SampleCells(ChartKind kind)
    {
        if (kind is ChartKind.Scatter) return new object?[,] { { "X", "Y" }, { 0.7, 2.7 }, { 1.8, 3.2 }, { 2.6, 0.8 } };
        if (kind is ChartKind.Bubble) return new object?[,] { { "X", "Y", null }, { 0.7, 2.7, 10.0 }, { 1.8, 3.2, 4.0 }, { 2.6, 0.8, 8.0 } };
        double[,] numbers = { { 4.3, 2.4, 2 }, { 2.5, 4.4, 2 }, { 3.5, 1.8, 3 }, { 4.5, 2.8, 5 } };
        var series = kind is ChartKind.Pie or ChartKind.Doughnut ? 1 : 3;
        var cells = new object?[5, series + 1];
        for (var s = 0; s < series; s++) cells[0, s + 1] = $"{Names.ChartSeries} {s + 1}";
        for (var r = 0; r < 4; r++)
        {
            cells[r + 1, 0] = $"{Names.ChartCategory} {r + 1}";
            for (var s = 0; s < series; s++) cells[r + 1, s + 1] = numbers[r, s];
        }
        return cells;
    }

    /// <summary>Series as a table: names above, categories (or x values) on the left; bubbles have their sizes next to them.</summary>
    private static object?[,] CellsOf(IReadOnlyList<ChartSeriesData> series, ChartKind kind)
    {
        var step = kind == ChartKind.Bubble ? 2 : 1;
        var rows = series.Max(static s => Math.Max(s.Values.Count, s.Categories.Count));
        var cells = new object?[rows + 1, series.Count * step + 1];
        for (var s = 0; s < series.Count; s++)
        {
            cells[0, s * step + 1] = series[s].Name;
            for (var r = 0; r < rows; r++)
            {
                if (s == 0 && r < series[0].Categories.Count) cells[r + 1, 0] = series[0].Categories[r];
                if (r < series[s].Values.Count) cells[r + 1, s * step + 1] = series[s].Values[r];
                if (step == 2 && r < series[s].Sizes.Count) cells[r + 1, s * step + 2] = series[s].Sizes[r];
            }
        }
        return cells;
    }

    /// <summary>The table with a name over every series: Office wants one to refer to.</summary>
    private object?[,] Named(object?[,] cells, ChartKind kind)
    {
        cells = (object?[,])cells.Clone();
        var step = kind == ChartKind.Bubble ? 2 : 1;
        for (var c = 1; c < cells.GetLength(1); c++)
            if (cells[0, c] is null or "") cells[0, c] = step == 2 && c % 2 == 0 ? Names.ChartSize : $"{Names.ChartSeries} {(c + step - 1) / step}";
        return cells;
    }

    /// <summary>The series of a table with names above and categories on the left, with the places they stand at.</summary>
    private static List<ChartSeriesData> SeriesOf(string sheet, int row, int column, object?[,] cells, ChartKind kind)
    {
        int last = cells.GetLength(0) - 1, step = kind == ChartKind.Bubble ? 2 : 1;
        var list = new List<ChartSeriesData>();
        for (var c = 1; c + step <= cells.GetLength(1); c += step)
            list.Add(new ChartSeriesData
            {
                NameFormula = ChartBuilder.Ref(sheet, row, column + c, row, column + c), Name = Convert.ToString(cells[0, c], System.Globalization.CultureInfo.CurrentCulture),
                CategoriesFormula = Place(0), Categories = [.. Enumerable.Range(1, last).Select(r => cells[r, 0])], ValuesFormula = Place(c), Values = Numbers(c), SizesFormula = step == 2 ? Place(c + 1) : null, Sizes = step == 2 ? Numbers(c + 1) : [],
            });
        return kind == ChartKind.Pie ? [.. list.Take(1)] : list;

        string Place(int c) => ChartBuilder.Ref(sheet, row + 1, column + c, row + last, column + c);

        double?[] Numbers(int c) => [.. Enumerable.Range(1, last).Select(r => cells[r, c] switch { double d => d, null or string => (double?)null, var n => Convert.ToDouble(n, System.Globalization.CultureInfo.InvariantCulture) })];
    }

    /// <summary>The chart's part, to read it with <see cref="ChartReader"/> and draw it.</summary>
    public string? ChartPart(int shape) => Page is { } page && page.Find(shape) is ChartShape { IsExtended: false } c && Package.RelById(page.Part, c.RelId) is { External: false } r && Package.Exists(r.Target) ? r.Target : null;

    /// <summary>Type, title, legend, colors…: through <see cref="ChartEditor"/>.</summary>
    public void ChangeChart(int shape, ChartChange change)
    {
        if (ChartPart(shape) is not { } part) throw new SlideEditException(SlideEditProblem.NoChartData);
        var was = Package.ReadText(part);
        var next = change(new ChartEditor(was)).Xml;
        if (next != was) ReplaceChart(shape, part, next, null);
    }

    private void ReplaceChart(int shape, string part, string text, byte[]? workbook)
    {
        var page = FrontPage;
        Apply(SlideEditKind.Chart, page.WithShape(shape, s => WithChart((ChartShape)s, page.Part, part, text, workbook)), Selection);
    }

    /// <summary>The shape refers to a new chart part that has everything else in common with the old one.</summary>
    private Shape WithChart(ChartShape shape, string page, string part, string text, byte[]? workbook)
    {
        var made = Package.FreePartName("ppt/charts/chart", ".xml");
        Package.SetText(made, text, ChartBuilder.ContentType);
        // a new workbook takes the place of the old one, also of one the chart was only linked to
        var old = workbook is null ? null : XmlParser.Parse(Package.ReadText(part)).Child("c:externalData")?["r:id"];
        foreach (var r in Package.RelsOf(part))
            if (workbook is null || (r.Kind != "package" && r.Id != old)) Package.AddRel(made, r.Type, r.Target, r.External, r.Id);
        if (workbook is not null) StoreChart(made, text, workbook);
        var relId = Package.AddRel(page, "chart", made);
        return shape.Change((e, _) => e.SetAttribute(shape.Chart, "r:id", relId));
    }

    /// <summary>The data as a grid: first row = names of the series, first column = categories.</summary>
    public object?[,] ChartCells(int shape)
    {
        if (ChartPart(shape) is not { } part) throw new SlideEditException(SlideEditProblem.NoChartData);
        return CellsIn(new ChartEditor(Package.ReadText(part)).Read());
    }

    private static object?[,] CellsIn(ChartModel model)
    {
        var series = model.Groups.SelectMany(static g => g.Series).OrderBy(static s => s.Order).ToList();
        if (series.Count == 0) return new object?[1, 1];
        return CellsOf([.. series.Select(static s => new ChartSeriesData
        {
            Name = s.Name, Values = s.Values.Numbers, Sizes = s.BubbleSizes?.Numbers ?? [],
            Categories = s.Categories is not { } c ? [] : c.IsNumeric ? [.. c.Numbers.Select(static n => (object?)n)] : [.. c.Texts],
        })], model.Groups[0].Kind);
    }

    /// <summary>New data for the chart and the workbook stored with it.</summary>
    public void SetChartCells(int shape, object?[,] cells)
    {
        if (ChartPart(shape) is not { } part) throw new SlideEditException(SlideEditProblem.NoChartData);
        var editor = new ChartEditor(Package.ReadText(part));
        var model = editor.Read();
        var kind = model.Groups.Count > 0 ? model.Groups[0].Kind : ChartKind.Column;
        var series = model.Groups.SelectMany(static g => g.Series).ToList();
        cells = Named(cells, kind);
        // where the table stands in the workbook; without names or categories, or spread over sheets, it is no plain table
        var ranges = series.SelectMany(static s => new[] { s.NameFormula, s.Categories?.Formula, s.Values.Formula }).Select(ChartWorkbook.Parse).ToList();
        byte[]? workbook = null;
        var (sheet, row, column) = (Sheet, 0, 0);
        if (ranges.Count > 0 && ranges.TrueForAll(r => r is { } x && x.Sheet == ranges[0]!.Value.Sheet) && Package.RelsOf(part).FirstOrDefault(static r => r is { Kind: "package", External: false }) is { } book && Package.Exists(book.Target))
        {
            (sheet, row, column) = (ranges[0]!.Value.Sheet, ranges.Min(static r => r!.Value.Row1), ranges.Min(static r => r!.Value.Column1));
            workbook = ChartWorkbook.Change(Package.ReadBytes(book.Target), sheet, row, column, cells, (ranges.Max(static r => r!.Value.Row2) - row + 1, ranges.Max(static r => r!.Value.Column2) - column + 1));
        }
        if (workbook is null) (workbook, sheet, row, column) = (ChartWorkbook.Create(Sheet, cells), Sheet, 0, 0);
        ReplaceChart(shape, part, editor.SetData(SeriesOf(sheet, row, column, cells, kind)).Xml, workbook);
    }

    /// <summary>
    /// The chart with a workbook of its own that has only the numbers it shows. A workbook it brought along stays outside (it may be a whole
    /// file full of other things), and nothing names the file it came from any more.
    /// </summary>
    private Shape WithOwnWorkbook(ChartShape shape, string page)
    {
        if (shape.IsExtended || Package.RelById(page, shape.RelId) is not { External: false } link || !Package.Exists(link.Target)) return shape;
        var text = Package.ReadText(link.Target);
        var own = ChartWorkbook.WithoutBooks(text);
        var root = XmlParser.Parse(own);
        if (ChartWorkbook.FromCaches(root) is { } book) return WithChart(shape, page, link.Target, own, book);
        // names or functions instead of places: the numbers go into a plain table
        var editor = new ChartEditor(own);
        var model = editor.Read();
        if (model.Groups.Count == 0 || model.Groups.All(static g => g.Series.Count == 0)) return WithChart(shape, page, link.Target, own, ChartWorkbook.Create(Sheet, new object?[1, 1]));
        var kind = model.Groups[0].Kind;
        var cells = Named(CellsIn(model), kind);
        return WithChart(shape, page, link.Target, editor.SetData(SeriesOf(Sheet, 0, 0, cells, kind)).Xml, ChartWorkbook.Create(Sheet, cells));
    }

    /// <summary>Gives a chart that was just copied here the colors and fonts of the page it came from, as "keep source formatting" does.</summary>
    private void KeepColors(ChartShape shape, string page, Presentation source, SlidePage from)
    {
        if (shape.IsExtended || Package.RelById(page, shape.RelId) is not { External: false } link || !Package.Exists(link.Target) || Package.PartByKind(link.Target, "themeOverride") is not null) return;
        var master = from as SlideMaster ?? source.MasterOf(from);
        var own = source.OverrideOf(from);
        var pieces = string.Concat(new[] { "a:clrScheme", "a:fontScheme", "a:fmtScheme" }.Select(name => own?.Element.Child(name) is { } x ? own.Fragment.Slice(x) : master?.Theme.Element.Path("a:themeElements", name) is { } y ? master.Theme.Fragment.Slice(y) : ""));
        if (pieces.Length == 0) return;
        var part = Reserve("ppt/theme/themeOverride", ContentTypes.ThemeOverride);
        // pictures in the formats of a theme do not come along
        var text = $"<a:themeOverride xmlns:a=\"{Namespaces.A}\" xmlns:r=\"{Namespaces.R}\">{pieces}</a:themeOverride>";
        Package.SetText(part, PresentationWriter.Declaration + new Relinker(Package, "ppt/theme/nowhere.xml", Package, part).Move(text), ContentTypes.ThemeOverride);
        Package.AddRel(link.Target, "themeOverride", part);
        if ((from.ColorMap ?? (from is Slide s ? source.LayoutOf(s)?.ColorMap : null) ?? master?.ColorMap) is not { } map) return;
        var chart = Package.ReadText(link.Target);
        var root = XmlParser.Parse(chart);
        var edit = new XmlEdit(new Fragment(chart, root));
        edit.Set(root, "c:clrMapOvr", $"<c:clrMapOvr {string.Join(' ', map.Select(static m => $"{m.Key}=\"{XmlText.Attr(m.Value)}\""))}/>", ChartSpaceOrder);
        Package.SetText(link.Target, edit.Apply(0, chart.Length));
    }
}
