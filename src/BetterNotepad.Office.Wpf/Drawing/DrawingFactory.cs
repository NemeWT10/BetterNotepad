using System.Collections.Concurrent;
using System.Globalization;
using System.Windows;
using BetterNotepad.Office.Charts;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Wpf.Charts;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Wpf.Drawing;

/// <summary>
/// Turns DrawingML, VML and chart elements into pieces. One per document, made on the UI thread; <see cref="Create"/> may be
/// called from any thread. Pictures are decoded in the background when a piece is drawn (see <see cref="ILoadingPiece"/>).
/// </summary>
public sealed partial class DrawingFactory : IDrawingFactory
{
    private readonly ConcurrentDictionary<OfficePackage, PictureStore> _stores = new();
    private readonly SynchronizationContext? _context = SynchronizationContext.Current;
    private bool _decodeInPlace;

    public DrawingFactory(DrawingLabels? labels = null) => Labels = labels ?? new DrawingLabels();

    public DrawingLabels Labels { get; }

    /// <summary>How sharp pictures are decoded: device pixels per point (zoom × screen scale × 96 / 72). Draw pieces again after raising it.</summary>
    public double PixelsPerPoint { get; set; } = 2;

    /// <summary>Decode pictures at once, on the thread that draws: for printing and export.</summary>
    public bool DecodeInPlace
    {
        get => _decodeInPlace;
        set
        {
            _decodeInPlace = value;
            foreach (var s in _stores.Values) s.InPlace = value;
        }
    }

    /// <summary>Shows the numbers of charts; the sheet gives its own formatter. Null = a simple built-in one.</summary>
    public NumberFormatter? NumberFormat { get; set; }

    /// <summary>Gives charts the current cells of a range ("Sheet1!$B$2:$B$5"); null = the values saved in the chart.</summary>
    public Func<string, ChartCells?>? ChartValues { get; set; }

    /// <summary>The chart part a c:chart element refers to, null when it is missing.</summary>
    public static string? ChartPart(XElem chart, DrawingScope scope) =>
        scope.Package.RelById(scope.Part, chart["r:id"]) is { External: false } rel && scope.Package.Exists(rel.Target) ? rel.Target : null;

    /// <summary>The part with the ready drawing Office keeps next to a diagram's data.</summary>
    /// <param name="relations">dgm:relIds.</param>
    internal static string? DiagramDrawing(XElem relations, OfficePackage package, string part)
    {
        var drawings = package.RelsOf(part).Where(r => r.Kind == "diagramDrawing" && !r.External && package.Exists(r.Target)).ToList();
        Relationship? drawing = null;
        if (drawings.Count > 1 && package.RelById(part, relations["r:dm"]) is { External: false } data && package.ReadXml(data.Target) is { } model)
        {
            var id = model.Descendants().FirstOrDefault(d => d.Name == "dsp:dataModelExt")?["relId"];
            drawing = drawings.FirstOrDefault(r => r.Id == id);
        }
        return (drawing ?? (drawings.Count > 0 ? drawings[0] : null))?.Target;
    }

    /// <summary>What there is to say about a chart of a newer kind (cx:chart) that is not drawn: its title and its data.</summary>
    internal static string? DescribeNewChart(XElem chart, OfficePackage package, string part) =>
        package.RelById(part, chart["r:id"]) is { External: false } rel && package.ReadXml(rel.Target) is { } space ? NewChartReader.Describe(space, CultureInfo.CurrentCulture) : null;

    /// <summary>A waterfall, funnel or histogram; null for the other new kinds, and when the part is missing.</summary>
    internal ChartPiece? CreateNewChart(XElem chart, Size size, DrawingScope scope)
    {
        var package = scope.Package;
        if (package.RelById(scope.Part, chart["r:id"]) is not { External: false } rel || package.ReadXml(rel.Target) is not { } space) return null;
        var style = package.PartByKind(rel.Target, "chartStyle") is { } look ? package.ReadXml(look) : null;
        return NewChartReader.Read(space, style, new WaterfallNames(Labels.Increase, Labels.Decrease, Labels.Total), CultureInfo.CurrentCulture) is { } model ? new ChartPiece(model, size, scope.Theme, NumberFormat, Labels, true) : null;
    }

    /// <summary>The chart a c:chart element refers to.</summary>
    /// <exception cref="System.IO.InvalidDataException">Its part is missing or damaged.</exception>
    internal ChartPiece CreateChart(XElem chart, Size size, DrawingScope scope, bool onSlide) => Chart(chart, size, scope, onSlide);

    private ChartPiece Chart(XElem e, Size size, DrawingScope scope, bool onSlide = false)
    {
        var package = scope.Package;
        if (ChartPart(e, scope) is not { } part || package.ReadXml(part) is not { } root) throw new System.IO.InvalidDataException("The chart is missing.");
        var theme = scope.Theme;
        // a chart pasted with the look of its source brings that document's colors along
        if (package.PartByKind(part, "themeOverride") is { } over) theme = theme.Overridden(package.ReadXml(over));
        // and says which of them are its background and text
        if (root.Child("c:clrMapOvr") is { Attrs.Length: > 0 } map) theme = theme.Mapped(map.Attrs.Where(static a => !a.Name.Contains(':')).ToDictionary(static a => a.Name, static a => a.Value, StringComparer.Ordinal));
        return new ChartPiece(ChartReader.Read(root, IsOffice2007(package), ChartValues), size, theme, NumberFormat, Labels, onSlide);
    }

    private static bool IsOffice2007(OfficePackage package) =>
        package.Exists("docProps/app.xml") && package.ReadXml("docProps/app.xml")?.Child("ep:AppVersion")?.Text.StartsWith("12.", StringComparison.Ordinal) == true;

    /// <summary>Forgets decoded pictures (a picture part was replaced, the document's tab was hidden).</summary>
    public void Forget() => _stores.Clear();

    public IPiece Create(XElem element, Size sizeInPoints, DrawingScope scope)
    {
        var size = new Size(Sane(sizeInPoints.Width), Sane(sizeInPoints.Height));
        var store = _stores.GetOrAdd(scope.Package, p => new PictureStore(p, _context) { InPlace = _decodeInPlace });
        var host = new PieceHost(this, store);
        Node? node = null;
        double? fit = null, wide = null;
        try
        {
            if (Unwrap(element) is { } e)
            {
                node = new Builder(this, host, scope).Build(e, new Rect(0, 0, size.Width, size.Height), null, true);
                (fit, wide) = node is ShapeNode shape ? (shape.FitHeight, shape.FitWidth) : (null, null);
                if (node is GroupNode { Grown: { } grown }) size = grown;
            }
        }
        catch (Exception ex) when (ex is System.IO.IOException or System.IO.InvalidDataException or FormatException or ArgumentException or InvalidOperationException or OverflowException or KeyNotFoundException or IndexOutOfRangeException or NullReferenceException)
        {
            // odd content: the placeholder below stands for it
        }
        node ??= new PlaceholderNode(Labels.Unsupported) { Box = new Rect(size) };
        return new DrawingPiece(node, host, size) { FitHeight = fit, FitWidth = wide };

        static double Sane(double v) => double.IsFinite(v) ? Math.Clamp(v, 0, 100000) : 0;
    }

    /// <summary>
    /// From what the document holds to the thing drawn: w:drawing → wp:inline → a:graphic → a:graphicData → pic:pic; mc:AlternateContent
    /// → the first choice this app understands, else the fallback.
    /// </summary>
    internal static XElem? Unwrap(XElem? e)
    {
        for (var depth = 0; e is not null && depth < 12; depth++)
        {
            switch (e.Name)
            {
                case "w:drawing": e = e.Child("wp:inline") ?? e.Child("wp:anchor"); break;
                case "wp:inline" or "wp:anchor": e = e.Child("a:graphic"); break;
                case "a:graphic": e = e.Child("a:graphicData"); break;
                case "a:graphicData": e = e.Children.Count > 0 ? e.Children[0] : null; break;
                case "mc:AlternateContent":
                {
                    var choice = e.ChildrenNamed("mc:Choice").FirstOrDefault(c => Understood(c));
                    var next = choice ?? e.Child("mc:Fallback");
                    e = next is { Children.Count: > 0 } ? next.Children[0] : null;
                    break;
                }
                default: return e;
            }
        }
        return e;

        // chart types newer than this app have a text box as their fallback; the choice is taken to show their title
        static bool Understood(XElem choice) =>
            (choice["Requires"] ?? "").Split(' ', StringSplitOptions.RemoveEmptyEntries).All(Namespaces.Understands) || choice.Descendants().Any(d => d.Name == "a:graphicData" && d["uri"]?.EndsWith("/chartex", StringComparison.Ordinal) == true);
    }

    /// <summary>Builds the nodes of one drawing.</summary>
    private sealed partial class Builder(DrawingFactory factory, PieceHost host, DrawingScope scope)
    {
        private Theme Theme => scope.Theme;

        /// <param name="box">The place inside the parent.</param>
        /// <param name="groupFill">The fill of the group around, for a:grpFill.</param>
        /// <param name="outermost">The box comes from the page or the cells, not from the element.</param>
        public Node? Build(XElem e, Rect box, Fill? groupFill, bool outermost)
        {
            if (e.Name == "mc:AlternateContent")
            {
                if (Unwrap(e) is not { } inner) return null;
                e = inner;
            }
            switch (e.Name)
            {
                case "pic:pic" or "xdr:pic" or "a:pic": return Picture(e, box, outermost);
                case "wps:wsp" or "xdr:sp" or "xdr:cxnSp" or "dsp:sp" or "a:sp" or "wps:cxnSp": return Shape(e, box, groupFill, outermost);
                case "wpg:wgp" or "wpg:grpSp" or "xdr:grpSp" or "wpc:wpc" or "dsp:spTree" or "a:grpSp": return Group(e, box, groupFill, outermost);
                case "xdr:graphicFrame" or "wpg:graphicFrame":
                    return Unwrap(e.Child("a:graphic")) is { } g ? Build(g, box, null, outermost) : Missing(box, factory.Labels.Unsupported);
                case "c:chart": return new PieceNode(factory.Chart(e, box.Size, scope)) { Box = box };
                case "cx:chart": return Missing(box, NewChartTitle(e, scope) ?? factory.Labels.Chart);
                case "dgm:relIds": return Diagram(e, box);
                case "w:pict" or "w:object" or "v:shape" or "v:rect" or "v:roundrect" or "v:oval" or "v:line" or "v:polyline" or "v:arc" or "v:curve" or "v:image" or "v:group": return new VmlBuilder(factory, host, scope).Build(e, box);
                default: return Missing(box, factory.Labels.Unsupported);
            }
        }

        /// <summary>The title of a chart of a newer kind (cx:chart).</summary>
        private static string? NewChartTitle(XElem chart, DrawingScope scope)
        {
            var title = scope.Package.RelById(scope.Part, chart["r:id"]) is { External: false } rel ? scope.Package.ReadXml(rel.Target)?.Descendant("cx:title") : null;
            var text = title is null ? "" : string.Concat(title.Descendants().Where(d => d.Name is "a:t" or "cx:v").Select(d => d.Text));
            return text.Length > 0 ? text : null;
        }

        private static PlaceholderNode Missing(Rect box, string text) => new(text) { Box = box };

        private XElem? PropertiesOf(XElem e) => e.Child(e.Prefix + ":spPr") ?? e.Child("wps:spPr") ?? e.Child("pic:spPr") ?? e.Child("xdr:spPr") ?? e.Child("a:spPr");

        /// <summary>Turns and flips from a:xfrm.</summary>
        private static void Turn(Node node, XElem? xfrm)
        {
            node.Rotation = RotationOf(xfrm);
            node.FlipH = xfrm?.Bool("flipH") ?? false;
            node.FlipV = xfrm?.Bool("flipV") ?? false;
        }

        private static double RotationOf(XElem? xfrm) => (xfrm?.Double("rot") ?? 0) / 60000 % 360;

        /// <summary>
        /// Excel anchors a shape turned by about a quarter to the cells its turned box covers. The size in the file tells: when the
        /// box fits it better on its side, the shape is as wide as the box is high.
        /// </summary>
        private static Rect Upright(Rect box, XElem? xfrm, bool outermost)
        {
            var quarter = Math.Abs(RotationOf(xfrm) % 180);
            if (!outermost || quarter is < 45 or >= 135 || xfrm?.Child("a:ext") is not { } ext) return box;
            double cx = (ext.Double("cx") ?? 0) / Units.EmuPerPoint, cy = (ext.Double("cy") ?? 0) / Units.EmuPerPoint;
            if (Math.Abs(box.Width - cy) + Math.Abs(box.Height - cx) >= Math.Abs(box.Width - cx) + Math.Abs(box.Height - cy)) return box;
            return new Rect(box.X + (box.Width - box.Height) / 2, box.Y + (box.Height - box.Width) / 2, box.Height, box.Width);
        }

        // ───────────── pictures and shapes ─────────────

        private ShapeNode Picture(XElem e, Rect box, bool outermost)
        {
            var spPr = PropertiesOf(e);
            var fill = e.Child(e.Prefix + ":blipFill") ?? e.Child("pic:blipFill") ?? e.Child("a:blipFill");
            var look = ShapeLook.Resolve(spPr, e.Child(e.Prefix + ":style"), Theme) with { Fill = fill is null ? Fill.None : new PictureFill(fill) };
            var node = ShapeOf(spPr, look, Upright(box, spPr?.Child("a:xfrm"), outermost));
            Turn(node, spPr?.Child("a:xfrm"));
            node.LineOutside = true;
            return node;
        }

        private ShapeNode ShapeOf(XElem? spPr, ShapeLook look, Rect box)
        {
            var (geometry, adjusts, preset) = ShapeGeometry.FromProperties(spPr);
            string? part = null, missing = null;
            var effects = PictureEffects.None;
            if ((look.Fill as PictureFill ?? look.Line.Fill as PictureFill)?.Element.Child("a:blip") is { } blip)
            {
                (part, var linked) = PicturePaint.PartOf(blip, scope.Package, scope.Part);
                missing = linked ? factory.Labels.LinkedPicture : factory.Labels.PictureMissing;
                effects = PictureEffects.Read(blip, Theme);
                if (part is not null) host.Uses(part, effects);
            }
            return new ShapeNode(host)
            {
                Box = box, Outline = geometry.Compute(box.Width, box.Height, adjusts), Look = look, IsPlainBox = preset == "rect", PicturePart = part, Effects = effects, MissingText = missing,
            };
        }

        private ShapeNode Shape(XElem e, Rect box, Fill? groupFill, bool outermost)
        {
            var spPr = PropertiesOf(e);
            var look = ShapeLook.Resolve(spPr, e.Child(e.Prefix + ":style"), Theme, groupFill);
            var xfrm = spPr?.Child("a:xfrm");
            var node = ShapeOf(spPr, look, Upright(box, xfrm, outermost));
            Turn(node, xfrm);

            var content = e.Path("wps:txbx", "w:txbxContent") ?? e.Child(e.Prefix + ":txBody") ?? e.Child("a:txBody");
            // a Word shape without text has a place for it
            if (content is null && e.Name != "wps:wsp") return node;
            var body = e.Child("wps:bodyPr") ?? content?.Child("a:bodyPr");
            AddText(node, e, content, body, look.TextColor, e.Name == "dsp:sp" ? DiagramTextBox(e, xfrm) : null);
            // in a group it takes its size here; outside of one whoever places the drawing asks for it again
            if (outermost || e.Name != "wps:wsp") return node;
            double w = node.FitWidth ?? box.Width, h = node.FitHeight ?? box.Height;
            if (Math.Abs(w - box.Width) < 0.05 && Math.Abs(h - box.Height) < 0.05) return node;
            var larger = ShapeOf(spPr, look, new Rect(box.X, box.Y, w, h));
            Turn(larger, xfrm);
            AddText(larger, e, content, body, look.TextColor);
            larger.Grown = larger.Box.Size;
            return larger;
        }

        /// <param name="ownRoom">A text rectangle given by the file (diagrams) instead of the geometry's.</param>
        public void AddText(ShapeNode node, XElem shape, XElem? content, XElem? body, Rgba? color, Rect? ownRoom = null)
        {
            var word = content is null or { Name: "w:txbxContent" };
            var layout = scope.Text ?? (word ? null : new DrawingTextLayout(Theme));
            // an empty text of a sheet's shape has a place too: somebody may write there
            if (layout is null || (!word && scope.Text is null && !content!.Descendants().Any(d => d.Name == "a:t" && d.Text.Length > 0))) return;

            var t = node.Outline.Text;
            var room = ownRoom ?? new Rect(t.Left, t.Top, Math.Max(t.Width, 0), Math.Max(t.Height, 0));
            // the text follows a flip with its place, and a vertical flip by standing on its head
            if (node.FlipH) room.X = node.Box.Width - room.Right;
            if (node.FlipV) room.Y = node.Box.Height - room.Bottom;
            var whole = room;
            var turn = node.FlipV ? 180.0 : 0;
            double l = Inset("lIns", 7.2), r = Inset("rIns", 7.2), top = Inset("tIns", 3.6), b = Inset("bIns", 3.6);
            if (word && node.Look.Line is { Visible: true } line)
            {
                // Word keeps its text off the inner half of the outline as well, on every side and in every shape
                var half = line.Width / 2;
                (l, r, top, b) = (l + half, r + half, top + half, b + half);
            }
            room = new Rect(room.X + l, room.Y + top, Math.Max(room.Width - l - r, 1), Math.Max(room.Height - top - b, 1));
            turn += body?["vert"] switch { "vert" or "eaVert" or "wordArtVert" or "mongolianVert" or "wordArtVertRtl" => 90, "vert270" => 270, _ => 0 };
            turn += Math.Round((body?.Double("rot") ?? 0) / 60000);
            if (body?.Bool("upright") == true) turn -= Math.Round(node.Rotation);
            turn = ((turn % 360) + 360) % 360;
            var sideways = turn is 90 or 270;
            var (across, along) = sideways ? (room.Height, room.Width) : (room.Width, room.Height);
            // ornamental text is as large as its shape: its lines together are stretched
            var stretched = !scope.ShowsAllText && body?.Child("a:prstTxWarp")?["prst"] is { } warp && warp != "textNoShape" && !warp.StartsWith("textArch", StringComparison.Ordinal) && !warp.StartsWith("textCircle", StringComparison.Ordinal)
                && !warp.StartsWith("textButton", StringComparison.Ordinal);
            var grows = body?.Child("a:spAutoFit") is not null;
            // Word cuts the text of a box of fixed size, but lets ornamental text run over
            var cut = word ? !grows && body?.Bool("fromWordArt") != true : body?["vertOverflow"] == "clip";
            var wraps = !word || stretched || body?["wrap"] != "none";
            if (layout.LayoutIn(new TextRoom(shape, content, stretched && body?["wrap"] == "none" ? 20000 : across, stretched ? double.PositiveInfinity : along, word && cut && !stretched, wraps, color)) is not { } piece) return;
            var there = piece is not IOptionalText { IsThere: false };
            var anchor = body?["anchor"] ?? "t";
            if (stretched) piece = new StretchedPiece(piece, across, grows ? piece.Height : along);
            node.Text = new ShapeText(piece, room, turn, cut, anchor) { Whole = whole, ShowsAll = scope.ShowsAllText };
            if (!there) return;
            if (grows && !sideways) node.FitHeight = piece.Height + (node.Box.Height - room.Height);
            else if (grows) node.FitWidth = piece.Height + (node.Box.Width - room.Width);
            if (!word && grows && piece is RichText { NeededWidth: > 0 and var needed })
            {
                if (sideways) node.FitHeight = needed + (node.Box.Height - room.Height);
                else node.FitWidth = needed + (node.Box.Width - room.Width);
            }
            if (!wraps && !sideways) node.FitWidth = piece.Width + (node.Box.Width - room.Width);

            double Inset(string name, double normal) => body?.Double(name) is { } v ? v / Units.EmuPerPoint : normal;
        }

        // ───────────── groups ─────────────

        private GroupNode Group(XElem e, Rect box, Fill? groupFill, bool outermost)
        {
            var props = e.Child(e.Prefix + ":grpSpPr") ?? e.Child("wpg:grpSpPr") ?? e.Child("xdr:grpSpPr");
            var xfrm = props?.Child("a:xfrm");
            var node = new GroupNode { Box = Upright(box, xfrm, outermost) };
            Turn(node, xfrm);
            var fill = ShapeLook.FillOf(props, Theme, null, groupFill) ?? groupFill;

            // the children live in coordinates of their own
            XElem? off = xfrm?.Child("a:chOff"), ext = xfrm?.Child("a:chExt");
            double ox = Pt(off, "x"), oy = Pt(off, "y"), w = Pt(ext, "cx"), h = Pt(ext, "cy");
            double sx = w > 0 ? node.Box.Width / w : 1, sy = h > 0 ? node.Box.Height / h : 1;
            if (e.Name == "wpc:wpc" && e.Child("wpc:bg") is { } bg && ShapeLook.FillOf(bg, Theme) is { } back and not NoFill)
                node.Children.Add(new ShapeNode(host) { Box = new Rect(node.Box.Size), Outline = PresetShapes.Get("rect")!.Compute(node.Box.Width, node.Box.Height), Look = new ShapeLook(back, LineLook.None, null, null) });
            foreach (var c in e.Children)
            {
                var child = c.Name == "mc:AlternateContent" ? Unwrap(c) : c;
                if (child is null || FrameOf(child) is not { } frame) continue;
                XElem? o = frame.Child("a:off"), x = frame.Child("a:ext");
                var place = new Rect((Pt(o, "x") - ox) * sx, (Pt(o, "y") - oy) * sy, Math.Max(Pt(x, "cx") * sx, 0), Math.Max(Pt(x, "cy") * sy, 0));
                if (Build(child, place, fill, false) is { } n) node.Children.Add(n);
            }
            node.ApplyFlips();
            node.GrowWithChildren();
            return node;

            static double Pt(XElem? p, string name) => (p?.Double(name) ?? 0) / Units.EmuPerPoint;
        }

        /// <summary>The a:xfrm of something inside a group; null for what is not drawn (names, properties).</summary>
        private XElem? FrameOf(XElem e) => e.Local switch
        {
            "wsp" or "sp" or "cxnSp" or "pic" => PropertiesOf(e)?.Child("a:xfrm"),
            "grpSp" or "wgp" => (e.Child(e.Prefix + ":grpSpPr") ?? e.Child("wpg:grpSpPr"))?.Child("a:xfrm"),
            "graphicFrame" => e.Child(e.Prefix + ":xfrm") ?? e.Child("wpg:xfrm"),
            _ => null,
        };

        // ───────────── diagrams and new charts ─────────────

        /// <summary>SmartArt: Office keeps a ready drawing of it next to its data.</summary>
        private Node Diagram(XElem e, Rect box)
        {
            var drawing = DiagramDrawing(e, scope.Package, scope.Part);
            if (drawing is null || scope.Package.ReadXml(drawing)?.Child("dsp:spTree") is not { } tree) return Missing(box, factory.Labels.Unsupported);
            var inner = new Builder(factory, host, scope with { Part = drawing, Text = null });
            return inner.Group(tree, box, null, false);
        }

        private static Rect? DiagramTextBox(XElem e, XElem? xfrm)
        {
            if (e.Child("dsp:txXfrm") is not { } t || t.Child("a:off") is not { } o || t.Child("a:ext") is not { } x || xfrm?.Child("a:off") is not { } so) return null;
            double Pt(XElem p, string n) => (p.Double(n) ?? 0) / Units.EmuPerPoint;
            return new Rect(Pt(o, "x") - Pt(so, "x"), Pt(o, "y") - Pt(so, "y"), Math.Max(Pt(x, "cx"), 1), Math.Max(Pt(x, "cy"), 1));
        }
    }
}
