using System.Globalization;
using System.Text;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.OpenDocument.Common;

public enum OdfShapeKind : byte
{
    /// <summary>Anything with an outline, with or without text.</summary>
    Shape,
    TextBox,
    /// <summary>A line or connector: it may hang on other shapes.</summary>
    Line,
    Picture,
    Group,
    Table,
    /// <summary>An embedded document: <see cref="OdfShape.Object"/> says which (a chart, an equation, a spreadsheet…).</summary>
    Object,
    /// <summary>Sound or film (draw:plugin).</summary>
    Media,
    /// <summary>The picture of the slide on a notes page.</summary>
    Thumbnail,
    /// <summary>A button, field or list of a form.</summary>
    Control,
}

/// <summary>A drawing object read from an OpenDocument file, its look already in DrawingML. What is around it (anchor, placeholder) is up to the kind of document.</summary>
public sealed class OdfShape
{
    public required OdfShapeKind Kind { get; init; }

    /// <summary>The element in the file: draw:frame, draw:custom-shape, draw:g…</summary>
    public required XElem Element { get; init; }

    public required OdfGraphics Look { get; init; }

    public OdfScope Scope { get; init; }

    public OdfBox Box { get; set; }

    public string Name { get; init; } = "";
    public string Title { get; init; } = "";
    public string Description { get; init; } = "";

    /// <summary>What other elements call it (draw:id, xml:id).</summary>
    public string? Id { get; init; }

    /// <summary>The number in the Office file, given when it is written.</summary>
    public int Number { get; set; }

    /// <summary>a:prstGeom or a:custGeom.</summary>
    public string Geometry { get; set; } = "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>";

    /// <summary>Fill, line and effects; "" where the file says nothing.</summary>
    public string Fill { get; set; } = "";
    public string Line { get; set; } = "";
    public string Effects { get; set; } = "";

    /// <summary>a:bodyPr with its insets, anchor and so on.</summary>
    public string Body { get; set; } = "<a:bodyPr/>";

    /// <summary>An element with nothing but the paragraphs and lists; null for a shape without text.</summary>
    public XElem? Text { get; init; }

    /// <summary>Fontwork: fill and line belong to the letters (they go into every a:rPr, first the line, then the fill).</summary>
    public string LetterLook { get; set; } = "";

    public List<OdfShape> Children { get; } = [];

    /// <summary>The picture of a frame: also what is shown instead of an object or film.</summary>
    public OdfPicture? Picture { get; init; }

    /// <summary>The drawing of which <see cref="Picture"/> is the bitmap.</summary>
    public OdfPicture? Svg { get; init; }

    /// <summary>a:srcRect, or "".</summary>
    public string Crop { get; init; } = "";

    /// <summary>Changes of color inside of a:blip.</summary>
    public string Recolor { get; init; } = "";

    /// <summary>table:table of a frame.</summary>
    public XElem? Table { get; init; }

    /// <summary>The embedded document of a frame.</summary>
    public OdfDocument? Object { get; init; }

    /// <summary>What <see cref="Object"/> holds: "chart", "formula", "spreadsheet"… ("" = something else, only its picture can be shown).</summary>
    public string ObjectKind { get; init; } = "";

    /// <summary>What it links to: an address, "#Slide 3", or null. Clicks with other actions are office:event-listeners.</summary>
    public string? Link { get; init; }

    /// <summary>What the ends of a connector hang on: the id of a shape and its glue point.</summary>
    public (string Id, int Glue)? Start { get; init; }
    public (string Id, int Glue)? End { get; init; }

    public IEnumerable<OdfShape> All() => Children.SelectMany(c => c.All()).Prepend(this);
}

/// <summary>Reads the drawing objects of a document.</summary>
public sealed class OdfShapes(OdfDocument document, OdfStyles styles, OdfPictures pictures, OdfLosses losses)
{
    private const int MaxDepth = 60;

    public OdfPaint Paint { get; } = new(styles, pictures);

    /// <summary>The text of a shape is counted here to find out how much a "shrink to fit" text was shrunk; null = not counted.</summary>
    public Func<OdfShape, double, double, double>? FitText { get; set; }

    public static bool IsShape(XElem e) => e.Prefix is "draw" or "dr3d" && e.Local is "frame" or "custom-shape" or "rect" or "ellipse" or "circle" or "line" or "polyline" or "polygon" or "path" or "regular-polygon" or "connector" or "measure" or "caption"
        or "g" or "a" or "control" or "page-thumbnail" or "scene";

    /// <summary>All shapes directly in an element (a page, a group, a paragraph).</summary>
    /// <param name="part">The part of the package they go into.</param>
    public List<OdfShape> ReadAll(XElem parent, OdfScope scope, string part)
    {
        var list = new List<OdfShape>();
        // LibreOffice writes shapes in the order they lie; a draw:z-index says otherwise in texts
        foreach (var c in parent.Children)
            if (Read(c, scope, part) is { } s) list.Add(s);
        return list;
    }

    public OdfShape? Read(XElem e, OdfScope scope, string part) => Read(e, scope, part, null, 0);

    private OdfShape? Read(XElem e, OdfScope scope, string part, string? link, int depth)
    {
        if (!IsShape(e) || depth > MaxDepth) return null;
        if (e.Name == "draw:a")
            return e.Children.FirstOrDefault(IsShape) is { } inside ? Read(inside, scope, part, e["xlink:href"], depth + 1) : null;
        if (e.Name == "dr3d:scene")
        {
            losses.Add(LossKind.Shapes);
            return null;
        }
        link ??= e.Child("draw:a")?["xlink:href"];
        var style = styles.Find("presentation", e["presentation:style-name"], scope) ?? styles.Find("graphic", e["draw:style-name"], scope);
        var look = new OdfGraphics(styles, style);
        if (e.Name == "draw:g") return Group(e, look, scope, part, link, depth);
        if (e.Name is "draw:line" or "draw:connector" or "draw:measure") return Straight(e, look, scope, part, link);

        var transform = OdfMatrix.Parse(e["draw:transform"]);
        double w = Length(e, "svg:width"), h = Length(e, "svg:height");
        if (e.Name == "draw:frame") return Frame(e, look, scope, part, link, transform);
        if (e.Name == "draw:circle" && OdfUnits.Points(e["svg:r"]) is { } r) (w, h) = (2 * r, 2 * r);
        double x = Length(e, "svg:x"), y = Length(e, "svg:y");
        if (e["svg:x"] is null && OdfUnits.Points(e["svg:cx"]) is { } cx) x = cx - w / 2;
        if (e["svg:y"] is null && OdfUnits.Points(e["svg:cy"]) is { } cy) y = cy - h / 2;
        var box = transform.Box(x, y, w, h);
        var geometry = Rect();
        var open = false;
        var wide = Math.Max(w, 0.01);
        var tall = Math.Max(h, 0.01);
        switch (e.Name)
        {
            case "draw:rect":
                if ((OdfUnits.Points(e["draw:corner-radius"]) ?? OdfUnits.Points(e["svg:rx"])) is > 0 and var radius) geometry = Preset("roundRect", Math.Min(radius / Math.Min(wide, tall), 0.5) * 100000);
                break;
            case "draw:ellipse" or "draw:circle": geometry = Ellipse(e); break;
            case "draw:custom-shape": return Custom(e, look, scope, part, link, box, wide, tall);
            case "draw:regular-polygon": geometry = OdfPaths.Custom(Regular(e, wide, tall), true, wide, tall); break;
            case "draw:caption": geometry = Caption(e, wide, tall); break;
            case "draw:polygon" or "draw:polyline" or "draw:path":
            {
                var steps = e.Name == "draw:path" ? OdfPaths.Parse(e["svg:d"]) : OdfPaths.Points(e["draw:points"], e.Name == "draw:polygon");
                open = !steps.Exists(s => s.Kind == 'Z');
                var view = OdfPaths.ViewBox(e["svg:viewBox"]) is { Width: > 0 } or { Height: > 0 } ? OdfPaths.ViewBox(e["svg:viewBox"])!.Value : OdfPaths.Bounds(steps) is { } b ? (b.Left, b.Top, b.Right - b.Left, b.Bottom - b.Top) : (0, 0, 1, 1);
                var (vx, vy, vw, vh) = view;
                geometry = OdfPaths.Custom(OdfPaths.Fit(steps, vx, vy, vw > 0 ? w / vw : 1, vh > 0 ? h / vh : 1), !open, w, h);
                break;
            }
            case "draw:control":
                losses.Add(LossKind.FormControls);
                return new OdfShape { Kind = OdfShapeKind.Control, Element = e, Look = look, Scope = scope, Box = box, Name = e["draw:name"] ?? "" };
            case "draw:page-thumbnail": return Make(OdfShapeKind.Thumbnail, e, look, scope, link, box);
        }
        var shape = Make(OdfShapeKind.Shape, e, look, scope, link, box, TextIn(e));
        shape.Geometry = geometry;
        Dress(shape, part, open, open);
        return shape;
    }

    private static double Length(XElem e, string attribute) => OdfUnits.Points(e[attribute]) ?? 0;

    private static bool HasText(XElem e) => e.Children.Any(c => c.Prefix == "text" && c.Local is "p" or "h" or "list");

    /// <summary>
    /// The paragraphs and lists of a shape without what stands beside them: titles, glue points, its outline. They keep their places in the source.
    /// Null without any.
    /// </summary>
    private static XElem? TextIn(XElem e)
    {
        var text = e.Children.Where(static c => c.Prefix == "text").ToList();
        return !HasText(e) ? null : text.Count == e.Children.Count ? e
            : new XElem { Name = e.Name, Attrs = e.Attrs, ChildList = text, Start = e.Start, End = e.End, ContentStart = text[0].Start, ContentEnd = text[^1].End };
    }

    private static string Rect() => "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>";

    private static string Preset(string name, params ReadOnlySpan<double> adjusts)
    {
        var sb = new StringBuilder($"<a:prstGeom prst=\"{name}\"><a:avLst>");
        for (var i = 0; i < adjusts.Length; i++) sb.Append(CultureInfo.InvariantCulture, $"<a:gd name=\"adj{(adjusts.Length == 1 ? "" : (i + 1).ToString(CultureInfo.InvariantCulture))}\" fmla=\"val {Math.Round(adjusts[i])}\"/>");
        return sb.Append("</a:avLst></a:prstGeom>").ToString();
    }

    private static OdfShape Make(OdfShapeKind kind, XElem e, OdfGraphics look, OdfScope scope, string? link, OdfBox box, XElem? text = null) => new()
    {
        Kind = kind, Element = e, Look = look, Scope = scope, Link = link, Box = box, Text = text, Name = e["draw:name"] ?? "", Title = e.Child("svg:title")?.Text ?? "", Description = e.Child("svg:desc")?.Text ?? "", Id = e["xml:id"] ?? e["draw:id"],
    };

    /// <summary>Fill, line, effects and the settings of the text.</summary>
    private void Dress(OdfShape s, string part, bool open, bool ends)
    {
        s.Fill = open ? "<a:noFill/>" : Paint.Fill(s.Look, part, s.Box.WidthPt, s.Box.HeightPt);
        s.Line = Paint.Line(s.Look, ends);
        s.Effects = Paint.Effects(s.Look);
        s.Body = BodyOf(s);
    }

    // ───────────── kinds ─────────────

    private OdfShape Group(XElem e, OdfGraphics look, OdfScope scope, string part, string? link, int depth)
    {
        var children = new List<OdfShape>();
        foreach (var c in e.Children)
            if (Read(c, scope, part, null, depth + 1) is { } s) children.Add(s);
        long l = 0, t = 0, r = 0, b = 0;
        if (children.Count > 0)
        {
            var all = children.Select(c => c.Box.Bounds).ToList();
            (l, t, r, b) = (all.Min(c => c.Left), all.Min(c => c.Top), all.Max(c => c.Right), all.Max(c => c.Bottom));
        }
        var group = Make(OdfShapeKind.Group, e, look, scope, link, new OdfBox(l, t, r - l, b - t));
        group.Children.AddRange(children);
        return group;
    }

    private OdfShape Custom(XElem e, OdfGraphics look, OdfScope scope, string part, string? link, OdfBox box, double w, double h)
    {
        var g = e.Child("draw:enhanced-geometry");
        if (g?.Bool("draw:mirror-horizontal") == true) box = box with { FlipH = !box.FlipH };
        if (g?.Bool("draw:mirror-vertical") == true) box = box with { FlipV = !box.FlipV };
        // PowerPoint mirrors what is turned already, the standard turns what is mirrored
        if (Paint.IsOffice && box.FlipH != box.FlipV) box = box with { Rotation = (360 - box.Rotation) % 360 };
        var shape = Make(OdfShapeKind.Shape, e, look, scope, link, box, TextIn(e));
        var fills = look["draw:fill"] is not (null or "none");
        var strokes = look["draw:stroke"] is not (null or "none");
        if (g is not null && g.Bool("draw:text-path") == true && HasText(e))
        {
            Dress(shape, part, false, false);
            shape.LetterLook = shape.Line + shape.Fill;
            var warp = WarpOf(g["draw:type"]);
            shape.Body = shape.Body.Replace("/>", "></a:bodyPr>", StringComparison.Ordinal);
            var at = shape.Body.IndexOf('>') + 1;
            shape.Body = shape.Body[..at] + $"<a:prstTxWarp prst=\"{warp}\"><a:avLst/></a:prstTxWarp>" + (shape.Body.Contains("utofit", StringComparison.Ordinal) || shape.Body.Contains("AutoFit", StringComparison.Ordinal) ? "" : "<a:noAutofit/>") + "</a:bodyPr>";
            shape.Fill = "<a:noFill/>";
            shape.Line = "<a:ln><a:noFill/></a:ln>";
            shape.Effects = "";
            return shape;
        }
        if (g is not null) shape.Geometry = OdfPresets.Read(g, w, h, fills, strokes, shape.Text is not null);
        if (g?.Bool("draw:extrusion") == true) losses.Add(LossKind.ShapeEffects);
        Dress(shape, part, false, PresetShapes.IsLine(PresetOf(shape.Geometry)));
        return shape;
    }

    internal static string? PresetOf(string geometry) => geometry.StartsWith("<a:prstGeom prst=\"", StringComparison.Ordinal) ? geometry[18..geometry.IndexOf('"', 18)] : null;

    private static readonly Dictionary<string, string> Warps = new(StringComparer.Ordinal)
    {
        ["fontwork-plain-text"] = "textPlain", ["fontwork-wave"] = "textWave1", ["fontwork-inflate"] = "textInflate", ["fontwork-stop"] = "textStop", ["fontwork-curve-up"] = "textCurveUp", ["fontwork-curve-down"] = "textCurveDown",
        ["fontwork-triangle-up"] = "textTriangle", ["fontwork-triangle-down"] = "textTriangleInverted", ["fontwork-fade-right"] = "textFadeRight", ["fontwork-fade-left"] = "textFadeLeft", ["fontwork-fade-up"] = "textFadeUp",
        ["fontwork-fade-down"] = "textFadeDown", ["fontwork-slant-up"] = "textSlantUp", ["fontwork-slant-down"] = "textSlantDown", ["fontwork-fade-up-and-right"] = "textCascadeUp", ["fontwork-fade-up-and-left"] = "textCascadeDown",
        ["fontwork-chevron-up"] = "textChevron", ["fontwork-chevron-down"] = "textChevronInverted", ["fontwork-arch-up-curve"] = "textArchUp", ["fontwork-arch-down-curve"] = "textArchDown", ["fontwork-circle-curve"] = "textCircle",
        ["fontwork-open-circle-curve"] = "textButton", ["fontwork-arch-up-pour"] = "textArchUpPour", ["fontwork-arch-down-pour"] = "textArchDownPour", ["fontwork-circle-pour"] = "textCirclePour", ["fontwork-open-circle-pour"] = "textButtonPour",
        ["mso-spt136"] = "textPlain", ["mso-spt137"] = "textStop", ["mso-spt138"] = "textTriangle", ["mso-spt139"] = "textTriangleInverted", ["mso-spt140"] = "textChevron", ["mso-spt141"] = "textChevronInverted",
        ["mso-spt142"] = "textRingInside", ["mso-spt143"] = "textRingOutside", ["mso-spt144"] = "textArchUp", ["mso-spt145"] = "textArchDown", ["mso-spt146"] = "textCircle", ["mso-spt147"] = "textButton", ["mso-spt148"] = "textArchUpPour",
        ["mso-spt149"] = "textArchDownPour", ["mso-spt150"] = "textCirclePour", ["mso-spt151"] = "textButtonPour", ["mso-spt152"] = "textCurveUp", ["mso-spt153"] = "textCurveDown", ["mso-spt154"] = "textCascadeUp", ["mso-spt155"] = "textCascadeDown",
        ["mso-spt156"] = "textWave1", ["mso-spt157"] = "textWave2", ["mso-spt158"] = "textDoubleWave1", ["mso-spt159"] = "textWave4", ["mso-spt160"] = "textInflate", ["mso-spt161"] = "textDeflate", ["mso-spt162"] = "textInflateBottom",
        ["mso-spt163"] = "textDeflateBottom", ["mso-spt164"] = "textInflateTop", ["mso-spt165"] = "textDeflateTop", ["mso-spt166"] = "textDeflateInflate", ["mso-spt167"] = "textDeflateInflateDeflate", ["mso-spt168"] = "textFadeRight",
        ["mso-spt169"] = "textFadeLeft", ["mso-spt170"] = "textFadeUp", ["mso-spt171"] = "textFadeDown", ["mso-spt172"] = "textSlantUp", ["mso-spt173"] = "textSlantDown", ["mso-spt174"] = "textCanUp", ["mso-spt175"] = "textCanDown",
    };

    internal static string WarpOf(string? type) => type is null ? "textPlain" : Warps.TryGetValue(type, out var w) ? w : type.StartsWith("ooxml-text", StringComparison.Ordinal) && TextWarps.Get(type[6..]) is not null ? type[6..] : "textPlain";

    private static string Ellipse(XElem e)
    {
        var kind = e["draw:kind"] ?? "full";
        if (kind == "full") return "<a:prstGeom prst=\"ellipse\"><a:avLst/></a:prstGeom>";
        static double Clockwise(double? degrees) => ((360 - (degrees ?? 0)) % 360 + 360) % 360 * 60000;
        return Preset(kind switch { "section" => "pie", "cut" => "chord", _ => "arc" }, Clockwise(OdfUnits.Degrees(e["draw:end-angle"])), Clockwise(OdfUnits.Degrees(e["draw:start-angle"])));
    }

    private static List<PathStep> Regular(XElem e, double w, double h)
    {
        var n = Math.Clamp(e.Int("draw:corners") ?? 5, 3, 1000);
        var star = e.Bool("draw:concave") == true;
        var inner = 1 - Math.Clamp(OdfUnits.Percent(e["draw:sharpness"]) ?? 0, 0, 1);
        var pen = new PathPen(1, 1);
        for (var i = 0; i < (star ? 2 * n : n); i++)
        {
            double a = 2 * Math.PI * i / (star ? 2 * n : n) - Math.PI / 2, r = star && i % 2 == 1 ? inner : 1, x = w / 2 * (1 + r * Math.Cos(a)), y = h / 2 * (1 + r * Math.Sin(a));
            if (i == 0) pen.Move(x, y);
            else pen.Line(x, y);
        }
        pen.Close();
        return pen.Steps;
    }

    private static string Caption(XElem e, double w, double h)
    {
        double px = Length(e, "draw:caption-point-x"), py = Length(e, "draw:caption-point-y");
        // the line leaves from the side the point lies on
        double sx = Math.Clamp(px, 0, w), sy = Math.Clamp(py, 0, h);
        if (px >= 0 && px <= w && py > h) sx = w / 2;
        else if (px >= 0 && px <= w && py < 0) sx = w / 2;
        else sy = h / 2;
        return Preset("borderCallout1", sy / h * 100000, sx / w * 100000, py / h * 100000, px / w * 100000);
    }

    // ───────────── lines ─────────────

    private OdfShape Straight(XElem e, OdfGraphics look, OdfScope scope, string part, string? link)
    {
        var m = OdfMatrix.Parse(e["draw:transform"]);
        var (x1, y1) = m.Apply(Length(e, "svg:x1"), Length(e, "svg:y1"));
        var (x2, y2) = m.Apply(Length(e, "svg:x2"), Length(e, "svg:y2"));
        var measure = e.Name == "draw:measure";
        if (measure)
        {
            // the line stands beside what it measures
            double away = look.Points("draw:line-distance", 0), length = Math.Sqrt((x2 - x1) * (x2 - x1) + (y2 - y1) * (y2 - y1));
            if (length > 0) (x1, y1, x2, y2) = (x1 + (y2 - y1) / length * away, y1 - (x2 - x1) / length * away, x2 + (y2 - y1) / length * away, y2 - (x2 - x1) / length * away);
        }
        var box = OdfBox.Points(Math.Min(x1, x2), Math.Min(y1, y2), x2 - x1, y2 - y1, 0, x2 < x1, y2 < y1);
        var geometry = "<a:prstGeom prst=\"line\"><a:avLst/></a:prstGeom>";
        (string, int)? start = null, end = null;
        if (e.Name == "draw:connector")
        {
            var type = e["draw:type"] ?? "standard";
            if (e["draw:start-shape"] is { Length: > 0 } from) start = (from, e.Int("draw:start-glue-point") ?? -1);
            if (e["draw:end-shape"] is { Length: > 0 } to) end = (to, e.Int("draw:end-glue-point") ?? -1);
            geometry = "<a:prstGeom prst=\"straightConnector1\"><a:avLst/></a:prstGeom>";
            if (type != "line") (box, geometry) = Bent(e, type, x1, y1, x2, y2) ?? (box, geometry);
        }
        var text = TextIn(e) is { } words && document.Content.PlainText(words).Length > 0 ? words : null;
        var shape = new OdfShape
        {
            Kind = text is null ? OdfShapeKind.Line : OdfShapeKind.Shape, Element = e, Look = look, Scope = scope, Link = link, Box = box, Text = text, Name = e["draw:name"] ?? "", Title = e.Child("svg:title")?.Text ?? "", Description = e.Child("svg:desc")?.Text ?? "",
            Id = e["xml:id"] ?? e["draw:id"], Start = start, End = end, Geometry = geometry,
        };
        Dress(shape, part, true, true);
        if (measure && !shape.Line.Contains("<a:headEnd", StringComparison.Ordinal)) shape.Line = shape.Line.Replace("</a:ln>", "<a:headEnd type=\"triangle\"/><a:tailEnd type=\"triangle\"/></a:ln>", StringComparison.Ordinal);
        return shape;
    }

    /// <summary>A connector with corners or a curve, as the preset with as many pieces; null when its way is not known.</summary>
    private static (OdfBox, string)? Bent(XElem e, string type, double x1, double y1, double x2, double y2)
    {
        var steps = OdfPaths.Parse(e["svg:d"]).Where(s => s.Kind != 'Z').ToList();
        // the corners; of a curve the ends of its pieces and where it bends
        var points = new List<(double X, double Y)>();
        foreach (var s in steps)
            if (s.Kind != 'C') points.Add((s.X1, s.Y1));
            else if (points.Count > 0)
            {
                var (px, py) = points[^1];
                // leaving along one axis: the corner the curve rounds off
                var across = Math.Abs(s.Y1 - py) <= Math.Abs(s.X1 - px);
                if (Math.Abs(s.X3 - px) > 1e-6 && Math.Abs(s.Y3 - py) > 1e-6) points.Add(across ? (s.X3, py) : (px, s.Y3));
                points.Add((s.X3, s.Y3));
            }
        var curve = type == "curve";
        if (points.Count < 2)
        {
            // no way given: as a program would draw it, out sideways and through the middle
            var middle = (x1 + x2) / 2;
            points = [(x1, y1), (middle, y1), (middle, y2), (x2, y2)];
        }
        else
        {
            var (fx, fy) = points[0];
            var (lx, ly) = points[^1];
            double sx = Math.Abs(lx - fx) > 1e-6 ? (x2 - x1) / (lx - fx) : double.NaN, sy = Math.Abs(ly - fy) > 1e-6 ? (y2 - y1) / (ly - fy) : double.NaN;
            if (double.IsNaN(sx)) sx = double.IsNaN(sy) ? 72 / 2540.0 : Math.Abs(sy);
            if (double.IsNaN(sy)) sy = Math.Abs(sx);
            points = [.. points.Select(p => (x1 + (p.X - fx) * sx, y1 + (p.Y - fy) * sy))];
        }
        // corners that are none: three points on one line
        for (var i = 1; i + 1 < points.Count;)
        {
            var ((ax, ay), (bx, by), (cx, cy)) = (points[i - 1], points[i], points[i + 1]);
            if ((Math.Abs(ax - bx) < 0.05 && Math.Abs(bx - cx) < 0.05) || (Math.Abs(ay - by) < 0.05 && Math.Abs(by - cy) < 0.05)) points.RemoveAt(i);
            else i++;
        }
        if (points.Count is < 3 or > 6) return points.Count == 2 ? null : (OdfBox.Points(Math.Min(x1, x2), Math.Min(y1, y2), x2 - x1, y2 - y1, 0, x2 < x1, y2 < y1), "<a:prstGeom prst=\"straightConnector1\"><a:avLst/></a:prstGeom>");
        var kind = $"{(curve ? "curved" : "bent")}Connector{points.Count - 1}";
        // the presets leave sideways: one that leaves upwards or downwards is turned by a quarter
        double mx = (x1 + x2) / 2, my = (y1 + y2) / 2;
        var upright = Math.Abs(points[1].Y - points[0].Y) > Math.Abs(points[1].X - points[0].X);
        var turned = upright ? points.Select(p => (X: mx + (p.Y - my), Y: my - (p.X - mx))).ToList() : points;
        var (sx1, sy1) = turned[0];
        var (ex, ey) = turned[^1];
        double w = ex - sx1, h = ey - sy1;
        var adjusts = new List<double>();
        for (var i = 1; i + 2 < turned.Count; i++)
            adjusts.Add(i % 2 == 1 ? Math.Abs(w) < 0.05 ? 50000 : (turned[i].X - sx1) / w * 100000 : Math.Abs(h) < 0.05 ? 50000 : (turned[i].Y - sy1) / h * 100000);
        var box = OdfBox.Points(Math.Min(sx1, ex), Math.Min(sy1, ey), w, h, upright ? 90 : 0, w < 0, h < 0);
        // names of adjust values count from 1 here even when there is one
        var list = string.Concat(adjusts.Select((a, i) => string.Create(CultureInfo.InvariantCulture, $"<a:gd name=\"adj{i + 1}\" fmla=\"val {Math.Round(Math.Clamp(a, -1e8, 1e8))}\"/>")));
        return (box, $"<a:prstGeom prst=\"{kind}\"><a:avLst>{list}</a:avLst></a:prstGeom>");
    }

    /// <summary>The number Office gives a glue point of this shape; null when it has none there.</summary>
    public static int? SiteOf(OdfShape shape, int glue)
    {
        double w = shape.Box.WidthPt, h = shape.Box.HeightPt;
        (double X, double Y) at;
        if (glue is >= 0 and < 4) at = glue switch { 0 => (w / 2, 0), 1 => (w, h / 2), 2 => (w / 2, h), _ => (0, h / 2) };
        else if (shape.Element.ChildrenNamed("draw:glue-point").FirstOrDefault(p => p.Int("draw:id") == glue) is { } own)
        {
            // from the middle, in shares of the size
            double? px = OdfUnits.Percent(own["svg:x"]), py = OdfUnits.Percent(own["svg:y"]);
            at = (w * (0.5 + (px ?? (OdfUnits.Points(own["svg:x"]) ?? 0) / Math.Max(w, 0.01))), h * (0.5 + (py ?? (OdfUnits.Points(own["svg:y"]) ?? 0) / Math.Max(h, 0.01))));
        }
        else if (glue >= 4 && shape.Element.Child("draw:enhanced-geometry") is { } g && OdfGeometry.Compute(g, w, h).Glue is { } points && glue - 4 < points.Count) at = points[glue - 4];
        else return null;
        var (geometry, adjusts, preset) = ShapeGeometry.FromProperties(XmlParser.ParseFragment($"<a:spPr>{shape.Geometry}</a:spPr>"));
        var sites = ShapeSites.Of(geometry, preset, w, h, adjusts);
        int? best = null;
        var near = double.MaxValue;
        for (var i = 0; i < sites.Count; i++)
        {
            var d = (sites[i].X - at.X) * (sites[i].X - at.X) + (sites[i].Y - at.Y) * (sites[i].Y - at.Y);
            if (d < near) (best, near) = (i, d);
        }
        return best;
    }

    // ───────────── frames ─────────────

    private OdfShape? Frame(XElem e, OdfGraphics look, OdfScope scope, string part, string? link, OdfMatrix transform)
    {
        double w = Length(e, "svg:width"), h = Length(e, "svg:height");
        var text = e.Child("draw:text-box");
        // a box that grows only has a smallest height
        if (e["svg:height"] is null) h = OdfUnits.Points(text?["fo:min-height"]) ?? OdfUnits.Points(e["fo:min-height"]) ?? OdfUnits.Points(look["fo:min-height"]) ?? 0;
        if (e["svg:width"] is null) w = OdfUnits.Points(text?["fo:min-width"]) ?? OdfUnits.Points(e["fo:min-width"]) ?? OdfUnits.Points(look["fo:min-width"]) ?? 0;
        var box = transform.Box(Length(e, "svg:x"), Length(e, "svg:y"), w, h);
        if (look["style:mirror"] is { } mirror)
        {
            if (mirror.Contains("horizontal", StringComparison.Ordinal)) box = box with { FlipH = !box.FlipH };
            if (mirror.Contains("vertical", StringComparison.Ordinal)) box = box with { FlipV = !box.FlipV };
        }
        if (text is not null)
        {
            var shape = Make(OdfShapeKind.TextBox, e, look, scope, link, box, text);
            if (OdfUnits.Points(text["draw:corner-radius"]) is > 0 and var radius) shape.Geometry = Preset("roundRect", Math.Min(radius / Math.Max(0.01, Math.Min(w, h)), 0.5) * 100000);
            Dress(shape, part, false, false);
            return shape;
        }
        var table = e.Child("table:table");
        var (shown, svg) = OdfPictures.Choose(document, e);
        XElem? inner = e.Child("draw:object"), plugin = e.Child("draw:plugin");
        OdfDocument? inside = null;
        var kind = OdfShapeKind.Picture;
        var holds = "";
        if (table is not null) kind = OdfShapeKind.Table;
        else if (plugin is not null) kind = OdfShapeKind.Media;
        else if (inner is not null || e.Child("draw:object-ole") is not null)
        {
            kind = OdfShapeKind.Object;
            inside = inner is null ? null : document.OpenObject(inner);
            holds = inside?.ContentRoot.Name == "math:math" ? "formula" : inside?.Body?.Local ?? "";
        }
        else if (e.Child("draw:image") is not { } image)
        {
            // an applet, a page of the web, an empty placeholder
            if (e.Child("draw:floating-frame") is not null || e.Child("draw:applet") is not null) losses.Add(LossKind.EmbeddedObjects);
            if (e["presentation:class"] is null) return null;
        }
        else if (shown is null && svg is null)
        {
            if (image["xlink:href"] is { Length: > 0 } && e.Bool("presentation:placeholder") != true) losses.Add(LossKind.Pictures);
            if (e["presentation:class"] is null) return null;
        }
        var frame = new OdfShape
        {
            Kind = kind, Element = e, Look = look, Scope = scope, Link = link, Box = box, Name = e["draw:name"] ?? "", Title = e.Child("svg:title")?.Text ?? "", Description = e.Child("svg:desc")?.Text ?? "", Id = e["xml:id"] ?? e["draw:id"],
            Picture = shown, Svg = svg, Crop = kind == OdfShapeKind.Picture ? CropOf(look["fo:clip"], shown) : "", Recolor = Recolored(look), Table = table, Object = inside, ObjectKind = holds,
        };
        frame.Fill = Paint.Fill(look, part, w, h);
        // the line of the default style is not meant for pictures
        frame.Line = look.Said("draw:stroke") is not null || look.Said("fo:border") is not null ? Paint.Line(look) : "";
        frame.Effects = Paint.Effects(look);
        return frame;
    }

    /// <summary>"rect(0.5cm, 0cm, 1cm, 0cm)": how much is cut off on top, right, below and left, measured on the picture in its own size.</summary>
    private static string CropOf(string? clip, OdfPicture? picture)
    {
        if (clip is null || picture is not { Size: (> 0, > 0) } || !clip.StartsWith("rect(", StringComparison.Ordinal)) return "";
        var v = clip[5..].TrimEnd(')').Split([',', ' '], StringSplitOptions.RemoveEmptyEntries).Select(s => OdfUnits.Points(s) ?? 0).ToList();
        if (v.Count < 4 || v.All(x => Math.Abs(x) < 0.01)) return "";
        var (w, h) = picture.Size;
        string Side(string name, double cut, double all) => Math.Abs(cut / all) < 1e-4 ? "" : string.Create(CultureInfo.InvariantCulture, $" {name}=\"{Math.Round(cut / all * 100000)}\"");
        return $"<a:srcRect{Side("l", v[3], w)}{Side("t", v[0], h)}{Side("r", v[1], w)}{Side("b", v[2], h)}/>";
    }

    private static string Recolored(OdfGraphics g)
    {
        var sb = new StringBuilder();
        if ((OdfUnits.Percent(g["draw:image-opacity"]) ?? OdfUnits.Percent(g.Said("draw:opacity"))) is { } see and < 0.9995) sb.Append(CultureInfo.InvariantCulture, $"<a:alphaModFix amt=\"{Math.Round(Math.Max(0, see) * 100000)}\"/>");
        var mode = g["draw:color-mode"];
        if (mode == "greyscale") sb.Append("<a:grayscl/>");
        if (mode == "mono") sb.Append("<a:biLevel thresh=\"50000\"/>");
        double bright = OdfUnits.Percent(g["draw:luminance"]) ?? 0, contrast = OdfUnits.Percent(g["draw:contrast"]) ?? 0;
        if (mode == "watermark") (bright, contrast) = (Math.Min(1, bright + 0.5), Math.Max(-1, contrast - 0.7));
        if (bright != 0 || contrast != 0) sb.Append(CultureInfo.InvariantCulture, $"<a:lum bright=\"{Math.Round(bright * 100000)}\" contrast=\"{Math.Round(contrast * 100000)}\"/>");
        return sb.ToString();
    }

    // ───────────── text settings ─────────────

    /// <summary>a:bodyPr of a shape with text.</summary>
    private string BodyOf(OdfShape s)
    {
        var g = s.Look;
        var frame = s.Kind == OdfShapeKind.TextBox;
        long Inset(string side) => Units.PtToEmu(OdfUnits.Points(styles.GetSide(g.Style, "style:graphic-properties", "fo:padding", side, false) ?? g["fo:padding-" + side] ?? g["fo:padding"]) ?? 0);
        var sb = new StringBuilder("<a:bodyPr");
        var mode = g["loext:writing-mode"] ?? g["style:writing-mode"] ?? g.Paragraph("loext:writing-mode") ?? g.Paragraph("style:writing-mode");
        // counted against the clock; a shape mirrored upside down turns the text over in Office, and here it does not
        var turned = ((OdfUnits.Degrees(s.Element.Child("draw:enhanced-geometry")?["draw:text-rotate-angle"]) ?? 0) % 360 + 360) % 360;
        var vert = mode switch { "tb-rl" or "tb" => "eaVert", "tb-lr" => "mongolianVert", "bt-lr" or "sideways-lr" => "vert270", "tb-rl90" or "sideways-rl" => "vert", _ => turned switch { 90 => "vert270", 270 => "vert", _ => null } };
        var turn = ((s.Box.FlipV && s.Kind == OdfShapeKind.Shape && s.Text is not null ? 180 : 0) - (vert is null || turned is not (90 or 270) ? turned : 0) + 360) % 360;
        if (turn != 0) sb.Append(CultureInfo.InvariantCulture, $" rot=\"{Math.Round(turn * 60000)}\"");
        if (vert is not null) sb.Append($" vert=\"{vert}\"");
        // wide as its text: no line is broken
        var grows = g.Bool("draw:auto-grow-width") == true && (frame || g["fo:wrap-option"] == "no-wrap");
        // "no-wrap" is for drawn shapes; a frame breaks its lines unless it grows as wide as they are. PowerPoint says it of both
        var wrap = frame && !Paint.IsOffice ? !grows : g["fo:wrap-option"] != "no-wrap" && !(grows && frame);
        sb.Append(wrap ? " wrap=\"square\"" : " wrap=\"none\"").Append(CultureInfo.InvariantCulture, $" lIns=\"{Inset("left")}\" tIns=\"{Inset("top")}\" rIns=\"{Inset("right")}\" bIns=\"{Inset("bottom")}\"");
        if (g.Child("style:columns") is { } columns && columns.Int("fo:column-count") is > 1 and var count) sb.Append(CultureInfo.InvariantCulture, $" numCol=\"{Math.Min(count, 16)}\" spcCol=\"{Units.PtToEmu(OdfUnits.Points(columns["fo:column-gap"]) ?? 0)}\"");
        // lines from top to bottom begin at one of the sides
        var first = vert is "vert" or "eaVert" ? "right" : "left";
        var stands = vert is null ? g["draw:textarea-vertical-align"] switch { "middle" => "ctr", "bottom" => "b", _ => "t" } : g["draw:textarea-horizontal-align"] switch { "center" => "ctr", "left" => first == "left" ? "t" : "b", "right" => first == "right" ? "t" : "b", _ => "t" };
        sb.Append($" anchor=\"{stands}\"");
        // Office says "center" there for every text that is centered itself
        if (vert is null ? (!wrap || !Paint.IsOffice) && g["draw:textarea-horizontal-align"] == "center" : !Paint.IsOffice && g["draw:textarea-vertical-align"] == "middle") sb.Append(" anchorCtr=\"1\"");
        var fit = g["draw:fit-to-size"];
        var shrinks = fit is "shrink-to-fit" || g.Bool("style:shrink-to-fit") == true;
        if (shrinks)
        {
            var (scale, less) = OdfUnits.Percent(g["loext:font-scale"]) is { } known ? (known, OdfUnits.Percent(g["loext:spacing-reduction"]) ?? 0) : (FitText is { } fitted && s.Text is not null ? fitted(s, s.Box.WidthPt, s.Box.HeightPt) : 1, 0);
            return sb.Append(scale >= 0.995 ? "><a:normAutofit/>" : string.Create(CultureInfo.InvariantCulture, $"><a:normAutofit fontScale=\"{Math.Round(scale * 100000)}\"{(less > 0 ? $" lnSpcReduction=\"{Math.Round(less * 100000)}\"" : "")}/>")).Append("</a:bodyPr>").ToString();
        }
        var tall = g.Bool("draw:auto-grow-height") ?? frame;
        return sb.Append(tall ? "><a:spAutoFit/></a:bodyPr>" : "><a:noAutofit/></a:bodyPr>").ToString();
    }
}
