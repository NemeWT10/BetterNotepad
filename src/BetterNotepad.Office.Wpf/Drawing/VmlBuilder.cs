using System.Globalization;
using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Fonts;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Wpf.Drawing;

public sealed partial class DrawingFactory
{
    /// <summary>v:shapetype elements seen so far, by id: Word writes one only the first time a part uses it.</summary>
    private readonly System.Collections.Concurrent.ConcurrentDictionary<string, XElem> _shapeTypes = new();

    /// <summary>Builds the nodes of VML drawings (w:pict, w:object).</summary>
    private sealed class VmlBuilder(DrawingFactory factory, PieceHost host, DrawingScope scope)
    {
        public Node? Build(XElem e, Rect box)
        {
            if (e.Name is "w:pict" or "w:object")
            {
                foreach (var c in e.Children)
                    if (c.Name == "v:shapetype" && c["id"] is { } id) factory._shapeTypes[id] = c;
                if (e.Child("w:drawing") is { } d) return new Builder(factory, host, scope).Build(Unwrap(d)!, box, null, true);
                return e.Children.FirstOrDefault(IsShape) is { } first ? Build(first, box) : null;
            }
            foreach (var t in e.ChildrenNamed("v:shapetype"))
                if (t["id"] is { } id) factory._shapeTypes[id] = t;
            return e.Name == "v:group" ? Group(e, box) : Shape(e, box);
        }

        private static bool IsShape(XElem e) => e.Name is "v:shape" or "v:rect" or "v:roundrect" or "v:oval" or "v:line" or "v:polyline" or "v:arc" or "v:curve" or "v:image" or "v:group";

        private GroupNode Group(XElem e, Rect box)
        {
            var node = new GroupNode { Box = box };
            Turn(node, Vml.Style(e["style"]));
            var (w, h) = Vml.Pair(e["coordsize"], 1000, 1000);
            var (ox, oy) = Vml.Pair(e["coordorigin"], 0, 0);
            double sx = w > 0 ? box.Width / w : 1, sy = h > 0 ? box.Height / h : 1;
            foreach (var c in e.Children.Where(IsShape))
            {
                Rect place;
                if (c.Name == "v:line" && c["from"] is not null)
                {
                    var (x1, y1) = Vml.Pair(c["from"], 0, 0);
                    var (x2, y2) = Vml.Pair(c["to"], 0, 0);
                    place = new Rect((Math.Min(x1, x2) - ox) * sx, (Math.Min(y1, y2) - oy) * sy, Math.Abs(x2 - x1) * sx, Math.Abs(y2 - y1) * sy);
                }
                else
                {
                    var s = Vml.Style(c["style"]);
                    // inside a group bare numbers are the group's units
                    double Of(string name, double scale, double origin) => s.TryGetValue(name, out var v) ? double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out var n) ? (n - origin) * scale : Vml.Length(v) ?? 0 : -origin * scale;
                    place = new Rect(Of("left", sx, ox), Of("top", sy, oy), Math.Max(Of("width", sx, 0), 0), Math.Max(Of("height", sy, 0), 0));
                }
                if (Build(c, place) is { } n) node.Children.Add(n);
            }
            node.ApplyFlips();
            return node;
        }

        private static void Turn(Node node, Dictionary<string, string> style)
        {
            node.Rotation = Vml.Angle(style.GetValueOrDefault("rotation")) % 360;
            var flip = style.GetValueOrDefault("flip") ?? "";
            node.FlipH = flip.Contains('x');
            node.FlipV = flip.Contains('y');
        }

        private ShapeNode Shape(XElem e, Rect box)
        {
            var style = Vml.Style(e["style"]);
            var typeId = e["type"]?.TrimStart('#');
            var type = typeId is null ? null : factory._shapeTypes.GetValueOrDefault(typeId);
            var number = (type?["o:spt"] ?? e["o:spt"]) is { } spt && double.TryParse(spt, NumberStyles.Float, CultureInfo.InvariantCulture, out var n) ? (int)n
                : typeId is not null && typeId.LastIndexOf("_t", StringComparison.Ordinal) is >= 0 and var u && int.TryParse(typeId.AsSpan(u + 2), NumberStyles.None, CultureInfo.InvariantCulture, out var t) ? t : 0;

            string? Attr(string name) => e[name] ?? type?[name];
            XElem? Part(string name) => e.Child(name) ?? type?.Child(name);

            var textPath = Part("v:textpath");
            var isWordArt = textPath is not null && e.Child("v:textpath")?["string"] is { Length: > 0 };
            var image = e.Child("v:imagedata");
            var isLine = e.Name == "v:line" || number is 20 or >= 32 and <= 40;

            // ── fill and line ──
            var fill = Fill.None;
            var fillColor = Vml.Color(e["fillcolor"] ?? type?["fillcolor"]) ?? Rgba.White;
            if ((XElem.ParseBool(Attr("filled")) ?? true) && (XElem.ParseBool(Part("v:fill")?["on"]) ?? true) && !isLine) fill = ReadFill(Part("v:fill"), fillColor);
            PictureFill? picture = null;
            string? part = null, missing = null;
            var effects = PictureEffects.None;
            if (image is not null)
            {
                (part, missing, effects) = Picture(image, "r:id");
                picture = new PictureFill(BlipFill(image));
            }
            else if (fill is PictureFill && Part("v:fill") is { } pf) (part, missing, effects) = Picture(pf, "r:id");
            if (part is not null) host.Uses(part, effects);

            var stroke = Part("v:stroke");
            var line = LineLook.None;
            if ((XElem.ParseBool(Attr("stroked")) ?? true) && (XElem.ParseBool(stroke?["on"]) ?? true) && !(image is not null && Attr("stroked") is null && type is null))
            {
                var color = Vml.Color(stroke?["color"] ?? Attr("strokecolor"), fillColor) ?? Rgba.Black;
                var alpha = Vml.Fraction(stroke?["opacity"]) ?? 1;
                line = new LineLook(new SolidFill(Rgba.From((byte)Math.Round(255 * Math.Clamp(alpha, 0, 1)), color.R, color.G, color.B)), Vml.Length(stroke?["weight"] ?? Attr("strokeweight")) ?? 0.75)
                {
                    Dash = Dash(stroke?["dashstyle"]),
                    Cap = stroke?["endcap"] switch { "round" => LineCap.Round, "square" => LineCap.Square, _ => LineCap.Flat },
                    Join = stroke?["joinstyle"] switch { "bevel" => LineJoin.Bevel, "miter" => LineJoin.Miter, _ => LineJoin.Round },
                    Head = Arrow(stroke, "startarrow"), Tail = Arrow(stroke, "endarrow"),
                    Compound = stroke?["linestyle"] switch { "thinThin" => "dbl", "thinThick" => "thinThick", "thickThin" => "thickThin", "thickBetweenThin" => "tri", _ => null },
                };
            }

            // ── outline ──
            ShapeOutline outline;
            var plain = false;
            if (e.Name == "v:line")
            {
                var (x1, y1) = Point(e["from"]);
                var (x2, y2) = Point(e["to"]);
                outline = Path(('M', x1 <= x2 ? 0 : box.Width, y1 <= y2 ? 0 : box.Height), ('L', x1 <= x2 ? box.Width : 0, y1 <= y2 ? box.Height : 0));
            }
            else if (e.Name == "v:oval") outline = Preset("ellipse", null);
            else if (e.Name == "v:roundrect") outline = Preset("roundRect", new Dictionary<string, double> { ["adj"] = (Vml.Fraction(e["arcsize"]) ?? 0.2) * 100000 });
            else if (e.Name == "v:polyline" && e["points"] is { } points)
            {
                var v = points.Split([',', ' '], StringSplitOptions.RemoveEmptyEntries).Select(p => Vml.Length(p, 0.75) ?? 0).ToArray();
                double left = v.Where((_, i) => i % 2 == 0).DefaultIfEmpty().Min(), top = v.Where((_, i) => i % 2 == 1).DefaultIfEmpty().Min();
                outline = Path([.. Enumerable.Range(0, v.Length / 2).Select(i => (i == 0 ? 'M' : 'L', v[2 * i] - left, v[2 * i + 1] - top))]);
            }
            else if (Attr("path") is { Length: > 0 } path && !isWordArt)
            {
                var formulas = (e.Child("v:formulas") ?? type?.Child("v:formulas"))?.ChildrenNamed("v:f").Select(f => f["eqn"] ?? "").ToList() ?? [];
                outline = Vml.Outline(path, formulas, Adjusts(e["adj"], type?["adj"]), Vml.Pair(Attr("coordsize"), 1000, 1000), Vml.Pair(Attr("coordorigin"), 0, 0), box.Width, box.Height, Part("v:path")?["textboxrect"]);
                plain = number is 75 or 202 or 1;
            }
            else
            {
                outline = Preset(Vml.PresetOf(number) ?? "rect", null);
                plain = Vml.PresetOf(number) is null or "rect";
            }

            var shadow = e.Child("v:shadow") is { } sh && sh.Bool("on") == true ? Shadow(sh) : null;
            var node = new ShapeNode(host)
            {
                Box = box, Outline = outline, Look = new ShapeLook(isWordArt ? Fill.None : (Fill?)picture ?? fill, isWordArt ? LineLook.None : line, isWordArt ? null : shadow, null), IsPlainBox = plain,
                PicturePart = part, MissingText = missing, Effects = effects,
            };
            Turn(node, style);
            if (isWordArt) node.Text = WordArt(e.Child("v:textpath")!, textPath!, fill, line, box);
            else if (e.Child("v:textbox") is { } textbox && textbox.Child("w:txbxContent") is { } content) AddText(node, textbox, content, style);
            return node;

            ShapeOutline Preset(string name, IReadOnlyDictionary<string, double>? adjusts) => PresetShapes.Get(name)!.Compute(box.Width, box.Height, adjusts);

            static ShapeOutline Path(params ReadOnlySpan<(char Kind, double X, double Y)> steps)
            {
                var list = new List<PathStep>();
                foreach (var (kind, x, y) in steps) list.Add(new PathStep(kind, x, y));
                return new ShapeOutline([new OutlinePath(PathShade.None, true, list)], default);
            }

            static (double, double) Point(string? s)
            {
                var p = (s ?? "").Split(',');
                return (Vml.Length(p[0], 1) ?? 0, p.Length > 1 ? Vml.Length(p[1], 1) ?? 0 : 0);
            }
        }

        /// <summary>The shape's own values over those of its type, place by place ("@@,5400" leaves the first one).</summary>
        private static double[] Adjusts(string? own, string? type)
        {
            var a = (own ?? "").Split(',');
            var b = (type ?? "").Split(',');
            var r = new double[Math.Max(a.Length, b.Length)];
            for (var i = 0; i < r.Length; i++)
                r[i] = i < a.Length && double.TryParse(a[i], NumberStyles.Float, CultureInfo.InvariantCulture, out var v) || i < b.Length && double.TryParse(b[i], NumberStyles.Float, CultureInfo.InvariantCulture, out v) ? v : 0;
            return r;
        }

        private static Fill ReadFill(XElem? f, Rgba color)
        {
            var first = WithAlpha(color, Vml.Fraction(f?["opacity"]));
            var type = f?["type"] ?? "solid";
            if (type is "frame" or "tile" or "pattern" && f?["r:id"] is not null) return new PictureFill(XmlParser.Parse($"<a:blipFill xmlns:a=\"{Namespaces.A}\">{(type == "frame" ? "<a:stretch/>" : "<a:tile/>")}</a:blipFill>"));
            if (!type.StartsWith("gradient", StringComparison.Ordinal)) return new SolidFill(first);

            var second = WithAlpha(Vml.Color(f!["color2"], color) ?? Rgba.White, Vml.Fraction(f["o:opacity2"]));
            var focus = Vml.Fraction(f["focus"]) ?? 0;
            if (type == "gradientRadial")
            {
                var (x, y) = Vml.Pair(f["focusposition"], 0, 0);
                return new GradientFill([(0, second), (1, first)], GradientKind.Rectangle, 0, false, new BoxD(x, y, x, y));
            }
            // VML counts counter-clockwise from "bottom to top"
            var angle = (270 - Vml.Angle(f["angle"]) + 720) % 360;
            if (Math.Abs(focus) is > 0.25 and < 0.75) return new GradientFill(focus > 0 ? [(0, first), (0.5, second), (1, first)] : [(0, second), (0.5, first), (1, second)], GradientKind.Linear, angle, false, default);
            return new GradientFill(Math.Abs(focus) >= 0.75 ? [(0, second), (1, first)] : [(0, first), (1, second)], GradientKind.Linear, angle, false, default);

            static Rgba WithAlpha(Rgba c, double? a) => a is { } v ? Rgba.From((byte)Math.Round(255 * Math.Clamp(v, 0, 1)), c.R, c.G, c.B) : c;
        }

        private (string? Part, string Missing, PictureEffects Effects) Picture(XElem e, string idName)
        {
            var labels = factory.Labels;
            if (scope.Package.RelById(scope.Part, e[idName] ?? e["o:relid"]) is not { } rel) return (null, e["r:href"] is not null || e["src"] is not null ? labels.LinkedPicture : labels.PictureMissing, PictureEffects.None);
            if (rel.External) return (null, labels.LinkedPicture, PictureEffects.None);
            var gain = Vml.Fraction(e["gain"]) ?? 1;
            var effects = new PictureEffects
            {
                Brightness = (Vml.Fraction(e["blacklevel"]) ?? 0) * 2, Contrast = gain < 1 ? gain - 1 : 1 - 1 / gain, Grayscale = e.Bool("grayscale") ?? false, Threshold = e.Bool("bilevel") == true ? 0.5 : null,
                ChangeFrom = Vml.Color(e["chromakey"]), ChangeTo = Vml.Color(e["chromakey"]) is not null ? new Rgba(0x00FFFFFF) : null,
            };
            return (scope.Package.Exists(rel.Target) ? rel.Target : null, labels.PictureMissing, effects == PictureEffects.None ? PictureEffects.None : effects);
        }

        /// <summary>The cropping of v:imagedata in DrawingML's words.</summary>
        private static XElem BlipFill(XElem image)
        {
            static int Of(string? s) => (int)Math.Round((Vml.Fraction(s) ?? 0) * 100000);
            return XmlParser.Parse(string.Create(CultureInfo.InvariantCulture, $"<a:blipFill xmlns:a=\"{Namespaces.A}\"><a:srcRect l=\"{Of(image["cropleft"])}\" t=\"{Of(image["croptop"])}\" r=\"{Of(image["cropright"])}\" b=\"{Of(image["cropbottom"])}\"/><a:stretch/></a:blipFill>"));
        }

        private static IReadOnlyList<double> Dash(string? style) => style switch
        {
            null or "solid" => [], "shortdash" => ShapeLook.PresetDash("sysDash"), "shortdot" or "1 1" => ShapeLook.PresetDash("sysDot"), "shortdashdot" => ShapeLook.PresetDash("sysDashDot"), "shortdashdotdot" => ShapeLook.PresetDash("sysDashDotDot"),
            "dot" => ShapeLook.PresetDash("dot"), "dash" => ShapeLook.PresetDash("dash"), "longdash" => ShapeLook.PresetDash("lgDash"), "dashdot" => ShapeLook.PresetDash("dashDot"), "longdashdot" => ShapeLook.PresetDash("lgDashDot"),
            "longdashdotdot" => ShapeLook.PresetDash("lgDashDotDot"),
            _ => [.. style.Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(s => double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) ? v : 1)],
        };

        private static ArrowHead Arrow(XElem? stroke, string name)
        {
            var kind = stroke?[name] switch { "block" => ArrowKind.Triangle, "classic" => ArrowKind.Stealth, "diamond" => ArrowKind.Diamond, "oval" => ArrowKind.Oval, "open" => ArrowKind.Open, _ => ArrowKind.None };
            return new ArrowHead(kind, stroke?[name + "width"] switch { "narrow" => 0, "wide" => 2, _ => 1 }, stroke?[name + "length"] switch { "short" => 0, "long" => 2, _ => 1 });
        }

        private static ShadowLook Shadow(XElem e)
        {
            var c = Vml.Color(e["color"]) ?? new Rgba(0xFF808080);
            var o = (e["offset"] ?? "2pt,2pt").Split(',');
            double x = Vml.Length(o[0]) ?? 2, y = o.Length > 1 ? Vml.Length(o[1]) ?? 2 : 2;
            return new ShadowLook(Rgba.From((byte)Math.Round(255 * Math.Clamp(Vml.Fraction(e["opacity"]) ?? 1, 0, 1)), c.R, c.G, c.B), 0, Math.Sqrt(x * x + y * y), Math.Atan2(y, x) * 180 / Math.PI);
        }

        private void AddText(ShapeNode node, XElem textbox, XElem content, Dictionary<string, string> style)
        {
            if (scope.Text is not { } layout) return;
            var own = Vml.Style(textbox["style"]);
            var inset = (textbox["inset"] ?? "").Split(',');
            double Inset(int i, double normal) => i < inset.Length && inset[i].Length > 0 ? Vml.Length(inset[i]) ?? normal : normal;
            var t = node.Outline.Text;
            if (node.Look.Line is { Visible: true, Width: > 0 and var line } && node.Box is { Width: > 0, Height: > 0 } box)
            {
                // the text has the place it would have in a shape that ends where the outline begins
                double sx = Math.Max(0, 1 - line / box.Width), sy = Math.Max(0, 1 - line / box.Height);
                t = new BoxD(line / 2 + t.Left * sx, line / 2 + t.Top * sy, line / 2 + t.Right * sx, line / 2 + t.Bottom * sy);
            }
            double l = Inset(0, 7.2), top = Inset(1, 3.6), r = Inset(2, 7.2), b = Inset(3, 3.6);
            var room = new Rect(t.Left + l, t.Top + top, Math.Max(t.Width - l - r, 1), Math.Max(t.Height - top - b, 1));
            var turn = own.GetValueOrDefault("layout-flow") is { } flow && flow.StartsWith("vertical", StringComparison.Ordinal) ? own.GetValueOrDefault("mso-layout-flow-alt") == "bottom-to-top" ? 270 : 90 : 0;
            if (layout.LayoutIn(new TextRoom(textbox, content, turn == 0 ? room.Width : room.Height, turn == 0 ? room.Height : room.Width, false, true, null)) is not { } piece) return;
            var anchor = style.GetValueOrDefault("v-text-anchor") is { } a ? a.StartsWith("middle", StringComparison.Ordinal) ? "ctr" : a.StartsWith("bottom", StringComparison.Ordinal) ? "b" : "t" : "t";
            var grows = own.GetValueOrDefault("mso-fit-shape-to-text") == "t";
            node.Text = new ShapeText(piece, room, turn, !grows, anchor) { Whole = new Rect(t.Left, t.Top, Math.Max(t.Width, 1), Math.Max(t.Height, 1)) };
            if (grows && turn == 0) node.FitHeight = piece.Height + (node.Box.Height - room.Height);
            else if (grows) node.FitWidth = piece.Height + (node.Box.Width - room.Width);
        }

        /// <summary>A watermark or old WordArt: one line of letters stretched over the shape's box.</summary>
        private static ShapeText WordArt(XElem own, XElem type, Fill fill, LineLook line, Rect box)
        {
            var style = Vml.Style(own["style"] ?? type["style"]);
            var family = (style.GetValueOrDefault("font-family") ?? "Times New Roman").Trim('"', '\'', ' ');
            var face = FontLibrary.Get(family, style.GetValueOrDefault("font-weight") == "bold", style.GetValueOrDefault("font-style") == "italic");
            var text = own["string"]!.Replace("\r\n", "\n").Split('\n');
            return new ShapeText(new WordArtPiece(text, face, fill, line, box.Size, (XElem.ParseBool(own["trim"] ?? type["trim"]) ?? false)), new Rect(box.Size), 0, false, "t");
        }
    }
}

/// <summary>Letters stretched to fill a box, painted like a shape. The curves WordArt can follow are not applied.</summary>
/// <param name="trim">The ink of the letters fills the box, not the whole height of the line.</param>
internal sealed class WordArtPiece(string[] lines, FontFace face, Fill fill, LineLook line, Size size, bool trim) : IPiece
{
    private Geometry? _geometry;

    public double Width => size.Width;
    public double Height => size.Height;
    public double Baseline => size.Height;

    public void Draw(DrawingContext dc)
    {
        var g = _geometry ??= Build();
        if (g.IsEmpty()) return;
        var box = new Rect(size);
        dc.DrawGeometry(Paint.Brush(fill, box), Paint.Pen(line, box), g);
    }

    private Geometry Build()
    {
        const double em = 100;
        var made = lines.Select(l => TextLine.Of(l, face, em, Brushes.Black)).ToList();
        var width = made.Max(l => l.Width);
        if (width <= 0 || size.Width <= 0 || size.Height <= 0) return Geometry.Empty;
        var all = new GeometryGroup { FillRule = FillRule.Nonzero };
        double y = 0;
        foreach (var l in made)
        {
            all.Children.Add(l.Outline((width - l.Width) / 2, y + l.Ascent));
            y += l.Ascent + l.Descent;
        }
        var from = trim && all.Bounds is { IsEmpty: false, Width: > 0, Height: > 0 } ink ? ink : new Rect(0, 0, width, y);
        all.Transform = new MatrixTransform(size.Width / from.Width, 0, 0, size.Height / from.Height, -from.X * size.Width / from.Width, -from.Y * size.Height / from.Height);
        return all.Frozen();
    }
}
