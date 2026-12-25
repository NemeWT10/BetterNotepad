using System.Globalization;
using System.Text;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;
using BetterNotepad.Sheet;

namespace BetterNotepad.OpenDocument.Sheets;

/// <content>What floats above the cells.</content>
internal sealed partial class OdsSheetWriter
{
    private const long Pixel = 9525;

    private Theme Theme => _book.Book.Theme;

    /// <summary>Puts what moves with the cells into them (see <see cref="_shapes"/>) and gives table:shapes with the rest.</summary>
    private string Drawings()
    {
        var free = new StringBuilder();
        var layer = 0;
        foreach (var d in _s.Drawings)
        {
            if (d.Kind is DrawingKind.Slicer or DrawingKind.Timeline) continue; // named by their parts
            if (d.Element is not null && d.Part is not null && IsStandIn(d.Element, d.Part)) continue;
            if (d.Element is null || d.Part is null)
            {
                _book.Losses.Add(LossKind.Shapes);
                continue;
            }
            var (box, from, to) = Place(d.Anchor);
            var turned = Turned(d.Element, box);
            var isFree = d.Anchor.Kind == AnchorKind.Absolute || d.Anchor.EditAs == "absolute";
            var attributes = $" draw:z-index=\"{layer++}\"";
            if (isFree)
            {
                free.Append(Shape(d.Element, d.Part, turned, attributes, 0));
                continue;
            }
            // counted from the cell it hangs on
            var stretches = d.Anchor.Kind == AnchorKind.TwoCell && d.Anchor.EditAs == "twoCell";
            if (stretches) attributes += $" table:end-cell-address=\"{XmlText.Attr($"{_name}.{OdsFormulaWriter.Cell(to.Row, to.Column)}")}\" table:end-x=\"{OdfUnits.EmuToCm(to.X)}\" table:end-y=\"{OdfUnits.EmuToCm(to.Y)}\"";
            var xml = Shape(d.Element, d.Part, turned.Moved(-Left(from.Column), -Top(from.Row)), attributes, 0);
            if (xml.Length == 0) continue;
            var key = (from.Row, from.Column);
            _shapes[key] = _shapes.GetValueOrDefault(key) + xml;
            Mark(from.Row, from.Column);
        }
        return free.Length == 0 ? "" : $"<table:shapes>{free}</table:shapes>";
    }

    private readonly Dictionary<string, List<(int From, int To)>> _standIns = new(StringComparer.Ordinal);

    /// <summary>The box Excel puts there for versions that do not know slicers of tables and timelines ("This shape represents…"): it says nothing to anybody else.</summary>
    private bool IsStandIn(XElem e, string part)
    {
        if (!_standIns.TryGetValue(part, out var places))
            _standIns[part] = places = [.. (_book.Package.ReadXml(part)?.Children ?? []).Select(static a => a.Child("mc:AlternateContent"))
                .Where(static a => a?.ChildrenNamed("mc:Choice").Any(static c => c.Descendants().Any(static x => x.Local is "slicer" or "timeslicer")) == true).Select(static a => a!.Child("mc:Fallback")).OfType<XElem>().Select(static f => (f.Start, f.End))];
        return places.Exists(p => e.Start >= p.From && e.End <= p.To);
    }

    private long Left(int column) => _s.ColumnLeft(column) * Pixel;

    private long Top(int row) => (long)(_s.RowTop(row) * Pixel);

    private (OdfBox Box, AnchorPoint From, AnchorPoint To) Place(DrawingAnchor a)
    {
        AnchorPoint Clean(AnchorPoint p) => p with { Column = Math.Clamp(p.Column, 0, CellRef.MaxColumns - 1), Row = Math.Clamp(p.Row, 0, CellRef.MaxRows - 1), X = Math.Clamp(p.X, 0, _s.ColumnPixels(Math.Clamp(p.Column, 0, CellRef.MaxColumns - 1)) * Pixel), Y = Math.Clamp(p.Y, 0, _s.RowPixels(Math.Clamp(p.Row, 0, CellRef.MaxRows - 1)) * Pixel) };
        if (a.Kind == AnchorKind.Absolute) return (new OdfBox(a.From.X, a.From.Y, a.Width, a.Height), default, default);
        var from = Clean(a.From);
        long x = Left(from.Column) + from.X, y = Top(from.Row) + from.Y;
        if (a.Kind == AnchorKind.OneCell) return (new OdfBox(x, y, a.Width, a.Height), from, from);
        var to = Clean(a.To);
        return (new OdfBox(x, y, Math.Max(0, Left(to.Column) + to.X - x), Math.Max(0, Top(to.Row) + to.Y - y)), from, to);
    }

    private static XElem? Properties(XElem e) => e.Child("xdr:spPr") ?? e.Child("xdr:grpSpPr");

    private static XElem? Transform(XElem e) => Properties(e)?.Child("a:xfrm") ?? e.Child("xdr:xfrm");

    /// <summary>The box with the turn and mirrors of the element. The anchor of a shape on its side is the box it would have standing.</summary>
    private static OdfBox Turned(XElem e, OdfBox box)
    {
        if (Transform(e) is not { } t) return box;
        var turn = (t.Long("rot") ?? 0) / 60000.0;
        turn = (turn % 360 + 360) % 360;
        if (turn % 180 is >= 45 and < 135) box = box with { X = box.X + (box.Width - box.Height) / 2, Y = box.Y + (box.Height - box.Width) / 2, Width = box.Height, Height = box.Width };
        return box with { Rotation = turn, FlipH = t.Bool("flipH") == true, FlipV = t.Bool("flipV") == true };
    }

    private static OdfBox BoxOf(XElem? t) => new(t?.Child("a:off")?.Long("x") ?? 0, t?.Child("a:off")?.Long("y") ?? 0, t?.Child("a:ext")?.Long("cx") ?? 0, t?.Child("a:ext")?.Long("cy") ?? 0);

    private string Shape(XElem e, string part, OdfBox box, string attributes, int depth)
    {
        if (depth > 40) return "";
        var names = e.Children.FirstOrDefault(static c => c.Local.StartsWith("nv", StringComparison.Ordinal))?.Child("xdr:cNvPr");
        string name = names?["name"] ?? "", title = names?["title"] ?? "", description = names?["descr"] ?? "";
        switch (e.Name)
        {
            case "xdr:grpSp":
            {
                var t = Transform(e);
                var inner = new OdfBox(t?.Child("a:chOff")?.Long("x") ?? 0, t?.Child("a:chOff")?.Long("y") ?? 0, t?.Child("a:chExt")?.Long("cx") ?? 0, t?.Child("a:chExt")?.Long("cy") ?? 0);
                var map = new OdfGroupMap(box, inner);
                var children = new StringBuilder();
                foreach (var c in e.Children)
                {
                    if (c.Name is not ("xdr:sp" or "xdr:cxnSp" or "xdr:pic" or "xdr:grpSp" or "xdr:graphicFrame")) continue;
                    var own = Transform(c);
                    var its = BoxOf(own) with { Rotation = (own?.Long("rot") ?? 0) / 60000.0, FlipH = own?.Bool("flipH") == true, FlipV = own?.Bool("flipV") == true };
                    children.Append(Shape(c, part, map.Map(its), "", depth + 1));
                }
                return children.Length == 0 ? "" : $"<draw:g{attributes}{OdfShapeWriter.Names(name, "")}>{OdfShapeWriter.Titles(title, description)}{children}</draw:g>";
            }
            case "xdr:pic": return Picture(e, part, box, attributes, name, title, description);
            case "xdr:graphicFrame":
            {
                if (e.Descendant("c:chart")?["r:id"] is { } id && _book.Package.RelById(part, id) is { External: false } link && _book.Package.ReadXml(link.Target) is { } chart
                    && OdfChartWriter.Write(_book.To, chart, Theme, box.WidthPt, box.HeightPt, link.Target, ranges: true, onPaper: true) is { } address)
                    return $"<draw:frame{attributes}{OdfShapeWriter.Names(name, "")}{OdfShapeWriter.Place(box with { Rotation = 0 })}><draw:object xlink:href=\"{address}\" xlink:type=\"simple\" xlink:show=\"embed\" xlink:actuate=\"onLoad\"/>{OdfShapeWriter.Titles(title, description)}</draw:frame>";
                _book.Losses.Add(e.Descendant("dgm:relIds") is not null ? LossKind.SmartArt : e.Descendant("c:chart") is null ? LossKind.NewCharts : LossKind.Charts);
                return "";
            }
            case "xdr:sp" or "xdr:cxnSp": break;
            case "mc:AlternateContent":
                _book.Losses.Add(LossKind.NewCharts);
                return "";
            default:
                _book.Losses.Add(LossKind.Shapes);
                return "";
        }
        var properties = Properties(e);
        var (geometry, adjusts, preset) = ShapeGeometry.FromProperties(properties);
        var look = ShapeLook.Resolve(properties, e.Child("xdr:style"), Theme);
        var line = PresetShapes.IsLine(preset);
        double w = box.WidthPt, h = box.HeightPt;
        var graphics = (line ? OdfInk.Look.Nothing : _book.Ink.Fill(look.Fill, null, part, w, h)) + _book.Ink.Line(look.Line, null, line) + OdfInk.Effects(look.Shadow, properties?.Child("a:effectLst"), x => ShapeLook.FillOf(x, Theme) is SolidFill s ? s.Color : null);
        var body = e.Child("xdr:txBody");
        var frame = Frame(body?.Child("a:bodyPr"));
        var style = Auto.Style("graphic", "gr", (graphics with { Attributes = graphics.Attributes + frame }).Xml());
        var text = body is null ? "" : Words(body, e.Child("xdr:style")?.Child("a:fontRef"));
        return OdfShapeWriter.Write(new OdfDrawing
        {
            Box = box, Geometry = geometry, Adjusts = adjusts, Preset = preset, Name = name, Title = title, Description = description, Attributes = $"{attributes} draw:style-name=\"{style}\"", Text = text,
        });
    }

    private string Picture(XElem e, string part, OdfBox box, string attributes, string name, string title, string description)
    {
        var fill = e.Child("xdr:blipFill");
        var id = fill?.Child("a:blip")?["r:embed"];
        if (id is null || _book.Package.RelById(part, id) is not { External: false } link || !_book.Package.Exists(link.Target))
        {
            _book.Losses.Add(LossKind.Pictures);
            return "";
        }
        var data = _book.Package.ReadBytes(link.Target);
        var address = _book.To.AddPicture(data, OdsWriter.ExtensionOf(link.Target), _book.Package.ContentTypeOf(link.Target));
        var look = ShapeLook.Resolve(Properties(e), e.Child("xdr:style"), Theme);
        var graphics = _book.Ink.Line(look.Line, null) + OdfInk.Effects(look.Shadow, null, static _ => null);
        var crop = "";
        if (fill!.Child("a:srcRect") is { Attrs.Length: > 0 } cut && ImageInfo.Read(data)?.Points is var (width, height) && width > 0)
        {
            string Side(string side, double size) => OdfUnits.Pt((cut.Double(side) ?? 0) / 100000 * size);
            crop = $" fo:clip=\"rect({Side("t", height)}, {Side("r", width)}, {Side("b", height)}, {Side("l", width)})\"";
        }
        if (fill.Child("a:blip")!.Children.Any(static c => c.Name is "a:duotone" or "a:lum" or "a:clrChange" or "a:biLevel" or "a:grayscl")) _book.Losses.Add(LossKind.PictureEffects);
        var mirror = (box.FlipH, box.FlipV) switch { (true, true) => " style:mirror=\"horizontal vertical\"", (true, false) => " style:mirror=\"horizontal\"", (false, true) => " style:mirror=\"vertical\"", _ => "" };
        var style = Auto.Style("graphic", "gr", (graphics with { Attributes = graphics.Attributes + " draw:fill=\"none\"" + crop + mirror }).Xml());
        return $"<draw:frame{attributes} draw:style-name=\"{style}\"{OdfShapeWriter.Names(name, "")}{OdfShapeWriter.Place(box)}><draw:image xlink:href=\"{XmlText.Attr(address)}\" xlink:type=\"simple\" xlink:show=\"embed\" xlink:actuate=\"onLoad\"/>{OdfShapeWriter.Titles(title, description)}</draw:frame>";
    }

    // ───────────── words in shapes ─────────────

    private static string Frame(XElem? body)
    {
        string Inset(string side, string attribute, long usual) => $" fo:padding-{side}=\"{OdfUnits.EmuToCm(body?.Long(attribute) ?? usual)}\"";
        var anchor = body?["anchor"] switch { "ctr" => "middle", "b" => "bottom", _ => "top" };
        return $" draw:textarea-vertical-align=\"{anchor}\" draw:textarea-horizontal-align=\"{(body?.Bool("anchorCtr") == true ? "center" : "justify")}\"{Inset("top", "tIns", 45720)}{Inset("bottom", "bIns", 45720)}{Inset("left", "lIns", 91440)}{Inset("right", "rIns", 91440)} fo:wrap-option=\"{(body?["wrap"] == "none" ? "no-wrap" : "wrap")}\""
            + (body?.Child("a:spAutoFit") is not null ? " draw:auto-grow-height=\"true\"" : " draw:auto-grow-height=\"false\"");
    }

    /// <summary>The paragraphs of a shape. Sheets hold plain ones: what lists and levels would add is left to presentations.</summary>
    private string Words(XElem body, XElem? font)
    {
        var usual = body.Child("a:lstStyle")?.Child("a:lvl1pPr");
        var sb = new StringBuilder();
        foreach (var p in body.ChildrenNamed("a:p"))
        {
            var props = p.Child("a:pPr");
            var align = (props?["algn"] ?? usual?["algn"]) switch { "ctr" => "center", "r" => "end", "just" or "dist" => "justify", _ => "start" };
            var style = Auto.Style("paragraph", "P", $"<style:paragraph-properties fo:text-align=\"{align}\"{(props?["rtl"] == "1" ? " style:writing-mode=\"rl-tb\"" : "")}/>{Letters(p.Child("a:endParaRPr"), props?.Child("a:defRPr") ?? usual?.Child("a:defRPr"), font)}");
            sb.Append($"<text:p text:style-name=\"{style}\">");
            var blank = true;
            foreach (var r in p.Children)
            {
                if (r.Name == "a:br")
                {
                    sb.Append("<text:line-break/>");
                    blank = false;
                }
                if (r.Name is not ("a:r" or "a:fld") || r.Child("a:t") is not { Text.Length: > 0 } t) continue;
                var look = Letters(r.Child("a:rPr"), props?.Child("a:defRPr") ?? usual?.Child("a:defRPr"), font);
                sb.Append($"<text:span text:style-name=\"{Auto.Style("text", "T", look)}\">");
                OdfXml.AppendText(sb, t.Text, ref blank);
                sb.Append("</text:span>");
            }
            sb.Append("</text:p>");
        }
        return sb.ToString();
    }

    private string Letters(XElem? own, XElem? under, XElem? font)
    {
        string? A(string name) => own?[name] ?? under?[name];
        XElem? C(string name) => own?.Child(name) ?? under?.Child(name);
        var size = double.TryParse(A("sz"), NumberStyles.Float, CultureInfo.InvariantCulture, out var hundredths) ? hundredths / 100 : 11;
        var face = C("a:latin")?["typeface"] ?? "+mn-lt";
        if (face.StartsWith("+mj", StringComparison.Ordinal)) face = Theme.MajorLatin;
        else if (face.StartsWith('+')) face = Theme.MinorLatin;
        var fill = ShapeLook.FillOf(own, Theme) ?? ShapeLook.FillOf(under, Theme) ?? ShapeLook.FillOf(XElem.Around("a:rPr", XElem.Around("a:solidFill", [.. font?.Children ?? []])), Theme);
        var color = fill is SolidFill solid ? solid.Color : Rgba.Black;
        // letters with an edge of their own: OpenDocument has none in another color, so pale ones take that of the edge to stay readable
        var edge = C("a:ln") is { } ln ? ShapeLook.FillOf(ln, Theme) as SolidFill : null;
        var shadow = C("a:effectLst")?.Child("a:outerShdw") is not null;
        if (edge is not null || C("a:effectLst") is { Children.Count: > 0 }) _book.Losses.Add(LossKind.TextEffects);
        if (edge is not null && (color.R * 299 + color.G * 587 + color.B * 114) / 1000 > 190) color = edge.Color;
        return $"<style:text-properties fo:font-family=\"{XmlText.Attr(face)}\" fo:font-size=\"{OdfUnits.Pt(size)}\" fo:color=\"{OdfUnits.Color(color)}\" fo:font-weight=\"{(XElem.ParseBool(A("b")) == true ? "bold" : "normal")}\" fo:font-style=\"{(XElem.ParseBool(A("i")) == true ? "italic" : "normal")}\""
            + (A("u") is { } u and not "none" ? $" style:text-underline-style=\"solid\"{(u == "dbl" ? " style:text-underline-type=\"double\"" : "")} style:text-underline-width=\"auto\" style:text-underline-color=\"font-color\"" : "") + (A("strike") is { } strike and not "noStrike" ? " style:text-line-through-style=\"solid\"" : "") + (shadow ? " fo:text-shadow=\"1pt 1pt\"" : "") + "/>";
    }
}
