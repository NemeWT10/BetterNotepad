using System.Text;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Reading;
using static BetterNotepad.OpenDocument.Common.OdfUnits;

namespace BetterNotepad.OpenDocument.Text;

internal sealed partial class OdtWriter
{
    // ───────────── equations ─────────────

    private string Equation(MathObject m, double size, ParaAlign align)
    {
        var x = m.Xml;
        // several lines of one display are one below another
        var lines = x.Name == "m:oMathPara" ? x.ChildrenNamed("m:oMath").ToList() : [x];
        return string.Join("<text:line-break/>", lines.Select(l =>
        {
            var folder = _to.NewObject(OdfPackageWriter.FormulaType);
            _to.Add(folder + "content.xml", Encoding.UTF8.GetBytes("<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n" + OdfMath.ToMathMl(l, m.Display)), "text/xml");
            var (width, above, below) = OdfMath.Measure(l);
            var style = _content.Style("graphic", "fr", "<style:graphic-properties style:vertical-pos=\"middle\" style:vertical-rel=\"text\" fo:margin-left=\"0pt\" fo:margin-right=\"0pt\" fo:padding=\"0pt\" fo:border=\"none\" fo:background-color=\"transparent\"/>");
            return $"<draw:frame draw:style-name=\"{style}\" draw:name=\"Formula{++_ids}\" text:anchor-type=\"as-char\" svg:width=\"{Pt(width * size)}\" svg:height=\"{Pt((above + below) * size)}\"><draw:object xlink:href=\"./{folder.TrimEnd('/')}\" xlink:type=\"simple\" xlink:show=\"embed\" xlink:actuate=\"onLoad\"/></draw:frame>";
        }));
    }

    // ───────────── drawings ─────────────

    /// <summary>A w:drawing, w:pict or w:object as frames and shapes.</summary>
    private string Drawing(Flow flow, DrawingObject d)
    {
        // read from its letters: the text in its boxes knows its places there
        var source = new PartText(Fragment.Wrap(d.Raw));
        var before = _source;
        _source = source;
        var xml = Drawing(flow, XmlParser.Parse(source.Text).Children[0]);
        _source = before;
        return xml;
    }

    /// <summary>The text the drawing being written was read from.</summary>
    private PartText? _source;

    private string Drawing(Flow flow, XElem x)
    {
        if (x.Name == "mc:AlternateContent") x = x.ChildrenNamed("mc:Choice").FirstOrDefault(c => (c["Requires"] ?? "").Split(' ', StringSplitOptions.RemoveEmptyEntries).All(Namespaces.Understands))?.Children.FirstOrDefault() ?? x.Child("mc:Fallback")?.Children.FirstOrDefault() ?? x;
        if (x.Name is "w:pict" or "w:object") return Old(flow, x);
        if ((x.Child("wp:inline") ?? x.Child("wp:anchor")) is not { } holder || holder.Path("a:graphic", "a:graphicData") is not { } data) return "";
        var extent = holder.Child("wp:extent");
        var box = new OdfBox(0, 0, extent?.Long("cx") ?? 0, extent?.Long("cy") ?? 0);
        var place = Anchor(holder, ref box);
        var about = holder.Child("wp:docPr");
        string name = about?["name"] ?? "", title = about?["title"] ?? "", text = about?["descr"] ?? "";
        switch (data.Children.FirstOrDefault())
        {
            case { Name: "pic:pic" } pic: return Picture(flow, pic, box, place, name, title, text);
            case { Name: "wps:wsp" } shape: return Shape(flow, shape, box, place, name, title, text);
            case { Name: "wpg:wgp" } group: return Group(flow, group, box, place, name, title, text);
            case { Name: "c:chart" } chart: return Chart(flow, chart, box, place, name, title, text);
            case { Name: "cx:chart" }: _losses.Add(LossKind.NewCharts); return "";
            case { Name: "dgm:relIds" }: _losses.Add(LossKind.SmartArt); return "";
            default: _losses.Add(LossKind.Shapes); return "";
        }
    }

    /// <summary>How a drawing hangs on the text: attributes of the element and of its style.</summary>
    private readonly record struct Hold(string Attributes, string Look, bool InLine);

    private Hold Anchor(XElem holder, ref OdfBox box)
    {
        string Gap(string name, string attribute) => $" fo:margin-{name}=\"{EmuToCm(holder.Double(attribute) ?? 0)}\"";
        var gaps = Gap("top", "distT") + Gap("bottom", "distB") + Gap("left", "distL") + Gap("right", "distR");
        if (holder.Name == "wp:inline") return new Hold(" text:anchor-type=\"as-char\"", $"{gaps} style:vertical-pos=\"top\" style:vertical-rel=\"baseline\"", true);
        var wrap = holder.Children.FirstOrDefault(c => c.Name.StartsWith("wp:wrap", StringComparison.Ordinal));
        var behind = holder.Bool("behindDoc") == true;
        var side = wrap?["wrapText"] switch { "left" => "left", "right" => "right", "largest" => "biggest", _ => "parallel" };
        var around = wrap?.Name switch { "wp:wrapSquare" => side, "wp:wrapTight" or "wp:wrapThrough" => side + "\" style:wrap-contour=\"true\" style:wrap-contour-mode=\"outside", "wp:wrapTopAndBottom" => "none", _ => "run-through" };
        XElem? h = holder.Child("wp:positionH"), v = holder.Child("wp:positionV");
        var (across, x) = Position(h, "center");
        var (down, y) = Position(v, "middle");
        var fromAcross = h?["relativeFrom"] switch { "page" => "page", "margin" => "page-content", "leftMargin" or "insideMargin" => "page-start-margin", "rightMargin" or "outsideMargin" => "page-end-margin", "character" => "char", _ => "paragraph" };
        var fromDown = v?["relativeFrom"] switch { "page" or "topMargin" => "page", "margin" => "page-content", "line" => "line", "bottomMargin" => "page", _ => "paragraph" };
        // an older way to say where: a place on the page
        if (holder.Bool("simplePos") == true && holder.Child("wp:simplePos") is { } simple) (across, x, down, y, fromAcross, fromDown) = ("from-left", simple.Long("x") ?? 0, "from-top", simple.Long("y") ?? 0, "page", "page");
        box = box with { X = x, Y = y };
        // aligned to a paragraph means from its top; an offset says so for certain
        return new Hold($" text:anchor-type=\"{(fromAcross == "char" || fromDown == "line" ? "char" : "paragraph")}\" draw:z-index=\"{Math.Clamp(holder.Long("relativeHeight") ?? 0, 0, int.MaxValue) % 1000000000}\"",
            $"{gaps} style:wrap=\"{around}\" style:number-wrapped-paragraphs=\"no-limit\" style:run-through=\"{(behind ? "background" : "foreground")}\" style:horizontal-pos=\"{across}\" style:horizontal-rel=\"{fromAcross}\" style:vertical-pos=\"{down}\" style:vertical-rel=\"{fromDown}\" style:flow-with-text=\"false\"", false);

        static (string, long) Position(XElem? e, string middle)
        {
            var from = middle == "center" ? "from-left" : "from-top";
            if (e?.Child("wp:align")?.Text.Trim() is { Length: > 0 } align) return (align switch { "center" => middle, "left" or "right" or "top" or "bottom" or "inside" or "outside" => align, _ => from }, 0);
            return (from, long.TryParse(e?.Child("wp:posOffset")?.Text.Trim(), out var at) ? at : 0);
        }
    }

    private string Named(string name) => $" draw:name=\"{A(name.Length == 0 ? "Object" + N(++_ids) : name)}\"";

    private string Picture(Flow flow, XElem pic, OdfBox box, Hold place, string name, string title, string text)
    {
        var fill = pic.Child("pic:blipFill");
        var blip = fill?.Child("a:blip");
        var look = pic.Child("pic:spPr");
        var svg = blip?.Descendant("asvg:svgBlip")?["r:embed"] is { } vector ? Media(flow.Part, vector) : null;
        var shown = blip?["r:embed"] is { } id ? Media(flow.Part, id) : null;
        if (shown is null && svg is null)
        {
            _losses.Add(LossKind.Pictures);
            return "";
        }
        string Image((byte[] Data, string Extension, string Type)? m) => m is { } p ? $"<draw:image xlink:href=\"{_to.AddPicture(p.Data, p.Extension, p.Type)}\" xlink:type=\"simple\" xlink:show=\"embed\" xlink:actuate=\"onLoad\" draw:mime-type=\"{p.Type}\"/>" : "";
        var sb = new StringBuilder(place.Look);
        if (fill?.Child("a:srcRect") is { } cut && ImageInfo.Read((shown ?? svg)!.Value.Data) is { } info)
        {
            double Side(string s, double of) => (cut.Double(s) ?? 0) / 100000 * of;
            var (w, h) = info.Points;
            if (cut.Attrs.Length > 0) sb.Append($" fo:clip=\"rect({Pt(Side("t", h))}, {Pt(Side("r", w))}, {Pt(Side("b", h))}, {Pt(Side("l", w))})\"");
        }
        if (blip?.Child("a:alphaModFix")?.Double("amt") is { } see) sb.Append($" draw:image-opacity=\"{Pct(see / 100000)}\"");
        if (blip?.Child("a:grayscl") is not null) sb.Append(" draw:color-mode=\"greyscale\"");
        else if (blip?.Child("a:biLevel") is not null) sb.Append(" draw:color-mode=\"mono\"");
        if (blip?.Child("a:lum") is { } lum) sb.Append($" draw:luminance=\"{Pct((lum.Double("bright") ?? 0) / 100000)}\" draw:contrast=\"{Pct((lum.Double("contrast") ?? 0) / 100000)}\"");
        if (blip?.Children.Any(c => c.Name is "a:duotone" or "a:clrChange" or "a:clrRepl" or "a:hsl" or "a:tint") == true || blip?.Descendant("a14:imgEffect") is not null) _losses.Add(LossKind.PictureEffects);
        var turned = look?.Child("a:xfrm");
        var mirror = (turned?.Bool("flipH") == true ? "horizontal" : "") + (turned?.Bool("flipV") == true ? (turned.Bool("flipH") == true ? " " : "") + "vertical" : "");
        if (mirror.Length > 0) sb.Append($" style:mirror=\"{mirror}\"");
        var line = ShapeLook.ReadLine(look?.Child("a:ln") ?? XElem.Around("a:ln"), _document.Theme, null, null);
        sb.Append(line.Fill is SolidFill s && s.Color.A > 0 ? $" fo:border=\"{Pt(line.Width)} {(line.Dash.Count > 0 ? "dashed" : "solid")} {OdfUnits.Color(s.Color)}\" fo:padding=\"0pt\"" : " fo:border=\"none\" fo:padding=\"0pt\"");
        if (look?.Children.Any(c => c.Name is "a:effectLst" && c.Children.Count > 0 || c.Name is "a:scene3d" or "a:sp3d") == true || look?.Child("a:prstGeom")?["prst"] is not (null or "rect")) _losses.Add(LossKind.PictureEffects);
        var style = flow.Auto.Style("graphic", "fr", $"<style:graphic-properties{sb}/>");
        box = box with { Rotation = (turned?.Double("rot") ?? 0) / 60000 };
        return $"<draw:frame draw:style-name=\"{style}\"{Named(name)}{place.Attributes}{Where(box, place)}>{Image(svg)}{Image(shown)}{OdfShapeWriter.Titles(title, text)}</draw:frame>";
    }

    /// <summary>Size and place; one that stands in the line has no place of its own.</summary>
    private static string Where(OdfBox box, Hold place) =>
        place.InLine && box.Rotation % 360 == 0 ? $" svg:width=\"{EmuToCm(box.Width)}\" svg:height=\"{EmuToCm(box.Height)}\"" : OdfShapeWriter.Place(box);

    private string TextOf(Flow flow, XElem? content, string part)
    {
        if (content is null) return "";
        if (flow.Depth > 6) throw new InvalidDataException("The document is nested too deep.");
        var inside = new Flow(this, part, flow.Auto, StoryPlace.TextBox, null, flow.Depth + 1);
        inside.Blocks(new StoryReader(_source!, new PropPool()).ReadAll(content));
        inside.Finish();
        return inside.Xml;
    }

    private string Shape(Flow flow, XElem shape, OdfBox box, Hold place, string name, string title, string text)
    {
        var look = shape.Child("wps:spPr") ?? XElem.Around("wps:spPr");
        var body = shape.Child("wps:bodyPr");
        var content = shape.Path("wps:txbx", "w:txbxContent");
        var turned = look.Child("a:xfrm");
        box = box with { Rotation = (turned?.Double("rot") ?? 0) / 60000, FlipH = turned?.Bool("flipH") == true, FlipV = turned?.Bool("flipV") == true };
        var (geometry, adjusts, preset) = ShapeGeometry.FromProperties(look);
        var ink = InkOf(shape, look, flow.Part, box, PresetShapes.IsLine(preset));
        double Inset(string side, double usual) => (body?.Double(side) ?? usual) / 12700;
        var room = $" fo:padding-top=\"{Pt(Inset("tIns", 45720))}\" fo:padding-bottom=\"{Pt(Inset("bIns", 45720))}\" fo:padding-left=\"{Pt(Inset("lIns", 91440))}\" fo:padding-right=\"{Pt(Inset("rIns", 91440))}\"";
        var vertical = $" draw:textarea-vertical-align=\"{(body?["anchor"] switch { "ctr" => "middle", "b" => "bottom", _ => "top" })}\"";
        var grows = body?.Child("a:spAutoFit") is not null;
        var inside = TextOf(flow, content, flow.Part);
        var warp = body?.Child("a:prstTxWarp")?["prst"] is { } w and not "textNoShape" ? w : null;
        if (warp is not null && content is not null) ink = LettersInk(content, flow.Part, box);
        // a plain text box is a frame: only that can hold tables, pictures and columns of text
        if (warp is null && shape.Child("wps:cNvSpPr")?.Bool("txBox") == true && preset is "rect" && box.Rotation % 360 == 0 && !box.FlipH && !box.FlipV)
        {
            var all = ShapeLook.Resolve(look, shape.Child("wps:style"), _document.Theme);
            var line = all.Line;
            var border = line.Fill is SolidFill s && s.Color.A > 0 ? $" fo:border=\"{Pt(line.Width)} {(line.Dash.Count > 0 ? "dashed" : "solid")} {OdfUnits.Color(s.Color)}\"" : " fo:border=\"none\"";
            var ground = all.Fill is SolidFill f && f.Color.A > 0 ? OdfUnits.Color(f.Color) : "transparent";
            var frame = flow.Auto.Style("graphic", "fr", new OdfInk.Look(place.Look + room + vertical + border + $" fo:background-color=\"{ground}\"" + _ink.Fill(all.Fill, null, flow.Part, box.WidthPt, box.HeightPt).Attributes, "").Xml());
            var size = place.InLine ? $" svg:width=\"{EmuToCm(box.Width)}\"" : $" svg:x=\"{EmuToCm(box.X)}\" svg:y=\"{EmuToCm(box.Y)}\" svg:width=\"{EmuToCm(box.Width)}\"";
            return $"<draw:frame draw:style-name=\"{frame}\"{Named(name)}{place.Attributes}{size}{(grows ? "" : $" svg:height=\"{EmuToCm(box.Height)}\"")}><draw:text-box{(grows ? $" fo:min-height=\"{EmuToCm(box.Height)}\"" : "")}>{(inside.Length == 0 ? "<text:p/>" : inside)}</draw:text-box>{OdfShapeWriter.Titles(title, text)}</draw:frame>";
        }
        var style = flow.Auto.Style("graphic", "gr", new OdfInk.Look(place.Look + room + vertical + $" draw:auto-grow-height=\"{(grows ? "true" : "false")}\" fo:wrap-option=\"{(body?["wrap"] == "none" ? "no-wrap" : "wrap")}\"" + ink.Attributes, ink.Children).Xml());
        return OdfShapeWriter.Write(new OdfDrawing { Box = box, Geometry = geometry, Adjusts = adjusts, Preset = preset, Name = name.Length == 0 ? "Shape" + N(++_ids) : name, Title = title, Description = text, Attributes = $" draw:style-name=\"{style}\"{place.Attributes}", Text = inside, Warp = warp });
    }

    /// <summary>Bent letters: OpenDocument takes their fill and line from the shape, Word from the letters.</summary>
    private OdfInk.Look LettersInk(XElem content, string part, OdfBox box)
    {
        var letters = content.Descendants().FirstOrDefault(e => e.Name == "w:r")?.Child("w:rPr");
        XElem? Drawn(string name) => letters?.Child(name) is { } e ? LetterEffects.Parse(_source!.Cut(e))?.Children.FirstOrDefault() : null;
        var theme = _document.Theme;
        var plain = letters?.Child("w:color")?["w:val"] is { } hex && Rgba.Parse(hex) is { } c ? c : Rgba.Black;
        var fill = ShapeLook.FillOf(Drawn("w14:textFill"), theme) ?? new SolidFill(plain);
        var line = Drawn("w14:textOutline") is { } ln ? ShapeLook.ReadLine(ln, theme, null, null) : LineLook.None;
        return _ink.Fill(fill, null, part, box.WidthPt, box.HeightPt) + _ink.Line(line, null, false);
    }

    /// <summary>Fill, line and effects, those of the theme's style included.</summary>
    private OdfInk.Look InkOf(XElem shape, XElem look, string part, OdfBox box, bool isLine)
    {
        var theme = _document.Theme;
        var own = look.Children.FirstOrDefault(c => c.Name is "a:solidFill" or "a:gradFill" or "a:pattFill" or "a:blipFill" or "a:noFill");
        var all = ShapeLook.Resolve(look, shape.Child("wps:style"), theme);
        if (look.Child("a:scene3d") is not null || look.Child("a:sp3d") is not null || look.Path("a:effectLst", "a:reflection") is not null) _losses.Add(LossKind.ShapeEffects);
        return (isLine ? new OdfInk.Look(" draw:fill=\"none\"", "") : _ink.Fill(all.Fill, own, part, box.WidthPt, box.HeightPt)) + _ink.Line(all.Line, look.Child("a:ln"), isLine)
            + OdfInk.Effects(all.Shadow, look.Child("a:effectLst"), e => theme.ColorIn(e));
    }

    private string Group(Flow flow, XElem group, OdfBox box, Hold place, string name, string title, string text)
    {
        var x = group.Path("wpg:grpSpPr", "a:xfrm");
        long L(string child, string attribute, long missing) => x?.Child(child)?.Long(attribute) ?? missing;
        var inner = new OdfBox(L("a:chOff", "x", 0), L("a:chOff", "y", 0), L("a:chExt", "cx", box.Width), L("a:chExt", "cy", box.Height));
        var outer = box with { Rotation = (x?.Double("rot") ?? 0) / 60000, FlipH = x?.Bool("flipH") == true, FlipV = x?.Bool("flipV") == true };
        var style = flow.Auto.Style("graphic", "gr", $"<style:graphic-properties{place.Look}/>");
        return $"<draw:g draw:style-name=\"{style}\"{Named(name)}{place.Attributes}>{OdfShapeWriter.Titles(title, text)}{Members(flow, group, new OdfGroupMap(outer, inner))}</draw:g>";
    }

    private string Members(Flow flow, XElem group, OdfGroupMap map)
    {
        var sb = new StringBuilder();
        var none = new Hold("", "", false);
        foreach (var c in group.Children)
        {
            var look = c.Child("wps:spPr") ?? c.Child("pic:spPr") ?? c.Child("wpg:grpSpPr");
            if (c.Name is not ("wps:wsp" or "pic:pic" or "wpg:grpSp") || look?.Child("a:xfrm") is not { } x) continue;
            var own = new OdfBox(x.Child("a:off")?.Long("x") ?? 0, x.Child("a:off")?.Long("y") ?? 0, x.Child("a:ext")?.Long("cx") ?? 0, x.Child("a:ext")?.Long("cy") ?? 0, (x.Double("rot") ?? 0) / 60000, x.Bool("flipH") == true, x.Bool("flipV") == true);
            var at = map.Map(own);
            var about = c.Child("wps:cNvPr") ?? c.Child("wpg:cNvPr") ?? c.Path("pic:nvPicPr", "pic:cNvPr");
            string name = about?["name"] ?? "", title = about?["title"] ?? "", text = about?["descr"] ?? "";
            if (c.Name == "wpg:grpSp")
            {
                var inner = new OdfBox(x.Child("a:chOff")?.Long("x") ?? own.X, x.Child("a:chOff")?.Long("y") ?? own.Y, x.Child("a:chExt")?.Long("cx") ?? own.Width, x.Child("a:chExt")?.Long("cy") ?? own.Height);
                sb.Append($"<draw:g{Named(name)}>{Members(flow, c, new OdfGroupMap(at, inner))}</draw:g>");
            }
            else if (c.Name == "pic:pic") sb.Append(Picture(flow, c, at, none, name, title, text));
            else sb.Append(Shape(flow, c, at, none, name, title, text));
        }
        return sb.ToString();
    }

    private string Chart(Flow flow, XElem chart, OdfBox box, Hold place, string name, string title, string text)
    {
        var target = _package.RelById(flow.Part, chart["r:id"])?.Target;
        if (target is null || _package.ReadXml(target) is not { } root || OdfChartWriter.Write(_to, root, _document.Theme, box.WidthPt, box.HeightPt, target, onPaper: true) is not { } href)
        {
            _losses.Add(LossKind.Charts);
            return "";
        }
        var style = flow.Auto.Style("graphic", "fr", $"<style:graphic-properties{place.Look} fo:border=\"none\" fo:padding=\"0pt\"/>");
        return $"<draw:frame draw:style-name=\"{style}\"{Named(name)}{place.Attributes}{Where(box, place)}><draw:object xlink:href=\"{A(href)}\" xlink:type=\"simple\" xlink:show=\"embed\" xlink:actuate=\"onLoad\"/>{OdfShapeWriter.Titles(title, text)}</draw:frame>";
    }

    // ───────────── the drawings of older versions ─────────────

    /// <summary>VML: a picture is written as one, text of a box stays, everything else is named as missing.</summary>
    private string Old(Flow flow, XElem x)
    {
        if (x.Descendant("o:OLEObject") is not null) _losses.Add(LossKind.EmbeddedObjects);
        var shape = x.Descendants().FirstOrDefault(e => e.Name is "v:shape" or "v:rect" or "v:oval" or "v:roundrect" or "v:line" or "v:group");
        if (shape is null) return "";
        var css = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var piece in (shape["style"] ?? "").Split(';'))
            if (piece.IndexOf(':') is > 0 and var colon) css[piece[..colon].Trim()] = piece[(colon + 1)..].Trim();
        double Size(string name, double missing) => css.TryGetValue(name, out var v) && Points(v) is { } p && Math.Abs(p) < 20000 ? p : missing;
        double width = Math.Abs(Size("width", 72)), height = Math.Abs(Size("height", 72)), left = Size("margin-left", 0), top = Size("margin-top", 0);
        Hold place;
        if (css.GetValueOrDefault("position") == "absolute")
        {
            string across = css.GetValueOrDefault("mso-position-horizontal") is "left" or "center" or "right" or "inside" or "outside" ? css["mso-position-horizontal"] : "from-left";
            string down = css.GetValueOrDefault("mso-position-vertical") switch { "top" => "top", "center" => "middle", "bottom" => "bottom", _ => "from-top" };
            string Of(string axis) => css.GetValueOrDefault($"mso-position-{axis}-relative") switch { "page" => "page", "margin" => "page-content", _ => "paragraph" };
            var behind = css.GetValueOrDefault("z-index")?.StartsWith('-') == true || flow.Place == StoryPlace.Header;
            place = new Hold(" text:anchor-type=\"paragraph\"", $" style:wrap=\"run-through\" style:run-through=\"{(behind ? "background" : "foreground")}\" style:horizontal-pos=\"{across}\" style:horizontal-rel=\"{Of("horizontal")}\""
                + $" style:vertical-pos=\"{down}\" style:vertical-rel=\"{Of("vertical")}\" style:flow-with-text=\"false\"", false);
        }
        else place = new Hold(" text:anchor-type=\"as-char\"", " style:vertical-pos=\"top\" style:vertical-rel=\"baseline\"", true);
        var box = OdfBox.Points(left, top, width, height) with { Rotation = double.TryParse(css.GetValueOrDefault("rotation"), System.Globalization.CultureInfo.InvariantCulture, out var turn) && Math.Abs(turn) <= 360 ? turn : 0 };
        if (shape.Child("v:textpath") is { } letters && letters["string"] is { Length: > 0 } words)
        {
            // text drawn as a shape: how Word makes its watermarks
            var fill = VmlColor(shape["fillcolor"]) ?? new Rgba(0xFFC0C0C0);
            if (OpacityOf(shape.Child("v:fill")?["opacity"]) is { } see) fill = Rgba.From((byte)Math.Round(255 * see), fill.R, fill.G, fill.B);
            var ink = shape["filled"] is "f" or "false" ? new OdfInk.Look(" draw:fill=\"none\"", "") : _ink.Fill(new SolidFill(fill), null, flow.Part, width, height);
            var line = shape["stroked"] is "f" or "false" ? LineLook.None : new LineLook(new SolidFill(VmlColor(shape["strokecolor"]) ?? Rgba.Black), Points(shape["strokeweight"]) ?? 0.75);
            var look = ink + _ink.Line(line, null, false);
            var style = flow.Auto.Style("graphic", "gr", new OdfInk.Look(place.Look + " draw:auto-grow-height=\"false\" fo:wrap-option=\"no-wrap\"" + look.Attributes, look.Children).Xml());
            var font = System.Text.RegularExpressions.Regex.Match(letters["style"] ?? "", "font-family:\\s*['\"]?([^;'\"]+)").Groups[1].Value.Trim();
            var run = new RunProps { Fonts = font.Length == 0 ? null : new WFonts { Ascii = font, HAnsi = font }, Bold = (letters["style"] ?? "").Contains("font-weight:bold", StringComparison.Ordinal) ? true : null, Size = 72 };
            var text = $"<text:p text:style-name=\"{A(ParagraphStyleName(null))}\"><text:span text:style-name=\"{A(flow.Auto.Style("text", "T", TextProperties(run, null, null, 36)))}\">{XmlText.Content(words)}</text:span></text:p>";
            return OdfShapeWriter.Write(new OdfDrawing { Box = box, Geometry = PresetShapes.Get("rect")!, Warp = "textPlain", Name = "WordArt" + N(++_ids), Title = shape["title"] ?? "", Description = shape["alt"] ?? "", Attributes = $" draw:style-name=\"{style}\"{place.Attributes}", Text = text });
        }
        if (x.Descendant("v:imagedata")?["r:id"] is { } id && Media(flow.Part, id) is { } m)
        {
            var style = flow.Auto.Style("graphic", "fr", $"<style:graphic-properties{place.Look} fo:border=\"none\" fo:padding=\"0pt\"/>");
            return $"<draw:frame draw:style-name=\"{style}\"{Named("")}{place.Attributes}{Where(box, place)}><draw:image xlink:href=\"{_to.AddPicture(m.Data, m.Extension, m.Type)}\" xlink:type=\"simple\" xlink:show=\"embed\" xlink:actuate=\"onLoad\" draw:mime-type=\"{m.Type}\"/></draw:frame>";
        }
        if (x.Descendant("w:txbxContent") is { } content)
        {
            var style = flow.Auto.Style("graphic", "fr", $"<style:graphic-properties{place.Look} fo:border=\"none\" fo:padding=\"3.6pt\"/>");
            return $"<draw:frame draw:style-name=\"{style}\"{Named("")}{place.Attributes} svg:x=\"{Pt(left)}\" svg:y=\"{Pt(top)}\" svg:width=\"{Pt(width)}\"><draw:text-box fo:min-height=\"{Pt(height)}\">{TextOf(flow, content, flow.Part)}</draw:text-box></draw:frame>";
        }
        _losses.Add(LossKind.Shapes);
        return "";

        static double? OpacityOf(string? s) => s is null ? null : s.EndsWith('f') && int.TryParse(s[..^1], out var parts) ? Math.Clamp(parts / 65536.0, 0, 1)
            : double.TryParse(s, System.Globalization.CultureInfo.InvariantCulture, out var v) ? Math.Clamp(v, 0, 1) : null;
    }

    /// <summary>"#c00", "silver", "#4472c4 [3204]".</summary>
    private static Rgba? VmlColor(string? s)
    {
        s = s?.Split(' ')[0].ToLowerInvariant();
        if (string.IsNullOrEmpty(s)) return null;
        if (s[0] == '#') return Rgba.Parse(s.Length == 4 ? $"{s[1]}{s[1]}{s[2]}{s[2]}{s[3]}{s[3]}" : s[1..]);
        return PresetColors.Get(s);
    }
}
