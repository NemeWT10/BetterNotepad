using System.Globalization;
using System.Text;
using BetterNotepad.Office;
using BetterNotepad.Office.Charts;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Resolve;

namespace BetterNotepad.OpenDocument.Slides;

/// <summary>The shapes of slides, layouts and masters on their way out.</summary>
internal sealed partial class DeckWriter
{
    /// <summary>Where a shape stands.</summary>
    /// <param name="Part">The part its pictures and links are looked up in.</param>
    /// <param name="Page">The master page of its slide: placeholders follow it. Null on masters.</param>
    /// <param name="Layer">draw:layer.</param>
    private sealed record Place(PageResolver Look, string Part, Target? Page, string Layer)
    {
        public bool OnMaster { get; init; }
        public OdfGroupMap[] Groups { get; init; } = [];
        public Fill? GroupFill { get; init; }

        public OdfBox Map(ShapeBox b)
        {
            var box = Box(b);
            // from the innermost group outwards
            for (var i = Groups.Length - 1; i >= 0; i--) box = Groups[i].Map(box);
            return box;
        }
    }

    private OdfAutoStyles _auto;
    private Target? _page;
    private int _index;
    private bool _paragraphs;
    private HashSet<int> _targetsOf = [];
    private readonly Dictionary<int, OdfDrawing> _drawings = [];

    private static OdfBox Box(ShapeBox b) => new(b.X, b.Y, b.Width, b.Height, b.Rotation, b.FlipH, b.FlipV);

    /// <summary>What connectors and animations call a shape or paragraph of a slide.</summary>
    private static Func<int, int, string> IdsOn(int index) => (shape, paragraph) => paragraph < 0 ? $"s{index + 1}-{shape}" : $"s{index + 1}-{shape}-{paragraph}";

    private string IdOf(Shape s, Place at) => !at.OnMaster && at.Page is not null && _targetsOf.Contains(s.Id) ? IdsOn(_index)(s.Id, -1) : "";

    // ───────────── text ─────────────

    private string _part = "";

    private OdfShapeTextWriter _text => Writer((1, 0));

    private OdfShapeTextWriter Writer((double, double) fit) => new(_auto, _ink)
    {
        Fit = fit,
        IndentsInParagraphs = true,
        Address = l => Address(l, _part), Lost = k => _losses.Add(k), Equation = InLine,
        BulletPicture = p => p.Blip["r:embed"] is { } id && Media(p.Part ?? _part, id) is { } m ? _to.AddPicture(m.Data, m.Extension, m.Type) : null,
    };

    private string Text(TextBody body, TextStyles styles, Func<int, OdfShapeTextWriter.Under?> under, string part, Func<int, string>? ids = null, bool outline = false, BodyLook? fit = null)
    {
        _part = part;
        return (fit is { Autofit: AutofitKind.Shrink } ? Writer((fit.FontScale, fit.SpacingReduction)) : _text).Write(body, styles, under, ids, "", outline);
    }

    /// <summary>The address of a link; null for one that only makes sense inside of PowerPoint.</summary>
    private string? Address(LinkTarget link, string part)
    {
        if (_package.RelById(part, link.RelId) is not { } r) return null;
        if (r.External) return r.Target;
        return _deck.IndexOf(r.Target) is >= 0 and var i ? "#" + NameOfPage(i) : null;
    }

    private string Listeners(Shape s, string part)
    {
        if (s.Click is not { } click) return "";
        const string prefix = "ppaction://hlinkshowjump?jump=";
        var jump = click.Action?.StartsWith(prefix, StringComparison.Ordinal) != true ? null : click.Action[prefix.Length..] switch
        {
            "nextslide" => "next-page", "previousslide" => "previous-page", "firstslide" => "first-page", "lastslide" => "last-page", "endshow" => "stop", "lastslideviewed" => "last-visited-page", _ => null,
        };
        var to = jump is null ? Address(click, part) : null;
        if (jump is null && to is null) return "";
        return $"<office:event-listeners><presentation:event-listener script:event-name=\"dom:click\" presentation:action=\"{jump ?? "show"}\"{(to is null ? "" : $" xlink:href=\"{XmlText.Attr(to)}\" xlink:type=\"simple\" xlink:show=\"embed\" xlink:actuate=\"onRequest\"")}/></office:event-listeners>";
    }

    // ───────────── looks ─────────────

    /// <summary>Everything a style says about a shape with text.</summary>
    private OdfInk.Look GraphicOf(AutoShape s, PageResolver look, bool frame, Fill? groupFill = null)
    {
        var p = look.LookOf(s, groupFill);
        var body = look.BodyOf(s);
        var source = Source(s, look);
        return _ink.Fill(p.Fill, source, p.FillPart, p.Box.Width / Units.EmuPerPoint, p.Box.Height / Units.EmuPerPoint) + _ink.Line(p.Line, LineSource(s, look), p.Preset is not null && PresetShapes.IsLine(p.Preset)) + Effects(p, look)
            + (s.Text is null ? OdfInk.Look.Nothing : OdfShapeWriter.Body(body, frame));
    }

    /// <summary>The element a fill was read from, when the shape or its placeholder says it: it may name a color of the theme.</summary>
    private static XElem? Source(Shape s, PageResolver look)
    {
        foreach (var x in look.Chain(s))
            if (x.Properties?.Children.FirstOrDefault(static c => c.Name is "a:solidFill" or "a:noFill" or "a:gradFill" or "a:blipFill" or "a:pattFill" or "a:grpFill") is { } f) return f;
        return s.Style?.Child("a:fillRef") is { } r && r.Int("idx") is 1 && r.Children.Count > 0 ? XElem.Around("a:solidFill", r.Children[0]) : null;
    }

    private static XElem? LineSource(Shape s, PageResolver look)
    {
        foreach (var x in look.Chain(s))
            if (x.Properties?.Child("a:ln") is { } l && l.Child("a:solidFill") is not null) return l;
        return null;
    }

    private OdfInk.Look Effects(PageShapeLook p, PageResolver look)
    {
        // lost for the eye: reflections, inner shadows, depth
        if (p.Effects?.Children.Any(static c => c.Name is "a:reflection" or "a:innerShdw" or "a:blur" or "a:prstShdw" or "a:fillOverlay") == true || p.Depth is { Children.Count: > 0 }) _losses.Add(LossKind.ShapeEffects);
        return OdfInk.Effects(p.Shadow, p.Effects, e => look.Theme.ColorIn(e));
    }

    // ───────────── one shape ─────────────

    private string Shape(Shape s, Place at)
    {
        if (s.Hidden)
        {
            _hidesShapes = true;
            at = at with { Layer = " draw:layer=\"hidden\"" };
        }
        switch (s)
        {
            case GroupShape g: return Group(g, at);
            case ConnectorShape c: return Connector(c, at);
            case PictureShape p: return Picture(p, at);
            case TableShape t: return Table(t, at);
            case ChartShape c: return Chart(c, at);
            case DiagramShape d: return Diagram(d, at);
            case OleShape o:
                _losses.Add(LossKind.EmbeddedObjects);
                return o.Picture is { } shown && ShapeReader.Read(new Fragment(o.Xml, XmlParser.ParseFragment(o.Xml)).Slice(shown)) is PictureShape stored ? Picture(stored, at, o) : "";
            case AutoShape a: return Auto(a, at);
            default:
                _losses.Add(LossKind.Shapes);
                return "";
        }
    }

    private OdfDrawing Drawing(Shape s, PageShapeLook p, Place at, string style) => new()
    {
        Box = at.Map(p.Box), Geometry = p.Geometry, Adjusts = p.Adjusts, Preset = p.Preset, Name = s.Name, Title = s.Title, Description = s.Description, Id = IdOf(s, at), Attributes = $" draw:style-name=\"{style}\"{at.Layer}", Before = Listeners(s, at.Part),
    };

    private string GraphicStyle(OdfInk.Look look) => _auto.Style("graphic", "gr", look.Whole(), " style:parent-style-name=\"standard\"");

    private Func<int, string>? Paragraphs(Shape s, Place at) => _paragraphs && IdOf(s, at).Length > 0 ? i => IdsOn(_index)(s.Id, i) : null;

    private string Auto(AutoShape s, Place at)
    {
        var p = at.Look.LookOf(s, at.GroupFill);
        if (s.Placeholder is { } ph && at.Groups.Length == 0) return Placeholder(s, ph, p, at);
        var body = at.Look.BodyOf(s);
        // nothing but an equation: a formula of its own, which all programs show
        if (s.Text is { } only && Alone(only) is { } math && p.Fill is NoFill) return Formula(s, math, only, at);
        var frame = s.IsTextBox && p.Preset == "rect" && body.Warp is null && body.Rotation == 0 && s.Text is not null;
        var looks = GraphicOf(s, at.Look, frame, at.GroupFill);
        if (body.Warp is not null && s.Text is { } bent && bent.Paragraphs.FirstOrDefault(static x => !x.Spans.IsEmpty) is { } first)
        {
            // letters along a path are drawn with the fill and line of the shape
            var letter = at.Look.StylesOf(s).Of(first, first.Spans[0].Props);
            looks = _ink.Fill(letter.Fill, null, at.Part, p.Box.Width / Units.EmuPerPoint, p.Box.Height / Units.EmuPerPoint) + _ink.Line(letter.Outline, null) + Effects(p with { Shadow = letter.Shadow, Effects = letter.Effects }, at.Look) + OdfShapeWriter.Body(body, false);
            if (p.Fill is not NoFill || p.Line.Visible) _losses.Add(LossKind.TextEffects);
        }
        var style = GraphicStyle(looks);
        var text = s.Text is null || s.Text.IsEmpty && !frame ? "" : Text(s.Text, at.Look.StylesOf(s), _ => PlainLook, at.Part, Paragraphs(s, at), false, body);
        var d = Drawing(s, p, at, style);
        if (frame) return $"<draw:frame{d.Attributes}{OdfShapeWriter.Names(d.Name, d.Id)}{OdfShapeWriter.Place(d.Box)}><draw:text-box>{text}</draw:text-box>{d.Before}{OdfShapeWriter.Titles(d.Title, d.Description)}</draw:frame>";
        if (body.Warp is { } warp) d = d with { Warp = warp["prst"] };
        d = d with { Text = text, TextTurn = body.Rotation };
        if (s.Element.Child("p:txXfrm") is { } room) d = Roomed(d, room, p.Box);
        _drawings[s.Id] = d;
        return OdfShapeWriter.Write(d);
    }

    /// <summary>Shapes of diagrams have their text in a box of its own.</summary>
    private static OdfDrawing Roomed(OdfDrawing d, XElem room, ShapeBox box)
    {
        if (ShapeBox.Read(room) is not { } r) return d;
        double x = (r.X - box.X) / Units.EmuPerPoint, y = (r.Y - box.Y) / Units.EmuPerPoint;
        return d with { Area = new BoxD(x, y, x + r.Width / Units.EmuPerPoint, y + r.Height / Units.EmuPerPoint), TextTurn = d.TextTurn + r.Rotation - box.Rotation };
    }

    private string Placeholder(AutoShape s, Placeholder ph, PageShapeLook p, Place at)
    {
        var kind = ClassOf(ph, null);
        var follows = kind is "title" or "subtitle" or "outline";
        var target = at.Page ?? _page;
        var graphic = GraphicOf(s, at.Look, true);
        var known = follows && target is not null && target.Places.ContainsKey(kind == "subtitle" && !target.Places.ContainsKey(kind) ? "outline" : kind);
        var parent = known ? $" style:parent-style-name=\"{target!.Name}-{(kind == "outline" ? "outline1" : kind)}\"" : target is null ? "" : $" style:parent-style-name=\"{target.Name}-backgroundobjects\"";
        var styles = at.Look.StylesOf(s);
        Func<int, OdfShapeTextWriter.Under?> under = _ => PlainLook;
        if (known)
        {
            var place = target!.Places.GetValueOrDefault(kind) ?? target.Places["outline"];
            var its = target.Look.StylesOf(place);
            // PowerPoint does not know the styles of the deeper levels: their text says everything itself
            under = l => l > 0 && kind == "outline" ? null : LookOf(its, 0);
            if (graphic.Whole() == target.Looks[kind]) graphic = OdfInk.Look.Nothing;
        }
        // text of footers starts from their own look, or it would have to be said at every slide
        var letters = known ? "" : FooterLook(styles);
        if (!known) under = _ => LookOf(styles, 0);
        var style = _auto.Style("presentation", "pr", graphic.Whole(letters), parent);
        var d = Drawing(s, p, at, style);
        var empty = s.Text is null || s.Text.IsEmpty;
        string text;
        if (at.OnMaster && ph.IsFooter && _page!.IsWhole)
            text = $"<text:p>{(kind == "page-number" ? "<text:page-number>&lt;number&gt;</text:page-number>" : $"<presentation:{kind}/>")}</text:p>";
        else text = empty ? "" : Text(s.Text!, styles, under, at.Part, Paragraphs(s, at), kind == "outline" && known, at.Look.BodyOf(s));
        var isEmpty = empty && !at.OnMaster && !ph.IsFooter;
        var attributes = $" presentation:style-name=\"{style}\"{at.Layer}{OdfShapeWriter.Names(d.Name, d.Id)}{OdfShapeWriter.Place(d.Box with { FlipH = false, FlipV = false })} presentation:class=\"{kind}\"{(isEmpty ? " presentation:placeholder=\"true\"" : "")}{(s.OwnBox is not null && !at.OnMaster ? " presentation:user-transformed=\"true\"" : "")}";
        return $"<draw:frame{attributes}><draw:text-box>{text}</draw:text-box>{d.Before}{OdfShapeWriter.Titles(d.Title, d.Description)}</draw:frame>";
    }

    private string FooterLook(TextStyles styles)
    {
        var look = LookOf(styles, 0);
        return OdfShapeTextWriter.Paragraph(look.Paragraph, null, look.Letters.Size, false) + Letters(styles, look, null, 0);
    }

    // ───────────── groups and lines ─────────────

    private string Group(GroupShape g, Place at)
    {
        if (g.OwnBox is not { } box) return "";
        var fill = g.Properties is { } p ? ShapeLook.FillOf(p, at.Look.Theme, null, at.GroupFill) : null;
        var inner = at with { Groups = [.. at.Groups, new OdfGroupMap(Box(box), Box(g.ChildBox))], GroupFill = fill ?? at.GroupFill };
        // members of a group are no placeholders for other programs
        var inside = string.Concat(g.Children.Select(c => Shape(c, inner)));
        return inside.Length == 0 ? "" : $"<draw:g{at.Layer}{OdfShapeWriter.Names(g.Name, IdOf(g, at))}>{OdfShapeWriter.Titles(g.Title, g.Description)}{Listeners(g, at.Part)}{inside}</draw:g>";
    }

    private string Connector(ConnectorShape c, Place at)
    {
        var p = at.Look.LookOf(c, at.GroupFill);
        var style = GraphicStyle(new OdfInk.Look(" draw:fill=\"none\"", "") + _ink.Line(p.Line, LineSource(c, at.Look), true) + Effects(p, at.Look));
        var d = Drawing(c, p, at, style);
        string Hang(string which, Glue? g)
        {
            if (g is not { } glue) return "";
            // the shape may come later: its outline is looked at here
            if (!_drawings.TryGetValue(glue.Shape, out var to))
            {
                if (_deck.Slides[_index].Find(glue.Shape) is not { } other || other is GroupShape || at.Look.LookOf(other) is not { } look) return "";
                to = Drawing(other, look, at with { Groups = [] }, "");
            }
            return OdfShapeWriter.Glue(which, to with { Id = IdsOn(_index)(glue.Shape, -1) }, glue.Site);
        }
        return at.OnMaster || at.Page is null ? OdfShapeWriter.Write(d) : OdfShapeWriter.Write(d, Hang("start", c.Start), Hang("end", c.End));
    }

    // ───────────── pictures and films ─────────────

    private string Frame(Shape s, Place at, OdfBox box, string style, string inside, string mirror = "")
    {
        var kind = s.Placeholder is { } ph && at.Page is not null && at.Groups.Length == 0 ? $" presentation:class=\"{ClassOf(ph, s)}\"" : "";
        return $"<draw:frame {(kind.Length > 0 ? "presentation" : "draw")}:style-name=\"{style}\"{at.Layer}{OdfShapeWriter.Names(s.Name, IdOf(s, at))}{OdfShapeWriter.Place(box)}{kind}{mirror}>{inside}{Listeners(s, at.Part)}{OdfShapeWriter.Titles(s.Title, s.Description)}</draw:frame>";
    }

    private string FrameStyle(Shape s, Place at, OdfInk.Look look) => s.Placeholder is not null && at.Page is { } page && at.Groups.Length == 0
        ? _auto.Style("presentation", "pr", look.Xml(), $" style:parent-style-name=\"{page.Name}-backgroundobjects\"") : GraphicStyle(look);

    private static string Href(string address) => $" xlink:href=\"{XmlText.Attr(address)}\" xlink:type=\"simple\" xlink:show=\"embed\" xlink:actuate=\"onLoad\"";

    /// <param name="place">The shape whose place the picture takes (an embedded object).</param>
    private string Picture(PictureShape p, Place at, Shape? place = null)
    {
        var look = at.Look.LookOf(p, at.GroupFill);
        var box = at.Map(place is null ? look.Box : at.Look.BoxOf(place));
        var s = place ?? p;
        if (p.ImageRelId is not { } id || Media(at.Part, id) is not { } m)
        {
            _losses.Add(LossKind.Pictures);
            return "";
        }
        var href = _to.AddPicture(m.Data, m.Extension, m.Type);
        var film = p.Media is { } media ? Film(media, at.Part) : "";
        // cut to a shape: a shape filled with the picture shows the same, as long as nothing else is cut off
        var (l, t, r, b) = p.Crop;
        var cropped = Math.Abs(l) + Math.Abs(t) + Math.Abs(r) + Math.Abs(b) > 0.0005;
        if (look.Preset != "rect" && film.Length == 0)
        {
            if (!cropped)
            {
                var filled = _ink.Fill(new PictureFill(p.BlipFill!), null, at.Part, box.WidthPt, box.HeightPt) + _ink.Line(look.Line, LineSource(p, at.Look)) + Effects(look, at.Look);
                return OdfShapeWriter.Write(Drawing(s, look, at, GraphicStyle(filled)));
            }
            _losses.Add(LossKind.PictureEffects);
        }
        var sb = new StringBuilder();
        if (cropped && ImageInfo.Read(m.Data)?.Points is (> 0, > 0) and var (w, h)) sb.Append($" fo:clip=\"rect({OdfUnits.Pt(t * h)}, {OdfUnits.Pt(r * w)}, {OdfUnits.Pt(b * h)}, {OdfUnits.Pt(l * w)})\"");
        if (box.FlipH || box.FlipV) sb.Append($" style:mirror=\"{(box.FlipH && box.FlipV ? "horizontal vertical" : box.FlipH ? "horizontal" : "vertical")}\"");
        foreach (var e in p.BlipFill?.Child("a:blip")?.Children ?? [])
            switch (e.Name)
            {
                case "a:alphaModFix": sb.Append($" draw:image-opacity=\"{OdfUnits.Pct((e.Double("amt") ?? 100000) / 100000)}\""); break;
                case "a:grayscl": sb.Append(" draw:color-mode=\"greyscale\""); break;
                case "a:biLevel": sb.Append(" draw:color-mode=\"mono\""); break;
                case "a:lum": sb.Append($" draw:luminance=\"{OdfUnits.Pct((e.Double("bright") ?? 0) / 100000)}\" draw:contrast=\"{OdfUnits.Pct((e.Double("contrast") ?? 0) / 100000)}\""); break;
                case "a:extLst" when e.Descendant("a14:imgEffect") is null: break;
                default: _losses.Add(LossKind.PictureEffects); break;
            }
        // a picture without a fill of its own says so: the default may be another
        var graphic = _ink.Fill(look.Fill, null, look.FillPart, box.WidthPt, box.HeightPt) + _ink.Line(look.Line, LineSource(p, at.Look)) + Effects(look, at.Look) + new OdfInk.Look(sb.ToString(), "");
        var svg = p.SvgRelId is { } drawn && Media(at.Part, drawn) is { } v ? $"<draw:image{Href(_to.AddPicture(v.Data, ".svg", "image/svg+xml"))}/>" : "";
        return Frame(s, at, box with { FlipH = false, FlipV = false }, FrameStyle(s, at, graphic), $"{film}<draw:image{Href(href)}/>{svg}");
    }

    private readonly Dictionary<string, string> _films = new(StringComparer.Ordinal);

    private string Film(MediaInfo media, string part)
    {
        if (media.TrimStart > 0 || media.TrimEnd > 0 || media.FadeIn > 0 || media.FadeOut > 0) _losses.Add(LossKind.VideoAndSound);
        if ((_package.RelById(part, media.EmbedRelId) ?? _package.RelById(part, media.RelId)) is not { } r) return "";
        var type = media.IsVideo ? "video/mp4" : "audio/mpeg";
        string href;
        if (r.External) href = r.Target;
        else if (!_package.Exists(r.Target)) return "";
        else (href, type) = (Stored(r.Target), _package.ContentTypeOf(r.Target));
        return $"<draw:plugin{Href(href)} draw:mime-type=\"{XmlText.Attr(type)}\"/>";
    }

    /// <summary>A film or sound in the new file, stored once.</summary>
    private string Stored(string part)
    {
        if (_films.TryGetValue(part, out var href)) return href;
        // the name comes from the file: only plain letters of it are taken
        var name = string.Concat(Path.GetFileNameWithoutExtension(part).Where(static c => char.IsAsciiLetterOrDigit(c) || c is '-' or '_')) + "." + string.Concat(Path.GetExtension(part).Where(char.IsAsciiLetterOrDigit));
        href = $"Media/{name}";
        for (var i = 2; _to.Exists(href); i++) href = $"Media/{i}-{name}";
        _to.Add(href, _package.ReadBytes(part), _package.ContentTypeOf(part));
        return _films[part] = href;
    }

    private string? Sound(string part, string id) => _package.RelById(part, id) is { External: false } r && _package.Exists(r.Target) ? Stored(r.Target) : null;

    // ───────────── objects ─────────────

    private string Chart(ChartShape c, Place at)
    {
        var box = at.Map(at.Look.BoxOf(c));
        var part = _package.RelById(at.Part, c.RelId)?.Target;
        if (c.IsExtended)
        {
            _losses.Add(LossKind.NewCharts);
            return Missing(c, at, box);
        }
        var href = part is not null && _package.ReadXml(part) is { } root ? OdfChartWriter.Write(_to, root, at.Look.Theme, box.WidthPt, box.HeightPt, part) : null;
        if (href is null)
        {
            _losses.Add(LossKind.Charts);
            return Missing(c, at, box);
        }
        return Frame(c, at, box, FrameStyle(c, at, new OdfInk.Look(" draw:fill=\"none\" draw:stroke=\"none\"", "")), $"<draw:object{Href(href)}/>");
    }

    /// <summary>A box with its name in the place of something that cannot be written, so that nobody overlooks it.</summary>
    private string Missing(Shape s, Place at, OdfBox box) =>
        $"<draw:frame draw:style-name=\"{GraphicStyle(new OdfInk.Look(" draw:fill=\"none\" draw:stroke=\"solid\" svg:stroke-width=\"0.75pt\" svg:stroke-color=\"#808080\" draw:textarea-vertical-align=\"middle\"", ""))}\"{at.Layer}{OdfShapeWriter.Names(s.Name, IdOf(s, at))}{OdfShapeWriter.Place(box)}><draw:text-box>{Plain(s.Name)}</draw:text-box></draw:frame>";

    /// <summary>SmartArt goes as the shapes it is drawn with.</summary>
    private string Diagram(DiagramShape d, Place at)
    {
        _losses.Add(LossKind.SmartArt);
        var box = at.Look.BoxOf(d);
        var data = _package.RelById(at.Part, d.Relations["r:dm"])?.Target;
        var drawing = data is null || !_package.Exists(data) ? null : _package.ReadXml(data)?.Descendants().FirstOrDefault(static x => x.Name == "dsp:dataModelExt")?["relId"];
        var part = drawing is null ? null : _package.RelById(at.Part, drawing)?.Target;
        if (part is null || !_package.Exists(part)) return Missing(d, at, at.Map(box));
        var text = PartNormalizer.Normalize(_package.ReadText(part)).Replace("<dsp:", "<p:", StringComparison.Ordinal).Replace("</dsp:", "</p:", StringComparison.Ordinal).Replace($"xmlns:dsp=\"{Namespaces.UriOf("dsp")}\"", $"xmlns:p=\"{Namespaces.P}\"", StringComparison.Ordinal);
        var root = XmlParser.Parse(text);
        if (root.Child("p:spTree") is not { } tree) return Missing(d, at, at.Map(box));
        var inner = at with { Part = part, Page = null, Groups = [.. at.Groups, new OdfGroupMap(Box(box), new OdfBox(0, 0, box.Width, box.Height))] };
        var inside = string.Concat(ShapeReader.ReadMembers(new Fragment(text, root), tree).Select(s => Shape(s, inner)));
        return inside.Length == 0 ? "" : $"<draw:g{at.Layer}{OdfShapeWriter.Names(d.Name, IdOf(d, at))}>{OdfShapeWriter.Titles(d.Title, d.Description)}{inside}</draw:g>";
    }

    /// <summary>The color of a fill in the middle, on a ground of this color; null when nothing is filled.</summary>
    private static Rgba? OnPaper(Fill fill, Rgba paper)
    {
        static Rgba Mix(Rgba a, Rgba b, double share) => Rgba.From(255, (byte)Math.Round(a.R * share + b.R * (1 - share)), (byte)Math.Round(a.G * share + b.G * (1 - share)), (byte)Math.Round(a.B * share + b.B * (1 - share)));
        Rgba On(Rgba c) => Mix(c, paper, c.A / 255.0);
        return fill switch
        {
            SolidFill s => s.Color.A == 0 ? null : On(s.Color), GradientFill { Stops.Count: > 0 } g => Mix(On(g.Stops[0].Color), On(g.Stops[^1].Color), 0.5), PatternFill p => Mix(On(p.Foreground), On(p.Background), 0.3), _ => null,
        };
    }

    private string Table(TableShape t, Place at)
    {
        var look = at.Look.LookOf(t.Table);
        var box = at.Map(at.Look.BoxOf(t));
        var options = t.Table.Options;
        var paper = at.Look.BackgroundOf(_deck.Slides[_index]).Fill is { } under && OnPaper(under, Rgba.White) is { } seen ? seen : Rgba.White;
        var sb = new StringBuilder("<table:table");
        if (TableStyles.All.Any(s => s.Id == t.Table.StyleId)) sb.Append($" table:template-name=\"{t.Table.StyleId}\"");
        foreach (var (name, on) in new[] { ("first-row", options.FirstRow), ("last-row", options.LastRow), ("first-column", options.FirstColumn), ("last-column", options.LastColumn), ("banding-rows", options.BandedRows), ("banding-columns", options.BandedColumns) }) sb.Append($" table:use-{name}-styles=\"{(on ? "true" : "false")}\"");
        sb.Append('>');
        foreach (var c in t.Table.Columns) sb.Append($"<table:table-column table:style-name=\"{_auto.Style("table-column", "co", $"<style:table-column-properties style:column-width=\"{OdfUnits.EmuToCm(c.Width)}\"/>")}\"/>");
        for (var r = 0; r < t.Table.Rows.Length; r++)
        {
            sb.Append($"<table:table-row table:style-name=\"{_auto.Style("table-row", "ro", $"<style:table-row-properties style:row-height=\"{OdfUnits.EmuToCm(t.Table.Rows[r].Height)}\"/>")}\">");
            for (var c = 0; c < t.Table.Columns.Length && c < t.Table.Rows[r].Cells.Length; c++)
            {
                var cell = t.Table[r, c];
                if (cell.IsCovered)
                {
                    sb.Append("<table:covered-table-cell/>");
                    continue;
                }
                var its = look[r, c];
                int across = Math.Min(cell.ColumnSpan, t.Table.Columns.Length - c), down = Math.Min(cell.RowSpan, t.Table.Rows.Length - r);
                var fill = _ink.Fill(its.Fill is NoFill ? look.Background : its.Fill, its.Fill is NoFill ? null : cell.Properties?.Child("a:solidFill"), at.Part, t.Table.Columns[c].Width / Units.EmuPerPoint, t.Table.Rows[r].Height / Units.EmuPerPoint);
                static string Line(LineLook? l) => l is not { Visible: true } || l.Width <= 0 ? "none" : $"{OdfUnits.Pt(l.Width)} {(l.Compound == "dbl" ? "double" : l.Dash.Count == 0 ? "solid" : l.Dash[0] <= 1 ? "dotted" : "dashed")} {OdfUnits.Color(OdfShapeTextWriter.ColorOf(l.Fill))}";
                var borders = $" fo:border-left=\"{Line(look.Vertical(r, c))}\" fo:border-right=\"{Line(look.Vertical(r, c + across))}\" fo:border-top=\"{Line(look.Horizontal(r, c))}\" fo:border-bottom=\"{Line(look.Horizontal(r + down, c))}\"";
                if (its.DiagonalDown is { Visible: true } || its.DiagonalUp is { Visible: true }) _losses.Add(LossKind.TableStyles);
                var b = its.Body;
                // LibreOffice reads fill and anchor among the graphic properties, PowerPoint among those of the cell
                var anchor = b.Anchor switch { "ctr" => "middle", "b" => "bottom", _ => "top" };
                var padding = $" fo:padding-top=\"{OdfUnits.Pt(b.Top)}\" fo:padding-bottom=\"{OdfUnits.Pt(b.Bottom)}\" fo:padding-left=\"{OdfUnits.Pt(b.Left)}\" fo:padding-right=\"{OdfUnits.Pt(b.Right)}\"";
                // the cell as the standard and LibreOffice name it, the paragraph as PowerPoint does
                var (way, sideways) = b.Direction switch { "vert" => (" style:writing-mode=\"tb-rl\"", " style:writing-mode=\"sideways-rl\""), "vert270" => (" style:writing-mode=\"bt-lr\"", " style:writing-mode=\"sideways-lr\""), _ => ("", "") };
                // one full color is all PowerPoint takes for a cell: what one sees of a veil, a gradient or a pattern from afar
                var back = OnPaper(its.Fill is NoFill ? look.Background : its.Fill, paper) is { } color ? OdfUnits.Color(color) : "transparent";
                var style = _auto.Style("table-cell", "ce", $"<style:table-cell-properties fo:background-color=\"{back}\" style:vertical-align=\"{anchor}\"{way}{padding}{borders}/>{(fill + new OdfInk.Look($" draw:textarea-vertical-align=\"{anchor}\"{padding}", "")).Xml()}<style:paragraph-properties{borders}{sideways}/>");
                sb.Append($"<table:table-cell table:style-name=\"{style}\"{(across > 1 ? $" table:number-columns-spanned=\"{across}\"" : "")}{(down > 1 ? $" table:number-rows-spanned=\"{down}\"" : "")}>{Text(cell.Text, its.Styles, _ => PlainLook, at.Part)}</table:table-cell>");
            }
            sb.Append("</table:table-row>");
        }
        return Frame(t, at, box, FrameStyle(t, at, new OdfInk.Look(" draw:fill=\"none\" draw:stroke=\"none\"", "")), sb.Append("</table:table>").ToString());
    }

    // ───────────── equations ─────────────

    private static List<XElem> Parts(EquationObject e) => e.Math is not { } m ? [] : m.Name == "m:oMath" ? [m] : [.. m.ChildrenNamed("m:oMath")];

    /// <summary>The equation of a text that holds nothing else; null for any other text.</summary>
    private static EquationObject? Alone(TextBody body) => body.Paragraphs is [{ Objects: [{ Object: EquationObject e }] } p] && p.Text.Trim(TextParagraph.Object, ' ').Length == 0 && Parts(e).Count == 1 ? e : null;

    private static double SizeOf(EquationObject e) => e.Element.Descendants().Select(static d => d.Name == "a:rPr" ? d.Double("sz") : null).FirstOrDefault(static s => s is not null) / 100 ?? 18;

    private string Object(XElem omath, bool display)
    {
        var folder = _to.NewObject(OdfPackageWriter.FormulaType);
        _to.Add(folder + "content.xml", Encoding.UTF8.GetBytes("<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n" + OdfMath.ToMathMl(omath, display)), "text/xml");
        return $"<draw:object{Href("./" + folder.TrimEnd('/'))}/>";
    }

    private string Formula(AutoShape s, EquationObject e, TextBody body, Place at)
    {
        var omath = Parts(e)[0];
        var size = SizeOf(e);
        var (w, above, below) = OdfMath.Measure(omath);
        var box = at.Map(at.Look.BoxOf(s));
        long width = Units.PtToEmu(Math.Max(4, w * size)), height = Units.PtToEmu(Math.Max(4, (above + below) * size));
        var look = at.Look.BodyOf(s);
        var align = at.Look.StylesOf(s).Of(body.Paragraphs[0]).Align;
        // an equation on a line of its own stands in the middle unless it says otherwise
        var how = e.Display ? e.Math!.Path("m:oMathParaPr", "m:jc")?["m:val"] switch { "left" => TextAlign.Left, "right" => TextAlign.Right, _ => TextAlign.Center } : align;
        var x = how == TextAlign.Left ? box.X + Units.PtToEmu(look.Left) : how == TextAlign.Right ? box.Right - Units.PtToEmu(look.Right) - width : box.X + (box.Width - width) / 2;
        var y = look.Anchor == "ctr" ? box.Y + (box.Height - height) / 2 : look.Anchor == "b" ? box.Bottom - Units.PtToEmu(look.Bottom) - height : box.Y + Units.PtToEmu(look.Top);
        return Frame(s, at, new OdfBox(x, y, width, height), GraphicStyle(new OdfInk.Look(" draw:fill=\"none\" draw:stroke=\"none\"", "")), Object(omath, true));
    }

    /// <summary>An equation in the line of a text, as PowerPoint writes it.</summary>
    private string? InLine(EquationObject e)
    {
        var parts = Parts(e);
        if (parts.Count == 0) return null;
        var size = SizeOf(e);
        var style = _auto.Style("graphic", "gr", "<style:graphic-properties draw:fill=\"none\" draw:stroke=\"none\" style:vertical-pos=\"middle\" style:vertical-rel=\"text\"/>", " style:parent-style-name=\"standard\"");
        return string.Concat(parts.Select(p =>
        {
            var (w, above, below) = OdfMath.Measure(p);
            return $"<draw:frame draw:style-name=\"{style}\" text:anchor-type=\"as-char\" svg:width=\"{OdfUnits.EmuToCm(Units.PtToEmu(Math.Max(4, w * size)))}\" svg:height=\"{OdfUnits.EmuToCm(Units.PtToEmu(Math.Max(4, (above + below) * size)))}\">{Object(p, e.Display)}</draw:frame>";
        }));
    }
}
