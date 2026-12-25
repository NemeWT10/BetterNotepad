using System.Text;

namespace SlidesCorpus.Xml;

/// <summary>What one shape looks like; anything left out comes from the style block (or, without one, is absent).</summary>
public sealed record Look
{
    /// <summary>Ready a:…Fill element; null = from the style.</summary>
    public string? Fill { get; init; }

    /// <summary>Ready a:ln element; null = from the style.</summary>
    public string? Line { get; init; }

    public string Effects { get; init; } = "";

    public double Rot { get; init; }

    public bool FlipH { get; init; }

    public bool FlipV { get; init; }

    public string Adj { get; init; } = "";

    /// <summary>The style block; null = the ordinary one, "" = none.</summary>
    public string? Style { get; init; }

    /// <summary>Attributes and children of a:bodyPr: "wrap=\"square\" anchor=\"t\"" and "&lt;a:spAutoFit/&gt;".</summary>
    public string BodyAttrs { get; init; } = "rtlCol=\"0\" anchor=\"ctr\"";

    public string BodyInner { get; init; } = "";

    public string ListStyle { get; init; } = "<a:lstStyle/>";

    public string? Name { get; init; }

    public string? Alt { get; init; }

    /// <summary>Own geometry (a:custGeom) in place of the preset.</summary>
    public string? Geometry { get; init; }

    /// <summary>a:hlinkClick of the shape itself.</summary>
    public string Click { get; init; } = "";

    /// <summary>Extra children of p:spPr after the effects (scene3d, sp3d).</summary>
    public string Tail3D { get; init; } = "";
}

/// <summary>Collects the shapes of a slide, layout or master, gives out ids and links. Measures are points.</summary>
public class ShapeTree(Deck deck, Links links)
{
    protected StringBuilder Xml = new();
    private int _nextId = 2;

    public Deck Deck { get; } = deck;

    public Links Links { get; } = links;

    /// <summary>Ids of all shapes in drawing order, for animations.</summary>
    public int LastId => _nextId - 1;

    /// <summary>The creation id of each shape, which threaded comments point at.</summary>
    public Dictionary<int, string> Guids { get; } = [];

    public string Content => Xml.ToString();

    protected bool Polish => Deck.Lang.StartsWith("pl", StringComparison.Ordinal);

    protected string Named(string pl, string en) => Polish ? pl : en;

    public string CNvPr(int id, string name, string? alt = null, string click = "", string ext = "")
    {
        var guid = Guids[id] = Deck.NewGuid();
        var inner = click + $"<a:extLst><a:ext uri=\"{{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}}\"><a16:creationId xmlns:a16=\"http://schemas.microsoft.com/office/drawing/2014/main\" id=\"{guid}\"/></a:ext>{ext}</a:extLst>";
        if (Deck.Legacy) inner = click;
        return $"<p:cNvPr id=\"{id}\" name=\"{Xt.Esc(name)}\"{(alt is null ? "" : $" descr=\"{Xt.Esc(alt)}\"")}{(inner.Length == 0 ? "/>" : $">{inner}</p:cNvPr>")}";
    }

    /// <summary>Adds an element that needs an id.</summary>
    public int Add(Func<int, string> make)
    {
        var id = _nextId++;
        Xml.Append(make(id));
        return id;
    }

    public int NewId() => _nextId++;

    public void Raw(string xml) => Xml.Append(xml);

    public int Shape(string preset, double x, double y, double w, double h, string text = "", Look? look = null)
    {
        look ??= new Look();
        return Add(id => ShapeXml(id, preset, x, y, w, h, text, look, false));
    }

    public string ShapeXml(int id, string preset, double x, double y, double w, double h, string text, Look look, bool box)
    {
        var name = look.Name ?? (box ? Named("pole tekstowe", "TextBox") : NameOf(preset)) + " " + (id - 1);
        var geometry = look.Geometry ?? Dml.Prst(preset, look.Adj);
        var style = box ? look.Style ?? "" : look.Style ?? Dml.Style();
        var body = text.Length == 0 ? Txt.P("", attrs: box ? "" : "algn=\"ctr\"") : text;
        return $"<p:sp><p:nvSpPr>{CNvPr(id, name, look.Alt, look.Click)}{(box ? "<p:cNvSpPr txBox=\"1\"/>" : "<p:cNvSpPr/>")}<p:nvPr/></p:nvSpPr><p:spPr>{Xt.Xfrm(x, y, w, h, look.Rot, look.FlipH, look.FlipV)}{geometry}{look.Fill ?? (box ? Dml.NoFill : "")}{look.Line}{look.Effects}{look.Tail3D}</p:spPr>{style}"
            + $"<p:txBody><a:bodyPr {look.BodyAttrs}{(look.BodyInner.Length == 0 ? "/>" : $">{look.BodyInner}</a:bodyPr>")}{look.ListStyle}{body}</p:txBody></p:sp>";
    }

    public int TextBox(double x, double y, double w, double h, string text, Look? look = null) =>
        Add(id => ShapeXml(id, "rect", x, y, w, h, text, look ?? new Look { BodyAttrs = "wrap=\"square\" rtlCol=\"0\"", BodyInner = "<a:spAutoFit/>" }, true));

    private string NameOf(string preset) => preset switch
    {
        "rect" => Named("Prostokąt", "Rectangle"), "roundRect" => Named("Prostokąt: zaokrąglone rogi", "Rectangle: Rounded Corners"), "ellipse" => Named("Owal", "Oval"),
        "triangle" => Named("Trójkąt równoramienny", "Isosceles Triangle"), "rightArrow" => Named("Strzałka: w prawo", "Arrow: Right"), "chevron" => Named("Strzałka: pagon", "Arrow: Chevron"),
        _ => preset,
    };

    /// <summary>A line or connector from one point to another. <paramref name="from"/> and <paramref name="to"/> glue it: (shape id, connection site).</summary>
    public int Connector(double x1, double y1, double x2, double y2, string? line = null, string preset = "line", (int Id, int Site)? from = null, (int Id, int Site)? to = null, string adj = "", double rot = 0, bool? flipH = null, bool? flipV = null, string? style = null)
    {
        double x = Math.Min(x1, x2), y = Math.Min(y1, y2), w = Math.Abs(x2 - x1), h = Math.Abs(y2 - y1);
        return Add(id =>
        {
            var glue = (from is { } f ? $"<a:stCxn id=\"{f.Id}\" idx=\"{f.Site}\"/>" : "") + (to is { } t ? $"<a:endCxn id=\"{t.Id}\" idx=\"{t.Site}\"/>" : "");
            return $"<p:cxnSp><p:nvCxnSpPr>{CNvPr(id, Named("Łącznik ", "Connector ") + (id - 1))}<p:cNvCxnSpPr{(glue.Length == 0 ? "/>" : $">{glue}</p:cNvCxnSpPr>")}<p:nvPr/></p:nvCxnSpPr><p:spPr>{Xt.Xfrm(x, y, w, h, rot, flipH ?? x2 < x1, flipV ?? y2 < y1)}{Dml.Prst(preset, adj)}{line}</p:spPr>{style ?? Dml.Style(line: true)}</p:cxnSp>";
        });
    }

    /// <summary>A picture; <paramref name="crop"/> as attributes of a:srcRect ("l=\"10000\""), <paramref name="blip"/> children of a:blip.</summary>
    public int Picture(byte[] data, string extension, double x, double y, double w, double h, string? alt = null, string crop = "", string geometry = "rect", string adj = "", string blip = "", string line = "", string effects = "", double rot = 0, bool flipH = false, bool flipV = false, byte[]? svg = null, string? name = null, string fill = "")
    {
        var rid = Links.Add("image", Deck.Parts.Media(data, extension));
        if (svg is not null) blip += $"<a:extLst><a:ext uri=\"{{96DAC541-7B7A-43D3-8B79-37D633B846F1}}\"><asvg:svgBlip xmlns:asvg=\"http://schemas.microsoft.com/office/drawing/2016/SVG/main\" r:embed=\"{Links.Add("image", Deck.Parts.Media(svg, "svg"))}\"/></a:ext></a:extLst>";
        return Add(id => $"<p:pic><p:nvPicPr>{CNvPr(id, name ?? Named("Obraz ", "Picture ") + (id - 1), alt)}<p:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>{BlipFill(rid, blip, crop)}<p:spPr>{Xt.Xfrm(x, y, w, h, rot, flipH, flipV)}{Dml.Prst(geometry, adj)}{fill}{line}{effects}</p:spPr></p:pic>");
    }

    /// <summary>A sound or film with its still picture; it is embedded, and linked a second time the way older versions want it.</summary>
    public int Clip(byte[] data, string extension, byte[] poster, double x, double y, double w, double h, string name)
    {
        var video = extension == "mp4";
        var part = Deck.Parts.Media(data, extension, "media");
        string embed = Links.Add("http://schemas.microsoft.com/office/2007/relationships/media", part), link = Links.Add(video ? "video" : "audio", part), still = Links.Add("image", Deck.Parts.Media(poster, "png"));
        return Add(id => $"<p:pic><p:nvPicPr>{CNvPr(id, name, null, "<a:hlinkClick r:id=\"\" action=\"ppaction://media\"/>")}<p:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></p:cNvPicPr><p:nvPr><a:{(video ? "videoFile" : "audioFile")} r:link=\"{link}\"/><p:extLst><p:ext uri=\"{{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}}\"><p14:media xmlns:p14=\"{Ns.P14}\" r:embed=\"{embed}\"/></p:ext></p:extLst></p:nvPr></p:nvPicPr>{BlipFill(still, "", "")}<p:spPr>{Xt.Xfrm(x, y, w, h)}{Dml.Prst("rect")}</p:spPr></p:pic>");
    }

    public static string BlipFill(string rid, string blip, string crop) =>
        $"<p:blipFill><a:blip r:embed=\"{rid}\"{(blip.Length == 0 ? "/>" : $">{blip}</a:blip>")}{(crop.Length == 0 ? "" : $"<a:srcRect {crop}/>")}<a:stretch><a:fillRect/></a:stretch></p:blipFill>";

    /// <summary>
    /// A group: <paramref name="fill"/> adds its members. Their coordinates are those of the child space, which is the group's own box unless
    /// given, so moving, scaling and turning a group leaves the members as they were.
    /// </summary>
    public int Group(double x, double y, double w, double h, Action fill, (double X, double Y, double W, double H)? child = null, double rot = 0, bool flipH = false, bool flipV = false, string props = "", string? name = null)
    {
        var id = _nextId++;
        var outer = Xml;
        Xml = new StringBuilder();
        fill();
        var inner = Xml;
        Xml = outer;
        var c = child ?? (x, y, w, h);
        Xml.Append($"<p:grpSp><p:nvGrpSpPr>{CNvPr(id, name ?? Named("Grupa ", "Group ") + (id - 1))}<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>")
            .Append(Xt.Xfrm(x, y, w, h, rot, flipH, flipV, child: $"<a:chOff x=\"{Xt.Emu(c.X)}\" y=\"{Xt.Emu(c.Y)}\"/><a:chExt cx=\"{Xt.Emu(c.W)}\" cy=\"{Xt.Emu(c.H)}\"/>")).Append(props).Append("</p:grpSpPr>").Append(inner).Append("</p:grpSp>");
        return id;
    }

    /// <summary>A frame holding a table, chart or diagram.</summary>
    public int Frame(string kind, double x, double y, double w, double h, string uri, string content, string locks = "<a:graphicFrameLocks noGrp=\"1\"/>", string nvPr = "<p:nvPr/>", string? alt = null) => Add(id =>
        $"<p:graphicFrame><p:nvGraphicFramePr>{CNvPr(id, $"{kind} {id - 1}", alt)}<p:cNvGraphicFramePr>{locks}</p:cNvGraphicFramePr>{nvPr}</p:nvGraphicFramePr>{Xt.Xfrm(x, y, w, h, tag: "p:xfrm")}<a:graphic><a:graphicData uri=\"{uri}\">{content}</a:graphicData></a:graphic></p:graphicFrame>");

    public int Table(double x, double y, TableSpec table, string nvPr = "<p:nvPr/>") =>
        Frame(Named("Tabela", "Table"), x, y, table.Width, table.Height, "http://schemas.openxmlformats.org/drawingml/2006/table", table.ToXml(Deck), nvPr: nvPr);

    public int Chart(double x, double y, double w, double h, ChartSpec chart, string nvPr = "<p:nvPr/>", string? alt = null)
    {
        var rid = Links.Add("chart", Deck.AddChart(chart));
        return Frame(Named("Wykres", "Chart"), x, y, w, h, "http://schemas.openxmlformats.org/drawingml/2006/chart", $"<c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" r:id=\"{rid}\"/>", "<a:graphicFrameLocks/>".Replace("/>", nvPr.Contains("<p:ph", StringComparison.Ordinal) ? " noGrp=\"1\"/>" : "/>"), nvPr, alt);
    }

    public int SmartArt(double x, double y, double w, double h, SmartArtSpec art, string nvPr = "<p:nvPr/>")
    {
        var (dm, lo, qs, cs) = Deck.AddSmartArt(this, art, w, h);
        return Frame("Diagram", x, y, w, h, "http://schemas.openxmlformats.org/drawingml/2006/diagram", $"<dgm:relIds xmlns:dgm=\"http://schemas.openxmlformats.org/drawingml/2006/diagram\" r:dm=\"{dm}\" r:lo=\"{lo}\" r:qs=\"{qs}\" r:cs=\"{cs}\"/>", "<a:graphicFrameLocks/>".Replace("/>", nvPr.Contains("<p:ph", StringComparison.Ordinal) ? " noGrp=\"1\"/>" : "/>"), nvPr);
    }

    /// <summary>A shape holding an equation, with a picture for programs that do not know equations.</summary>
    public int Equation(double x, double y, double w, double h, string omml, double size = 24, string before = "", string after = "", string? plain = null, string align = "center")
    {
        var id = _nextId++;
        var name = Named("pole tekstowe ", "TextBox ") + (id - 1);
        var nv = CNvPr(id, name);
        var picture = Links.Add("image", Deck.Parts.Media(Art.FormulaPicture(plain ?? "∫ f(x) dx", w, h, size), "png"));
        var math = $"<a14:m><m:oMathPara xmlns:m=\"{Omml.Ns}\"><m:oMathParaPr><m:jc m:val=\"{(align == "center" ? "centerGroup" : align)}\"/></m:oMathParaPr><m:oMath xmlns:m=\"{Omml.Ns}\">{omml.Replace("@SZ@", ((int)(size * 100)).ToString())}</m:oMath></m:oMathPara></a14:m>";
        Xml.Append($"<mc:AlternateContent xmlns:mc=\"{Ns.Mc}\"><mc:Choice xmlns:a14=\"http://schemas.microsoft.com/office/drawing/2010/main\" Requires=\"a14\">")
            .Append($"<p:sp><p:nvSpPr>{nv}<p:cNvSpPr txBox=\"1\"/><p:nvPr/></p:nvSpPr><p:spPr>{Xt.Xfrm(x, y, w, h)}{Dml.Prst("rect")}<a:noFill/></p:spPr><p:txBody><a:bodyPr wrap=\"square\" rtlCol=\"0\"><a:spAutoFit/></a:bodyPr><a:lstStyle/>{before}<a:p>{math}<a:endParaRPr lang=\"{Txt.Lang}\" sz=\"{(int)(size * 100)}\" dirty=\"0\"/></a:p>{after}</p:txBody></p:sp>")
            .Append("</mc:Choice><mc:Fallback>")
            .Append($"<p:sp><p:nvSpPr>{nv}<p:cNvSpPr txBox=\"1\"><a:spLocks noRot=\"1\" noChangeAspect=\"1\" noMove=\"1\" noResize=\"1\" noEditPoints=\"1\" noAdjustHandles=\"1\" noChangeArrowheads=\"1\" noChangeShapeType=\"1\" noTextEdit=\"1\"/></p:cNvSpPr><p:nvPr/></p:nvSpPr><p:spPr>{Xt.Xfrm(x, y, w, h)}{Dml.Prst("rect")}<a:blipFill><a:blip r:embed=\"{picture}\"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang=\"{Txt.Lang}\"/><a:t> </a:t></a:r></a:p></p:txBody></p:sp>")
            .Append("</mc:Fallback></mc:AlternateContent>");
        return id;
    }

    public string LinkTo(string address) => Links.Add("hyperlink", address, external: true);
}
