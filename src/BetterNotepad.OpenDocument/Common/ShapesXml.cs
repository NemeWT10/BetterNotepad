using System.Globalization;
using System.Text;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.OpenDocument.Common;

/// <summary>Which of the three programs a shape is written for: the elements around DrawingML have other names in each.</summary>
public enum OdfDialect : byte
{
    /// <summary>p:sp, p:pic, p:grpSp… on a slide.</summary>
    Slide,
    /// <summary>xdr:sp… in the drawing of a sheet.</summary>
    Sheet,
    /// <summary>wps:wsp, pic:pic, wpg:wgp in a w:drawing.</summary>
    Word,
}

/// <summary>
/// Writes shapes that were read as elements of an Office package. Text, links, placeholders and embedded things come from the caller: they
/// differ between texts, sheets and slides.
/// </summary>
/// <param name="part">The part the elements go into: pictures are linked from there.</param>
public sealed class OdfShapeXml(OdfDialect dialect, string part, OdfPictures pictures)
{
    private const string Wps = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape", Wpg = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup";

    /// <summary>The text of a shape: a:lstStyle and a:p elements, or w:p elements for Word; null = no text at all.</summary>
    public Func<OdfShape, string?>? Text { get; set; }

    /// <summary>The a:graphic of a table, chart or other object; null = its picture is shown.</summary>
    public Func<OdfShape, string?>? Graphic { get; set; }

    /// <summary>The whole element for something only the caller knows (a film, the picture of a slide); null = the usual one, "" = left out.</summary>
    public Func<OdfShape, string?>? Whole { get; set; }

    /// <summary>Inside of p:nvPr: the placeholder.</summary>
    public Func<OdfShape, string>? Application { get; set; }

    /// <summary>Inside of the names (p:cNvPr): a:hlinkClick.</summary>
    public Func<OdfShape, string>? Click { get; set; }

    /// <summary>What a shape without a name is called.</summary>
    public Func<OdfShape, string>? NameOf { get; set; }

    private readonly Dictionary<string, OdfShape> _byId = new(StringComparer.Ordinal);
    private string _p = dialect switch { OdfDialect.Slide => "p", OdfDialect.Sheet => "xdr", _ => "wps" };

    /// <summary>Gives every shape its number, beginning with <paramref name="next"/>; needed before the first is written, because connectors name others. Returns the next free one.</summary>
    public int Number(IEnumerable<OdfShape> shapes, int next)
    {
        foreach (var s in shapes.SelectMany(s => s.All()))
        {
            s.Number = next++;
            if (s.Id is not null) _byId.TryAdd(s.Id, s);
        }
        return next;
    }

    public string Write(IEnumerable<OdfShape> shapes) => string.Concat(shapes.Select(s => Write(s)));

    public string Write(OdfShape s, bool inGroup = false)
    {
        if (Whole?.Invoke(s) is { } whole) return whole;
        switch (s.Kind)
        {
            case OdfShapeKind.Group: return Group(s, inGroup);
            case OdfShapeKind.Table or OdfShapeKind.Object or OdfShapeKind.Media or OdfShapeKind.Picture:
                if (s.Kind != OdfShapeKind.Picture && Graphic?.Invoke(s) is { } graphic) return Frame(s, graphic);
                return s.Picture is null && s.Svg is null ? "" : Picture(s);
            case OdfShapeKind.Line when dialect != OdfDialect.Word: return Connector(s);
            case OdfShapeKind.Thumbnail or OdfShapeKind.Control: return "";
            default: return Shape(s, inGroup);
        }
    }

    /// <summary>An a:graphic with the shape for a w:drawing.</summary>
    public string WordGraphic(OdfShape s) => Write(s) is not { Length: > 0 } inside ? "" : inside.StartsWith("<a:graphic", StringComparison.Ordinal) ? inside
        : $"<a:graphic xmlns:a=\"{Namespaces.A}\"><a:graphicData uri=\"{(inside.StartsWith("<pic:", StringComparison.Ordinal) ? Namespaces.Pic : inside.StartsWith("<wpg:", StringComparison.Ordinal) ? Wpg : Wps)}\">{inside}</a:graphicData></a:graphic>";

    // ───────────── parts of elements ─────────────

    /// <summary>p:cNvPr with name, alternative text and link.</summary>
    public string Names(OdfShape s, string? prefix = null)
    {
        var name = s.Name.Length > 0 ? s.Name : NameOf?.Invoke(s) ?? $"{Usual(s.Kind)} {(s.Number - 1).ToString(CultureInfo.InvariantCulture)}";
        var click = Click?.Invoke(s) ?? "";
        return $"<{prefix ?? _p}:cNvPr id=\"{s.Number.ToString(CultureInfo.InvariantCulture)}\" name=\"{XmlText.Attr(name)}\"{(s.Description.Length > 0 ? $" descr=\"{XmlText.Attr(s.Description)}\"" : "")}{(s.Title.Length > 0 ? $" title=\"{XmlText.Attr(s.Title)}\"" : "")}"
            + (click.Length == 0 ? "/>" : $">{click}</{prefix ?? _p}:cNvPr>");
    }

    private static string Usual(OdfShapeKind kind) => kind switch
    {
        OdfShapeKind.TextBox => "TextBox", OdfShapeKind.Line => "Connector", OdfShapeKind.Picture => "Picture", OdfShapeKind.Group => "Group", OdfShapeKind.Table => "Table", OdfShapeKind.Object => "Object", OdfShapeKind.Media => "Media", _ => "Shape",
    };

    private string Nv(OdfShape s, string element, string own) => dialect == OdfDialect.Slide ? $"<p:{element}>{Names(s)}{own}{App(s)}</p:{element}>" : $"<{_p}:{element}>{Names(s)}{own}</{_p}:{element}>";

    private string App(OdfShape s) => Application?.Invoke(s) is { Length: > 0 } a ? $"<p:nvPr>{a}</p:nvPr>" : "<p:nvPr/>";

    /// <summary>Inside of p:spPr: place, outline, fill, line, effects.</summary>
    public static string Properties(OdfShape s) => s.Box.Xml() + s.Geometry + s.Fill + s.Line + s.Effects;

    private string Shape(OdfShape s, bool inGroup)
    {
        var text = s.Text is null && s.Kind != OdfShapeKind.TextBox ? null : Text?.Invoke(s);
        var box = s.Kind == OdfShapeKind.TextBox ? " txBox=\"1\"" : "";
        if (dialect == OdfDialect.Word)
            return $"<wps:wsp xmlns:wps=\"{Wps}\">{(inGroup ? Names(s) : "")}<wps:cNvSpPr{box}/><wps:spPr>{Properties(s)}</wps:spPr>{(text is null ? "" : $"<wps:txbx><w:txbxContent xmlns:w=\"{Namespaces.W}\">{text}</w:txbxContent></wps:txbx>")}{Wide(s.Body, "a:bodyPr", "wps:bodyPr")}</wps:wsp>";
        var body = text is null ? dialect == OdfDialect.Slide ? "" : $"<xdr:txBody>{s.Body}<a:lstStyle/><a:p><a:endParaRPr/></a:p></xdr:txBody>" : $"<{_p}:txBody>{s.Body}{text}</{_p}:txBody>";
        return $"<{_p}:sp{(dialect == OdfDialect.Sheet ? " macro=\"\" textlink=\"\"" : "")}>{Nv(s, "nvSpPr", $"<{_p}:cNvSpPr{box}/>")}<{_p}:spPr>{Properties(s)}</{_p}:spPr>{body}</{_p}:sp>";
    }

    private static string Wide(string xml, string from, string to) => xml.Replace("<" + from, "<" + to, StringComparison.Ordinal).Replace("</" + from, "</" + to, StringComparison.Ordinal);

    private string Connector(OdfShape s)
    {
        string Hang(string element, (string Id, int Glue)? end) => end is { } e && _byId.TryGetValue(e.Id, out var to) && OdfShapes.SiteOf(to, e.Glue) is { } site
            ? $"<a:{element} id=\"{to.Number.ToString(CultureInfo.InvariantCulture)}\" idx=\"{site.ToString(CultureInfo.InvariantCulture)}\"/>" : "";
        var ends = Hang("stCxn", s.Start) + Hang("endCxn", s.End);
        var own = ends.Length == 0 ? $"<{_p}:cNvCxnSpPr/>" : $"<{_p}:cNvCxnSpPr>{ends}</{_p}:cNvCxnSpPr>";
        return $"<{_p}:cxnSp{(dialect == OdfDialect.Sheet ? " macro=\"\"" : "")}>{Nv(s, "nvCxnSpPr", own)}<{_p}:spPr>{s.Box.Xml()}{s.Geometry}{s.Line}{s.Effects}</{_p}:spPr></{_p}:cxnSp>";
    }

    /// <summary>a:blip with the bitmap and the drawing it was made of, cut and stretched.</summary>
    public string BlipFill(OdfShape s, string prefix)
    {
        var shown = s.Picture ?? s.Svg!;
        var more = s.Svg is { } svg ? $"<a:extLst><a:ext uri=\"{{96DAC541-7B7A-43D3-8B79-37D633B846F1}}\"><asvg:svgBlip xmlns:asvg=\"http://schemas.microsoft.com/office/drawing/2016/SVG/main\" r:embed=\"{pictures.Link(part, svg)}\"/></a:ext></a:extLst>" : "";
        return $"<{prefix}:blipFill><a:blip xmlns:r=\"{Namespaces.R}\" r:embed=\"{pictures.Link(part, shown)}\"{(s.Recolor.Length + more.Length == 0 ? "/>" : $">{s.Recolor}{more}</a:blip>")}{s.Crop}<a:stretch><a:fillRect/></a:stretch></{prefix}:blipFill>";
    }

    /// <summary>The picture of a frame, whatever else it may hold.</summary>
    public string Picture(OdfShape s)
    {
        var look = $"{s.Box.Xml()}{s.Geometry}{s.Fill}{s.Line}{s.Effects}";
        if (dialect == OdfDialect.Word) return $"<pic:pic xmlns:pic=\"{Namespaces.Pic}\"><pic:nvPicPr>{Names(s, "pic")}<pic:cNvPicPr/></pic:nvPicPr>{BlipFill(s, "pic")}<pic:spPr>{look}</pic:spPr></pic:pic>";
        return $"<{_p}:pic{(dialect == OdfDialect.Sheet ? " macro=\"\"" : "")}>{Nv(s, "nvPicPr", $"<{_p}:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></{_p}:cNvPicPr>")}{BlipFill(s, _p)}<{_p}:spPr>{look}</{_p}:spPr></{_p}:pic>";
    }

    /// <summary>A frame with a table, chart…; for Word the bare a:graphic, which goes into the w:drawing.</summary>
    public string Frame(OdfShape s, string graphic)
    {
        if (dialect == OdfDialect.Word) return graphic;
        return $"<{_p}:graphicFrame{(dialect == OdfDialect.Sheet ? " macro=\"\"" : "")}>{Nv(s, "nvGraphicFramePr", $"<{_p}:cNvGraphicFramePr/>")}{(s.Box with { Rotation = 0, FlipH = false, FlipV = false }).Xml(_p + ":xfrm")}{graphic}</{_p}:graphicFrame>";
    }

    private string Group(OdfShape s, bool inGroup)
    {
        var inside = string.Concat(s.Children.Select(c => Write(c, true)));
        if (inside.Length == 0) return "";
        var b = s.Box;
        var place = b.Xml(inside: string.Create(CultureInfo.InvariantCulture, $"<a:chOff x=\"{b.X}\" y=\"{b.Y}\"/><a:chExt cx=\"{b.Width}\" cy=\"{b.Height}\"/>"));
        if (dialect != OdfDialect.Word) return $"<{_p}:grpSp>{Nv(s, "nvGrpSpPr", $"<{_p}:cNvGrpSpPr/>")}<{_p}:grpSpPr>{place}</{_p}:grpSpPr>{inside}</{_p}:grpSp>";
        var element = inGroup ? "wpg:grpSp" : "wpg:wgp";
        return $"<{element} xmlns:wpg=\"{Wpg}\">{(inGroup ? Names(s, "wpg") : "")}<wpg:cNvGrpSpPr/><wpg:grpSpPr>{place}</wpg:grpSpPr>{inside}</{element}>";
    }
}
