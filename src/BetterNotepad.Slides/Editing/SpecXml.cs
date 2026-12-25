using System.Globalization;
using System.Text;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Editing;

/// <summary>Writes fills, lines and effects as DrawingML. <paramref name="addImage"/> stores a picture and gives its relationship id in the part being changed.</summary>
internal sealed class SpecXml(Func<ImageData, string> addImage)
{
    public static string Emu(double points) => Units.PtToEmu(points).ToString(CultureInfo.InvariantCulture);

    public static string Share(double v) => ((long)Math.Round(v * 100000)).ToString(CultureInfo.InvariantCulture);

    public static string Angle(double degrees) => (((long)Math.Round(((degrees % 360) + 360) % 360 * 60000)) % 21600000).ToString(CultureInfo.InvariantCulture);

    /// <summary>a:schemeClr or a:srgbClr.</summary>
    public static string Color(ObjectColor c, double transparency = 0)
    {
        var alpha = transparency > 0 ? $"<a:alpha val=\"{Share(1 - transparency)}\"/>" : "";
        if (c.Slot is not { } slot)
        {
            var hex = (c.Color ?? Rgba.Black).Hex;
            return alpha.Length == 0 ? $"<a:srgbClr val=\"{hex}\"/>" : $"<a:srgbClr val=\"{hex}\">{alpha}</a:srgbClr>";
        }
        // slides name ground and text by their use
        slot = slot switch { "lt1" => "bg1", "dk1" => "tx1", "lt2" => "bg2", "dk2" => "tx2", _ => slot };
        var change = c.Tint > 0 ? $"<a:lumMod val=\"{Share(1 - c.Tint)}\"/><a:lumOff val=\"{Share(c.Tint)}\"/>" : c.Tint < 0 ? $"<a:lumMod val=\"{Share(1 + c.Tint)}\"/>" : "";
        return change.Length + alpha.Length == 0 ? $"<a:schemeClr val=\"{slot}\"/>" : $"<a:schemeClr val=\"{slot}\">{change}{alpha}</a:schemeClr>";
    }

    public string Fill(FillSpec fill, string blipFill = "a:blipFill")
    {
        switch (fill)
        {
            case SolidFillSpec s: return s.Color.Color is null && s.Color.Slot is null ? "<a:noFill/>" : $"<a:solidFill>{Color(s.Color, s.Transparency)}</a:solidFill>";
            case GradientFillSpec g:
                return "<a:gradFill flip=\"none\" rotWithShape=\"1\"><a:gsLst>" + string.Concat(g.Stops.OrderBy(static s => s.Position).Select(static s => $"<a:gs pos=\"{Share(s.Position)}\">{Color(s.Color, s.Transparency)}</a:gs>")) + "</a:gsLst>"
                    + (g.Path is { } path ? $"<a:path path=\"{path}\"><a:fillToRect l=\"50000\" t=\"50000\" r=\"50000\" b=\"50000\"/></a:path><a:tileRect/>" : $"<a:lin ang=\"{Angle(g.Angle)}\" scaled=\"1\"/><a:tileRect/>") + "</a:gradFill>";
            case PatternFillSpec p: return $"<a:pattFill prst=\"{XmlText.Attr(p.Name)}\"><a:fgClr>{Color(p.Foreground)}</a:fgClr><a:bgClr>{Color(p.Background)}</a:bgClr></a:pattFill>";
            case PictureFillSpec p:
                var alpha = p.Transparency > 0 ? $"<a:alphaModFix amt=\"{Share(1 - p.Transparency)}\"/>" : "";
                return $"<{blipFill} dpi=\"0\" rotWithShape=\"1\"><a:blip r:embed=\"{XmlText.Attr(addImage(p.Image))}\">{alpha}</a:blip><a:srcRect/>{(p.Tiled ? "<a:tile tx=\"0\" ty=\"0\" sx=\"100000\" sy=\"100000\" flip=\"none\" algn=\"tl\"/>" : "<a:stretch><a:fillRect/></a:stretch>")}</{blipFill}>";
            default: return "<a:noFill/>";
        }
    }

    /// <summary>A line made of the old one and what is new; everything else about it stays.</summary>
    /// <param name="old">The element there is now, in its fragment; null = none.</param>
    /// <param name="styled">The line shows without a fill of its own (its style gives one).</param>
    public string Line(LineSpec spec, Fragment? old, bool styled, string name = "a:ln")
    {
        var of = old ?? Fragment.Parse($"<{name}/>");
        var e = of.Element;
        var edit = new XmlEdit(of);
        if (spec.Width is { } w) edit.SetAttribute(e, "w", Emu(w));
        if (spec.Compound is { } c) edit.SetAttribute(e, "cmpd", c);
        var fill = spec.Fill is { } f ? Fill(f) : null;
        var had = e.Children.FirstOrDefault(static x => Orders.Fills.Contains(x.Name));
        // a width or dash alone would show nothing on a shape without a line
        if (fill is null && (had is null && !styled || had?.Name == "a:noFill") && (spec.Width is > 0 || spec.Dash is not null)) fill = "<a:solidFill><a:schemeClr val=\"tx1\"/></a:solidFill>";
        if (fill is not null) edit.SetOne(e, Orders.Fills, fill, Orders.Line);
        if (spec.Dash is { } dash) edit.SetOne(e, Orders.Dashes, $"<a:prstDash val=\"{XmlText.Attr(dash)}\"/>", Orders.Line);
        if (spec.Start is { } start) edit.Set(e, "a:headEnd", Arrow("a:headEnd", start), Orders.Line);
        if (spec.End is { } end) edit.Set(e, "a:tailEnd", Arrow("a:tailEnd", end), Orders.Line);
        return edit.Apply();

        static string Arrow(string name, ArrowHead a) => a.Kind == ArrowKind.None ? $"<{name} type=\"none\"/>"
            : $"<{name} type=\"{a.Kind switch { ArrowKind.Triangle => "triangle", ArrowKind.Stealth => "stealth", ArrowKind.Diamond => "diamond", ArrowKind.Oval => "oval", _ => "arrow" }}\"{Size("w", a.Width)}{Size("len", a.Length)}/>";

        static string Size(string name, int v) => v switch { 0 => $" {name}=\"sm\"", 2 => $" {name}=\"lg\"", _ => "" };
    }

    private static readonly string[] EffectOrder = ["a:blur", "a:fillOverlay", "a:glow", "a:innerShdw", "a:outerShdw", "a:prstShdw", "a:reflection", "a:softEdge"];

    /// <summary>An a:effectLst made of the present one and what is new.</summary>
    public static string Effects(EffectSpec spec, Fragment? old)
    {
        var of = old ?? Fragment.Parse("<a:effectLst/>");
        var e = of.Element;
        var edit = new XmlEdit(of);
        if (spec.Shadow is { } s)
            edit.SetOne(e, ["a:innerShdw", "a:outerShdw", "a:prstShdw"], s.Transparency >= 1 ? null : s.Inner
                ? $"<a:innerShdw blurRad=\"{Emu(s.Blur)}\" dist=\"{Emu(s.Distance)}\" dir=\"{Angle(s.Angle)}\">{Color(s.Color, s.Transparency)}</a:innerShdw>"
                : $"<a:outerShdw blurRad=\"{Emu(s.Blur)}\" dist=\"{Emu(s.Distance)}\" dir=\"{Angle(s.Angle)}\"{(s.Scale == 1 ? "" : $" sx=\"{Share(s.Scale)}\" sy=\"{Share(s.Scale)}\"")} algn=\"{(s.Scale == 1 ? "tl" : "ctr")}\" rotWithShape=\"0\">{Color(s.Color, s.Transparency)}</a:outerShdw>", EffectOrder);
        if (spec.Glow is { } g) edit.Set(e, "a:glow", g.Radius <= 0 ? null : $"<a:glow rad=\"{Emu(g.Radius)}\">{Color(g.Color, g.Transparency)}</a:glow>", EffectOrder);
        if (spec.SoftEdge is { } soft) edit.Set(e, "a:softEdge", soft <= 0 ? null : $"<a:softEdge rad=\"{Emu(soft)}\"/>", EffectOrder);
        if (spec.Reflection is { } r)
            edit.Set(e, "a:reflection", r.Size <= 0 ? null : $"<a:reflection blurRad=\"{Emu(r.Blur)}\" stA=\"{Share(1 - r.Transparency)}\" endPos=\"{Share(r.Size)}\" dist=\"{Emu(r.Distance)}\" dir=\"5400000\" sy=\"-100000\" algn=\"bl\" rotWithShape=\"0\"/>", EffectOrder);
        return edit.Apply();
    }

    /// <summary>A preset geometry with adjust values.</summary>
    public static string Geometry(string preset, IReadOnlyDictionary<string, double>? adjusts = null)
    {
        if (adjusts is null || adjusts.Count == 0) return $"<a:prstGeom prst=\"{XmlText.Attr(preset)}\"><a:avLst/></a:prstGeom>";
        var sb = new StringBuilder($"<a:prstGeom prst=\"{XmlText.Attr(preset)}\"><a:avLst>");
        foreach (var (name, value) in adjusts) sb.Append($"<a:gd name=\"{XmlText.Attr(name)}\" fmla=\"val {((long)Math.Round(value)).ToString(CultureInfo.InvariantCulture)}\"/>");
        return sb.Append("</a:avLst></a:prstGeom>").ToString();
    }
}
