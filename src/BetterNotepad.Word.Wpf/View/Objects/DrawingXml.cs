using System.Globalization;
using System.Text.RegularExpressions;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Office.Xml;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Wpf.View.Objects;

/// <summary>Small changes inside the XML of a drawing: fill, outline, mirroring, order. Everything else stays letter for letter.</summary>
internal static partial class DrawingXml
{
    private const string Ns = " xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"";
    private static readonly string[] Fills = ["a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:grpFill"], Geometries = ["a:custGeom", "a:prstGeom"];

    [GeneratedRegex("relativeHeight=\"(\\d+)\"")]
    private static partial Regex Height();

    /// <summary>Where it is drawn among the others; null = in the line of the text.</summary>
    public static long? OrderOf(string raw) => Height().Match(raw) is { Success: true } m && long.TryParse(m.Groups[1].Value, CultureInfo.InvariantCulture, out var v) ? v : null;

    public static string WithOrder(string raw, long order) => Height().Replace(raw, "relativeHeight=\"" + Math.Clamp(order, 0, uint.MaxValue).ToString(CultureInfo.InvariantCulture) + "\"", 1);

    /// <summary>The shape properties of the raw text; places count from the start of <paramref name="text"/>.</summary>
    private static XElem? Properties(DrawingObject d, out string text)
    {
        text = Fragment.Wrap(d.Raw);
        return Find(XmlParser.Parse(text), static e => e.Name is "wps:spPr" or "pic:spPr" or "wpg:grpSpPr");
    }

    internal static XElem? Find(XElem e, Func<XElem, bool> which)
    {
        if (which(e)) return e;
        foreach (var c in e.Children)
            if (Find(c, which) is { } found) return found;
        return null;
    }

    private static string Unwrap(string text) => text[(text.IndexOf('>') + 1)..text.LastIndexOf("</", StringComparison.Ordinal)];

    public static string? Mirrored(DrawingObject d, bool vertical)
    {
        if (Properties(d, out var text) is not { } p || p.Child("a:xfrm") is not { } x) return null;
        var name = vertical ? "flipV" : "flipH";
        var tag = Regex.Replace(text[x.Start..x.ContentStart], "\\s+" + name + "=\"[^\"]*\"", "");
        if (x.Bool(name) != true) tag = tag.Insert(tag.IndexOfAny([' ', '>', '/', '\t', '\n', '\r'], 1), " " + name + "=\"1\"");
        return Unwrap(text[..x.Start] + tag + text[x.ContentStart..]);
    }

    private static string ColorXml(RibbonColor c)
    {
        if (c.Color is not { } rgb) return "<a:noFill" + Ns + "/>";
        if (c.ThemeSlot is not { } slot) return "<a:solidFill" + Ns + "><a:srgbClr val=\"" + (rgb.Value & 0xFFFFFF).ToString("X6", CultureInfo.InvariantCulture) + "\"/></a:solidFill>";
        // Word names the ground and text colors by their use
        slot = slot switch { "lt1" => "bg1", "dk1" => "tx1", "lt2" => "bg2", "dk2" => "tx2", _ => slot };
        var change = c.Tint > 0 ? $"<a:lumMod val=\"{Part(1 - c.Tint)}\"/><a:lumOff val=\"{Part(c.Tint)}\"/>" : c.Tint < 0 ? $"<a:lumMod val=\"{Part(1 + c.Tint)}\"/>" : "";
        return "<a:solidFill" + Ns + "><a:schemeClr val=\"" + slot + "\">" + change + "</a:schemeClr></a:solidFill>";

        static string Part(double v) => ((int)Math.Round(v * 100000)).ToString(CultureInfo.InvariantCulture);
    }

    public static string? WithFill(DrawingObject d, RibbonColor color)
    {
        if (Properties(d, out var text) is not { } p) return null;
        return Unwrap(Put(text, p, p.Children.FirstOrDefault(static c => Fills.Contains(c.Name)), ColorXml(color)));
    }

    /// <summary>Outline: what is null stays. Width in points; dash is a DrawingML name.</summary>
    public static string? WithOutline(DrawingObject d, RibbonColor? color = null, double? width = null, string? dash = null)
    {
        if (Properties(d, out var text) is not { } p) return null;
        var source = text;
        var ln = p.Child("a:ln");
        var fill = color is not null ? ColorXml(color) : Keep(static c => Fills.Contains(c.Name));
        // a width or dash alone means nothing on a drawing without a line
        if (fill.Length == 0 || color is null && fill.StartsWith("<a:noFill", StringComparison.Ordinal)) fill = ColorXml(new RibbonColor(Rgba.Black, "dk1"));
        var w = width is { } v ? Units.PtToEmu(v).ToString(CultureInfo.InvariantCulture) : ln?["w"] ?? "9525";
        var attributes = ln is null ? "" : string.Concat(new[] { "cap", "cmpd", "algn" }.Where(a => ln[a] is not null).Select(a => $" {a}=\"{ln[a]}\""));
        var line = "<a:ln" + Ns + " w=\"" + w + "\"" + attributes + ">" + fill + (dash is not null ? "<a:prstDash val=\"" + dash + "\"/>" : Keep(static c => c.Name is "a:prstDash" or "a:custDash"))
            + Keep(static c => c.Name is "a:round" or "a:bevel" or "a:miter") + Keep(static c => c.Name == "a:headEnd") + Keep(static c => c.Name == "a:tailEnd") + "</a:ln>";
        return Unwrap(Put(text, p, ln, line));

        string Keep(Func<XElem, bool> which) => ln?.Children.FirstOrDefault(which) is { } c ? source[c.Start..c.End] : "";
    }

    /// <summary>Replaces a child, or puts it behind the geometry (and fill), where the schema wants it.</summary>
    private static string Put(string text, XElem parent, XElem? old, string xml)
    {
        if (old is not null) return text[..old.Start] + xml + text[old.End..];
        var line = xml.StartsWith("<a:ln", StringComparison.Ordinal);
        XElem? after = null;
        foreach (var c in parent.Children)
            if (c.Name == "a:xfrm" || Geometries.Contains(c.Name) || line && Fills.Contains(c.Name)) after = c;
        var at = after?.End ?? parent.ContentStart;
        return text[..at] + xml + text[at..];
    }
}
