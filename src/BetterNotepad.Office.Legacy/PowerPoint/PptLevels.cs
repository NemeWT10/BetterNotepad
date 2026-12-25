using System.Text;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Legacy.PowerPoint;

/// <summary>
/// The look of one level of text in the new format, one entry for each property: attributes begin with "@", those of characters
/// with "r". Two of them can be compared, so that a slide only says what its layout and master do not say already.
/// </summary>
internal sealed class PptLook : Dictionary<string, string>
{
    private static readonly string[] ParaAttributes = ["marL", "marR", "indent", "algn", "defTabSz", "rtl", "eaLnBrk", "fontAlgn", "latinLnBrk", "hangingPunct"],
        ParaElements = ["lnSpc", "spcBef", "spcAft", "buClr", "buSz", "buFont", "bu", "tabLst"], RunAttributes = ["sz", "b", "i", "u", "strike", "kern", "cap", "spc", "baseline"], RunElements = ["ln", "fill", "effect", "latin", "ea", "cs", "sym"];

    private static readonly Dictionary<string, string> Defaults = new(StringComparer.Ordinal)
    {
        ["@marL"] = "0", ["@indent"] = "0", ["@algn"] = "l", ["@defTabSz"] = "914400", ["@rtl"] = "0", ["@eaLnBrk"] = "1", ["@latinLnBrk"] = "0", ["@hangingPunct"] = "0", ["@fontAlgn"] = "base",
        ["lnSpc"] = "<a:spcPct val=\"100000\"/>", ["spcBef"] = "<a:spcPct val=\"0\"/>", ["spcAft"] = "<a:spcPct val=\"0\"/>", ["bu"] = "<a:buNone/>", ["buSz"] = "<a:buSzTx/>", ["buClr"] = "<a:buClrTx/>", ["buFont"] = "", ["tabLst"] = "",
        ["r@sz"] = "1800", ["r@b"] = "0", ["r@i"] = "0", ["r@u"] = "none", ["r@baseline"] = "0", ["reffect"] = "", ["rlatin"] = "", ["rea"] = "", ["rsym"] = "",
    };

    public PptLook() : base(StringComparer.Ordinal)
    {
    }

    public PptLook(PptLook other) : base(other, StringComparer.Ordinal)
    {
    }

    /// <summary>This look with everything replaced that the other says.</summary>
    public PptLook With(PptLook? over)
    {
        if (over is null || over.Count == 0) return this;
        var all = new PptLook(this);
        foreach (var (key, value) in over) all[key] = value;
        return all;
    }

    /// <summary>What has to be written so that text over <paramref name="inherited"/> looks like this.</summary>
    public PptLook Without(PptLook inherited)
    {
        var rest = new PptLook();
        foreach (var (key, value) in this)
            if ((inherited.GetValueOrDefault(key) ?? Defaults.GetValueOrDefault(key)) is var had && had != value && !(Zero(value) && Zero(had))) rest[key] = value;
        // the font of a bullet that is not there would only be noise
        if (GetValueOrDefault("bu") == "<a:buNone/>") foreach (var key in new[] { "buFont", "buSz", "buClr" }) rest.Remove(key);
        return rest;
    }

    private static bool Zero(string? v) => v is "<a:spcPct val=\"0\"/>" or "<a:spcPts val=\"0\"/>";

    private string? GetValueOrDefault(string key) => TryGetValue(key, out var v) ? v : null;

    /// <summary>Attributes and content of a paragraph's properties.</summary>
    public (string Attributes, string Inside) Paragraph()
    {
        StringBuilder a = new(), e = new();
        foreach (var name in ParaAttributes) if (GetValueOrDefault("@" + name) is { } v) a.Append($" {name}=\"{v}\"");
        foreach (var name in ParaElements)
        {
            if (GetValueOrDefault(name) is not { } v) continue;
            e.Append(name switch
            {
                "lnSpc" or "spcBef" or "spcAft" => $"<a:{name}>{v}</a:{name}>",
                "buFont" => v.Length == 0 ? "<a:buFontTx/>" : $"<a:buFont typeface=\"{XmlText.Attr(v)}\"/>",
                "tabLst" => $"<a:tabLst>{v}</a:tabLst>",
                _ => v,
            });
        }
        return (a.ToString(), e.ToString());
    }

    /// <summary>Attributes and content of the properties of characters.</summary>
    public (string Attributes, string Inside) Characters()
    {
        StringBuilder a = new(), e = new();
        foreach (var name in RunAttributes) if (GetValueOrDefault("r@" + name) is { } v) a.Append($" {name}=\"{v}\"");
        foreach (var name in RunElements)
        {
            if (GetValueOrDefault("r" + name) is not { } v) continue;
            if (name is "ln" or "fill") e.Append(v);
            else if (name == "effect") e.Append(v.Length == 0 ? "<a:effectLst/>" : v);
            else if (v.Length > 0) e.Append($"<a:{name} typeface=\"{XmlText.Attr(v)}\"/>");
        }
        return (a.ToString(), e.ToString());
    }

    /// <summary>One level of a list of styles.</summary>
    public string Level(int level)
    {
        var (attributes, inside) = Paragraph();
        var (letters, more) = Characters();
        if (attributes.Length + inside.Length + letters.Length + more.Length == 0) return "";
        return $"<a:lvl{level + 1}pPr{attributes}>{inside}<a:defRPr{letters}{(more.Length == 0 ? "/>" : $">{more}</a:defRPr>")}</a:lvl{level + 1}pPr>";
    }

    /// <summary>Reads the levels of a list of styles.</summary>
    /// <param name="font">The name behind the name of a theme's font.</param>
    public static PptLook[] Read(XElem? styles, Func<string, string> font)
    {
        var levels = new PptLook[9];
        for (var i = 0; i < 9; i++) levels[i] = styles?.Child("a:lvl" + (i + 1).S() + "pPr") is { } e ? ReadLevel(e, font) : [];
        return levels;
    }

    private static PptLook ReadLevel(XElem level, Func<string, string> font)
    {
        var look = new PptLook();
        foreach (var name in ParaAttributes) if (level[name] is { } v) look["@" + name] = Bool(name, v);
        foreach (var c in level.Children)
        {
            var name = c.Name[2..];
            if (name is "lnSpc" or "spcBef" or "spcAft" && c.Children.FirstOrDefault() is { } s) look[name] = $"<{s.Name} val=\"{s["val"]}\"/>";
            else if (name.StartsWith("buClr", StringComparison.Ordinal)) look["buClr"] = Write(c);
            else if (name.StartsWith("buSz", StringComparison.Ordinal)) look["buSz"] = Write(c);
            else if (name.StartsWith("buFont", StringComparison.Ordinal)) look["buFont"] = font(c["typeface"] ?? "");
            else if (name.StartsWith("bu", StringComparison.Ordinal)) look["bu"] = Write(c);
            else if (name == "tabLst") look["tabLst"] = string.Concat(c.Children.Select(Write));
        }
        if (level.Child("a:defRPr") is not { } run) return look;
        foreach (var name in RunAttributes) if (run[name] is { } v) look["r@" + name] = Bool(name, v);
        foreach (var c in run.Children)
        {
            var name = c.Name[2..];
            if (name.EndsWith("Fill", StringComparison.Ordinal)) look["rfill"] = Write(c);
            else if (name is "ln") look["rln"] = Write(c);
            else if (name is "effectLst") look["reffect"] = c.Children.Count == 0 ? "" : Write(c);
            else if (name is "latin" or "ea" or "cs" or "sym") look["r" + name] = font(c["typeface"] ?? "");
        }
        return look;
    }

    private static string Bool(string name, string v) => name is "rtl" or "eaLnBrk" or "latinLnBrk" or "hangingPunct" or "b" or "i" ? v is "1" or "true" ? "1" : "0" : v;

    /// <summary>An element written anew, so that equal ones are equal as text too.</summary>
    public static string Write(XElem e)
    {
        var sb = new StringBuilder("<" + e.Name);
        foreach (var a in e.Attrs) if (!a.Name.StartsWith("xmlns", StringComparison.Ordinal)) sb.Append($" {a.Name}=\"{XmlText.Attr(a.Value)}\"");
        if (e.Children.Count == 0) return sb.Append("/>").ToString();
        sb.Append('>');
        foreach (var c in e.Children) sb.Append(Write(c));
        return sb.Append($"</{e.Name}>").ToString();
    }
}
