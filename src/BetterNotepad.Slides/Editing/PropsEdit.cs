using System.Globalization;
using System.Text;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Editing;

/// <summary>Changes of character and paragraph properties; what they do not touch stays as the file has it.</summary>
internal static class PropsEdit
{
    private static RunProps Edit(RunProps p, Action<XmlEdit, XElem> change)
    {
        var edit = new XmlEdit(p.Fragment);
        change(edit, p.Fragment.Element);
        return edit.Any ? RunProps.From(edit.Apply()) : p;
    }

    private static ParaProps Edit(ParaProps p, Action<XmlEdit, XElem> change)
    {
        var edit = new XmlEdit(p.Fragment);
        change(edit, p.Fragment.Element);
        return edit.Any ? ParaProps.From(edit.Apply()) : p;
    }

    public static RunProps WithoutLinks(RunProps p) => p.Xml.Contains("a:hlink", StringComparison.Ordinal) ? Edit(p, static (e, r) =>
    {
        e.Set(r, "a:hlinkClick", null, Orders.Run);
        e.Set(r, "a:hlinkMouseOver", null, Orders.Run);
    }) : p;

    /// <param name="link">The raw a:hlinkClick; null takes the link off.</param>
    public static RunProps WithLink(RunProps p, string? link) => link is null && p.Values.Click is null ? p : Edit(p, (e, r) => e.Set(r, "a:hlinkClick", link, Orders.Run));

    /// <summary>Exactly this size, in points.</summary>
    public static RunProps WithSize(RunProps p, double size) => Edit(p, (e, r) => e.SetAttribute(r, "sz", ((int)Math.Round(size * 100, MidpointRounding.AwayFromZero)).ToString(CultureInfo.InvariantCulture)));

    public static RunProps WithLanguage(RunProps p, string language) => p.Values.Language == language ? p : Edit(p, (e, r) => e.SetAttribute(r, "lang", language));

    /// <summary>Only what says nothing about the look: language and links.</summary>
    public static RunProps Plain(RunProps p)
    {
        if (p.Xml.Length == 0) return p;
        var f = p.Fragment;
        var attributes = new StringBuilder();
        foreach (var a in new[] { "lang", "altLang", "dirty" })
            if (f.Element[a] is { } v) attributes.Append(' ').Append(a).Append("=\"").Append(XmlText.Attr(v)).Append('"');
        var links = string.Concat(f.Element.Children.Where(static c => c.Name is "a:hlinkClick" or "a:hlinkMouseOver").Select(f.Slice));
        return RunProps.From(links.Length == 0 ? $"<a:rPr{attributes}/>" : $"<a:rPr{attributes}>{links}</a:rPr>");
    }

    /// <param name="scale">The font scale of the shape: sizes are given as they show.</param>
    public static RunProps Apply(RunProps p, TextFormat f, SpecXml xml, double scale = 1) => Edit(p, (e, r) =>
    {
        if (f.Language is { } language) e.SetAttribute(r, "lang", language);
        // tenths of a point are the finest PowerPoint offers; a scaled text takes the whole points that show as the wished size
        if (f.Size is { } size) e.SetAttribute(r, "sz", ((int)Math.Clamp(scale == 1 ? Math.Round(size * 10) * 10 : Math.Round(size / scale) * 100, 100, 400000)).ToString(CultureInfo.InvariantCulture));
        if (f.Bold is { } b) e.SetAttribute(r, "b", b ? "1" : "0");
        if (f.Italic is { } i) e.SetAttribute(r, "i", i ? "1" : "0");
        if (f.Underline is { } u) e.SetAttribute(r, "u", u);
        if (f.Strike is { } s) e.SetAttribute(r, "strike", s);
        if (f.Caps is { } c) e.SetAttribute(r, "cap", c);
        if (f.Spacing is { } spacing) e.SetAttribute(r, "spc", ((int)Math.Round(spacing * 100)).ToString(CultureInfo.InvariantCulture));
        if (f.Baseline is { } baseline) e.SetAttribute(r, "baseline", SpecXml.Share(baseline));
        if (f.Outline is { } line) e.Set(r, "a:ln", xml.Line(line, r.Child("a:ln") is { } old ? new Fragment(e.Of.Source, old) : null, false), Orders.Run);
        if (f.Fill is { } fill) e.SetOne(r, Orders.Fills, xml.Fill(fill), Orders.Run);
        if (f.Effects is { } effects) e.SetOne(r, Orders.Effects, SpecXml.Effects(effects, r.Child("a:effectLst") is { } had ? new Fragment(e.Of.Source, had) : null), Orders.Run);
        if (f.Highlight is { } h) e.Set(r, "a:highlight", h.Color is null && h.Slot is null ? null : $"<a:highlight>{SpecXml.Color(h)}</a:highlight>", Orders.Run);
        if (f.UnderlineColor is { } uc) e.SetOne(r, ["a:uFillTx", "a:uFill"], uc.Color is null && uc.Slot is null ? null : $"<a:uFill><a:solidFill>{SpecXml.Color(uc)}</a:solidFill></a:uFill>", Orders.Run);
        if (f.Font is not { } font) return;
        // a font of the theme has a partner for each kind of script
        var slot = font is "+mn-lt" or "+mj-lt" ? font[..4] : null;
        e.Set(r, "a:latin", $"<a:latin typeface=\"{XmlText.Attr(font)}\"/>", Orders.Run);
        e.Set(r, "a:ea", slot is null ? null : $"<a:ea typeface=\"{slot}ea\"/>", Orders.Run);
        e.Set(r, "a:cs", $"<a:cs typeface=\"{(slot is null ? XmlText.Attr(font) : slot + "cs")}\"/>", Orders.Run);
    });

    public static string AlignName(TextAlign a) => a switch
    {
        TextAlign.Center => "ctr", TextAlign.Right => "r", TextAlign.Justify => "just", TextAlign.JustifyLow => "justLow", TextAlign.Distributed => "dist", TextAlign.ThaiDistributed => "thaiDist", _ => "l",
    };

    public static ParaProps Apply(ParaProps p, ParagraphFormat f, Func<ImageData, string> addImage) => Edit(p, (e, r) =>
    {
        if (f.Align is { } align) e.SetAttribute(r, "algn", AlignName(align));
        if (f.MarginLeft is { } left) e.SetAttribute(r, "marL", SpecXml.Emu(Math.Max(left, 0)));
        if (f.MarginRight is { } right) e.SetAttribute(r, "marR", SpecXml.Emu(Math.Max(right, 0)));
        if (f.Indent is { } indent) e.SetAttribute(r, "indent", SpecXml.Emu(indent));
        if (f.RightToLeft is { } rtl) e.SetAttribute(r, "rtl", rtl ? "1" : "0");
        if (f.LineSpacing is { } line) e.Set(r, "a:lnSpc", Spacing("a:lnSpc", line), Orders.Paragraph);
        if (f.Before is { } before) e.Set(r, "a:spcBef", Spacing("a:spcBef", before), Orders.Paragraph);
        if (f.After is { } after) e.Set(r, "a:spcAft", Spacing("a:spcAft", after), Orders.Paragraph);
        if (f.Tabs is { } tabs) e.Set(r, "a:tabLst", tabs.Count == 0 ? null : "<a:tabLst>" + string.Concat(tabs.OrderBy(static t => t.Position).Select(static t => $"<a:tab pos=\"{SpecXml.Emu(t.Position)}\" algn=\"{t.Align}\"/>")) + "</a:tabLst>", Orders.Paragraph);
        if (f.Bullet is not { } bullet) return;
        e.SetOne(r, Orders.Bullet, bullet switch
        {
            { Image: { } image } => $"<a:buBlip><a:blip r:embed=\"{XmlText.Attr(addImage(image))}\"/></a:buBlip>",
            { Bullet: CharBullet c } => $"<a:buChar char=\"{XmlText.Attr(c.Char)}\"/>",
            { Bullet: NumberBullet n } => $"<a:buAutoNum type=\"{XmlText.Attr(n.Scheme)}\"{(n.StartAt == 1 ? "" : string.Create(CultureInfo.InvariantCulture, $" startAt=\"{n.StartAt}\""))}/>",
            _ => "<a:buNone/>",
        }, Orders.Paragraph);
        if (bullet.Font is { } font) e.SetOne(r, Orders.BulletFont, font.Length == 0 ? "<a:buFontTx/>" : $"<a:buFont typeface=\"{XmlText.Attr(font)}\"{(font == "Wingdings" ? " pitchFamily=\"2\" charset=\"2\"" : "")}/>", Orders.Paragraph);
        if (bullet.Color is { } color) e.SetOne(r, Orders.BulletColor, color.Color is null && color.Slot is null ? "<a:buClrTx/>" : $"<a:buClr>{SpecXml.Color(color)}</a:buClr>", Orders.Paragraph);
        if (bullet.Size is { } size) e.SetOne(r, Orders.BulletSize, $"<a:buSzPct val=\"{SpecXml.Share(Math.Clamp(size, 0.25, 4))}\"/>", Orders.Paragraph);

        static string Spacing(string name, TextSpacing s) => $"<{name}>{(s.IsShare ? $"<a:spcPct val=\"{SpecXml.Share(Math.Max(s.Value, 0))}\"/>" : $"<a:spcPts val=\"{(int)Math.Round(Math.Max(s.Value, 0) * 100)}\"/>")}</{name}>";
    });

    /// <summary>Another level; its own margins move along.</summary>
    public static ParaProps WithLevel(ParaProps p, int level, double marginShift) => level == p.Level ? p : Edit(p, (e, r) =>
    {
        e.SetAttribute(r, "lvl", level == 0 ? null : level.ToString(CultureInfo.InvariantCulture));
        if (p.Values.MarginLeft is { } margin && (margin > 0 || p.Values.Bullet is not NoBullet)) e.SetAttribute(r, "marL", SpecXml.Emu(Math.Max(margin + marginShift, 0)));
    });

    /// <summary>Takes statements away, so that the style's count again.</summary>
    public static ParaProps Without(ParaProps p, string[] attributes, string[] children) => p.Xml.Length == 0 ? p : Edit(p, (e, r) =>
    {
        foreach (var a in attributes) e.SetAttribute(r, a, null);
        foreach (var c in r.Children)
            if (children.Contains(c.Name)) e.Remove(c);
    });
}
