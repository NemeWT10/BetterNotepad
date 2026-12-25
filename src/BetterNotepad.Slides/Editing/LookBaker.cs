using System.Collections.Immutable;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;

namespace BetterNotepad.Slides.Editing;

/// <summary>
/// Writes into a shape what it only inherits, so that it looks the same somewhere else: a placeholder becomes an ordinary shape with the
/// place, fill and text styles of its layout. With <paramref name="literal"/> also colors and fonts of the theme become fixed ones.
/// </summary>
internal sealed class LookBaker(PageResolver look, bool literal)
{
    private static readonly Regex SchemeColors = new("<a:schemeClr val=\"(\\w+)\"([^>]*)>|</a:schemeClr>", RegexOptions.CultureInvariant), ThemeFonts = new("typeface=\"(\\+m[jn]-(?:lt|ea|cs))\"", RegexOptions.CultureInvariant);

    public Shape Bake(Shape shape)
    {
        if (shape is GroupShape g) shape = g.With([.. g.Children.Select(Bake)]);
        var text = shape as AutoShape;
        var styles = text?.Text is null || (shape.Placeholder is null && !literal) ? null : look.StylesOf(text);
        var body = styles is null ? null : look.BodyOf(text!);
        if (shape.Placeholder is not null)
        {
            var box = look.BoxOf(shape);
            var chain = look.Chain(shape);
            shape = Placement.WithBox(shape, box).Change((e, x) =>
            {
                if (x.Children.FirstOrDefault(static c => c.Local.StartsWith("nv", StringComparison.Ordinal)) is { } nv)
                {
                    if (nv.Child("p:nvPr")?.Child("p:ph") is { } ph) e.Remove(ph);
                    foreach (var c in nv.Children)
                        if (c.Name == "p:cNvSpPr") e.SetAttribute(c, "txBox", "1");
                    foreach (var locks in nv.Children.SelectMany(static c => c.Children).Where(static c => c.Local.EndsWith("Locks", StringComparison.Ordinal))) e.SetAttribute(locks, "noGrp", null);
                }
                if (x.Child("p:spPr") is not { } own) return;
                // what the layout or master gives the placeholder; pictures would need their part and stay out
                foreach (var kinds in new[] { Orders.Geometry, Orders.Fills, ["a:ln"], Orders.Effects })
                {
                    if (own.Children.Any(c => kinds.Contains(c.Name))) continue;
                    var from = chain.Skip(1).SelectMany(static s => s.Properties?.Children ?? []).FirstOrDefault(c => kinds.Contains(c.Name) && c.Name != "a:blipFill");
                    if (from is not null) e.Add(own, XmlWriting.Write(from), Orders.ShapeProperties);
                    else if (kinds == Orders.Geometry) e.Add(own, SpecXml.Geometry("rect"), Orders.ShapeProperties);
                }
            });
        }
        if (styles is not null && shape is AutoShape { Text: { } now } made)
        {
            var levels = now.Paragraphs.Select(static p => p.Level).Distinct().Order();
            var list = "<a:lstStyle>" + string.Concat(levels.Select(l => Level(l, styles.Level(l)))) + "</a:lstStyle>";
            shape = made.With(now.Change((e, root) =>
            {
                e.Set(root, "a:lstStyle", list, Orders.TextBody);
                if (root.Child("a:bodyPr") is not { } p || body is not { } b) return;
                foreach (var (name, value) in new[]
                         {
                             ("vert", b.Direction), ("wrap", b.Wrap ? "square" : "none"), ("lIns", SpecXml.Emu(b.Left)), ("tIns", SpecXml.Emu(b.Top)), ("rIns", SpecXml.Emu(b.Right)), ("bIns", SpecXml.Emu(b.Bottom)), ("anchor", b.Anchor),
                         })
                    if (p[name] is null) e.SetAttribute(p, name, value);
                if (!p.Children.Any(static c => Orders.Autofit.Contains(c.Name)) && b.Autofit != AutofitKind.None) e.Add(p, b.Autofit == AutofitKind.Shrink ? "<a:normAutofit/>" : "<a:spAutoFit/>", Orders.Body);
            }));
        }
        return literal ? Literal(shape) : shape;
    }

    private Shape Literal(Shape shape) => shape.Xml is var xml && Fixed(xml) is var next && next == xml ? shape : ShapeReader.Read(next);

    /// <summary>XML with the theme's colors and fonts as fixed ones.</summary>
    public string Fixed(string xml)
    {
        var open = new Stack<bool>();
        xml = SchemeColors.Replace(xml, m =>
        {
            if (m.Value[1] == '/') return open.TryPop(out var changed) && changed ? "</a:srgbClr>" : m.Value;
            var color = m.Groups[1].Value == "phClr" ? null : look.Theme.Color(m.Groups[1].Value);
            if (!m.Value.EndsWith("/>", StringComparison.Ordinal)) open.Push(color is not null);
            return color is { } c ? $"<a:srgbClr val=\"{c.Hex}\"{m.Groups[2].Value}>" : m.Value;
        });
        return ThemeFonts.Replace(xml, m => $"typeface=\"{XmlText.Attr(TextStyles.FontOf(m.Groups[1].Value, look.Theme) ?? "")}\"");
    }

    /// <summary>One level of a:lstStyle from what counts there.</summary>
    private static string Level(int level, ParaValues v)
    {
        var name = $"a:lvl{level + 1}pPr";
        var sb = new StringBuilder("<").Append(name);
        Emu("marL", v.MarginLeft);
        Emu("marR", v.MarginRight);
        Emu("indent", v.Indent);
        if (v.Align is { } a) sb.Append(" algn=\"").Append(PropsEdit.AlignName(a)).Append('"');
        Emu("defTabSz", v.DefaultTab);
        Flag("rtl", v.RightToLeft);
        Flag("eaLnBrk", v.BreakEastAsian);
        if (v.FontAlign is { } fa) sb.Append(" fontAlgn=\"").Append(fa).Append('"');
        Flag("latinLnBrk", v.BreakLatinWords);
        Flag("hangingPunct", v.HangingPunctuation);
        sb.Append('>');
        Spacing("a:lnSpc", v.LineSpacing);
        Spacing("a:spcBef", v.Before);
        Spacing("a:spcAft", v.After);
        foreach (var e in new[] { v.BulletColor, v.BulletSize, v.BulletFont }) Element(e);
        sb.Append(v.Bullet switch
        {
            NoBullet => "<a:buNone/>", CharBullet c => $"<a:buChar char=\"{XmlText.Attr(c.Char)}\"/>",
            NumberBullet n => $"<a:buAutoNum type=\"{XmlText.Attr(n.Scheme)}\"{(n.StartAt == 1 ? "" : string.Create(CultureInfo.InvariantCulture, $" startAt=\"{n.StartAt}\""))}/>", PictureBullet => "<a:buChar char=\"•\"/>", _ => "",
        });
        if (v.Tabs is { Count: > 0 } tabs) sb.Append("<a:tabLst>").Append(string.Concat(tabs.Select(static t => $"<a:tab pos=\"{SpecXml.Emu(t.Position)}\" algn=\"{t.Align}\"/>"))).Append("</a:tabLst>");
        var r = v.Run;
        sb.Append("<a:defRPr");
        if (r.Language is { } lang) sb.Append(" lang=\"").Append(XmlText.Attr(lang)).Append('"');
        Hundredths("sz", r.Size);
        Flag("b", r.Bold);
        Flag("i", r.Italic);
        Text("u", r.Underline);
        Text("strike", r.Strike);
        Hundredths("kern", r.Kerning);
        Text("cap", r.Caps);
        Hundredths("spc", r.Spacing);
        if (r.Baseline is { } bl) sb.Append(" baseline=\"").Append(SpecXml.Share(bl)).Append('"');
        sb.Append('>');
        Element(r.Outline);
        // the color of a font reference stands bare in it
        if (r.Fill is { Name: "a:fontRef" or "a:tcTxStyle" } f) sb.Append("<a:solidFill>").Append(XmlWriting.Write(f.Children.First(static c => c.Name.EndsWith("Clr", StringComparison.Ordinal)))).Append("</a:solidFill>");
        else Element(r.Fill);
        foreach (var e in new[] { r.Effects, r.Highlight, r.UnderlineLine, r.UnderlineFill }) Element(e);
        foreach (var (tag, face) in new[] { ("a:latin", r.Latin), ("a:ea", r.EastAsian), ("a:cs", r.Complex), ("a:sym", r.Symbol) })
            if (face is not null) sb.Append('<').Append(tag).Append(" typeface=\"").Append(XmlText.Attr(face)).Append("\"/>");
        return sb.Append("</a:defRPr></").Append(name).Append('>').ToString();

        void Emu(string n, double? points)
        {
            if (points is { } p) sb.Append(' ').Append(n).Append("=\"").Append(SpecXml.Emu(p)).Append('"');
        }

        void Flag(string n, bool? on)
        {
            if (on is { } b) sb.Append(' ').Append(n).Append(b ? "=\"1\"" : "=\"0\"");
        }

        void Text(string n, string? s)
        {
            if (s is not null) sb.Append(' ').Append(n).Append("=\"").Append(XmlText.Attr(s)).Append('"');
        }

        void Hundredths(string n, double? d)
        {
            if (d is { } x) sb.Append(CultureInfo.InvariantCulture, $" {n}=\"{(int)Math.Round(x * 100)}\"");
        }

        void Spacing(string n, TextSpacing? s)
        {
            if (s is { } x) sb.Append('<').Append(n).Append(x.IsShare ? $"><a:spcPct val=\"{SpecXml.Share(x.Value)}\"/></" : string.Create(CultureInfo.InvariantCulture, $"><a:spcPts val=\"{(int)Math.Round(x.Value * 100)}\"/></")).Append(n).Append('>');
        }

        void Element(XElem? e)
        {
            if (e is not null) sb.Append(XmlWriting.Write(e));
        }
    }
}
