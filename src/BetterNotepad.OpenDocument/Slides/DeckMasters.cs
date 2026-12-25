using System.Text;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;
using BetterNotepad.Slides.Resolve;
using BetterNotepad.Slides.Writing;

namespace BetterNotepad.OpenDocument.Slides;

/// <summary>
/// Masters and layouts. LibreOffice has only master pages, one for every design; PowerPoint writes a page for every layout and names them
/// "Master1-Layout2-obj-…", by which they are put under one master again.
/// </summary>
internal sealed partial class DeckReader
{
    private void PlanMasters()
    {
        var used = _pages.Select(static p => p["draw:master-page-name"]).ToHashSet();
        foreach (var page in _styles.MasterPages)
        {
            if (OfficeName().Match(page.Name) is { Success: true } m && int.TryParse(m.Groups[1].Value, out var number))
            {
                var master = _masters.Find(x => x.Number == number);
                if (!m.Groups[2].Success)
                {
                    if (master is null) _masters.Add(new DeckMaster { Page = page, Number = number });
                    continue;
                }
                if (master is null) _masters.Add(master = new DeckMaster { Page = page, Number = number });
                master.Pages.Add((page, m.Groups[3].Value));
            }
            else if (used.Contains(page.Name) || _styles.MasterPages.Count <= 40) _masters.Add(new DeckMaster { Page = page });
            if (_masters.Count >= MaxMasters) break;
        }
    }

    // ───────────── styles of text ─────────────

    private Dictionary<string, OdfStyle>? _byDisplayName;

    /// <summary>A style of the master for a kind of text: "Default-title", "Default-outline1".</summary>
    private OdfStyle? StyleOf(OdfMasterPage page, string kind)
    {
        _byDisplayName ??= _styles.Named("presentation").GroupBy(static s => s.DisplayName).ToDictionary(static g => g.Key, static g => g.First(), StringComparer.Ordinal);
        return _styles.Find("presentation", $"{page.Name}-{kind}", OdfScope.Styles) ?? _byDisplayName.GetValueOrDefault($"{page.DisplayName}-{kind}");
    }

    /// <summary>A style of the outline stands for its first level; this gives the one of another level.</summary>
    private OdfStyle? OfLevel(OdfStyle? style, int level)
    {
        if (level == 0) return style;
        foreach (var s in _styles.Chain(style, false))
            if (s.Name.EndsWith("-outline1", StringComparison.Ordinal)) return _styles.Find("presentation", $"{s.Name[..^1]}{Math.Min(level, 8) + 1}", OdfScope.Styles) ?? s;
        return style;
    }

    private readonly Dictionary<XElem, OdfListStyle> _lists = [];

    /// <summary>The list style in the look of a shape or of the outline.</summary>
    private OdfListStyle? ListOf(OdfStyle? style)
    {
        if (_styles.GetChild(style, "style:graphic-properties", "text:list-style", false) is not { } e) return null;
        if (_lists.TryGetValue(e, out var known)) return known;
        var list = new OdfListStyle { Name = e["style:name"] ?? "", Element = e };
        foreach (var l in e.Children)
            if (l.Int("text:level") is >= 1 and <= 10 and var n) list.Levels[n] = new OdfListLevel { Level = n, Element = l };
        return _lists[e] = list;
    }

    /// <summary>Everything a style says about letters and paragraphs, down to the default of all shapes.</summary>
    private (List<XElem> Letters, List<XElem> Paragraphs) Whole(OdfStyle? style)
    {
        List<XElem> letters = _text.LettersOf(style, withDefault: true), paragraphs = _text.ParagraphsOf(style, withDefault: true);
        if (_styles.Default("graphic")?.Element is { } d)
        {
            if (d.Child("style:text-properties") is { } t && !letters.Contains(t)) letters.Add(t);
            if (d.Child("style:paragraph-properties") is { } p && !paragraphs.Contains(p)) paragraphs.Add(p);
        }
        return (letters, paragraphs);
    }

    private static bool Shows(OdfListLevel? l) => l is not null && (l.IsBullet || l.IsPicture || l.NumFormat.Length > 0);

    private string Level(int level, List<XElem> letters, List<XElem> paragraphs, OdfListLevel? list) =>
        _text.Paragraph($"a:lvl{level + 1}pPr", paragraphs, Shows(list) ? new OdfShapeText.ListPlace(level, list, true, null) : null, Letters(letters), true);

    /// <summary>a:defRPr with all a level needs: size and color are always said.</summary>
    private string Letters(List<XElem> groups)
    {
        var xml = _text.Letters("a:defRPr", groups);
        if (!xml.Contains(" sz=", StringComparison.Ordinal)) xml = xml.Insert(9, " sz=\"1800\"");
        if (xml.Contains("<a:solidFill>", StringComparison.Ordinal) || xml.Contains("<a:noFill/>", StringComparison.Ordinal)) return xml;
        const string text = "<a:solidFill><a:schemeClr val=\"tx1\"/></a:solidFill>";
        var end = xml.IndexOf('>');
        return xml[end - 1] == '/' ? $"{xml[..(end - 1)]}>{text}</a:defRPr>" : xml.Insert(end + 1, text);
    }

    /// <summary>Nine levels that look the same.</summary>
    private string[] Same((List<XElem> Letters, List<XElem> Paragraphs) look) => [.. Enumerable.Range(0, 9).Select(i => Level(i, look.Letters, look.Paragraphs, null))];

    /// <summary>
    /// The levels of a place: from the named styles of the master page, or, where a file has none, from the sample text that stands in the
    /// place.
    /// </summary>
    private string[] LevelsOf(OdfMasterPage page, string kind, OdfShape? shape)
    {
        var levels = new string[9];
        Array.Fill(levels, "");
        var outline = kind == "outline";
        var named = StyleOf(page, outline ? "outline1" : kind);
        if (named is not null)
        {
            var list = ListOf(shape?.Look.Style) ?? ListOf(named);
            List<XElem> letters = shape is null ? [] : _text.LettersOf(shape.Look.Style, static s => !s.Automatic), paragraphs = shape is null ? [] : _text.ParagraphsOf(shape.Look.Style, static s => !s.Automatic);
            for (var i = 0; i < 9; i++)
            {
                var under = Whole(outline ? StyleOf(page, $"outline{i + 1}") ?? named : named);
                levels[i] = Level(i, [.. letters, .. under.Letters], [.. paragraphs, .. under.Paragraphs], outline ? list?.Levels[i + 1] : null);
            }
            return levels;
        }
        if (shape?.Text is null) return levels;
        var below = Whole(shape.Look.Style);
        Collect(shape.Text, -1, null, 0);
        // deeper levels go on like the last one that is shown
        for (var i = 1; i < 9; i++)
            if (levels[i].Length == 0) levels[i] = levels[i - 1].Replace($"a:lvl{i}pPr", $"a:lvl{i + 1}pPr", StringComparison.Ordinal);
        return levels;

        void Collect(XElem e, int depth, OdfListStyle? list, int deep)
        {
            if (deep > 40) return;
            foreach (var c in e.Children)
                if (c.Name is "text:p" or "text:h")
                {
                    var at = Math.Clamp(depth, 0, 8);
                    if (levels[at].Length > 0) continue;
                    var style = _styles.Find("paragraph", c["text:style-name"], shape.Scope);
                    var letters = c.Child("text:span") is { } span ? _text.LettersOf(_styles.Find("text", span["text:style-name"], shape.Scope)) : [];
                    levels[at] = Level(at, [.. letters, .. _text.LettersOf(style), .. below.Letters], [.. _text.ParagraphsOf(style), .. below.Paragraphs], depth < 0 ? null : list?.Levels[at + 1]);
                }
                else if (c.Name == "text:list") Collect(c, depth + 1, _styles.FindList(c["text:style-name"], shape.Scope) ?? list, deep + 1);
                else if (c.Name is "text:list-item" or "text:list-header") Collect(c, depth, list, deep + 1);
        }
    }

    // ───────────── masters ─────────────

    /// <summary>The kind of placeholder for a presentation:class.</summary>
    private static string? TypeOf(string? kind) => kind switch
    {
        "title" => "title", "subtitle" => "subTitle", "outline" or "text" or "notes" => "body", "object" => "", "graphic" => "pic", "chart" => "chart", "table" => "tbl", "orgchart" => "dgm", "page" => "sldImg", "header" => "hdr", "footer" => "ftr", "date-time" => "dt", "page-number" => "sldNum", _ => null,
    };

    /// <summary>p:bg for a page with a fill of its own; "" when it has none.</summary>
    private string Background(OdfStyle? style, string part)
    {
        const string group = "style:drawing-page-properties";
        if (_styles.Get(style, group, "draw:fill", false) is null or "none") return "";
        // the attributes are those of shapes, in another element
        var e = _styles.Chain(style, false).Select(s => s.Element.Child(group)).First(g => g?["draw:fill"] is not null)!;
        var like = new OdfStyle { Name = style!.Name, Family = "graphic", Element = XElem.Around("style:style", new XElem { Name = "style:graphic-properties", Attrs = e.Attrs, ChildList = [.. e.Children] }), Automatic = true, Scope = style.Scope };
        return Paper(like, part);
    }

    private string Paper(OdfStyle style, string part) =>
        _shapes.Paint.Fill(new OdfGraphics(_styles, style), part, Units.EmuToPt(_width), Units.EmuToPt(_height), true) is { Length: > 0 } xml && xml != "<a:noFill/>" ? $"<p:bg><p:bgPr>{xml}<a:effectLst/></p:bgPr></p:bg>" : "";

    private string MasterBackground(OdfMasterPage page, string part) => Background(_styles.Find("drawing-page", page.Element["draw:style-name"], OdfScope.Styles), part) is { Length: > 0 } own ? own
        // older files keep it in a style of its own
        : StyleOf(page, "background") is { } old ? Paper(old, part) : "";

    private List<OdfShape> ShapesOf(XElem page, OdfScope scope, string part)
    {
        _part = part;
        return _shapes.ReadAll(page, scope, part);
    }

    private (string Name, string[] Colors)? ThemeOf(DeckMaster m) => DeckTheme.Read(m.Page.Element) ?? DeckTheme.Read(_document.StylesRoot.Child("office:styles")) ?? DeckTheme.Read(_document.StylesRoot.Child("office:master-styles"));

    private static string? FontIn(string level)
    {
        const string mark = "<a:latin typeface=\"";
        var at = level.IndexOf(mark, StringComparison.Ordinal);
        return at < 0 ? null : XmlText.Decode(level[(at + mark.Length)..level.IndexOf('"', at + mark.Length)]);
    }

    /// <summary>The fonts of the theme under the names the theme gives them.</summary>
    private static string Themed(DeckMaster m, string xml) => xml.Replace($"<a:latin typeface=\"{XmlText.Attr(m.MinorFont)}\"/>", "<a:latin typeface=\"+mn-lt\"/>", StringComparison.Ordinal).Replace($"<a:latin typeface=\"{XmlText.Attr(m.MajorFont)}\"/>", "<a:latin typeface=\"+mj-lt\"/>", StringComparison.Ordinal);

    private void WriteMaster(DeckMaster m)
    {
        var n = _masters.IndexOf(m) + 1;
        m.Part = $"ppt/slideMasters/slideMaster{n}.xml";
        m.Theme = $"ppt/theme/theme{n}.xml";
        _package.AddRel(m.Part, "theme", m.Theme);
        var themed = ThemeOf(m);
        _shapes.Paint.ThemeColors = themed is not null;
        _text.Face = null;
        var shapes = ShapesOf(m.Page.Element, OdfScope.Styles, m.Part);
        OdfShape? Of(string kind) => shapes.Find(s => s.Element["presentation:class"] == kind);
        string[] title = LevelsOf(m.Page, "title", Of("title")), text = LevelsOf(m.Page, "outline", Of("outline"));
        m.MinorFont = FontIn(text[0]) ?? FontIn(_plain[0]) ?? "Liberation Sans";
        m.MajorFont = FontIn(title[0]) ?? m.MinorFont;
        m.Title = new OdfLevels([.. title.Select(l => l.Replace($"<a:latin typeface=\"{XmlText.Attr(m.MajorFont)}\"/>", "<a:latin typeface=\"+mj-lt\"/>", StringComparison.Ordinal))], _plain);
        m.Text = new OdfLevels([.. text.Select(l => Themed(m, l))], _plain);
        m.Background = MasterBackground(m.Page, m.Part);

        var (name, colors) = themed ?? (m.Page.DisplayName, [.. ThemeXml.OfficeColors]);
        if (themed is null)
        {
            // the two colors new text and new slides have
            Rgba paper = ColorIn(m.Background) ?? Rgba.White, ink = ColorIn(m.Text[0]) ?? Rgba.Black;
            m.IsDark = paper.Luma < ink.Luma;
            if (Math.Abs(paper.Luma - ink.Luma) < 0.2) (paper, ink, m.IsDark) = (Rgba.White, Rgba.Black, false);
            (colors[0], colors[1]) = m.IsDark ? (paper.Hex, ink.Hex) : (ink.Hex, paper.Hex);
            FindAccents(colors);
        }
        _package.SetText(m.Theme, ThemeXml.Build(name, name, colors, name, m.MajorFont, m.MinorFont), ContentTypes.Theme);
        FollowFonts(m);

        var tree = Tree(shapes, null, (s, kind) =>
        {
            var type = TypeOf(kind);
            if (type is null or "sldImg") return null;
            if (type is "subTitle" or "" or "pic" or "chart" or "tbl" or "dgm") type = "body";
            // a master has one of each
            if (m.Places.Exists(p => p.Type == type)) return null;
            var levels = type switch { "title" => m.Title, "body" => m.Text, _ => new OdfLevels([.. LevelsOf(m.Page, kind, s).Select(l => Themed(m, l))], _plain) };
            var place = new DeckPlace(type, type == "title" ? 0 : (uint)m.Places.Count + 1, kind, s.Box, levels, s.Body, s.Fill + s.Line + s.Effects);
            m.Places.Add(place);
            var words = type switch { "title" => Paragraph(_words.EditTitle, 0), "body" => string.Concat(_words.EditText.Select(Paragraph)), "sldNum" => FooterText(type, "", "‹#›"), _ => null };
            return (place, type is "title" or "body" ? "" : place.Levels[0], words);
        });
        // a master page without places for text (drawings made into presentations) gets the usual ones, so that slides can be added
        if (!m.Places.Exists(static p => p.Type == "title")) tree += Added(m, "title", "title", new OdfBox(_width / 20, _height / 25, _width * 9 / 10, _height / 6), m.Title, 9000);
        if (!m.Places.Exists(static p => p.Type == "body")) tree += Added(m, "body", "outline", new OdfBox(_width / 20, _height / 4, _width * 9 / 10, _height * 2 / 3), m.Text, 9001);
        var map = m.IsDark ? "bg1=\"dk1\" tx1=\"lt1\" bg2=\"dk2\" tx2=\"lt2\"" : "bg1=\"lt1\" tx1=\"dk1\" bg2=\"lt2\" tx2=\"dk2\"";
        var background = m.Background.Length > 0 ? m.Background : "<p:bg><p:bgPr><a:solidFill><a:schemeClr val=\"bg1\"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>";
        _package.SetText(m.Part, DeckXml.Page("p:sldMaster", " preserve=\"1\"", "", background, tree, $"<p:clrMap {map} accent1=\"accent1\" accent2=\"accent2\" accent3=\"accent3\" accent4=\"accent4\" accent5=\"accent5\" accent6=\"accent6\" hlink=\"hlink\" folHlink=\"folHlink\"/><p:sldLayoutIdLst/>"
            + $"<p:txStyles><p:titleStyle>{m.Title[0]}</p:titleStyle><p:bodyStyle>{m.Text.Xml}</p:bodyStyle><p:otherStyle>{_plain.Xml}</p:otherStyle></p:txStyles>"), ContentTypes.Master);
        foreach (var (page, type) in m.Pages) WriteLayoutPage(m, page, type);
    }

    /// <summary>PowerPoint does not write the theme, but what it made of it: the colors in its table styles and in the look of new shapes.</summary>
    private void FindAccents(string[] colors)
    {
        if (!_shapes.Paint.IsOffice) return;
        if (OdfUnits.Hex(_styles.Default("graphic")?.Element.Child("style:graphic-properties")?["draw:fill-color"]) is { } first) colors[4] = first;
        foreach (var t in _document.StylesRoot.Child("office:styles")?.ChildrenNamed("table:table-template") ?? [])
        {
            if (TableStyles.All.FirstOrDefault(s => s.Id == t["table:name"]) is not { Accent: > 0 } known || known.Name.StartsWith("Medium Style 4", StringComparison.Ordinal) || known.Group is "best" or "dark") continue;
            if (_styles.Find("table-cell", t.Child("table:first-row")?["table:style-name"], OdfScope.Styles)?.Element.Child("style:table-cell-properties") is not { } head) continue;
            if ((OdfUnits.Hex(head["fo:background-color"]) ?? (known.Name.StartsWith("Light Style", StringComparison.Ordinal) && head["fo:border-bottom"] is { } line ? OdfPaint.BorderOf(line).Color.Hex : null)) is { } color) colors[3 + known.Accent] = color;
        }
    }

    private void FollowFonts(DeckMaster m) => _text.Face = f => f == m.MinorFont ? "+mn-lt" : f == m.MajorFont ? "+mj-lt" : f;

    /// <summary>The first plain color in a piece of DrawingML.</summary>
    private static Rgba? ColorIn(string xml)
    {
        const string mark = "<a:solidFill><a:srgbClr val=\"";
        var at = xml.IndexOf(mark, StringComparison.Ordinal);
        return at < 0 ? null : Rgba.Parse(xml.Substring(at + mark.Length, 6));
    }

    private string Paragraph(string words, int level) => $"<a:p>{(level == 0 ? "" : $"<a:pPr lvl=\"{level}\"/>")}<a:r><a:rPr lang=\"{_language}\"/><a:t>{XmlText.Content(words)}</a:t></a:r></a:p>";

    private string Added(DeckMaster m, string type, string kind, OdfBox box, OdfLevels levels, int id)
    {
        var title = type == "title";
        var place = new DeckPlace(type, title ? 0 : (uint)m.Places.Count + 1, kind, box, levels, $"<a:bodyPr{(title ? " anchor=\"ctr\"" : "")}><a:normAutofit/></a:bodyPr>", "");
        m.Places.Add(place);
        return DeckXml.Place(DeckXml.Names(id, title ? _words.Title : _words.Text), place.Xml, box.Xml() + "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>", place.Body, "", title ? Paragraph(_words.EditTitle, 0) : string.Concat(_words.EditText.Select(Paragraph)));
    }

    // ───────────── layouts ─────────────

    private string NewLayoutPart(DeckMaster m)
    {
        var part = $"ppt/slideLayouts/slideLayout{++_layoutCount}.xml";
        _package.AddRel(part, "slideMaster", m.Part);
        return part;
    }

    private static DeckPlace? Under(DeckMaster m, string type) => m.Places.Find(p => p.Type == (type is "title" or "ctrTitle" ? "title" : type is "dt" or "ftr" or "sldNum" or "hdr" ? type : "body"));

    /// <summary>A layout that has a page of its own.</summary>
    private void WriteLayoutPage(DeckMaster m, OdfMasterPage page, string type)
    {
        var part = NewLayoutPart(m);
        var places = new List<DeckPlace>();
        var shapes = ShapesOf(page.Element, OdfScope.Styles, part);
        // what comes from the master stands on the page again, on a layer that says so
        var repeated = shapes.RemoveAll(static s => s.Element["draw:layer"] is { } l && l.StartsWith("Master", StringComparison.Ordinal) && l.EndsWith("-bg", StringComparison.Ordinal)) > 0;
        var index = 1u;
        var tree = Tree(shapes, m, (s, kind) =>
        {
            if (TypeOf(kind) is not { } t || t == "sldImg") return null;
            if (t == "title" && type == "title") t = "ctrTitle";
            // text and "anything" are told apart by the layout
            if (kind == "outline" && type is "obj" or "twoObj" or "twoTxTwoObj" or "objTx") t = "";
            if (Under(m, t) is not { } under) return null;
            string[] all = [.. LevelsOf(page, kind, s).Select(l => Themed(m, l))];
            var levels = string.Concat(all.Where((l, i) => l != under.Levels[i]));
            var title = t is "title" or "ctrTitle";
            var place = new DeckPlace(t, title ? 0 : under.IsFooter ? 9 + index++ : index++, kind, s.Box, new OdfLevels(all, under.Levels), s.Body, s.Fill + s.Line + s.Effects);
            places.Add(place);
            var words = title ? Paragraph(_words.EditTitle, 0) : t == "subTitle" ? Paragraph(_words.EditSubtitle, 0) : t == "sldNum" ? FooterText(t, "", "‹#›") : under.IsFooter ? null : string.Concat(_words.EditText.Select(Paragraph));
            return (place, levels, words);
        });
        var background = MasterBackground(page, part);
        if (background == m.Background) background = "";
        var name = page.Element["style:display-name"];
        if (name is null && OfficeName().Match(page.Name) is { Success: true } match)
            name = _document.StylesRoot.Child("office:styles")?.ChildrenNamed("style:presentation-page-layout").FirstOrDefault(l => l["style:name"] == $"Master{match.Groups[1].Value}-PPL{match.Groups[2].Value}")?["style:display-name"] ?? page.Name[match.Length..].Replace('-', ' ');
        // nothing of the master stands there although it has something: the layout hides it
        var hides = !repeated && _hasBackdrop.Contains(m.Part);
        _package.SetText(part, DeckXml.Page("p:sldLayout", (IsUsual(type) ? $" type=\"{type}\"" : "") + " preserve=\"1\"" + (hides ? " showMasterSp=\"0\"" : ""), name ?? page.DisplayName, background, tree, DeckXml.Inherit), ContentTypes.Layout);
        var layout = new DeckLayout { Part = part, Places = places, Background = background.Length > 0 ? background : m.Background, Key = "page:" + page.Name };
        m.Layouts.Add(layout);
        m.ByPage[page.Name] = layout;
    }

    /// <summary>Masters with shapes that show behind their slides.</summary>
    private readonly HashSet<string> _hasBackdrop = new(StringComparer.Ordinal);

    private static bool IsUsual(string type) => type is "title" or "obj" or "secHead" or "twoObj" or "twoTxTwoObj" or "titleOnly" or "blank" or "objTx" or "picTx" or "vertTx" or "vertTitleAndTx" or "tx" or "tbl" or "chart";

    /// <summary>The layout for a slide of a master page without layouts: one for every set of places slides have.</summary>
    private DeckLayout LayoutFor(DeckMaster m, List<(string Type, string Class, OdfBox Box)> wanted)
    {
        var key = string.Join('|', wanted.Select(static w => w.Type));
        if (wanted is [{ Type: "" }, ..]) key = "|" + key;
        if (m.Layouts.Find(l => l.Key == key) is { } known) return known;
        if (m.Layouts.Count >= 100) return m.Layouts[0];
        var (type, name) = key switch { "ctrTitle|subTitle" => ("title", 0), "title|" => ("obj", 1), "title||" => ("twoObj", 3), "title" => ("titleOnly", 5), "" => ("blank", 6), _ => ("", -1) };
        return MakeLayout(m, key, type, name >= 0 ? _words.Layouts[name] : $"{_words.NewLayout} {m.Layouts.Count + 1}", wanted);
    }

    /// <summary>What a user wants for new slides, whatever the slides of the file have.</summary>
    private void StandardLayouts(DeckMaster m)
    {
        if (m.Pages.Count > 0) return;
        OdfBox title = m.Places.First(static p => p.Type == "title").Box, body = m.Places.First(static p => p.Type == "body").Box;
        var half = (body.Width - _width / 60) / 2;
        LayoutFor(m, [("ctrTitle", "title", new OdfBox(title.X, _height * 3 / 10, title.Width, _height / 5)), ("subTitle", "subtitle", new OdfBox(body.X, _height * 11 / 20, body.Width, _height / 4))]);
        LayoutFor(m, [("title", "title", title), ("", "outline", body)]);
        LayoutFor(m, [("title", "title", title), ("", "outline", body with { Width = half }), ("", "outline", body with { X = body.X + body.Width - half, Width = half })]);
        LayoutFor(m, [("title", "title", title)]);
        LayoutFor(m, []);
    }

    private DeckLayout MakeLayout(DeckMaster m, string key, string type, string name, List<(string Type, string Class, OdfBox Box)> wanted)
    {
        var part = NewLayoutPart(m);
        var places = new List<DeckPlace>();
        var sb = new StringBuilder();
        var id = 1;
        var index = 0u;
        foreach (var (kind, cls, box) in wanted)
        {
            var under = Under(m, kind)!;
            var levels = under.Levels;
            var own = "";
            if (kind == "subTitle" && LevelsOf(m.Page, "subtitle", null) is [{ Length: > 0 }, ..] all)
            {
                all = [.. all.Select(l => Themed(m, l))];
                (levels, own) = (new OdfLevels(all, under.Levels), string.Concat(all));
            }
            var title = kind is "title" or "ctrTitle";
            var place = new DeckPlace(kind, title ? 0 : ++index, cls, box, levels, under.Body, under.Paint);
            places.Add(place);
            var (called, words) = title ? (_words.Title, Paragraph(_words.EditTitle, 0)) : kind == "subTitle" ? (_words.Subtitle, Paragraph(_words.EditSubtitle, 0)) : (_words.Content, string.Concat(_words.EditText.Select(Paragraph)));
            id++;
            sb.Append(DeckXml.Place(DeckXml.Names(id, $"{called} {id - 1}"), place.Xml, place.IsNear(under.Box) ? "" : box.Xml(), "<a:bodyPr/>", own, words));
        }
        foreach (var p in m.Places.Where(static p => p.IsFooter && p.Type != "hdr"))
        {
            var place = p with { Index = 9 + ++index };
            places.Add(place);
            id++;
            sb.Append(DeckXml.Place(DeckXml.Names(id, $"{FooterName(p.Type)} {id - 1}"), place.Xml, "", "<a:bodyPr/>", "", FooterText(p.Type, "", "‹#›")));
        }
        _package.SetText(part, DeckXml.Page("p:sldLayout", (type.Length == 0 ? "" : $" type=\"{type}\"") + " preserve=\"1\"", name, "", sb.ToString(), DeckXml.Inherit), ContentTypes.Layout);
        var layout = new DeckLayout { Part = part, Key = key, Places = places, Background = m.Background };
        m.Layouts.Add(layout);
        return layout;
    }

    private string FooterName(string type) => type == "dt" ? _words.Date : type == "ftr" ? _words.Footer : _words.Number;

    /// <summary>The paragraph of a date, footer or number.</summary>
    /// <param name="text">"datetime1|24.12.2026" for a field, else plain words behind a bar.</param>
    private string FooterText(string type, string text, string number)
    {
        string Special(string kind, string shown) => $"<a:fld id=\"{OdfShapeText.FieldId(kind)}\" type=\"{kind}\"><a:rPr lang=\"{_language}\"/><a:t>{XmlText.Content(shown)}</a:t></a:fld>";
        var bar = text.IndexOf('|');
        var words = text[(bar + 1)..];
        var inside = type == "sldNum" ? Special("slidenum", number) : bar > 0 ? Special(text[..bar], words) : words.Length == 0 ? "" : $"<a:r><a:rPr lang=\"{_language}\"/><a:t>{XmlText.Content(words)}</a:t></a:r>";
        return $"<a:p>{inside}<a:endParaRPr lang=\"{_language}\"/></a:p>";
    }
}
