using System.Collections.Immutable;
using System.Globalization;
using System.Text.RegularExpressions;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Resolve;

namespace BetterNotepad.Slides.Editing;

// The look of the whole: slide size, backgrounds, theme, date, footer and numbers.
public sealed partial class PresentationEditor
{
    // ───────────── background ─────────────

    private static SlidePage WithBackground(SlidePage page, string? fill) => page.Change((e, root) => e.Set(root.Child("p:cSld")!, "p:bg", fill is null ? null : $"<p:bg><p:bgPr>{fill}<a:effectLst/></p:bgPr></p:bg>", Orders.Common));

    private IReadOnlyList<SlidePage> DesignPages => Page is SlideLayout or SlideMaster ? [Page] : [.. SelectedSlides];

    /// <summary>The background of the selected slides (or the layout / master in front); null = that of the layout again.</summary>
    public void SetBackground(FillSpec? fill)
    {
        var d = Presentation;
        foreach (var page in DesignPages)
            if (page.Problem is null && (fill is not null || page is not SlideMaster)) d = d.With(WithBackground(page, fill is null ? null : Specs(page.Part).Fill(fill)));
        Apply(SlideEditKind.Background, d);
    }

    /// <summary>The background of the slide in front for all: it goes into the master.</summary>
    public void SetBackgroundForAll(FillSpec fill)
    {
        if (Page is not { } front || Presentation.MasterOf(front) is not { } master) return;
        var d = Presentation.With(WithBackground(master, Specs(master.Part).Fill(fill)));
        foreach (var l in master.Layouts)
            if (l.Problem is null && l.Background is not null) d = d.With(WithBackground(l, null));
        foreach (var s in Presentation.Slides)
            if (s.Problem is null && s.Background is not null && Presentation.MasterOf(s)?.Part == master.Part) d = d.With(WithBackground(s, null));
        Apply(SlideEditKind.Background, d);
    }

    /// <summary>Shapes of the master behind the selected slides on or off.</summary>
    public void ShowMasterShapes(bool shown)
    {
        var d = Presentation;
        foreach (var page in DesignPages)
            if (page is not SlideMaster && page.Problem is null) d = d.With(page.Change((e, root) => e.SetAttribute(root, "showMasterSp", shown ? null : "0")));
        Apply(SlideEditKind.Background, d);
    }

    // ───────────── theme ─────────────

    /// <param name="part">
    /// "a:clrScheme" or "a:fontScheme": what the page in front has of its own of that goes, or nothing would be seen of the change. Null for a
    /// whole theme: as in PowerPoint all slides of the master lose colors of their own, but keep fonts and formats; layouts keep theirs.
    /// </param>
    private void ChangeTheme(string? part, Func<ThemePart, ThemePart> change)
    {
        if (Page is not { } front || Presentation.MasterOf(front) is not { } master || master.Theme.Part.Length == 0) return;
        var next = change(master.Theme);
        var d = ReferenceEquals(next, master.Theme) ? Presentation : Presentation.With(master.With(master.Loaded with { Theme = next }));
        if (part is null)
        {
            // slides nobody has looked at yet are only read when they have something of their own
            foreach (var slide in d.Slides)
                if ((slide.IsLoaded ? slide.ThemeOverride is not null : Package.PartByKind(slide.Part, "themeOverride") is not null) && d.MasterOf(slide)?.Part == master.Part) Without(slide, "a:clrScheme");
        }
        else if ((front.ThemeOverride is not null ? front : front is Slide s ? d.LayoutOf(s) : null) is { } holder) Without(holder, part);
        if (!ReferenceEquals(d, Presentation)) Apply(SlideEditKind.Theme, d);

        void Without(SlidePage page, string name)
        {
            if (page is not { Problem: null, ThemeOverride: { } own } || own.Element.Child(name) is null) return;
            var left = own.Change((e, root) => e.Remove(root.Child(name)!));
            d = d.With(page.With(page.Content.WithOverride(left.Element.Children.Count > 0 ? left : null)));
        }
    }

    /// <summary>Colors of the theme of the page in front's master.</summary>
    public void SetColors(ColorScheme colors) => ChangeTheme("a:clrScheme", t => t.Change((e, root) =>
    {
        if (root.Child("a:themeElements")?.Child("a:clrScheme") is { } old) e.Replace(old, ThemeXml.Colors(colors.Name, [.. colors.Colors.Select(static c => c.Hex)]));
    }));

    public void SetFonts(FontScheme fonts) => ChangeTheme("a:fontScheme", t => t.Change((e, root) =>
    {
        if (root.Child("a:themeElements")?.Child("a:fontScheme") is { } old) e.Replace(old, ThemeXml.Fonts(fonts.Name, fonts.Major, fonts.Minor, scripts: true));
    }));

    /// <summary>A whole theme (the text of a theme part) for the master of the page in front. Pictures it names stay out: for a theme with some there is the other form.</summary>
    public void SetTheme(string themeXml) => SetTheme(themeXml, Package, null);

    /// <summary>The theme of another file, with the pictures its fills are made of.</summary>
    /// <param name="part">The theme in that file, "ppt/theme/theme1.xml".</param>
    public void SetTheme(OfficePackage from, string part) => SetTheme(from.ReadText(part), from, part);

    private void SetTheme(string themeXml, OfficePackage from, string? part)
    {
        var text = PartNormalizer.Normalize(themeXml);
        var root = XmlParser.Parse(text);
        if (root.Path("a:themeElements", "a:fmtScheme") is null) throw new InvalidDataException("This is not a whole theme.");
        ChangeTheme(null, t =>
        {
            // (a part that is not there has no links; "" would be the package itself). Links of the old theme stay in the package, so that it can come back
            var moved = text[..root.Start] + new Relinker(from, part ?? "ppt/theme/nowhere.xml", Package, t.Part).Move(text[root.Start..root.End]);
            return new ThemePart(t.Part, () => moved);
        });
    }

    // ───────────── slide size ─────────────

    /// <summary>
    /// EMU. What is on slides is made smaller or larger as wished, around the middle of the slide and always in proportion; layouts and masters
    /// take the new proportions in place and size, their letters shrink with those of the slides.
    /// </summary>
    public void SetSlideSize(long width, long height, SizeScaling scaling)
    {
        var (w, h) = Presentation.SlideSize;
        if (width == w && height == h) return;
        double sx = width / (double)w, sy = height / (double)h, scale = scaling switch { SizeScaling.EnsureFit => Math.Min(sx, sy), SizeScaling.Maximize => Math.Max(sx, sy), _ => 1 };
        // letters without a size of their own follow the defaults of the presentation. Those shrink only with a slide of the same proportions,
        // so that new text on another one starts with its usual size; there the old text gets its size written down
        var defaults = scale != 1 && Math.Abs(sx - sy) < 0.001;
        var type = (width, height) switch { (9144000, 6858000) => "screen4x3", (9144000, 5143500) => "screen16x9", (9144000, 5715000) => "screen16x10", (9906000, 6858000) => "A4", _ => null };
        var before = Presentation;
        var d = Presentation.Change((e, root) => e.Set(root, "p:sldSz", string.Create(CultureInfo.InvariantCulture, $"<p:sldSz cx=\"{width}\" cy=\"{height}\"{(type is null ? "" : $" type=\"{type}\"")}/>"), Orders.Presentation));
        foreach (var m in Presentation.Masters)
        {
            if (m.Problem is null) d = d.With(d.Page(m.Part)!.With(Sized(m, stretch: true)));
            foreach (var l in m.Layouts)
                if (l.Problem is null) d = d.With(d.Page(l.Part)!.With(Sized(l, stretch: true)));
        }
        foreach (var s in Presentation.Slides)
            if (s.Problem is null) d = d.With(d.Page(s.Part)!.With(Sized(s, stretch: false)));
        if (defaults) d = d with { Root = Fragment.Parse(ScaledText(d.Root.Xml, scale)) };
        Apply(SlideEditKind.PageSetup, d, Selection);

        PageContent Sized(SlidePage page, bool stretch)
        {
            var look = PageResolver.Of(before, page);
            var shapes = page.Shapes.Select(s =>
            {
                // sizes first: they are looked up in the old shape
                if (scale != 1) s = Letters(s, look);
                if (s.OwnBox is not { } b) return s;
                ShapeBox next = stretch ? new(Near(b.X * sx), Near(b.Y * sy), Near(b.Width * sx), Near(b.Height * sy), b.Rotation, b.FlipH, b.FlipV)
                    : new(Near((b.X - w / 2.0) * scale + width / 2.0), Near((b.Y - h / 2.0) * scale + height / 2.0), Near(b.Width * scale), Near(b.Height * scale), b.Rotation, b.FlipH, b.FlipV);
                // a shape that is as high as its text: the distance to the edges does not shrink
                if (!stretch && scale != 1 && s is AutoShape { Text: { } text } own && text.Properties?.Child("a:spAutoFit") is not null && look.BodyOf(own) is var body && (body.Top + body.Bottom) * 12700 is var rim && b.Height > rim)
                    next = next with { Height = Near((b.Height - rim) * scale + rim) };
                return Placement.WithBox(s, next);
            }).ToImmutableArray();
            var content = page.Content.With(shapes);
            // the text styles of a master
            return scale == 1 || page is not SlideMaster ? content : content.Rewrite(x => x.Contains("<p:txStyles>", StringComparison.Ordinal) ? ScaledText(x, scale) : x);
        }

        // Letters, distances of lines and margins of cells; the lines of shapes and the space around text stay as they are.
        Shape Letters(Shape s, PageResolver look)
        {
            if (s is GroupShape g) return g.With([.. g.Children.Select(c => Letters(c, look))]);
            if (!defaults && s is AutoShape { Placeholder: null, Text: { } text } a && !SaysSize(text)) s = a.With(Written(text, look.StylesOf(a)));
            if (s is TableShape { Table: var t } table)
            {
                for (var r = 0; r < t.Rows.Length; r++)
                    for (var c = 0; c < t.Columns.Length; c++)
                    {
                        var cell = t[r, c];
                        if (!defaults && !SaysSize(cell.Text)) cell = cell.With(Written(cell.Text, look.LookOf(table.Table)[r, c].Styles));
                        t = t.With(r, c, cell.Change((e, x) =>
                        {
                            // the usual margins are written down, or they would be too wide for the smaller cell
                            if (x.Child("a:tcPr") is not { } p) e.Set(x, "a:tcPr", "<a:tcPr marL=\"91440\" marR=\"91440\" marT=\"45720\" marB=\"45720\"/>", ["a:txBody", "a:tcPr", "a:extLst"]);
                            else
                                foreach (var (name, usual) in new[] { ("marL", "91440"), ("marR", "91440"), ("marT", "45720"), ("marB", "45720") })
                                    if (p[name] is null) e.SetAttribute(p, name, usual);
                        }));
                    }
                s = table.With(t);
            }
            return ScaledText(s.Xml, scale) is var xml && xml != s.Xml ? ShapeReader.Read(xml) : s;
        }

        static bool SaysSize(TextBody text) => text.ListStyle?.Descendants().Any(static x => x["sz"] is not null) == true;

        static TextBody Written(TextBody text, TextStyles styles) => text.With([.. text.Paragraphs.Select(p => ParagraphEdit.Map(p, 0, p.Length, r => r.Values.Size is null ? PropsEdit.WithSize(r, styles.Of(p, r).Size) : r, true))]);

        static long Near(double v) => (long)Math.Round(v, MidpointRounding.AwayFromZero);
    }

    private static readonly Regex SizedTags = new("<(a:(?:rPr|endParaRPr|defRPr|pPr|lvl[1-9]pPr|defPPr|tab|tcPr)|a:spcPts)(?=[ />])[^>]*>", RegexOptions.CultureInvariant), Measures = new(" (sz|spc|marL|marR|marT|marB|indent|defTabSz|pos|val)=\"(-?\\d+)\"", RegexOptions.CultureInvariant);

    /// <summary>Font sizes, indents, tabs and distances of a text made larger or smaller.</summary>
    private static string ScaledText(string xml, double scale) => SizedTags.Replace(xml, tag => Measures.Replace(tag.Value, m =>
    {
        var v = Math.Round(double.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture) * scale, MidpointRounding.AwayFromZero);
        return $" {m.Groups[1].Value}=\"{(m.Groups[1].Value == "sz" ? Math.Max(v, 100) : v).ToString(CultureInfo.InvariantCulture)}\"";
    }));

    // ───────────── date, footer, number ─────────────

    /// <summary>What the slide in front shows.</summary>
    public HeaderFooter GetHeaderFooter()
    {
        if (Page is not { } page) return new HeaderFooter();
        var date = (page.FindPlaceholder("dt") as AutoShape)?.Text;
        var field = date?.Paragraphs.SelectMany(static p => p.Objects).Select(static o => o.Object).OfType<FieldObject>().FirstOrDefault(static f => f.IsDate);
        return new HeaderFooter
        {
            Number = page.FindPlaceholder("sldNum") is not null, Footer = page.FindPlaceholder("ftr") is not null, FooterText = (page.FindPlaceholder("ftr") as AutoShape)?.Text?.PlainText ?? "",
            Date = date is not null, DateType = field?.Type, DateText = field is null ? date?.PlainText ?? "" : "", Header = page.FindPlaceholder("hdr") is not null, HeaderText = (page.FindPlaceholder("hdr") as AutoShape)?.Text?.PlainText ?? "",
        };
    }

    /// <summary>Date, footer and number of the selected or all slides (and of what new slides get); with a notes page in front those of notes pages.</summary>
    public void SetHeaderFooter(HeaderFooter value, bool all, bool exceptTitleSlides)
    {
        var d = Presentation;
        if (Page is NotesPage front)
        {
            foreach (var s in d.Slides)
                if (s.Notes is { Problem: null } n && (all || n.Part == front.Part) && d.NotesMaster is { } master) d = d.With(WithFooters(n, master, value));
        }
        else
        {
            foreach (var s in all ? d.Slides : [.. SelectedSlides])
                if (s.Problem is null && Presentation.LayoutOf(s) is { } layout) d = d.With(WithFooters(s, layout, exceptTitleSlides && layout.LayoutType == "title" ? new HeaderFooter() : value));
            if (all)
            {
                d = d.Change((e, root) => e.SetAttribute(root, "showSpecialPlsOnTitleSld", exceptTitleSlides ? "0" : null));
                // new slides, also those PowerPoint adds, take them from the layouts
                foreach (var pattern in d.Masters.Cast<SlidePage>().Concat(d.Masters.SelectMany(static m => m.Layouts)).ToList())
                    if (pattern.Problem is null) d = d.With(WithSwitches(d.Page(pattern.Part)!, value));
            }
        }
        Apply(SlideEditKind.HeaderFooter, d, Selection);
    }

    /// <summary>The page with just the footers wished; what its layout has no place for stays out.</summary>
    private SlidePage WithFooters(SlidePage page, SlidePage patterns, HeaderFooter v)
    {
        foreach (var (type, on) in new[] { ("dt", v.Date), ("ftr", v.Footer), ("sldNum", v.Number), ("hdr", v.Header) })
        {
            var there = page.FindPlaceholder(type) as AutoShape;
            if (!on)
            {
                if (there is not null) page = Remove(page, [there.Id]);
                continue;
            }
            if (there is null)
            {
                if (patterns.FindPlaceholder(type) is not { } pattern) continue;
                var id = page.FreeId();
                there = (AutoShape)EmptyPlaceholder(pattern, id, NameLike(pattern, id));
                page = page.With(page.Shapes.Add(there));
            }
            if (Filled(there.Text!, type, v, page is Slide s ? Presentation.NumberOf(Presentation.IndexOf(s.Part)) : null) is { } made) page = page.WithShape(there.Id, x => ((AutoShape)x).With(made));
        }
        return page;
    }

    /// <summary>The text of a date, footer, number or header; null when it is there already.</summary>
    private TextBody? Filled(TextBody was, string type, HeaderFooter v, int? number)
    {
        var first = was.Paragraphs[0];
        var props = first.Length > 0 ? first.PropsAt(0) : first.EndProps.Xml.Length > 0 ? first.EndProps : RunProps.From($"<a:rPr lang=\"{NewLanguage}\"/>");
        var field = type == "sldNum" ? "slidenum" : type == "dt" ? v.DateType : null;
        if (field is not null && was.Paragraphs.SelectMany(static p => p.Objects).Any(o => o.Object is FieldObject f && f.Type == field)) return null;
        var text = type switch { "ftr" => v.FooterText, "hdr" => v.HeaderText, _ => v.DateText };
        var empty = new TextParagraph("", [], [], first.Props, props);
        return was.With([field is null ? ParagraphEdit.Insert(empty, 0, Clean(text).Replace('\r', ' '), props) : ParagraphEdit.Insert(empty, 0, NewField(field, props.Values.Language, number), props)]);
    }

    /// <summary>A layout or master that says which footers its new slides get, and what is in them.</summary>
    private SlidePage WithSwitches(SlidePage page, HeaderFooter v)
    {
        page = page.Change((e, root) => e.Set(root, "p:hf", $"<p:hf{(v.Number ? "" : " sldNum=\"0\"")} hdr=\"0\"{(v.Footer ? "" : " ftr=\"0\"")}{(v.Date ? "" : " dt=\"0\"")}/>", Orders.Page));
        foreach (var (type, on) in new[] { ("dt", v.Date), ("ftr", v.Footer) })
            if (on && page.FindPlaceholder(type) is AutoShape { Text: { } text } there && Filled(text, type, v, null) is { } made) page = page.WithShape(there.Id, x => ((AutoShape)x).With(made));
        return page;
    }

    private FieldObject NewField(string type, string? language, int? number)
    {
        var field = new FieldObject { Type = type, Shown = "", Xml = Writing.PageXml.Field(type, language ?? "en-US", "") };
        var shown = FieldText.Of(field, number, _clock.GetLocalNow().DateTime, language);
        return new FieldObject { Type = type, Shown = shown, Xml = Writing.PageXml.Field(type, language ?? "en-US", shown) };
    }

    /// <summary>The number the first slide has.</summary>
    public void SetFirstNumber(int number) => Apply(SlideEditKind.PageSetup, Presentation.Change((e, root) => e.SetAttribute(root, "firstSlideNum", number == 1 ? null : Math.Clamp(number, 0, 9999).ToString(CultureInfo.InvariantCulture))), Selection);

    /// <summary>"The title slide has no number and the next one is 1": are the slides set up like that?</summary>
    public bool NumbersStartAfterTitle => Presentation is { FirstNumber: 0, Slides: [var first, ..] } && first.FindPlaceholder("sldNum") is null;

    /// <summary>Sets that up in one step, or takes it back.</summary>
    public void SetNumbersStartAfterTitle(bool on)
    {
        var d = Presentation.Change((e, root) =>
        {
            e.SetAttribute(root, "firstSlideNum", on ? "0" : null);
            e.SetAttribute(root, "showSpecialPlsOnTitleSld", on ? "0" : null);
        });
        for (var i = 0; i < d.Slides.Length; i++)
        {
            var s = d.Slides[i];
            if (s.Problem is not null || d.LayoutOf(s) is not { } layout) continue;
            var has = s.FindPlaceholder("sldNum");
            // the first slide has none, all others have one
            if (i == 0 && on)
            {
                if (has is not null) d = d.With(Remove(s, [has.Id]));
            }
            else if (has is null && layout.FindPlaceholder("sldNum") is { } pattern)
            {
                var id = s.FreeId();
                var made = (AutoShape)EmptyPlaceholder(pattern, id, NameLike(pattern, id));
                var props = made.Text!.Paragraphs[0].EndProps;
                d = d.With(s.With(s.Shapes.Add(made.With(made.Text.With([ParagraphEdit.Insert(new TextParagraph("", [], [], ParaProps.Empty, props), 0, NewField("slidenum", props.Values.Language, d.NumberOf(i)), props)])))));
            }
        }
        // where layouts say what new slides get, the number belongs to it now
        if (on)
            foreach (var pattern in d.Masters.Cast<SlidePage>().Concat(d.Masters.SelectMany(static m => m.Layouts)).ToList())
                if (pattern is { Problem: null, HasSwitches: true, Switches.Number: false }) d = d.With(d.Page(pattern.Part)!.Change((e, root) => e.SetAttribute(root.Child("p:hf")!, "sldNum", null)));
        Apply(SlideEditKind.HeaderFooter, d, Selection);
    }
}
