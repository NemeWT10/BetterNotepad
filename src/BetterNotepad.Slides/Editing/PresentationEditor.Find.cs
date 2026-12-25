using System.Text.RegularExpressions;
using BetterNotepad.Office;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Editing;

// What goes through the whole presentation: finding, replacing, one language, one font for another. And the format painter.
public sealed partial class PresentationEditor
{
    // ───────────── find and replace ─────────────

    /// <summary>All places in reading order: slide by slide, each followed by its notes.</summary>
    public IReadOnlyList<TextRange> Find(FindOptions options, CancellationToken cancel = default) => Find(Presentation, options, cancel);

    public static IReadOnlyList<TextRange> Find(Presentation presentation, FindOptions options, CancellationToken cancel = default)
    {
        var found = new List<TextRange>();
        if (options.Pattern.Length == 0 || PatternOf(options) is not { } pattern) return found;
        if (options.Within is { } within)
        {
            if (TextOf(presentation, within.Text) is { } body) Search(within.Text, body, within.Start, within.End);
            return found;
        }
        IEnumerable<SlidePage> pages = presentation.Slides.SelectMany(s => options.Notes && s.Notes is { } n ? new SlidePage[] { s, n } : [s]);
        if (options.Masters) pages = pages.Concat(presentation.Masters.SelectMany(static m => m.Layouts.Cast<SlidePage>().Prepend(m)));
        foreach (var page in pages)
        {
            cancel.ThrowIfCancellationRequested();
            foreach (var (text, body) in TextsOf(page)) Search(text, body, new TextPosition(text, 0, 0), new TextPosition(text, body.Paragraphs.Length - 1, body.Paragraphs[^1].Length));
        }
        return found;

        void Search(TextRef text, TextBody body, TextPosition from, TextPosition to)
        {
            for (var i = from.Paragraph; i <= to.Paragraph; i++)
            {
                var s = body.Paragraphs[i].Text;
                int start = i == from.Paragraph ? from.Offset : 0, end = i == to.Paragraph ? to.Offset : s.Length;
                foreach (Match m in pattern.Matches(s))
                    if (m.Length > 0 && m.Index >= start && m.Index + m.Length <= end) found.Add(new TextRange(new TextPosition(text, i, m.Index), new TextPosition(text, i, m.Index + m.Length)));
            }
        }
    }

    /// <summary>Null for a pattern that is no valid expression.</summary>
    private static Regex? PatternOf(FindOptions o)
    {
        try
        {
            var text = o.Regex ? o.Pattern : Regex.Escape(o.Pattern);
            if (o.WholeWords) text = $@"(?<!\w)(?:{text})(?!\w)";
            return new Regex(text, (o.MatchCase ? RegexOptions.None : RegexOptions.IgnoreCase) | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(2));
        }
        catch (ArgumentException)
        {
            return null;
        }
    }

    /// <summary>Selects the next place after the selection, from the beginning again at the end; false when there is none.</summary>
    public bool FindNext(FindOptions options, bool back = false)
    {
        var all = Find(options).ToList();
        if (all.Count == 0) return false;
        var pages = Presentation.Slides.SelectMany(static s => new[] { s.Part, s.Notes?.Part }).ToList();
        var here = Selection.Text;
        // the present place in reading order; a page without a caret counts as its beginning (backwards: its end)
        var now = here is { } h ? Order(back ? h.Start : h.End) : (pages.IndexOf(Selection.Page), back ? int.MaxValue : -1, 0, 0);
        var at = back ? all.FindLastIndex(r => Order(r.End).CompareTo(now) <= 0) : all.FindIndex(r => Order(r.Start).CompareTo(now) >= 0);
        Select(all[at >= 0 ? at : back ? all.Count - 1 : 0]);
        return true;

        (int Page, int Text, int Paragraph, int Offset) Order(TextPosition p)
        {
            var texts = Presentation.Page(p.Text.Page) is { } page ? TextsOf(page).Select(static t => t.Ref).ToList() : [];
            return (pages.IndexOf(p.Text.Page), texts.IndexOf(p.Text), p.Paragraph, p.Offset);
        }
    }

    /// <summary>Replaces the selected place and goes on to the next; without one it only looks for it. False when nothing (more) is found.</summary>
    public bool Replace(FindOptions options, string with)
    {
        if (Selection.Text is { IsEmpty: false } range && Find(options with { Within = null }).Contains(new TextRange(range.Start, range.End)) && TextOf(range.Text) is { } body)
        {
            var (text, end) = Replaced(body, new TextRange(range.Start, range.End), options, with);
            Apply(SlideEditKind.Replace, WithText(Presentation, range.Text, text), At(end));
        }
        return FindNext(options);
    }

    public int ReplaceAll(FindOptions options, string with)
    {
        var all = Find(options);
        var d = Presentation;
        foreach (var text in all.GroupBy(static r => r.Text))
        {
            var body = TextOf(d, text.Key)!;
            // from the end, so that places in front stay where they are
            foreach (var r in text.OrderByDescending(static r => r.Start)) (body, _) = Replaced(body, r, options, with);
            d = WithText(d, text.Key, body);
        }
        Apply(SlideEditKind.Replace, d, Selection);
        return all.Count;
    }

    private static (TextBody Body, TextPosition End) Replaced(TextBody body, TextRange r, FindOptions options, string with)
    {
        var p = body.Paragraphs[r.Start.Paragraph];
        if (options.Regex && PatternOf(options)?.Matches(p.Text).FirstOrDefault(m => m.Index == r.Start.Offset) is { } m) with = m.Result(with);
        with = Clean(with).Replace('\r', '\n');
        var props = p.PropsAt(r.Start.Offset);
        p = ParagraphEdit.Insert(ParagraphEdit.Delete(p, r.Start.Offset, r.End.Offset), r.Start.Offset, with, props);
        return (body.With(r.Start.Paragraph, p), r.Start.At(r.Start.Offset + with.Length));
    }

    // ───────────── the whole presentation ─────────────

    /// <summary>Changes the XML of every page (not of damaged ones), of charts, of the defaults and, if wished, of themes and table styles.</summary>
    private Presentation Everywhere(Func<string, string> change, bool looks)
    {
        var d = Presentation;
        foreach (var page in AllPages(d).ToList())
            if (page.Problem is null && page.Content.Rewrite(change) is var next && !ReferenceEquals(next, page.Content)) d = d.With(d.Page(page.Part)!.With(next));
        if (change(d.Root.Xml) is var root && root != d.Root.Xml) d = d with { Root = Fragment.Parse(root) };
        if (looks)
        {
            foreach (var m in d.Masters)
                if (change(m.Theme.Fragment.Source) is var theme && theme != m.Theme.Fragment.Source) d = d.With(m.With(m.Loaded with { Theme = new ThemePart(m.Theme.Part, () => theme) }));
            foreach (var page in AllPages(d).ToList())
                if (page is { Problem: null, ThemeOverride: { } own } && change(own.Fragment.Source) is var text && text != own.Fragment.Source) d = d.With(d.Page(page.Part)!.With(page.Content.WithOverride(new ThemePart(own.Part, () => text))));
            if (change(d.TableStyles.Text) is var styles && styles != d.TableStyles.Text) d = d with { TableStyles = new TextPart(d.TableStyles.Part, styles, d.TableStyles.Exists) };
        }
        foreach (var page in AllPages(d).ToList())
            foreach (var chart in page.AllShapes().OfType<ChartShape>())
            {
                if (Package.RelById(page.Part, chart.RelId) is not { External: false } r || !Package.Exists(r.Target)) continue;
                var was = Package.ReadText(r.Target);
                if (change(was) is var text && text != was) d = d.With(d.Page(page.Part)!.WithShape(chart.Id, s => WithChart((ChartShape)s, page.Part, r.Target, text, null)));
            }
        return d;
    }

    private static readonly Regex TextProperties = new("<a:(?:rPr|endParaRPr|defRPr)(?=[ />])[^>]*>", RegexOptions.CultureInvariant), Lang = new(" lang=\"[^\"]*\"", RegexOptions.CultureInvariant);

    /// <summary>One spelling language for all text, also that typed later: runs, paragraph ends, notes, charts, layouts, masters, defaults.</summary>
    public void SetLanguageEverywhere(string language)
    {
        Language = language;
        Apply(SlideEditKind.Language, Everywhere(xml => InLanguage(xml, language), looks: false), Selection);
    }

    private static string InLanguage(string xml, string language)
    {
        var value = $" lang=\"{XmlText.Attr(language)}\"";
        return TextProperties.Replace(xml, m => Lang.IsMatch(m.Value) ? Lang.Replace(m.Value, value) : m.Value.Insert(m.Value.IndexOfAny([' ', '/', '>']), value));
    }

    private static readonly Regex FontTags = new("<a:(latin|ea|cs|sym|buFont) [^>]*?typeface=\"([^\"]*)\"[^>]*>", RegexOptions.CultureInvariant);

    /// <summary>Every font and where it is used: themes, text, bullets, tables, charts, masters. Fonts of a theme are listed once per theme, not at every text that follows it.</summary>
    public static IReadOnlyList<FontUse> Fonts(Presentation presentation, OfficePackage package)
    {
        var found = new Dictionary<string, (HashSet<string> Slots, List<FontPlace> Places)>(StringComparer.OrdinalIgnoreCase);
        foreach (var m in presentation.Masters)
            foreach (var (slot, name) in new[] { ("major", m.Theme.Theme.MajorLatin), ("minor", m.Theme.Theme.MinorLatin) }) At(name, new FontPlace(null, 0, "theme")).Slots.Add(slot);
        Look(presentation.Root.Xml, null, 0, "defaults");
        Look(presentation.TableStyles.Text, null, 0, "table style");
        foreach (var page in AllPages(presentation))
        {
            if (page.ThemeOverride?.Element.Child("a:fontScheme") is not null)
                foreach (var (slot, name) in presentation.ThemeOf(page) is var t ? new[] { ("major", t.MajorLatin), ("minor", t.MinorLatin) } : []) At(name, new FontPlace(page.Part, 0, "theme")).Slots.Add(slot);
            foreach (var s in page.Shapes)
            {
                Look(s.Xml, page.Part, s.Id, "text");
                foreach (var chart in s.Descendants().OfType<ChartShape>())
                    if (package.RelById(page.Part, chart.RelId) is { External: false } r && package.Exists(r.Target)) Look(package.ReadText(r.Target), page.Part, chart.Id, "chart");
            }
            if (page is SlideMaster or PrintMaster) Look(page.Content.With([]).Compose(), page.Part, 0, "styles");
        }
        return [.. found.Select(static f => new FontUse(f.Key, [.. f.Value.Slots.Order()], f.Value.Places)).OrderBy(static f => f.Name, StringComparer.OrdinalIgnoreCase)];

        (HashSet<string> Slots, List<FontPlace> Places) At(string name, FontPlace place)
        {
            if (!found.TryGetValue(name, out var x)) found[name] = x = ([], []);
            if (!x.Places.Contains(place)) x.Places.Add(place);
            return x;
        }

        void Look(string xml, string? page, int shape, string what)
        {
            foreach (Match m in FontTags.Matches(xml))
                if (XmlText.Decode(m.Groups[2].Value) is { Length: > 0 } name && name[0] != '+') At(name, new FontPlace(page, shape, m.Groups[1].Value == "buFont" ? "bullet" : what));
        }
    }

    /// <summary>One font instead of another in the whole presentation, in themes and charts too.</summary>
    public void ReplaceFont(string font, string with)
    {
        var to = XmlText.Attr(with);
        // what describes the old font (panose, pitch, character set) goes with it
        Apply(SlideEditKind.Fonts, Everywhere(xml => FontTags.Replace(xml, m => string.Equals(XmlText.Decode(m.Groups[2].Value), font, StringComparison.OrdinalIgnoreCase)
            ? $"<a:{m.Groups[1].Value} typeface=\"{to}\"{(m.Value.EndsWith("/>", StringComparison.Ordinal) ? "/>" : ">")}" : m.Value), looks: true), Selection);
    }

    // ───────────── format painter ─────────────

    private static bool IsLook(XElem c) => c.Name is not ("a:xfrm" or "a:prstGeom" or "a:custGeom" or "a:extLst");

    /// <summary>The look at the selection, to be put on something else: of text, or of a shape with its text.</summary>
    public FormatPainter CopyFormat()
    {
        if (Selection.Text is { } range && TextOf(range.Text) is { } body)
        {
            var p = body.Paragraphs[range.Start.Paragraph];
            var whole = range.IsEmpty || range.Start.Paragraph != range.End.Paragraph || (range.Start.Offset == 0 && range.End.Offset == p.Length);
            return new FormatPainter { Run = PropsEdit.WithoutLinks(range.IsEmpty ? _pending ?? p.TypingProps(range.Start.Offset) : p.PropsAt(range.Start.Offset)), Paragraph = whole ? p.Props : null };
        }
        if (SelectedShapes.FirstOrDefault() is not { } s) return new FormatPainter();
        var first = Stretches().FirstOrDefault().Body?.Paragraphs[0];
        return new FormatPainter
        {
            Page = Selection.Page, Style = s.Style is { } style ? s.Source.Whole.Slice(style) : "", Shape = string.Concat(s.Properties?.Children.Where(IsLook).Select(s.Source.Whole.Slice) ?? []),
            Run = first is null ? null : PropsEdit.WithoutLinks(first.PropsAt(0)), Paragraph = first?.Props,
        };
    }

    public void PasteFormat(FormatPainter painter) => Group(SlideEditKind.Format, () =>
    {
        if (painter.Shape is { } look && Selection.Text is null)
        {
            var parts = Fragment.Parse(new Relinker(Package, painter.Page, Package, Selection.Page).Move("<p:spPr>" + look + "</p:spPr>"));
            ChangeShapes(SlideEditKind.Format, s => s is not (AutoShape or PictureShape or ConnectorShape) ? s : s.Change((e, x) =>
            {
                e.Set(x, "p:style", painter.Style is { Length: > 0 } style ? style : null, Orders.ShapeParts);
                if (x.Child("p:spPr") is not { } p) return;
                foreach (var c in p.Children)
                    if (IsLook(c)) e.Remove(c);
                foreach (var c in parts.Element.Children) e.Add(p, parts.Slice(c), Orders.ShapeProperties);
            }));
        }
        if (painter.Run is { } run)
        {
            // with only a caret the word around it gets the look
            if (Selection.Text is { IsEmpty: true } caret && TextOf(caret.Text) is { } body && TextNavigator.WordAt(body.Paragraphs[caret.Focus.Paragraph].Text, caret.Focus.Offset) is var (from, to) && to > from)
                Selection = Selection with { Text = new TextRange(caret.Focus.At(from), caret.Focus.At(to)) };
            ChangeRuns(SlideEditKind.Format, (p, _, _) =>
            {
                var next = p.Fragment.Element.Child("a:hlinkClick") is { } link ? PropsEdit.WithLink(run, p.Fragment.Slice(link)) : run;
                return p.Values.Language is { } language ? PropsEdit.WithLanguage(next, language) : next;
            });
        }
        if (painter.Paragraph is { } paragraph) ChangeParagraphs(SlideEditKind.Format, (p, _) => PropsEdit.WithLevel(paragraph, p.Level, 0));
    });
}
