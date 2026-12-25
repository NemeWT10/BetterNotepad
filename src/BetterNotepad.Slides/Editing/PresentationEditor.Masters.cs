using System.Collections.Immutable;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Writing;

namespace BetterNotepad.Slides.Editing;

// Layouts and masters. What stands on them is edited with the same operations as a slide.
public sealed partial class PresentationEditor
{
    private (SlideLayout Layout, SlideMaster Master) LayoutAndMaster(string layout) => Presentation.Page(layout) is SlideLayout l && Presentation.MasterOf(l) is { } m ? (l, m) : throw new SlideEditException(SlideEditProblem.NothingSelected);

    /// <summary>A copy of a layout behind it; its part.</summary>
    public string DuplicateLayout(string layout)
    {
        var (l, m) = LayoutAndMaster(layout);
        if (l.Problem is not null) throw new SlideEditException(SlideEditProblem.DamagedPage);
        var part = Reserve("ppt/slideLayouts/slideLayout", ContentTypes.Layout);
        var id = Presentation.Masters.Select(static x => x.Id).Concat(Presentation.Masters.SelectMany(static x => x.Layouts).Select(static x => x.Id)).Max() + 1;
        var taken = m.Layouts.Select(static x => x.Name).ToHashSet();
        var name = Enumerable.Range(1, 1000).Select(n => $"{n}_{l.Name}").First(n => !taken.Contains(n));
        // it is a layout of its own from now on, no second one of a built-in kind
        var content = Copied(l, new Relinker(Package, l.Part, Package, part)).Change((e, root) =>
        {
            e.SetAttribute(root.Child("p:cSld")!, "name", name);
            e.SetAttribute(root, "type", null);
            e.SetAttribute(root, "userDrawn", "1");
        });
        var made = new SlideLayout(part, id, new PageLoader<PageContent>(content));
        Apply(SlideEditKind.Master, Presentation.With(m.With(m.Loaded with { Layouts = m.Layouts.Insert(m.Layouts.IndexOf(l) + 1, made) })), SlideSelection.Of(part));
        return part;
    }

    /// <summary>Only a layout no slide uses can go, and not the last one of its master.</summary>
    public void DeleteLayout(string layout)
    {
        var (l, m) = LayoutAndMaster(layout);
        if (m.Layouts.Length == 1 || Presentation.Slides.Any(s => string.Equals(s.LayoutPart, l.Part, StringComparison.OrdinalIgnoreCase))) throw new SlideEditException(SlideEditProblem.LayoutInUse);
        var at = m.Layouts.IndexOf(l);
        var rest = m.Layouts.RemoveAt(at);
        Apply(SlideEditKind.Master, Presentation.With(m.With(m.Loaded with { Layouts = rest })), Selection.Page == l.Part ? SlideSelection.Of(rest[Math.Min(at, rest.Length - 1)].Part) : Selection);
    }

    /// <summary>The name of a layout, or of a master (that is its theme's name).</summary>
    public void RenamePage(string page, string name)
    {
        var p = Editable(page);
        if (p is SlideMaster m) Apply(SlideEditKind.Master, Presentation.With(m.With(m.Loaded with { Theme = m.Theme.Change((e, root) => e.SetAttribute(root, "name", name)) })), Selection);
        else Apply(SlideEditKind.Master, p.Change((e, root) => e.SetAttribute(root.Child("p:cSld")!, "name", name)), Selection);
    }

    /// <summary>A new layout behind another one of the same master, with a title and the three footers; its part.</summary>
    public string AddLayout(string behind)
    {
        var (l, m) = LayoutAndMaster(behind);
        var texts = FileTexts.For(PlainLanguage);
        var part = Reserve("ppt/slideLayouts/slideLayout", ContentTypes.Layout);
        var id = Presentation.Masters.Select(static x => x.Id).Concat(Presentation.Masters.SelectMany(static x => x.Layouts).Select(static x => x.Id)).Max() + 1;
        var taken = m.Layouts.Select(static x => x.Name).ToHashSet();
        var name = Enumerable.Range(0, 1000).Select(n => n == 0 ? texts.NewLayout : $"{n}_{texts.NewLayout}").First(n => !taken.Contains(n));
        var shapes = Pattern("title", 2) + string.Concat(new[] { "dt", "ftr", "sldNum" }.Select((t, i) => Pattern(t, i + 3)));
        var made = new SlideLayout(part, id, new PageLoader<PageContent>(ContentOf(PageXml.Page("p:sldLayout", " preserve=\"1\" userDrawn=\"1\"", name, "", shapes, PageXml.MasterColors))));
        Apply(SlideEditKind.Master, Presentation.With(m.With(m.Loaded with { Layouts = m.Layouts.Insert(m.Layouts.IndexOf(l) + 1, made) })), SlideSelection.Of(part));
        return part;
    }

    /// <summary>
    /// A placeholder on the layout in front: "obj" (any content), "body" (text), "pic", "chart", "tbl", "media", "dgm"; "title" and the footers
    /// "dt", "ftr", "sldNum" stand where the master has them.
    /// </summary>
    /// <param name="vertical">For text and content: written from top to bottom.</param>
    public int AddPlaceholder(string type, ShapeBox box, bool vertical = false)
    {
        if (FrontPage is not SlideLayout layout) throw new SlideEditException(SlideEditProblem.NothingSelected);
        var id = layout.FreeId();
        Apply(SlideEditKind.Master, layout.With(layout.Shapes.Add(ShapeReader.Read(Pattern(type, id, box, layout, vertical)))), Shapes(id));
        return id;
    }

    /// <summary>A placeholder of a layout as PowerPoint writes it.</summary>
    private string Pattern(string type, int id, ShapeBox box = default, SlideLayout? layout = null, bool vertical = false)
    {
        var texts = FileTexts.For(PlainLanguage);
        var language = XmlText.Attr(PlainLanguage);
        string Line(string text, string level) => $"<a:p>{level}<a:r><a:rPr lang=\"{language}\"/><a:t>{XmlText.Content(text)}</a:t></a:r></a:p>";
        var end = $"<a:endParaRPr lang=\"{language}\"/>";
        if (type is "title" or "ctrTitle" or "dt" or "ftr" or "sldNum")
        {
            var (kind, inside, ph) = type switch
            {
                "dt" => (texts.Date, "<a:p>" + PageXml.Field("datetimeFigureOut", PlainLanguage, DateTime.Now.ToString("d", System.Globalization.CultureInfo.CurrentCulture)) + end + "</a:p>", PageXml.Ph(type, 10, "half")),
                "ftr" => (texts.Footer, "<a:p>" + end + "</a:p>", PageXml.Ph(type, 11, "quarter")), "sldNum" => (texts.Number, "<a:p>" + PageXml.Field("slidenum", PlainLanguage, "‹#›") + end + "</a:p>", PageXml.Ph(type, 12, "quarter")),
                _ => (texts.Title, Line(texts.EditTitle, ""), PageXml.Ph(type, 0)),
            };
            return PageXml.Placeholder(id, $"{kind} {id - 1}", ph, "", "<a:bodyPr/>", "", inside);
        }
        // numbers from 13 on: those below belong to the title and the footers
        var others = layout?.AllShapes().Select(static s => s.Placeholder).OfType<Placeholder>().Where(static p => p.Index != Placeholder.NoIndex).ToList() ?? [];
        var index = Math.Max(others.Select(static p => p.Index).DefaultIfEmpty(0u).Max(), 12) + 1;
        var text = type is "obj" or "body";
        vertical &= text;
        var name = type switch { "pic" => texts.Picture, "chart" => texts.Chart, "tbl" => texts.Table, "media" => texts.Media, "dgm" => texts.Diagram, "body" => vertical ? texts.VerticalText : texts.Text, _ => texts.Content };
        var shape = PageXml.Placeholder(id, $"{name} {id - 1}", PageXml.Ph(type, index, index > 13 ? "quarter" : null, vertical), PageXml.Transform(box), vertical ? "<a:bodyPr vert=\"eaVert\"/>" : "<a:bodyPr/>", "",
            text ? string.Concat(texts.EditText.Select((t, i) => Line(t, $"<a:pPr lvl=\"{i}\"/>"))) : "<a:p>" + end + "</a:p>");
        return type == "pic" ? shape.Replace("<a:spLocks noGrp=\"1\"/>", "<a:spLocks noGrp=\"1\" noChangeAspect=\"1\"/>", StringComparison.Ordinal) : shape;
    }

    /// <summary>Has the layout in front a title?</summary>
    public bool LayoutHasTitle => Page is SlideLayout l && l.FindPlaceholder("title") is not null;

    /// <summary>Has the layout in front a place for date, footer or number?</summary>
    public bool LayoutHasFooters => Page is SlideLayout l && l.AllShapes().Any(static s => s.Placeholder is { IsFooter: true });

    /// <summary>The title of the layout in front there or not. One that comes back stands where the master has it.</summary>
    public void SetLayoutTitle(bool on)
    {
        if (FrontPage is not SlideLayout layout || on == LayoutHasTitle) return;
        ChangePatterns(layout, static p => p.IsTitle, on ? [layout.LayoutType == "title" ? "ctrTitle" : "title"] : []);
    }

    /// <summary>Date, footer and number of the layout in front there or not; missing ones come back.</summary>
    public void SetLayoutFooters(bool on)
    {
        if (FrontPage is not SlideLayout layout) return;
        ChangePatterns(layout, static p => p.IsFooter, on ? ["dt", "ftr", "sldNum"] : []);
    }

    private void ChangePatterns(SlideLayout layout, Func<Placeholder, bool> kind, string[] wanted)
    {
        SlidePage page = layout;
        var gone = layout.AllShapes().Where(s => s.Placeholder is { } p && kind(p) && !wanted.Contains(p.Type)).Select(static s => s.Id).ToList();
        if (gone.Count > 0) page = Remove(page, [.. gone]);
        foreach (var type in wanted)
            if (page.FindPlaceholder(type) is null) page = page.With(page.Shapes.Add(ShapeReader.Read(Pattern(type, page.FreeId()))));
        if (!ReferenceEquals(page, layout)) Apply(SlideEditKind.Master, page);
    }
}
