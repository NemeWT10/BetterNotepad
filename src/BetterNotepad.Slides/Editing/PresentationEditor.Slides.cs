using System.Collections.Immutable;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;
using BetterNotepad.Slides.Writing;

namespace BetterNotepad.Slides.Editing;

// Slides as a whole: new, copied, moved, deleted ones, their layout, sections.
public sealed partial class PresentationEditor
{
    /// <summary>The slides selected in the panel in their order; without any the one in front.</summary>
    public IReadOnlyList<Slide> SelectedSlides
    {
        get
        {
            var chosen = Presentation.Slides.Where(s => Selection.Slides.Contains(s.Part)).ToList();
            if (chosen.Count == 0 && (Page as Slide ?? (Page is NotesPage n ? Presentation.OwnerOfNotes(n.Part) : null)) is { } front) chosen.Add(front);
            return chosen;
        }
    }

    private uint FreeSlideId() => Math.Max(Presentation.Slides.Select(static s => s.Id).DefaultIfEmpty(255u).Max(), 255u) + 1;

    /// <summary>A name for a new part; it is taken from now on.</summary>
    private string Reserve(string prefix, string type)
    {
        var part = Package.FreePartName(prefix, ".xml");
        Package.SetText(part, "<p:sld/>", type);
        return part;
    }

    // ───────────── new slides ─────────────

    /// <summary>A new slide from a layout in front of the <paramref name="index"/>th; its part.</summary>
    public string AddSlide(int index, string layoutPart)
    {
        index = Math.Clamp(index, 0, Presentation.Slides.Length);
        if (Presentation.Page(layoutPart) is not SlideLayout layout) throw new SlideEditException(SlideEditProblem.NothingSelected);
        var part = Reserve("ppt/slides/slide", ContentTypes.Slide);
        var text = PageXml.Page("p:sld", "", "", "", "", PageXml.MasterColors);
        var root = XmlParser.Parse(text);
        var shapes = ImmutableArray.CreateBuilder<Shape>();
        var id = 2;
        foreach (var pattern in layout.AllShapes())
            if (pattern.Placeholder is { IsFooter: false }) shapes.Add(EmptyPlaceholder(pattern, id, NameLike(pattern, id++)));
        // date, footer and number: what the layout switches on ("apply to all" leaves that there), else as on the slide before
        if (Presentation.FootersOnTitleSlides || layout.LayoutType != "title")
        {
            var neighbor = Presentation.Slides.ElementAtOrDefault(Math.Max(index - 1, 0)) is { Problem: null } s ? s : null;
            foreach (var (type, on) in new[] { ("dt", layout.Switches.Date), ("ftr", layout.Switches.Footer), ("sldNum", layout.Switches.Number) })
            {
                if (layout.FindPlaceholder(type) is not AutoShape pattern) continue;
                var there = neighbor?.FindPlaceholder(type) as AutoShape;
                if (layout.HasSwitches ? on : there is not null) shapes.Add(Footer(pattern, layout.HasSwitches && pattern.Text is { IsEmpty: false } ? pattern.Text : there?.Text, id, NameLike(pattern, id++), Presentation.NumberOf(index)));
            }
        }
        var content = PageContent.Read(new Fragment(text, root), prolog: text[..root.Start]).With(shapes.ToImmutable());
        var slide = new Slide(part, FreeSlideId(), new PageLoader<Slide.Parts>(new Slide.Parts(content, layoutPart, null, [])));
        Apply(SlideEditKind.NewSlide, Inserted(Presentation, index, [slide]), SlideSelection.Of(part));
        return part;
    }

    /// <summary>"Title 1", "Symbol zastępczy zawartości 2": the name of the layout's placeholder with a number of its own.</summary>
    private static string NameLike(Shape pattern, int id) => $"{pattern.Name.TrimEnd('0', '1', '2', '3', '4', '5', '6', '7', '8', '9').TrimEnd()} {id - 1}".TrimStart();

    private Shape Footer(Shape pattern, TextBody? text, int id, string name, int number)
    {
        var empty = (AutoShape)EmptyPlaceholder(pattern, id, name);
        text ??= (pattern as AutoShape)?.Text;
        if (text is null) return empty;
        // a pattern shows "‹#›" and a date of a kind only patterns have
        if (text.Paragraphs is [{ Objects: [{ Object: FieldObject { Type: "datetimeFigureOut" or "slidenum" } field }] } only])
            return empty.With(empty.Text!.With([ParagraphEdit.Insert(ParagraphEdit.Delete(only, 0, only.Length), 0, NewField(field.IsDate ? "datetime1" : field.Type, only.PropsAt(0).Values.Language ?? PlainLanguage, number), only.PropsAt(0))]));
        return empty.With(empty.Text!.With(text.Paragraphs));
    }

    /// <summary>Slides put in at a place; they join the section of the slide before them.</summary>
    private static Presentation Inserted(Presentation d, int index, IReadOnlyList<Slide> slides)
    {
        var next = d with { Slides = d.Slides.InsertRange(index, slides) };
        if (d.Sections.IsEmpty || d.Slides.IsEmpty) return next;
        var neighbor = d.Slides[Math.Max(index - 1, 0)].Id;
        var at = Math.Max(d.Sections.ToList().FindIndex(s => s.Slides.Contains(neighbor)), 0);
        var own = d.Sections[at].Slides;
        var place = index == 0 || !own.Contains(neighbor) ? 0 : own.IndexOf(neighbor) + 1;
        return next with { Sections = d.Sections.SetItem(at, d.Sections[at] with { Slides = own.InsertRange(place, slides.Select(static s => s.Id)) }) };
    }

    private static int IndexOfSection(ImmutableArray<SlideSection> sections, string id) => sections.ToList().FindIndex(s => s.Id == id);

    /// <summary>Copies of the selected slides behind the last of them, with their notes and comments.</summary>
    public IReadOnlyList<string> DuplicateSlides()
    {
        var chosen = SelectedSlides;
        if (chosen.Count == 0) throw new SlideEditException(SlideEditProblem.NothingSelected);
        if (chosen.Any(static s => s.Problem is not null)) throw new SlideEditException(SlideEditProblem.DamagedPage);
        var id = FreeSlideId();
        var copies = chosen.Select(s => CopyOf(s, id++)).ToList();
        IReadOnlyList<string> parts = [.. copies.Select(static c => c.Part)];
        Apply(SlideEditKind.DuplicateSlide, Inserted(Presentation, Presentation.IndexOf(chosen[^1].Part) + 1, copies), new SlideSelection { Page = parts[0], Slides = [.. parts] });
        return parts;
    }

    private Slide CopyOf(Slide s, uint id)
    {
        var part = Reserve("ppt/slides/slide", ContentTypes.Slide);
        var link = new Relinker(Package, s.Part, Package, part);
        var content = Copied(s, link);
        NotesPage? notes = null;
        if (s.Notes is { Problem: null } n)
        {
            var notesPart = Reserve("ppt/notesSlides/notesSlide", ContentTypes.Notes);
            notes = new NotesPage(notesPart, new PageLoader<PageContent>(Copied(n, new Relinker(Package, n.Part, Package, notesPart))));
        }
        return new Slide(part, id, new PageLoader<Slide.Parts>(new Slide.Parts(content, s.LayoutPart, notes, s.Comments)));
    }

    /// <summary>The content of a page for another part: its links lead to the same things from there.</summary>
    private static PageContent Copied(SlidePage page, Relinker link)
    {
        var shapes = page.Shapes.Select(link.Move).ToImmutableArray();
        var frame = Fragment.Parse(link.Move(page.Content.With([]).Compose()[page.Content.Prolog.Length..]));
        // colors of its own come along
        var own = page.ThemeOverride is { } o ? new ThemePart(link.Copy(o.Part), () => o.Fragment.Source) : null;
        return PageContent.Read(frame, shapes, page.Content.Prolog).WithOverride(own).Change(static (e, root) =>
        {
            if (root.Path("p:cSld", "p:extLst")?.Descendant("p14:creationId") is { } mark) e.SetAttribute(mark, "val", Random.Shared.NextInt64(1, uint.MaxValue).ToString(System.Globalization.CultureInfo.InvariantCulture));
        });
    }

    // ───────────── deleting, moving, hiding ─────────────

    public void DeleteSlides() => DeleteSlides(SlideEditKind.DeleteSlide);

    private void DeleteSlides(SlideEditKind kind)
    {
        var chosen = SelectedSlides;
        if (chosen.Count == 0) return;
        if (chosen.Count == Presentation.Slides.Length) throw new SlideEditException(SlideEditProblem.LastSlide);
        var first = Presentation.IndexOf(chosen[0].Part);
        var next = WithoutSlides(Presentation, chosen);
        Apply(kind, next, SlideSelection.Of(next.Slides[Math.Min(first, next.Slides.Length - 1)].Part));
    }

    private Presentation WithoutSlides(Presentation d, IReadOnlyList<Slide> gone)
    {
        var parts = gone.Select(static s => s.Part).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var ids = gone.Select(static s => s.Id).ToHashSet();
        d = d with { Slides = [.. d.Slides.Where(s => !parts.Contains(s.Part))], Sections = d.Sections.IsEmpty ? d.Sections : [.. d.Sections.Select(s => s.Slides.Any(ids.Contains) ? s with { Slides = [.. s.Slides.Where(i => !ids.Contains(i))] } : s)] };
        // links that led to them
        foreach (var page in d.Slides.Cast<SlidePage>().Concat(d.Masters).Concat(d.Masters.SelectMany(static m => m.Layouts)).ToList())
        {
            if (Leading(page.Part) is { Count: > 0 } links) d = d.With(WithoutLinks(page, links));
            // notes are looked at only when they have such a link: asking for them reads the slide
            if (page is Slide s && (s.IsLoaded ? s.Notes?.Part : Package.PartByKind(s.Part, "notesSlide")) is { } notes && Leading(notes) is { Count: > 0 } theirs && s.Notes is { } n) d = d.With(WithoutLinks(n, theirs));
        }
        return d;

        HashSet<string> Leading(string part) => [.. Package.RelsOf(part).Where(r => r is { Kind: "slide", External: false } && parts.Contains(r.Target)).Select(static r => r.Id)];
    }

    /// <summary>The page without links through some relationships; what was linked stays.</summary>
    private static SlidePage WithoutLinks(SlidePage page, HashSet<string> ids)
    {
        var shapes = page.Shapes.Select(s =>
        {
            var xml = s.Xml;
            if (!ids.Any(i => xml.Contains($"\"{i}\"", StringComparison.Ordinal))) return s;
            var f = Fragment.Parse(xml);
            var edit = new XmlEdit(f);
            foreach (var e in f.Element.Descendants())
                if (e.Name is "a:hlinkClick" or "a:hlinkHover" or "a:hlinkMouseOver" && e["r:id"] is { } id && ids.Contains(id)) edit.Remove(e);
            return edit.Any ? ShapeReader.Read(edit.Apply()) : s;
        }).ToImmutableArray();
        return shapes.AsSpan().SequenceEqual(page.Shapes.AsSpan()) ? page : page.With(shapes);
    }

    /// <summary>The selected slides come in front of the slide that is now the <paramref name="index"/>th; they join the section of the slide before them.</summary>
    public void MoveSlides(int index)
    {
        var chosen = SelectedSlides;
        if (chosen.Count == 0) return;
        var d = Presentation;
        var parts = chosen.Select(static s => s.Part).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var before = d.Slides.Take(Math.Clamp(index, 0, d.Slides.Length)).Count(s => !parts.Contains(s.Part));
        var ids = chosen.Select(static s => s.Id).ToHashSet();
        var rest = d with { Slides = [.. d.Slides.Where(s => !parts.Contains(s.Part))], Sections = d.Sections.IsEmpty ? d.Sections : [.. d.Sections.Select(s => s with { Slides = [.. s.Slides.Where(i => !ids.Contains(i))] })] };
        if (rest.Slides.IsEmpty) return;
        var next = Inserted(rest, before, chosen);
        if (next.Slides.AsSpan().SequenceEqual(d.Slides.AsSpan()) && next.Sections.Select(static s => s.Slides.Length).SequenceEqual(d.Sections.Select(static s => s.Slides.Length))) next = d;
        Apply(SlideEditKind.MoveSlide, next, Selection with { InsertAt = null });
    }

    public void HideSlides(bool hidden)
    {
        var d = Presentation;
        foreach (var s in SelectedSlides)
            if (s.Problem is null) d = d.With(s.Change((e, root) => e.SetAttribute(root, "show", hidden ? "0" : null)));
        Apply(SlideEditKind.HideSlide, d);
    }

    // ───────────── layouts ─────────────

    /// <summary>
    /// Another layout (or the same once more): filled placeholders move into the best fitting ones and take over their place; empty ones that
    /// do not fit go, filled ones stay where they are.
    /// </summary>
    public void SetLayout(string layoutPart)
    {
        if (Presentation.Page(layoutPart) is not SlideLayout layout) throw new SlideEditException(SlideEditProblem.NothingSelected);
        var d = Presentation;
        foreach (var s in SelectedSlides)
        {
            if (s.Problem is not null) continue;
            var page = WithPlaceholders(s, layout);
            d = d.With(page.With(page.Loaded with { LayoutPart = layoutPart }));
        }
        Apply(SlideEditKind.Layout, d);
    }

    /// <summary>Text does not go where a picture or table is wanted, and a picture not where only text is.</summary>
    private static bool CanHold(Placeholder pattern, Shape content) => content switch
    {
        AutoShape { Text: { IsEmpty: false } } => pattern.Type is not ("pic" or "chart" or "tbl" or "dgm" or "media" or "clipArt"),
        AutoShape => true,
        _ => pattern.Type is not ("body" or "subTitle") || content.Placeholder!.Type == pattern.Type,
    };

    /// <summary>Which placeholders fit each other, the closest kinship first.</summary>
    private static readonly Func<Placeholder, Placeholder, bool>[] Kinship =
    [
        static (a, b) => a.IsTitle && b.IsTitle, static (a, b) => a.IsFooter && a.Type == b.Type, static (a, b) => a.IsBody && a.Type == b.Type,
        static (a, b) => a.IsBody && b.IsBody,
    ];

    private Slide WithPlaceholders(Slide slide, SlideLayout layout)
    {
        var look = Resolver(slide);
        var free = layout.AllShapes().Where(static x => x.Placeholder is not null).ToList();
        SlidePage page = slide;
        var own = slide.AllShapes().Where(static x => x.Placeholder is not null).ToList();
        var pairs = new Dictionary<int, Shape>();
        // content first, in its order; empty ones take what is left
        foreach (var some in own.ToLookup(static x => x is AutoShape { Text: null or { IsEmpty: true } }).OrderBy(static g => g.Key))
            foreach (var fits in Kinship)
                foreach (var x in some)
                    if (!pairs.ContainsKey(x.Id) && free.Find(f => fits(x.Placeholder!, f.Placeholder!) && CanHold(f.Placeholder!, x)) is { } match)
                    {
                        pairs[x.Id] = match;
                        free.Remove(match);
                    }
        foreach (var x in own)
        {
            if (pairs.TryGetValue(x.Id, out var pattern))
            {
                var ph = pattern.Placeholder!;
                var place = pattern.OwnBox ?? Resolver(layout).BoxOf(pattern);
                page = page.WithShape(x.Id, s => WithPlaceholder(s, PageXml.Ph(ph.Type, ph.Index, ph.Size, ph.Vertical), place, ph.Type == "pic"));
                // a picture fills a picture placeholder; in one for any content it lies whole, in its own size
                if (x is PictureShape { Media: null } picture && ph.Type != "pic" && NaturalSize(slide.Part, picture.ImageRelId) is { } size) page = page.WithShape(x.Id, s => Placement.WithBox(s, Fitted(size, place, false)));
            }
            else if (x is AutoShape { Text: null or { IsEmpty: true } } || x.Placeholder!.IsFooter) page = Remove(page, [x.Id]);
            else
            {
                var ph = x.Placeholder!;
                var box = look.BoxOf(x);
                page = page.WithShape(x.Id, s => Placement.WithBox(WithPlaceholder(s, PageXml.Ph(ph.Type, Placeholder.NoIndex, ph.Size, ph.Vertical), null, false), box));
            }
        }
        foreach (var pattern in free)
            if (!pattern.Placeholder!.IsFooter)
            {
                var id = page.FreeId();
                page = page.With(page.Shapes.Add(EmptyPlaceholder(pattern, id, NameLike(pattern, id))));
            }
        return (Slide)page;
    }

    /// <summary>A shape as another placeholder. With a new place its own one goes; a table or chart, which has to say its place itself, gets the new one.</summary>
    private static Shape WithPlaceholder(Shape shape, string ph, ShapeBox? place, bool fills) => shape.Change((e, root) =>
    {
        if (root.Children.FirstOrDefault(static c => c.Local.StartsWith("nv", StringComparison.Ordinal))?.Child("p:nvPr")?.Child("p:ph") is { } old) e.Replace(old, ph);
        if (place is not { } box) return;
        if (root.Child("p:xfrm") is { } frame) e.Replace(frame, PageXml.Transform(box, "p:xfrm"));
        else if (root.Child("p:spPr")?.Child("a:xfrm") is { } own) e.Remove(own);
        // the cut belonged to the old frame
        if (!fills && root.Child("p:blipFill")?.Child("a:srcRect") is { } crop) e.Remove(crop);
    });

    /// <summary>Placeholders back to the place, size and formatting of the layout; missing ones come back.</summary>
    public void ResetSlides()
    {
        var d = Presentation;
        foreach (var s in SelectedSlides)
        {
            if (s.Problem is not null || d.LayoutOf(s) is not { } layout) continue;
            SlidePage page = s;
            var there = new HashSet<Shape>();
            foreach (var x in s.AllShapes())
            {
                if (x.Placeholder is not { } ph || PageResolver.Match(ph, layout, true) is not { } pattern) continue;
                there.Add(pattern);
                page = page.WithShape(x.Id, Plain);
            }
            foreach (var pattern in layout.AllShapes())
            {
                if (pattern.Placeholder is null or { IsFooter: true } || there.Contains(pattern)) continue;
                var id = page.FreeId();
                page = page.With(page.Shapes.Add(EmptyPlaceholder(pattern, id, NameLike(pattern, id))));
            }
            d = d.With(page);
        }
        Apply(SlideEditKind.Layout, d);

        static Shape Plain(Shape s)
        {
            if (s is AutoShape { Text: { } text } a)
            {
                var plain = text.Change(static (e, root) =>
                {
                    if (root.Child("a:bodyPr") is { } p && (p.Attrs.Length > 0 || p.Children.Count > 0)) e.Replace(p, p["vert"] is { } vert ? $"<a:bodyPr vert=\"{XmlText.Attr(vert)}\"/>" : p.Child("a:normAutofit") is not null ? "<a:bodyPr><a:normAutofit/></a:bodyPr>" : "<a:bodyPr/>");
                    if (root.Child("a:lstStyle") is { Children.Count: > 0 } l) e.Replace(l, "<a:lstStyle/>");
                });
                s = a.With(plain.With([.. plain.Paragraphs.Select(static p => ParagraphEdit.With(ParagraphEdit.Map(p, 0, p.Length, PropsEdit.Plain, true), PropsEdit.WithLevel(ParaProps.Empty, p.Level, 0)))]));
            }
            return s.Change(static (e, root) =>
            {
                foreach (var c in root.Child("p:spPr")?.Children ?? [])
                    if (c.Name != "a:extLst") e.Remove(c);
                if (root.Child("p:style") is { } style) e.Remove(style);
            });
        }
    }

    // ───────────── sections ─────────────

    /// <summary>A section that starts with a slide; its id.</summary>
    public string AddSection(int slideIndex, string name)
    {
        var d = Presentation;
        slideIndex = Math.Clamp(slideIndex, 0, d.Slides.Length);
        var id = PageXml.NewGuid();
        ImmutableArray<uint> all = [.. d.Slides.Select(static s => s.Id)];
        ImmutableArray<SlideSection> sections;
        if (d.Sections.IsEmpty) sections = slideIndex == 0 ? [new SlideSection(id, name, all)] : [new SlideSection(PageXml.NewGuid(), Names.DefaultSection, all[..slideIndex]), new SlideSection(id, name, all[slideIndex..])];
        else if (slideIndex == d.Slides.Length) sections = d.Sections.Add(new SlideSection(id, name, []));
        else
        {
            var at = Math.Max(d.Sections.ToList().FindIndex(s => s.Slides.Contains(all[slideIndex])), 0);
            var cut = Math.Max(d.Sections[at].Slides.IndexOf(all[slideIndex]), 0);
            sections = d.Sections.SetItem(at, d.Sections[at] with { Slides = d.Sections[at].Slides[..cut] }).Insert(at + 1, new SlideSection(id, name, d.Sections[at].Slides[cut..]));
        }
        Apply(SlideEditKind.Section, d with { Sections = sections });
        return id;
    }

    public void RenameSection(string id, string name)
    {
        if (IndexOfSection(Presentation.Sections, id) is >= 0 and var i && Presentation.Sections[i].Name != name) Apply(SlideEditKind.Section, Presentation with { Sections = Presentation.Sections.SetItem(i, Presentation.Sections[i] with { Name = name }) });
    }

    /// <summary>The section goes, its slides join the one before or go too.</summary>
    public void RemoveSection(string id, bool withSlides = false)
    {
        var d = Presentation;
        var i = IndexOfSection(d.Sections, id);
        if (i < 0) return;
        var slides = d.Sections[i].Slides;
        if (withSlides)
        {
            var gone = d.Slides.Where(s => slides.Contains(s.Id)).ToList();
            if (gone.Count == d.Slides.Length) throw new SlideEditException(SlideEditProblem.LastSlide);
            d = WithoutSlides(d, gone);
        }
        var sections = d.Sections.RemoveAt(i);
        if (!withSlides && !sections.IsEmpty)
        {
            var to = Math.Max(i - 1, 0);
            sections = sections.SetItem(to, sections[to] with { Slides = i == 0 ? sections[to].Slides.InsertRange(0, slides) : sections[to].Slides.AddRange(slides) });
        }
        Apply(SlideEditKind.Section, d with { Sections = sections });
    }

    public void RemoveAllSections()
    {
        if (!Presentation.Sections.IsEmpty) Apply(SlideEditKind.Section, Presentation with { Sections = [] });
    }

    /// <summary>A whole section to another place among the sections.</summary>
    public void MoveSection(string id, int index)
    {
        var d = Presentation;
        var i = IndexOfSection(d.Sections, id);
        if (i < 0) return;
        var rest = d.Sections.RemoveAt(i);
        var sections = rest.Insert(Math.Clamp(index, 0, rest.Length), d.Sections[i]);
        if (sections.SequenceEqual(d.Sections)) return;
        var place = sections.SelectMany(static s => s.Slides).Select(static (slide, n) => (slide, n)).ToDictionary(static x => x.slide, static x => x.n);
        Apply(SlideEditKind.Section, d with { Sections = sections, Slides = [.. d.Slides.OrderBy(s => place.GetValueOrDefault(s.Id, int.MaxValue))] });
    }
}
