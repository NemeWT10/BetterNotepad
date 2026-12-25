using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Wpf.View;

// Commands for whole slides, sections, layouts and for the view itself.
public sealed partial class SlidesView
{
    private (Presentation Of, string? Page, IReadOnlyList<RibbonChoice> List)? _layoutChoices;

    private bool OnSlides => _mode != SlidesViewMode.Master && FrontSlide is not null;

    private void ConnectSlides(RibbonCommands c)
    {
        Act("slides.new", () => NewSlide(null), () => _mode != SlidesViewMode.Master && Document.Masters.Any(static m => m.Layouts.Length > 0));
        Set<string>("slides.new.layout", NewSlide, can: () => _mode != SlidesViewMode.Master);
        c.Choices("slides.new.layout", LayoutChoices).Choices("slides.layout.set", LayoutChoices);
        Act("slides.slide.duplicate", () => Editor.DuplicateSlides(), () => OnSlides);
        Act("slides.slide.delete", Editor.DeleteSlides, () => OnSlides);
        Switch("slides.slide.hide", () => Editor.HideSlides(FrontSlide?.Hidden != true), () => FrontSlide?.Hidden, () => OnSlides);
        Set<string>("slides.layout.set", l => Editor.SetLayout(l), () => FrontSlide?.LayoutPart, () => OnSlides);
        Act("slides.layout.reset", Editor.ResetSlides, () => OnSlides);
        Act("slides.duplicate", () =>
        {
            if (SlidesHaveFocus) Editor.DuplicateSlides();
            else Editor.DuplicateShapes(ShapeOffset, ShapeOffset);
        }, () => SlidesHaveFocus ? OnSlides : HasShapes);

        Open("slides.section.add", () => AskName("section.add", Labels["section.new"], name => Editor.AddSection(Editor.Selection.InsertAt ?? FirstSelected, name)), () => OnSlides);
        Open("slides.section.rename", () => { if (SectionHere is { } s) AskName("section.rename", s.Name, name => Editor.RenameSection(s.Id, name)); }, () => SectionHere is not null);
        Act("slides.section.remove", () => { if (SectionHere is { } s) Editor.RemoveSection(s.Id); }, () => SectionHere is not null);
        Act("slides.section.remove.slides", () => { if (SectionHere is { } s) Editor.RemoveSection(s.Id, true); }, () => SectionHere is not null);
        Act("slides.section.remove.all", Editor.RemoveAllSections, () => Document.Sections.Length > 0);
        Act("slides.section.up", () => MoveSection(-1), () => SectionHere is { } s && Document.Sections.IndexOf(s) > 0);
        Act("slides.section.down", () => MoveSection(1), () => SectionHere is { } s && Document.Sections.IndexOf(s) < Document.Sections.Length - 1);
        c.Add("slides.section.collapse", () => Collapse(true), () => Document.Sections.Length > 0).Add("slides.section.expand", () => Collapse(false), () => Document.Sections.Length > 0);
        c.Add("slides.show.start", () => _services.StartShow?.Invoke(true), () => _services.StartShow is not null && Document.Slides.Length > 0).Add("slides.show.current", () => _services.StartShow?.Invoke(false), () => _services.StartShow is not null && FrontSlide is not null);
        ConnectShowForm();
        c.Add("slides.export.png", () => SaveAsPicture(false), () => _scene is not null);
    }

    /// <summary>A copy lies a little to the right and below, EMU.</summary>
    private const long ShapeOffset = 12 * 12700;

    /// <summary>Behind the selected slides (or where the line in the panel is), with the same layout; behind a title slide "title and content".</summary>
    private void NewSlide(string? layout)
    {
        if (layout is null)
        {
            var here = FrontSlide;
            layout = here is null ? null : Document.LayoutOf(here) is { LayoutType: "title" } ? null : here.LayoutPart;
            var master = here is null ? Document.Masters.FirstOrDefault() : Document.MasterOf(here);
            layout ??= (master?.Layouts.FirstOrDefault(static l => l.LayoutType == "obj") ?? master?.Layouts.ElementAtOrDefault(1) ?? master?.Layouts.FirstOrDefault())?.Part;
        }
        if (layout is null) return;
        var at = Editor.Selection.InsertAt ?? (Editor.Selection.Slides.Select(Document.IndexOf).DefaultIfEmpty(Document.Slides.Length - 1).Max() + 1);
        Editor.SelectPage(Editor.AddSlide(at, layout));
    }

    private int FirstSelected => Editor.Selection.Slides.Select(Document.IndexOf).Where(static i => i >= 0).DefaultIfEmpty(0).Min();

    /// <summary>The section the first selected slide is in.</summary>
    private SlideSection? SectionHere
    {
        get
        {
            if (Document.Sections.IsEmpty || Document.Slides.IsEmpty) return null;
            var id = Document.Slides[Math.Min(FirstSelected, Document.Slides.Length - 1)].Id;
            return Document.Sections.FirstOrDefault(s => s.Slides.Contains(id));
        }
    }

    private void MoveSection(int by)
    {
        if (SectionHere is { } s) Editor.MoveSection(s.Id, Document.Sections.IndexOf(s) + (by > 0 ? 2 : -1));
    }

    private void Collapse(bool closed)
    {
        _panel?.CollapseAll(closed);
        _sorter?.CollapseAll(closed);
    }

    private void AskName(string title, string now, Action<string> done) => OpenForm(new FormSpec(Labels[title], [new FormText("name", Labels["name.label"], now)], Labels["ok"], v => Edit(() => done(((string)v["name"]).Trim())))
    {
        Check = v => ((string)v["name"]).Trim().Length == 0 ? Labels["error.empty"] : null,
    });

    /// <summary>All layouts, as small pictures of themselves; the same list as long as nothing about them changes.</summary>
    private IReadOnlyList<RibbonChoice> LayoutChoices()
    {
        if (_layoutChoices is { } known && known.Of.Masters == Document.Masters && known.Of.SlideSize == Document.SlideSize) return known.List;
        var list = new List<RibbonChoice>();
        foreach (var m in Document.Masters)
            foreach (var l in m.Layouts)
                list.Add(new RibbonChoice(l.Part, NameOf(l), new SlideLook(_services.Renderer.Create(Document, l, new SceneOptions(SceneUse.Thumbnail) { PixelsPerPoint = 0.4, Prompts = true, DecodeInPlace = true }))) { Heading = Document.Masters.Length > 1 ? m.Theme.Name : null });
        _layoutChoices = (Document, null, list);
        return list;
    }

    /// <summary>The usual layouts in the user's language, others by their own name.</summary>
    internal string NameOf(SlideLayout l) => EnglishLayouts.Contains(l.Name) && l.LayoutType != "cust" ? Labels["layout." + l.LayoutType] : l.Name.Length > 0 ? l.Name : Labels["layout.cust"];

    private static readonly HashSet<string> EnglishLayouts = ["Title Slide", "Title and Content", "Section Header", "Two Content", "Comparison", "Title Only", "Blank", "Content with Caption", "Picture with Caption", "Title and Vertical Text", "Vertical Title and Text"];

    // ───────────── the view itself ─────────────

    private void ConnectView(RibbonCommands c)
    {
        c.Toggle("slides.view.normal", () => Mode = SlidesViewMode.Normal, () => _mode == SlidesViewMode.Normal).Toggle("slides.view.sorter", () => Mode = _mode == SlidesViewMode.Sorter ? SlidesViewMode.Normal : SlidesViewMode.Sorter, () => _mode == SlidesViewMode.Sorter);
        c.Toggle("slides.view.notespage", () => Mode = _mode == SlidesViewMode.Notes ? SlidesViewMode.Normal : SlidesViewMode.Notes, () => _mode == SlidesViewMode.Notes);
        c.Toggle("slides.view.master", () => Mode = _mode == SlidesViewMode.Master ? SlidesViewMode.Normal : SlidesViewMode.Master, () => _mode == SlidesViewMode.Master, () => Document.Masters.Length > 0);
        c.Add("slides.master.close", () => Mode = SlidesViewMode.Normal, () => _mode == SlidesViewMode.Master);
        Check("slides.view.grid", v => Change(_options with { Gridlines = v }), () => _options.Gridlines);
        Check("slides.view.guides", v =>
        {
            // the first time one of each through the middle, as everywhere
            if (v && _guideLines.Count == 0) _guideLines = [(true, _surface.Geometry.Page.Width / 2), (false, _surface.Geometry.Page.Height / 2)];
            Change(_options with { Guides = v });
        }, () => _options.Guides);
        Check("slides.view.snap", v => Change(_options with { SmartGuides = v }), () => _options.SmartGuides);
        Check("slides.view.smalltext", v => Change(_options with { SmallTextMark = v }), () => _options.SmallTextMark);
        c.Toggle("slides.view.notes", () => Change(_options with { Notes = !_options.Notes }), () => _options.Notes);
        c.Add<double>("slides.zoom.set", v => Zoom = v / 100, () => RibbonState.Of(Math.Round(Zoom * 100))).Add("slides.zoom.fit", () => FitsWindow = true);
        c.Toggle("slides.spelling", () => Change(_options with { Spelling = !_options.Spelling }), () => _options.Spelling, () => _services.Spelling is not null);
    }
}
