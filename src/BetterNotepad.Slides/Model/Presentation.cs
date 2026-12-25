using System.Collections.Immutable;
using System.Globalization;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Slides.Model;

/// <summary>A named run of slides (kept in an extension of presentation.xml).</summary>
/// <param name="Id">"{GUID}".</param>
/// <param name="Slides">The ids of its slides (<see cref="Slide.Id"/>) in order.</param>
public sealed record SlideSection(string Id, string Name, ImmutableArray<uint> Slides);

/// <summary>Who wrote comments. Old comments know their author by a number, new ones by a GUID.</summary>
public sealed record CommentAuthor(string Id, string Name, string Initials)
{
    /// <summary>Of the kind of comments written since 2021.</summary>
    public bool Modern { get; init; }
    public int ColorIndex { get; init; }
    /// <summary>The number of the author's last comment (old kind).</summary>
    public int LastIndex { get; init; }
    public string UserId { get; init; } = "";
    public string ProviderId { get; init; } = "None";
}

/// <summary>An answer to a comment.</summary>
public sealed record CommentReply(string Id, string AuthorId, DateTime? Time, string Text);

/// <summary>A comment on a slide. Times are the local ones the file has.</summary>
public sealed record SlideComment(string Id, string AuthorId, DateTime? Time, string Text)
{
    /// <summary>Of the kind written since 2021 (threads, resolved, tied to a shape).</summary>
    public bool Modern { get; init; }
    /// <summary>The number shown with its author's initials (old kind).</summary>
    public int Index { get; init; }
    public bool Resolved { get; init; }
    public ImmutableArray<CommentReply> Replies { get; init; } = [];
    /// <summary>Where its mark stands, EMU from the slide's corner; null = at the slide or shape as a whole.</summary>
    public (long X, long Y)? Position { get; init; }
    /// <summary>The shape it belongs to.</summary>
    public int? Shape { get; init; }

    /// <summary>The XML it was read from; written back while nothing in the comment changed.</summary>
    internal string? Raw { get; init; }
}

/// <summary>How the show runs (presProps.xml).</summary>
public sealed record ShowSettings
{
    /// <summary>"present" (a speaker, full screen), "browse" (a window), "kiosk" (by itself).</summary>
    public string Mode { get; init; } = "present";
    public bool Loop { get; init; }
    public bool WithoutAnimation { get; init; }
    public bool WithoutNarration { get; init; }
    /// <summary>Slides change by their saved times where they have them.</summary>
    public bool UseTimings { get; init; } = true;
    /// <summary>From … to (1-based) when only a part is shown.</summary>
    public (int From, int To)? Range { get; init; }
    /// <summary>The pen's color (an a:srgbClr or a:schemeClr); null = the usual red.</summary>
    public XElem? PenColor { get; init; }

    public ShowSettings WithPen(ObjectColor? color) => this with { PenColor = color is { } c ? Fragment.Parse(Editing.SpecXml.Color(c)).Element : null };
}

/// <summary>A part that is read whole and changed as text: presProps.xml, tableStyles.xml.</summary>
public sealed class TextPart
{
    private Fragment? _fragment;

    internal TextPart(string part, string text, bool exists) => (Part, Text, Exists) = (part, text, exists);

    public string Part { get; }
    internal string Text { get; }
    /// <summary>The file has it.</summary>
    internal bool Exists { get; }

    internal Fragment Fragment => _fragment ??= new Fragment(Text, XmlParser.Parse(Text));

    public XElem Element => Fragment.Element;

    internal TextPart Change(Action<XmlEdit, XElem> change)
    {
        var edit = new XmlEdit(Fragment);
        change(edit, Element);
        return edit.Any ? new TextPart(Part, edit.Apply(0, Text.Length), Exists) : this;
    }
}

/// <summary>
/// A whole presentation at one moment. Immutable: every edit makes a new one that shares everything untouched, so undo is keeping
/// the old one and thumbnails, saving and printing work on a snapshot in the background. Pages are read when their content is first
/// asked for.
/// </summary>
public sealed record Presentation
{
    private Dictionary<string, SlidePage>? _pages;
    private Dictionary<string, (SlideLayout Layout, SlideMaster Master)>? _layouts;

    /// <summary>The main part ("ppt/presentation.xml").</summary>
    public required string Part { get; init; }

    /// <summary>presentation.xml itself. Lists of slides, masters and sections in it are those of the file; the present ones are here.</summary>
    internal Fragment Root { get; init; } = null!;

    public required ImmutableArray<Slide> Slides { get; init; }

    public ImmutableArray<SlideSection> Sections { get; init; } = [];

    public required ImmutableArray<SlideMaster> Masters { get; init; }

    public PrintMaster? NotesMaster { get; init; }

    public PrintMaster? HandoutMaster { get; init; }

    public ImmutableArray<CommentAuthor> Authors { get; init; } = [];

    /// <summary>presProps.xml.</summary>
    internal TextPart Properties { get; init; } = null!;

    /// <summary>tableStyles.xml.</summary>
    public required TextPart TableStyles { get; init; }

    /// <summary>The presentation as it was read; saving compares with it.</summary>
    internal PresentationOrigin? Origin { get; init; }

    public XElem Element => Root.Element;

    /// <summary>EMU.</summary>
    public (long Width, long Height) SlideSize => Element.Child("p:sldSz") is { } s && s.Long("cx") is > 0 and var w && s.Long("cy") is > 0 and var h ? (w, h) : (9144000, 6858000);

    /// <summary>"screen4x3", "screen16x9", "A4", "custom"…</summary>
    public string SlideSizeType => Element.Child("p:sldSz")?["type"] ?? "custom";

    /// <summary>The size of notes pages and handouts, EMU.</summary>
    public (long Width, long Height) NotesSize => Element.Child("p:notesSz") is { } s && s.Long("cx") is > 0 and var w && s.Long("cy") is > 0 and var h ? (w, h) : (6858000, 9144000);

    /// <summary>The number of the first slide.</summary>
    public int FirstNumber => Element.Int("firstSlideNum") ?? 1;

    /// <summary>False: date, footer and number are not put on slides made from a title layout.</summary>
    public bool FootersOnTitleSlides => Element.Bool("showSpecialPlsOnTitleSld") != false;

    public bool RightToLeft => Element.Bool("rtl") == true;

    /// <summary>p:defaultTextStyle: text of shapes that are no placeholders.</summary>
    public XElem? DefaultTextStyle => Element.Child("p:defaultTextStyle");

    public ShowSettings Show
    {
        get
        {
            if (Properties.Element.Child("p:showPr") is not { } e) return new ShowSettings();
            return new ShowSettings
            {
                Mode = e.Child("p:kiosk") is not null ? "kiosk" : e.Child("p:browse") is not null ? "browse" : "present", Loop = e.Bool("loop") == true, WithoutAnimation = e.Bool("showAnimation") == false,
                // off unless it says so; without any p:showPr PowerPoint plays it
                WithoutNarration = e.Bool("showNarration") != true, UseTimings = e.Bool("useTimings") != false,
                Range = e.Child("p:sldRg") is { } r ? (r.Int("st") ?? 1, r.Int("end") ?? int.MaxValue) : null, PenColor = e.Child("p:penClr") is { Children.Count: > 0 } pen ? pen.Children[0] : null,
            };
        }
    }

    // ───────────── pages ─────────────

    /// <summary>The theme as it counts on a page: that of its master with what the slide, or its layout, has of its own. Without the page's color map.</summary>
    public Theme ThemeOf(SlidePage page)
    {
        var theme = page switch { SlideMaster m => m.Theme, PrintMaster p => p.Theme, NotesPage => NotesMaster?.Theme, _ => MasterOf(page)?.Theme } ?? Masters.FirstOrDefault()?.Theme;
        return (theme?.Theme ?? Theme.Default).Overridden(OverrideOf(page)?.Element);
    }

    /// <summary>What a page has in place of the theme's, itself or from its layout.</summary>
    internal ThemePart? OverrideOf(SlidePage page) => page.ThemeOverride ?? (page is Slide s ? LayoutOf(s)?.ThemeOverride : null);

    /// <summary>The number a slide shows.</summary>
    public int NumberOf(int index) => FirstNumber + index;

    public int IndexOf(string part)
    {
        for (var i = 0; i < Slides.Length; i++)
            if (Slides[i].Part == part) return i;
        return -1;
    }

    public Slide? SlideById(uint id) => Slides.FirstOrDefault(s => s.Id == id);

    /// <summary>
    /// Any page by its part. Notes pages are found through the slides, so asking for one reads slides until it is there; everything
    /// else is found at once.
    /// </summary>
    public SlidePage? Page(string part)
    {
        var pages = _pages ??= Collect();
        if (pages.TryGetValue(part, out var page)) return page;
        if (Layouts.TryGetValue(part, out var l)) return l.Layout;
        return OwnerOfNotes(part)?.Notes;

        Dictionary<string, SlidePage> Collect()
        {
            var d = new Dictionary<string, SlidePage>(StringComparer.OrdinalIgnoreCase);
            foreach (var s in Slides) d.TryAdd(s.Part, s);
            foreach (var m in Masters) d.TryAdd(m.Part, m);
            if (NotesMaster is { } n) d.TryAdd(n.Part, n);
            if (HandoutMaster is { } h) d.TryAdd(h.Part, h);
            return d;
        }
    }

    /// <summary>The slide a notes page belongs to.</summary>
    public Slide? OwnerOfNotes(string part) =>
        Slides.Where(static s => s.IsLoaded).Concat(Slides.Where(static s => !s.IsLoaded)).FirstOrDefault(s => string.Equals(s.Notes?.Part, part, StringComparison.OrdinalIgnoreCase));

    private Dictionary<string, (SlideLayout Layout, SlideMaster Master)> Layouts
    {
        get
        {
            if (_layouts is { } d) return d;
            d = new(StringComparer.OrdinalIgnoreCase);
            foreach (var m in Masters)
                foreach (var l in m.Layouts) d.TryAdd(l.Part, (l, m));
            return _layouts = d;
        }
    }

    /// <summary>A slide's layout; null when the file has lost it.</summary>
    public SlideLayout? LayoutOf(Slide slide) => Layouts.TryGetValue(slide.LayoutPart, out var l) ? l.Layout : null;

    /// <summary>The master behind a slide or layout (a master's own is itself); null for notes and handouts.</summary>
    public SlideMaster? MasterOf(SlidePage page) => page switch
    {
        SlideMaster m => m,
        SlideLayout l => Layouts.TryGetValue(l.Part, out var x) ? x.Master : Masters.FirstOrDefault(),
        Slide s => Layouts.TryGetValue(s.LayoutPart, out var x) ? x.Master : Masters.FirstOrDefault(),
        _ => null,
    };

    /// <summary>Lets go of the content of every page nobody edited; it is read again when needed. For tabs that are hidden.</summary>
    public void Release()
    {
        foreach (var s in Slides)
            if (Origin?.Holds(s) == true) s.Release();
        foreach (var m in Masters) Resolve.PageResolver.Forget(m);
        if (NotesMaster is { } notes) Resolve.PageResolver.Forget(notes);
    }

    // ───────────── changes ─────────────

    /// <summary>Another version of a page in its place.</summary>
    internal Presentation With(SlidePage page)
    {
        switch (page)
        {
            case Slide s:
            {
                var i = IndexOf(s.Part);
                return i < 0 || ReferenceEquals(Slides[i], s) ? this : this with { Slides = Slides.SetItem(i, s) };
            }
            case SlideMaster m:
                for (var i = 0; i < Masters.Length; i++)
                    if (Masters[i].Part == m.Part) return ReferenceEquals(Masters[i], m) ? this : this with { Masters = Masters.SetItem(i, m) };
                return this;
            case SlideLayout l:
                foreach (var m in Masters)
                    for (var i = 0; i < m.Layouts.Length; i++)
                        if (m.Layouts[i].Part == l.Part) return ReferenceEquals(m.Layouts[i], l) ? this : With(m.With(m.Loaded with { Layouts = m.Layouts.SetItem(i, l) }));
                return this;
            case NotesPage n: return OwnerOfNotes(n.Part) is { } owner && !ReferenceEquals(owner.Notes, n) ? With(owner.With(owner.Loaded with { Notes = n })) : this;
            case PrintMaster { Kind: PageKind.NotesMaster } n: return this with { NotesMaster = n };
            case PrintMaster h: return this with { HandoutMaster = h };
            default: return this;
        }
    }

    /// <summary>Changes presentation.xml.</summary>
    internal Presentation Change(Action<XmlEdit, XElem> change)
    {
        var edit = new XmlEdit(Root);
        change(edit, Element);
        return edit.Any ? this with { Root = Fragment.Parse(edit.Apply()) } : this;
    }

    internal Presentation()
    {
    }

    // the lookup tables belong to one version
    private Presentation(Presentation from)
    {
        (Part, Root, Slides, Sections, Masters, NotesMaster, HandoutMaster) = (from.Part, from.Root, from.Slides, from.Sections, from.Masters, from.NotesMaster, from.HandoutMaster);
        (Authors, Properties, TableStyles, Origin) = (from.Authors, from.Properties, from.TableStyles, from.Origin);
    }

    public bool Equals(Presentation? other) => ReferenceEquals(this, other);

    public override int GetHashCode() => System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(this);

    public override string ToString() => string.Create(CultureInfo.InvariantCulture, $"{Part}: {Slides.Length} slides");
}

/// <summary>What was read from the file.</summary>
internal sealed class PresentationOrigin
{
    public Presentation Presentation { get; set; } = null!;

    private HashSet<SlidePage>? _slides;

    /// <summary>Is this the very page that was read (so that it can be read again)?</summary>
    public bool Holds(SlidePage page) => (_slides ??= [.. Presentation.Slides]).Contains(page);
}
