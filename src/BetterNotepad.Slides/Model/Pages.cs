using System.Collections.Immutable;
using System.Globalization;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Timing;

namespace BetterNotepad.Slides.Model;

public enum PageKind : byte { Slide, Layout, Master, Notes, NotesMaster, HandoutMaster }

/// <summary>What a page is painted with first: a fill of its own (p:bgPr) or one of the theme's (p:bgRef).</summary>
/// <param name="Fill">a:solidFill, a:gradFill, a:blipFill… of its own.</param>
/// <param name="Reference">p:bgRef: the number of a fill of the theme and its color.</param>
public sealed record Background(XElem? Fill, XElem? Reference)
{
    internal static Background? Read(XElem? bg)
    {
        if (bg?.Child("p:bgPr") is { } own) return new Background(own.Children.FirstOrDefault(static c => Orders.Fills.Contains(c.Name)), null);
        return bg?.Child("p:bgRef") is { } reference ? new Background(null, reference) : null;
    }
}

/// <summary>Which of date, footer, slide number and header pages made from a layout or master get (p:hf).</summary>
public sealed record FooterSwitches(bool Date = true, bool Footer = true, bool Number = true, bool Header = true);

/// <summary>What is in a page's part: everything but the shapes as text (the frame), and the shapes.</summary>
internal sealed class PageContent
{
    private Dictionary<int, Shape>? _byId;
    private FooterSwitches? _switches;
    private Transition? _transition;
    private SlideTiming? _timing;
    private bool _transitionRead;

    public required Fragment Frame { get; init; }

    /// <summary>The stretch of the frame's source in which the shapes stand.</summary>
    public required int From { get; init; }
    public required int To { get; init; }
    public required ImmutableArray<Shape> Shapes { get; init; }

    /// <summary>Text in front of the root element (the XML declaration).</summary>
    public string Prolog { get; init; } = "";

    /// <summary>Why the part could not be read; it is kept as it is.</summary>
    public string? Problem { get; init; }

    /// <summary>Colors, fonts or formats of this page's own in place of those of the theme (a:themeOverride); null = as the theme.</summary>
    public ThemePart? Override { get; init; }

    public PageContent WithOverride(ThemePart? own) => ReferenceEquals(own, Override) ? this : new() { Frame = Frame, From = From, To = To, Shapes = Shapes, Prolog = Prolog, Problem = Problem, Override = own };

    public XElem Root => Frame.Element;

    public Dictionary<int, Shape> ById
    {
        get
        {
            if (_byId is { } d) return d;
            d = [];
            foreach (var s in Shapes.SelectMany(static s => s.Descendants())) d.TryAdd(s.Id, s);
            return _byId = d;
        }
    }

    public Transition? Transition
    {
        get
        {
            if (_transitionRead) return _transition;
            _transition = Transition.Read(Frame);
            _transitionRead = true;
            return _transition;
        }
    }

    public SlideTiming Timing => _timing ??= SlideTiming.Read(Frame);

    public FooterSwitches Switches => _switches ??= Root.Child("p:hf") is { } hf
        ? new FooterSwitches(hf.Bool("dt") ?? true, hf.Bool("ftr") ?? true, hf.Bool("sldNum") ?? true, hf.Bool("hdr") ?? true) : new FooterSwitches();

    /// <summary>The whole part's text.</summary>
    public string Compose() => string.Concat(Prolog, Frame.Source.AsSpan(Root.Start, From - Root.Start), ShapeReader.Join(Shapes), Frame.Source.AsSpan(To, Root.End - To));

    public PageContent With(ImmutableArray<Shape> shapes) => new() { Frame = Frame, From = From, To = To, Shapes = shapes, Prolog = Prolog, Override = Override };

    /// <summary>Changes anything but the shapes, which stay the same objects.</summary>
    public PageContent Change(Action<XmlEdit, XElem> change)
    {
        var edit = new XmlEdit(Frame);
        change(edit, Root);
        if (!edit.Any) return this;
        edit.Replace(From, To, "", last: true);
        return Read(Fragment.Parse(edit.Apply()), Shapes, Prolog).WithOverride(Override);
    }

    /// <summary>Another text of everything but the shapes, and other shapes.</summary>
    public PageContent Rewrite(Func<string, string> change)
    {
        var shapes = Shapes.Select(s => s.Xml is var xml && change(xml) is var next && next == xml ? s : ShapeReader.Read(next)).ToImmutableArray();
        var frame = With([]).Compose()[Prolog.Length..];
        var text = change(frame);
        if (text != frame) return Read(Fragment.Parse(text), shapes, Prolog).WithOverride(Override);
        return shapes.AsSpan().SequenceEqual(Shapes.AsSpan()) ? this : With(shapes);
    }

    public static PageContent Read(Fragment frame, ImmutableArray<Shape>? shapes = null, string prolog = "")
    {
        var root = frame.Element;
        if (root.Path("p:cSld", "p:spTree") is not { } tree) throw new InvalidDataException("The page has no shape tree.");
        if (tree.ContentStart == tree.End)
        {
            // <p:spTree/>
            var edit = new XmlEdit(frame);
            edit.Append(tree, "<p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>");
            return Read(Fragment.Parse(edit.Apply()), shapes, prolog);
        }
        var (from, to) = ShapeReader.Members(tree);
        return new PageContent { Frame = frame, From = from, To = to, Shapes = shapes ?? Unique(ShapeReader.ReadMembers(frame, tree)), Prolog = prolog };
    }

    /// <summary>Files of other programs use an id twice now and then: the later shape gets a free one (also in the file, when it is saved).</summary>
    private static ImmutableArray<Shape> Unique(ImmutableArray<Shape> shapes)
    {
        var seen = new HashSet<int>();
        var clash = false;
        foreach (var s in shapes.SelectMany(static s => s.Descendants())) clash |= s.Id <= 0 || !seen.Add(s.Id);
        if (!clash) return shapes;
        var next = seen.Max() + 1;
        seen.Clear();
        return [.. shapes.Select(Own)];

        Shape Own(Shape s)
        {
            if (s.Id <= 0 || !seen.Add(s.Id)) s = s.WithId(next++);
            if (s is not GroupShape g) return s;
            ImmutableArray<Shape> children = [.. g.Children.Select(Own)];
            return children.AsSpan().SequenceEqual(g.Children.AsSpan()) ? g : g.With(children);
        }
    }
}

/// <summary>
/// Reads a page when somebody needs it and lets go of it again when asked (<see cref="Release"/>); a page that was edited holds its
/// content for good. Safe from several threads.
/// </summary>
internal sealed class PageLoader<T>(Func<T> load) where T : class
{
    private readonly Lock _lock = new();
    private T? _content;
    private WeakReference<T>? _weak;

    public PageLoader(T content) : this(() => content) => _content = content;

    public bool IsLoaded => _content is not null;

    public T Get()
    {
        if (_content is { } c) return c;
        lock (_lock)
        {
            if (_content is { } done) return done;
            if (_weak?.TryGetTarget(out var again) == true) return _content = again;
            return _content = load();
        }
    }

    public void Release()
    {
        lock (_lock)
        {
            if (_content is null) return;
            _weak = new WeakReference<T>(_content);
            _content = null;
        }
    }
}

/// <summary>
/// A slide, layout, master or notes page. Immutable: an edit makes a new one that shares every shape it did not touch.
/// <see cref="Part"/> names it for good, also while it is edited; it is what positions and selections refer to.
/// </summary>
public abstract class SlidePage
{
    private protected SlidePage(string part) => Part = part;

    /// <summary>The package part ("ppt/slides/slide1.xml"); relationship ids inside refer to it.</summary>
    public string Part { get; }

    public abstract PageKind Kind { get; }

    internal abstract PageContent Content { get; }

    internal abstract SlidePage With(PageContent content);

    /// <summary>Has it been read? The first use of its content reads it, on the thread that asks.</summary>
    public abstract bool IsLoaded { get; }

    /// <summary>The part is damaged: why. Such a page has no shapes and cannot be edited; it stays in the file as it is.</summary>
    public string? Problem => Content.Problem;

    /// <summary>From back to front.</summary>
    public ImmutableArray<Shape> Shapes => Content.Shapes;

    /// <summary>The root of the part. Everything but the shapes in it is current.</summary>
    public XElem Element => Content.Root;

    /// <summary>The name in the file: layouts and masters have one.</summary>
    public string Name => Element.Child("p:cSld")?["name"] ?? "";

    public Background? Background => Background.Read(Element.Path("p:cSld", "p:bg"));

    /// <summary>The page's own color map: that of a master, or the one with which a slide or layout overrides it.</summary>
    public IReadOnlyDictionary<string, string>? ColorMap
    {
        get
        {
            var e = Element.Child("p:clrMap") ?? Element.Path("p:clrMapOvr", "a:overrideClrMapping");
            return e?.Attrs.Where(static a => !a.Name.Contains(':')).ToDictionary(static a => a.Name, static a => a.Value, StringComparer.Ordinal);
        }
    }

    public FooterSwitches Switches => Content.Switches;

    /// <summary>Colors, fonts or formats of the page's own in place of those of the theme; null for nearly every page.</summary>
    public ThemePart? ThemeOverride => Content.Override;

    /// <summary>It says itself which footers new pages get (p:hf); without it <see cref="Switches"/> are all on, but nobody asked for them.</summary>
    public bool HasSwitches => Element.Child("p:hf") is not null;

    public Transition? Transition => Content.Transition;

    public SlideTiming Timing => Content.Timing;

    /// <summary>A shape anywhere on the page, also inside groups.</summary>
    public Shape? Find(int id) => Content.ById.GetValueOrDefault(id);

    /// <summary>Every shape, groups before their members.</summary>
    public IEnumerable<Shape> AllShapes() => Shapes.SelectMany(static s => s.Descendants());

    /// <summary>The groups around a shape, the outermost first.</summary>
    public IReadOnlyList<GroupShape> GroupsAround(int id)
    {
        var path = new List<GroupShape>();
        return Look(Shapes) ? path : [];

        bool Look(ImmutableArray<Shape> list)
        {
            foreach (var s in list)
            {
                if (s.Id == id) return true;
                if (s is not GroupShape g) continue;
                path.Add(g);
                if (Look(g.Children)) return true;
                path.RemoveAt(path.Count - 1);
            }
            return false;
        }
    }

    /// <summary>The placeholder of a kind ("title" also finds "ctrTitle").</summary>
    public Shape? FindPlaceholder(string type) => AllShapes().FirstOrDefault(s => s.Placeholder is { } p && (p.Type == type || (type == "title" && p.IsTitle)));

    // ───────────── changes ─────────────

    internal SlidePage With(ImmutableArray<Shape> shapes) => With(Content.With(shapes));

    /// <summary>Another version of one shape (null = gone); all others stay the same objects.</summary>
    internal SlidePage WithShape(int id, Func<Shape, Shape?> change)
    {
        var next = Replace(Shapes, id, change);
        return next == Shapes ? this : With(next);
    }

    internal static ImmutableArray<Shape> Replace(ImmutableArray<Shape> list, int id, Func<Shape, Shape?> change)
    {
        for (var i = 0; i < list.Length; i++)
        {
            var s = list[i];
            if (s.Id == id) return change(s) is not { } n ? list.RemoveAt(i) : ReferenceEquals(n, s) ? list : list.SetItem(i, n);
            if (s is not GroupShape g) continue;
            var inside = Replace(g.Children, id, change);
            if (inside != g.Children) return list.SetItem(i, g.With(inside));
        }
        return list;
    }

    internal SlidePage Change(Action<XmlEdit, XElem> change)
    {
        var next = Content.Change(change);
        return ReferenceEquals(next, Content) ? this : With(next);
    }

    /// <summary>An id no shape of the page has.</summary>
    internal int FreeId() => Math.Max(AllShapes().Select(static s => s.Id).DefaultIfEmpty(1).Max(), 1) + 1;

    public override string ToString() => $"{Kind} {Part}";
}

/// <summary>A slide with what hangs on it.</summary>
public sealed class Slide : SlidePage
{
    internal sealed record Parts(PageContent Content, string LayoutPart, NotesPage? Notes, ImmutableArray<SlideComment> Comments);

    private readonly PageLoader<Parts> _loader;

    internal Slide(string part, uint id, PageLoader<Parts> loader) : base(part) => (Id, _loader) = (id, loader);

    public override PageKind Kind => PageKind.Slide;

    /// <summary>The slide's number in the file (p:sldId id): sections and links to slides use it.</summary>
    public uint Id { get; }

    internal Parts Loaded => _loader.Get();

    internal override PageContent Content => Loaded.Content;

    public override bool IsLoaded => _loader.IsLoaded;

    internal void Release() => _loader.Release();

    /// <summary>The part of its layout.</summary>
    public string LayoutPart => Loaded.LayoutPart;

    /// <summary>The page with the speaker notes; null until there are some.</summary>
    public NotesPage? Notes => Loaded.Notes;

    public ImmutableArray<SlideComment> Comments => Loaded.Comments;

    /// <summary>Left out in the show.</summary>
    public bool Hidden => Element.Bool("show") == false;

    /// <summary>The master's (and layout's) own shapes are shown behind the slide's.</summary>
    public bool ShowsMasterShapes => Element.Bool("showMasterSp") != false;

    /// <summary>The text of its title, as one line; "" without one.</summary>
    public string TitleText => (FindPlaceholder("title") as AutoShape)?.Text?.PlainText.Replace('\n', ' ').Trim() ?? "";

    internal Slide With(Parts parts) => new(Part, Id, new PageLoader<Parts>(parts));

    internal override SlidePage With(PageContent content) => With(Loaded with { Content = content });
}

/// <summary>A layout: the arrangement of placeholders slides are made from.</summary>
public sealed class SlideLayout : SlidePage
{
    private readonly PageLoader<PageContent> _loader;

    internal SlideLayout(string part, uint id, PageLoader<PageContent> loader) : base(part) => (Id, _loader) = (id, loader);

    public override PageKind Kind => PageKind.Layout;

    public uint Id { get; }

    internal override PageContent Content => _loader.Get();

    public override bool IsLoaded => _loader.IsLoaded;

    /// <summary>"title", "obj", "secHead", "twoObj", "twoTxTwoObj", "titleOnly", "blank", "objTx", "picTx", "vertTx", "vertTitleAndTx"; "cust" for others.</summary>
    public string LayoutType => Element["type"] ?? "cust";

    public bool ShowsMasterShapes => Element.Bool("showMasterSp") != false;

    /// <summary>Stays although no slide uses it.</summary>
    public bool Preserved => Element.Bool("preserve") == true;

    internal override SlidePage With(PageContent content) => new SlideLayout(Part, Id, new PageLoader<PageContent>(content));
}

/// <summary>A theme with the text it was read from.</summary>
public sealed class ThemePart
{
    private readonly Lazy<Fragment> _fragment;
    private readonly Lazy<Theme> _theme;

    internal ThemePart(string part, Func<string> text)
    {
        Part = part;
        _fragment = new Lazy<Fragment>(() =>
        {
            try
            {
                var t = text();
                return new Fragment(t, XmlParser.Parse(t));
            }
            catch (InvalidDataException)
            {
                return Fragment.Parse("<a:theme/>");
            }
        });
        _theme = new Lazy<Theme>(() => Theme.Parse(Element));
    }

    /// <summary>"ppt/theme/theme1.xml"; pictures in the theme's fills refer to it.</summary>
    public string Part { get; }

    internal Fragment Fragment => _fragment.Value;

    public XElem Element => _fragment.Value.Element;

    public Theme Theme => _theme.Value;

    public string Name => Element["name"] ?? "";

    public string ColorsName => Element.Path("a:themeElements", "a:clrScheme")?["name"] ?? "";

    public string FontsName => Element.Path("a:themeElements", "a:fontScheme")?["name"] ?? "";

    internal ThemePart Change(Action<XmlEdit, XElem> change)
    {
        var edit = new XmlEdit(Fragment);
        change(edit, Element);
        if (!edit.Any) return this;
        var text = edit.Apply(0, Fragment.Source.Length);
        return new ThemePart(Part, () => text);
    }
}

/// <summary>A slide master: theme, color map, text styles, its own shapes and its layouts.</summary>
public sealed class SlideMaster : SlidePage
{
    internal sealed record Parts(PageContent Content, ThemePart Theme, ImmutableArray<SlideLayout> Layouts);

    private readonly PageLoader<Parts> _loader;

    internal SlideMaster(string part, uint id, PageLoader<Parts> loader) : base(part) => (Id, _loader) = (id, loader);

    public override PageKind Kind => PageKind.Master;

    public uint Id { get; }

    internal Parts Loaded => _loader.Get();

    internal override PageContent Content => Loaded.Content;

    public override bool IsLoaded => _loader.IsLoaded;

    public ThemePart Theme => Loaded.Theme;

    public ImmutableArray<SlideLayout> Layouts => Loaded.Layouts;

    /// <summary>p:txStyles with p:titleStyle, p:bodyStyle and p:otherStyle.</summary>
    public XElem? TextStyles => Element.Child("p:txStyles");

    public bool Preserved => Element.Bool("preserve") == true;

    internal SlideMaster With(Parts parts) => new(Part, Id, new PageLoader<Parts>(parts));

    internal override SlidePage With(PageContent content) => With(Loaded with { Content = content });
}

/// <summary>The page with a slide's notes: a picture of the slide and the text.</summary>
public sealed class NotesPage : SlidePage
{
    private readonly PageLoader<PageContent> _loader;

    internal NotesPage(string part, PageLoader<PageContent> loader) : base(part) => _loader = loader;

    public override PageKind Kind => PageKind.Notes;

    internal override PageContent Content => _loader.Get();

    public override bool IsLoaded => _loader.IsLoaded;

    /// <summary>The placeholder with the notes.</summary>
    public AutoShape? Body => FindPlaceholder("body") as AutoShape;

    /// <summary>The notes as plain text.</summary>
    public string Text => Body?.Text?.PlainText ?? "";

    internal override SlidePage With(PageContent content) => new NotesPage(Part, new PageLoader<PageContent>(content));
}

/// <summary>The master of notes pages or handouts: one per presentation, with a theme of its own.</summary>
public sealed class PrintMaster : SlidePage
{
    internal sealed record Parts(PageContent Content, ThemePart Theme);

    private readonly PageLoader<Parts> _loader;

    internal PrintMaster(string part, PageKind kind, PageLoader<Parts> loader) : base(part) => (Kind, _loader) = (kind, loader);

    public override PageKind Kind { get; }

    internal override PageContent Content => _loader.Get().Content;

    public override bool IsLoaded => _loader.IsLoaded;

    public ThemePart Theme => _loader.Get().Theme;

    /// <summary>p:notesStyle.</summary>
    public XElem? NotesStyle => Element.Child("p:notesStyle");

    internal PrintMaster With(Parts parts) => new(Part, Kind, new PageLoader<Parts>(parts));

    internal override SlidePage With(PageContent content) => With(_loader.Get() with { Content = content });
}
