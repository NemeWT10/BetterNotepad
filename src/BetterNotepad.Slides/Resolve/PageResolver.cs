using System.Collections.Concurrent;
using System.Runtime.CompilerServices;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Resolve;

/// <summary>
/// Answers "what does this look like" for the shapes of one page through the whole chain: the shape itself, the placeholder of the
/// layout, that of the master, the master's text styles, the presentation's defaults, the theme with the color map that counts here.
/// Get one with <see cref="Of"/>: it is the same object (with everything it worked out so far) until the layout, the master, the theme or
/// the page's color map changes. Thread-safe.
/// </summary>
public sealed class PageResolver
{
    private sealed record Key(string Part, SlidePage? Layout, string Colors, XElem? Defaults, ThemePart? Override);

    private static readonly ConditionalWeakTable<SlidePage, ConcurrentDictionary<Key, PageResolver>> Known = new();
    private static readonly Dictionary<string, double> NoAdjusts = [];

    private readonly SlidePage? _layout, _master;
    private readonly XElem? _defaults;
    private readonly PageKind _kind;
    private readonly ThemePart? _themePart;
    private readonly ConditionalWeakTable<Shape, Shape[]> _chains = new();
    private readonly ConcurrentDictionary<(string List, string Style, string Kind, Shape? Layout, Shape? Master), TextStyles> _styles = new();
    private readonly ConditionalWeakTable<Table, TableLook> _tables = new();
    private ParaValues[]?[]? _masterLists;

    private PageResolver(Presentation presentation, SlidePage page, SlidePage? layout, SlidePage? master, ThemePart? theme, ThemePart? own, IReadOnlyDictionary<string, string>? colors)
    {
        (Part, _kind, _layout, _master, _defaults, _themePart) = (page.Part, page.Kind, layout, master, presentation.DefaultTextStyle, own?.Element.Child("a:fmtScheme") is null ? theme : own);
        Theme = (theme?.Theme ?? Theme.Default).Overridden(own?.Element).Mapped(colors);
        TableStyles = presentation.TableStyles;
    }

    /// <summary>The page's part: relationships in its shapes refer to it.</summary>
    public string Part { get; }

    /// <summary>Colors ("tx1", "bg1", "accent1"…) and fonts as they count on this page.</summary>
    public Theme Theme { get; }

    internal TextPart TableStyles { get; }

    /// <param name="page">A page of the presentation; it may be one of an earlier version.</param>
    /// <param name="shownOn">The slide in whose colors a layout or master is drawn as backdrop.</param>
    public static PageResolver Of(Presentation presentation, SlidePage page, SlidePage? shownOn = null)
    {
        SlidePage? layout = page is Slide s ? presentation.LayoutOf(s) : null;
        SlidePage? master = page switch { SlideMaster or PrintMaster => page, NotesPage => presentation.NotesMaster, _ => presentation.MasterOf(page) };
        var own = shownOn ?? page;
        var colors = own.ColorMap ?? (own is Slide onSlide ? presentation.LayoutOf(onSlide)?.ColorMap : null) ?? master?.ColorMap;
        var theme = master switch { SlideMaster m => m.Theme, PrintMaster p => p.Theme, _ => presentation.Masters.FirstOrDefault()?.Theme };
        // colors of its own: those of the slide also count for the shapes of layout and master behind it
        var over = presentation.OverrideOf(own);
        // a page without any master is a rare damage: it shares the table of the presentation's first slide
        var holder = master ?? presentation.Masters.FirstOrDefault() ?? page;
        var key = new Key(page.Part, layout, colors is null ? "" : string.Join(';', colors.OrderBy(static c => c.Key, StringComparer.Ordinal).Select(static c => c.Key + c.Value)), presentation.DefaultTextStyle, over);
        var all = Known.GetValue(holder, static _ => new ConcurrentDictionary<Key, PageResolver>());
        if (all.TryGetValue(key, out var known) && ReferenceEquals(known.TableStyles, presentation.TableStyles)) return known;
        return all[key] = new PageResolver(presentation, page, layout, master is null || ReferenceEquals(master, page) ? null : master, theme, over, colors) { Self = page is SlideMaster or PrintMaster ? page : null };
    }

    /// <summary>Lets go of everything worked out for the pages of a master; it is worked out again when needed.</summary>
    internal static void Forget(SlidePage master) => Known.Remove(master);

    /// <summary>The master itself, when the page is one: its text styles count for its own placeholders.</summary>
    private SlidePage? Self { get; init; }

    // ───────────── placeholders ─────────────

    /// <summary>The shape, then the placeholders it takes over what it does not say itself: that of the layout, that of the master.</summary>
    public IReadOnlyList<Shape> Chain(Shape shape) => _chains.GetValue(shape, s =>
    {
        if (s.Placeholder is not { } ph) return [s];
        var below = _layout is null ? null : Match(ph, _layout, true);
        // the layout may have given its placeholder another kind
        var root = _master is null ? null : Match(below?.Placeholder ?? ph, _master, false) ?? Match(ph, _master, false);
        return below is null ? root is null ? [s] : [s, root] : root is null ? [s, below] : [s, below, root];
    });

    /// <summary>
    /// The placeholder that belongs to one of a page above. In a layout the number (idx) counts, for titles and footers the kind; a
    /// master has one of each kind, and everything with content belongs to its body.
    /// </summary>
    internal static Shape? Match(Placeholder ph, SlidePage below, bool byIndex)
    {
        // left over after a change of layout: it has everything itself
        if (byIndex && ph.Index == Placeholder.NoIndex) return null;
        Shape? sameIndex = null, sameType = null;
        foreach (var s in below.AllShapes())
        {
            if (s.Placeholder is not { } p) continue;
            if (ph.IsTitle || ph.IsFooter)
            {
                if (ph.IsTitle ? p.IsTitle : p.Type == ph.Type) return s;
                continue;
            }
            if (!byIndex)
            {
                if (p.Type == ph.Type && ph.Type == "sldImg") return s;
                if (p.Type == "body" && ph.IsBody) return s;
                continue;
            }
            if (p.IsTitle || p.IsFooter) continue;
            if (p.Index == ph.Index)
            {
                if (p.Type == ph.Type) return s;
                sameIndex ??= s;
            }
            else if (p.Type == ph.Type) sameType ??= s;
        }
        return sameIndex ?? sameType;
    }

    // ───────────── place, geometry, look ─────────────

    /// <summary>Where a shape is; a placeholder without a place of its own takes that of the layout or master.</summary>
    public ShapeBox BoxOf(Shape shape)
    {
        foreach (var s in Chain(shape))
            if (s.OwnBox is { } box) return box;
        return default;
    }

    /// <param name="groupFill">What a:grpFill means here: the fill of the group around.</param>
    public PageShapeLook LookOf(Shape shape, Fill? groupFill = null)
    {
        var chain = Chain(shape);
        XElem? geometry = null, effects = null, style = null, scene = null, depth = null;
        Fill? fill = null;
        var fillPart = Part;
        foreach (var s in chain)
        {
            style ??= s.Style;
            if (s.Properties is not { } p) continue;
            geometry ??= p.Child("a:prstGeom") is not null || p.Child("a:custGeom") is not null ? p : null;
            effects ??= p.Child("a:effectLst") ?? p.Child("a:effectDag");
            scene ??= p.Child("a:scene3d");
            depth ??= p.Child("a:sp3d");
            if (fill is null && (fill = ShapeLook.FillOf(p, Theme, null, groupFill)) is not null) fillPart = PartOf(chain, s);
        }
        // what the style refers to in the theme lies under everything the shapes say
        var themed = ShapeLook.Resolve(null, style, Theme, groupFill);
        if (fill is null)
        {
            fill = themed.Fill;
            if (fill is PictureFill && _themePart is not null) fillPart = _themePart.Part;
        }
        var line = themed.Line;
        for (var i = chain.Count - 1; i >= 0; i--)
            if (chain[i].Properties?.Child("a:ln") is { } ln) line = ShapeLook.ReadLine(ln, Theme, null, line);
        Rgba? effectColor = null;
        if (style?.Child("a:effectRef") is { } reference && reference.Int("idx") is > 0 and var index && Theme.FormatScheme?.Child("a:effectStyleLst") is { } list && index <= list.Children.Count)
        {
            effectColor = Theme.ColorIn(reference);
            var themedEffects = list.Children[index - 1];
            effects ??= themedEffects.Child("a:effectLst");
            scene ??= themedEffects.Child("a:scene3d");
            depth ??= themedEffects.Child("a:sp3d");
        }
        var shadow = chain.Any(static s => s.Properties?.Child("a:effectLst") is not null) ? ShapeLook.ReadShadow(effects, Theme, null) : themed.Shadow;
        var (g, adjusts, preset) = geometry is null ? (PresetShapes.Get(shape is ConnectorShape ? "line" : "rect")!, NoAdjusts, shape is ConnectorShape ? "line" : "rect") : ShapeGeometry.FromProperties(geometry);
        return new PageShapeLook(BoxOf(shape), g, adjusts, preset, fill, fillPart, line, shadow, effects) { EffectColor = effectColor, Scene = scene, Depth = depth };
    }

    private string PartOf(IReadOnlyList<Shape> chain, Shape s)
    {
        if (ReferenceEquals(s, chain[0])) return Part;
        return _layout is not null && _layout.Find(s.Id) is { } l && ReferenceEquals(l, s) ? _layout.Part : _master?.Part ?? Part;
    }

    /// <summary>The page's paint: its own, or that of the layout or master.</summary>
    public BackgroundLook BackgroundOf(SlidePage page)
    {
        foreach (var p in new[] { page, _layout, _master })
        {
            if (p?.Background is not { } b) continue;
            if (b.Fill is { } own) return new BackgroundLook(ShapeLook.ReadFill(own, Theme) ?? Fill.None, p.Part);
            if (b.Reference is not { } reference || reference.Int("idx") is not { } index) continue;
            var color = Theme.ColorIn(reference);
            var list = index > 1000 ? Theme.FormatScheme?.Child("a:bgFillStyleLst") : Theme.FormatScheme?.Child("a:fillStyleLst");
            var i = index > 1000 ? index - 1001 : index - 1;
            if (list is not null && i >= 0 && i < list.Children.Count && ShapeLook.ReadFill(list.Children[i], Theme, color) is { } fill) return new BackgroundLook(fill, _themePart?.Part ?? p.Part);
            return new BackgroundLook(color is { } c && index != 0 && index != 1000 ? new SolidFill(c) : Fill.None, p.Part);
        }
        return new BackgroundLook(new SolidFill(Theme.Color("bg1") ?? Rgba.White), Part);
    }

    /// <summary>Shapes of the master and layout that show behind a page, from back to front. Placeholders there are only patterns and do not show.</summary>
    public static IEnumerable<BackdropShape> BackdropOf(Presentation presentation, SlidePage page)
    {
        SlidePage? layout = page is Slide s ? presentation.LayoutOf(s) : null, master = page is NotesPage ? presentation.NotesMaster : page is SlideMaster or PrintMaster ? null : presentation.MasterOf(page);
        if (page is Slide { ShowsMasterShapes: false } or SlideLayout { ShowsMasterShapes: false }) yield break;
        if (master is not null && layout is not SlideLayout { ShowsMasterShapes: false })
            foreach (var x in master.Shapes)
                if (x.Placeholder is null && !x.Hidden) yield return new BackdropShape(master, x);
        foreach (var x in layout?.Shapes ?? [])
            if (x.Placeholder is null && !x.Hidden) yield return new BackdropShape(layout!, x);
    }

    // ───────────── text ─────────────

    /// <summary>How the text stands in a shape.</summary>
    public BodyLook BodyOf(AutoShape shape)
    {
        var chain = Chain(shape);
        var list = new List<XElem>(3);
        foreach (var s in chain)
            if ((s as AutoShape)?.Text?.Properties is { } p) list.Add(p);
        return ReadBody(list);
    }

    internal static BodyLook ReadBody(IReadOnlyList<XElem> chain)
    {
        var usual = new BodyLook();
        XElem? fit = null, warp = null;
        var depth = false;
        foreach (var p in chain)
        {
            fit ??= p.Children.FirstOrDefault(static c => c.Name is "a:noAutofit" or "a:normAutofit" or "a:spAutoFit");
            warp ??= p.Child("a:prstTxWarp");
            depth |= p.Child("a:sp3d") is not null;
        }
        return new BodyLook
        {
            Left = Pt("lIns") ?? usual.Left, Top = Pt("tIns") ?? usual.Top, Right = Pt("rIns") ?? usual.Right, Bottom = Pt("bIns") ?? usual.Bottom, Anchor = Text("anchor") ?? "t", AnchorCenter = Is("anchorCtr") ?? false,
            Wrap = Text("wrap") != "none", Direction = Text("vert") ?? "horz", Rotation = (Number("rot") ?? 0) / 60000, Upright = Is("upright") ?? false, Columns = (int)Math.Clamp(Number("numCol") ?? 1, 1, 16),
            ColumnGap = Pt("spcCol") ?? 0, ColumnsRightToLeft = Is("rtlCol") ?? false,
            Autofit = fit?.Name switch { "a:normAutofit" => AutofitKind.Shrink, "a:spAutoFit" => AutofitKind.Grow, _ => AutofitKind.None },
            FontScale = fit?.Double("fontScale") / 100000 ?? 1, SpacingReduction = fit?.Double("lnSpcReduction") / 100000 ?? 0,
            VerticalOverflow = Text("vertOverflow") ?? "overflow", HorizontalOverflow = Text("horzOverflow") ?? "overflow", KeepsOuterSpacing = Is("spcFirstLastPara") ?? false,
            Warp = warp?["prst"] is null or "textNoShape" ? null : warp, Has3D = depth,
        };

        string? Text(string name)
        {
            foreach (var p in chain)
                if (p[name] is { } v) return v;
            return null;
        }

        double? Number(string name)
        {
            foreach (var p in chain)
                if (p.Double(name) is { } v) return v;
            return null;
        }

        double? Pt(string name) => Number(name) / Units.EmuPerPoint;

        bool? Is(string name) => XElem.ParseBool(Text(name));
    }

    /// <summary>The text styles of a shape. Typing in it does not change them: the same object comes back.</summary>
    public TextStyles StylesOf(AutoShape shape)
    {
        var chain = Chain(shape);
        Shape? layout = null, master = null;
        for (var i = 1; i < chain.Count; i++)
            if (_layout is not null && layout is null && ReferenceEquals(_layout.Find(chain[i].Id), chain[i])) layout = chain[i];
            else master = chain[i];
        var kind = shape.Placeholder is not { } ph ? "" : KindOf(layout?.Placeholder is { IsBody: false } below ? below : ph);
        var style = shape.Style?.Child("a:fontRef");
        var own = shape.Text?.ListStyle is { Children.Count: > 0 } list ? list : null;
        var key = (own is null ? "" : shape.Text!.Frame.Slice(own), style is null ? "" : FontRefKey(style), kind, layout, master);
        if (_styles.TryGetValue(key, out var known)) return known;
        return _styles.GetOrAdd(key, _ => new TextStyles(Theme, TextStyles.Merge(
        [
            TextStyles.Read(own, Part), TextStyles.Read((layout as AutoShape)?.Text?.ListStyle, _layout?.Part ?? Part), TextStyles.Read((master as AutoShape)?.Text?.ListStyle, _master?.Part ?? Part),
            // a shape style counts more than the text styles of the master, but less than what a placeholder of layout or master says in a
            // list of its own; font and color each come from the first style in the chain that names one
            TextStyles.Everywhere(chain.Select(static s => FontReference(s.Style?.Child("a:fontRef"))).OfType<RunValues>().Aggregate((RunValues?)null, static (all, next) => all?.Over(next) ?? next)),
            kind.Length == 0 ? null : MasterList(kind), .. Defaults(kind),
        ])));

        static string FontRefKey(XElem e) => string.Concat(e["idx"], e.Children.Count == 0 ? "" : Describe(e.Children[0]));

        static string Describe(XElem e) => e.Name + e["val"] + string.Concat(e.Attrs.Select(static a => a.Name + a.Value)) + string.Concat(e.Children.Select(Describe));
    }

    /// <summary>The text styles of anything on the page that is neither placeholder nor styled shape: table cells without a style, new text boxes.</summary>
    public TextStyles PlainStyles => _styles.GetOrAdd(("", "", "plain", null, null), _ => new TextStyles(Theme, TextStyles.Merge(Defaults(""))));

    /// <param name="key">Says which parts of which table style <paramref name="fromStyle"/> was put together from.</param>
    internal TextStyles CellStyles(string key, RunValues? fromStyle, TextBody text)
    {
        var own = text.ListStyle is { Children.Count: > 0 } list ? list : null;
        return _styles.GetOrAdd((own is null ? "" : text.Frame.Slice(own), key, "cell", null, null), _ => new TextStyles(Theme, TextStyles.Merge([TextStyles.Read(own, Part), TextStyles.Everywhere(fromStyle), .. Defaults("")])));
    }

    private IEnumerable<ParaValues[]?> Defaults(string kind)
    {
        // notes have one list for everything
        if (kind != "other") yield return TextStyles.Read(_defaults, Part);
        yield return MasterList("other");
        if (kind == "other") yield return TextStyles.Read(_defaults, Part);
    }

    internal static RunValues? FontReference(XElem? fontRef) => fontRef is null ? null : new RunValues
    {
        Fill = fontRef.Children.Count > 0 ? fontRef : null,
        Latin = fontRef["idx"] switch { "major" => "+mj-lt", "minor" => "+mn-lt", _ => null },
        EastAsian = fontRef["idx"] switch { "major" => "+mj-ea", "minor" => "+mn-ea", _ => null },
        Complex = fontRef["idx"] switch { "major" => "+mj-cs", "minor" => "+mn-cs", _ => null },
    };

    /// <summary>Which of the master's lists a placeholder takes: "title", "body", "other", in notes "notes".</summary>
    private string KindOf(Placeholder ph) => _kind is PageKind.Notes or PageKind.NotesMaster or PageKind.HandoutMaster ? ph.Type == "body" ? "notes" : "other" : ph.IsTitle ? "title" : ph.IsBody ? "body" : "other";

    private ParaValues[]? MasterList(string kind)
    {
        var lists = _masterLists ??= Load();
        return kind switch { "title" => lists[0], "body" => lists[1], "other" => lists[2], _ => lists[3] };

        ParaValues[]?[] Load()
        {
            var master = Self ?? _master;
            var part = master?.Part ?? Part;
            var styles = (master as SlideMaster)?.TextStyles;
            return [TextStyles.Read(styles?.Child("p:titleStyle"), part), TextStyles.Read(styles?.Child("p:bodyStyle"), part), TextStyles.Read(styles?.Child("p:otherStyle"), part),
                TextStyles.Read((master as PrintMaster)?.NotesStyle, part)];
        }
    }

    // ───────────── tables ─────────────

    /// <summary>Fills, lines and text styles of a table's cells.</summary>
    public TableLook LookOf(Table table) => _tables.GetValue(table, t => TableLook.Make(t, this));
}
