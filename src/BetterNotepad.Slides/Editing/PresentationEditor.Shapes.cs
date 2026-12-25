using System.Collections.Immutable;
using System.Globalization;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Timing;
using BetterNotepad.Slides.Writing;

namespace BetterNotepad.Slides.Editing;

// Shapes on the page in front: new ones, their place, order and look.
public sealed partial class PresentationEditor
{
    private SlidePage FrontPage => Editable(Selection.Page);

    private SlideSelection Shapes(params ReadOnlySpan<int> ids) => Selection with { Shapes = [.. ids], Text = null, Cells = null, InsertAt = null };

    /// <summary>Stores a picture and links it from a page.</summary>
    private string AddImage(string page, ImageData image) => Package.AddRel(page, "image", MediaParts.Store(Package, image.Bytes, image.Extension));

    private string NewLanguage => XmlText.Attr(Language ?? Presentation.DefaultTextStyle?.Path("a:defPPr", "a:defRPr")?["lang"] ?? "en-US");

    /// <summary>What shapes of this kind get unless the theme says otherwise (a:spDef, a:lnDef, a:txDef).</summary>
    private XElem? Default(string name) => ThemeText?.Element.Path("a:objectDefaults", name);

    private Fragment? ThemeText => (Presentation.MasterOf(FrontPage)?.Theme ?? Presentation.NotesMaster?.Theme)?.Fragment;

    /// <summary>Puts a shape in front of all others and selects it.</summary>
    private int Add(string xml, SlideEditKind kind = SlideEditKind.Insert)
    {
        var page = FrontPage;
        var shape = ShapeReader.Read(xml);
        Apply(kind, page.With(page.Shapes.Add(shape)), Shapes(shape.Id));
        return shape.Id;
    }

    // ───────────── new shapes ─────────────

    /// <summary>A shape of the gallery ("rect", "ellipse"…) with the look new shapes have; its id. It is selected.</summary>
    public int AddShape(string preset, ShapeBox box)
    {
        if (PresetShapes.IsLine(preset)) return AddConnector(preset, (box.FlipH ? box.Right : box.X, box.FlipV ? box.Bottom : box.Y), (box.FlipH ? box.X : box.Right, box.FlipV ? box.Y : box.Bottom));
        var id = FrontPage.FreeId();
        var own = Default("a:spDef");
        string Own(string name) => own?.Child(name) is { } e ? ThemeText!.Slice(e) : "";
        // the theme's own default replaces the usual look
        var look = own?.Child("a:spPr") is { } p ? string.Concat(p.Children.Where(static c => c.Name is not ("a:xfrm" or "a:prstGeom" or "a:custGeom")).Select(ThemeText!.Slice)) : "";
        var style = own?.Child("a:style") is { } st ? $"<p:style>{ThemeText!.Source[st.ContentStart..st.ContentEnd]}</p:style>" : own is not null && look.Length > 0 ? "" : ShapeStyles.New;
        var body = Own("a:bodyPr") is { Length: > 0 } b ? b : "<a:bodyPr rtlCol=\"0\" anchor=\"ctr\"/>";
        var list = Own("a:lstStyle") is { Length: > 0 } l ? l : "<a:lstStyle/>";
        return Add($"<p:sp><p:nvSpPr>{PageXml.Names(id, $"{Names.Presets.GetValueOrDefault(preset, Names.Shape)} {id - 1}")}<p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>{PageXml.Transform(box)}{SpecXml.Geometry(preset)}{look}</p:spPr>{style}"
            + $"<p:txBody>{body}{list}<a:p><a:pPr algn=\"ctr\"/><a:endParaRPr lang=\"{NewLanguage}\"/></a:p></p:txBody></p:sp>");
    }

    /// <summary>A text box; without height it grows with its text. The caret stands in it.</summary>
    public int AddTextBox(ShapeBox box, bool vertical = false)
    {
        var id = FrontPage.FreeId();
        var wrap = box.Width > 0;
        if (box.Width <= 0) box = box with { Width = 184731 };
        // one line of 18 points with the usual margins
        var free = box.Height <= 0;
        if (free) box = box with { Height = 369332 };
        var own = Default("a:txDef")?.Child("a:spPr") is { } p ? string.Concat(p.Children.Where(static c => c.Name is not ("a:xfrm" or "a:prstGeom" or "a:custGeom")).Select(ThemeText!.Slice)) : "<a:noFill/>";
        var page = FrontPage;
        var shape = ShapeReader.Read($"<p:sp><p:nvSpPr>{PageXml.Names(id, $"{Names.TextBox} {id - 1}")}<p:cNvSpPr txBox=\"1\"/><p:nvPr/></p:nvSpPr><p:spPr>{PageXml.Transform(box)}{SpecXml.Geometry("rect")}{own}</p:spPr>"
            + $"<p:txBody><a:bodyPr{(vertical ? " vert=\"eaVert\"" : "")} wrap=\"{(wrap ? "square" : "none")}\" rtlCol=\"0\"><a:spAutoFit/></a:bodyPr><a:lstStyle/><a:p><a:endParaRPr lang=\"{NewLanguage}\"/></a:p></p:txBody></p:sp>");
        Apply(SlideEditKind.Insert, page.With(page.Shapes.Add(shape)), Shapes(id) with { Text = new TextRange(new TextPosition(new TextRef(page.Part, id), 0, 0)) });
        return id;
    }

    /// <summary>"line", "straightConnector1", "bentConnector3", "curvedConnector3" from one point to another; ends may stick to shapes.</summary>
    public int AddConnector(string preset, (long X, long Y) from, (long X, long Y) to, Glue? start = null, Glue? end = null, LineSpec? line = null)
    {
        var page = FrontPage;
        var id = page.FreeId();
        var box = new ShapeBox(Math.Min(from.X, to.X), Math.Min(from.Y, to.Y), Math.Abs(to.X - from.X), Math.Abs(to.Y - from.Y), 0, to.X < from.X, to.Y < from.Y);
        string Tie(string name, Glue? g) => g is { } x ? string.Create(CultureInfo.InvariantCulture, $"<{name} id=\"{x.Shape}\" idx=\"{x.Site}\"/>") : "";
        var ties = Tie("a:stCxn", start) + Tie("a:endCxn", end);
        var look = Default("a:lnDef")?.Child("a:spPr")?.Child("a:ln") is { } ln ? new Fragment(ThemeText!.Source, ln) : null;
        var own = line is null ? look?.Xml ?? "" : Specs(page.Part).Line(line, look, true);
        var style = Default("a:lnDef")?.Child("a:style") is { } st ? $"<p:style>{ThemeText!.Source[st.ContentStart..st.ContentEnd]}</p:style>" : ShapeStyles.NewLine;
        var shape = ShapeReader.Read($"<p:cxnSp><p:nvCxnSpPr>{PageXml.Names(id, $"{Names.Presets.GetValueOrDefault(preset, Names.Line)} {id - 1}")}{(ties.Length == 0 ? "<p:cNvCxnSpPr/>" : $"<p:cNvCxnSpPr>{ties}</p:cNvCxnSpPr>")}<p:nvPr/></p:nvCxnSpPr>"
            + $"<p:spPr>{PageXml.Transform(box)}{SpecXml.Geometry(preset)}{own}</p:spPr>{style}</p:cxnSp>");
        page = page.With(page.Shapes.Add(shape));
        if (start is not null || end is not null) page = Connectors.Reroute(page, Resolver(page), (ConnectorShape)shape);
        Apply(SlideEditKind.Insert, page, Shapes(id));
        return id;
    }

    /// <summary>A freeform through points in EMU; <paramref name="closed"/> joins its ends.</summary>
    public int AddFreeform(IReadOnlyList<(long X, long Y)> points, bool closed)
    {
        if (points.Count < 2) throw new SlideEditException(SlideEditProblem.NothingSelected);
        long left = points.Min(static p => p.X), top = points.Min(static p => p.Y), width = Math.Max(points.Max(static p => p.X) - left, 1), height = Math.Max(points.Max(static p => p.Y) - top, 1);
        var id = FrontPage.FreeId();
        string Point((long X, long Y) p) => string.Create(CultureInfo.InvariantCulture, $"<a:pt x=\"{p.X - left}\" y=\"{p.Y - top}\"/>");
        var path = string.Create(CultureInfo.InvariantCulture, $"<a:path w=\"{width}\" h=\"{height}\"{(closed ? "" : " fill=\"none\"")}><a:moveTo>{Point(points[0])}</a:moveTo>") + string.Concat(points.Skip(1).Select(p => $"<a:lnTo>{Point(p)}</a:lnTo>")) + (closed ? "<a:close/>" : "") + "</a:path>";
        return Add($"<p:sp><p:nvSpPr>{PageXml.Names(id, $"{Names.Presets.GetValueOrDefault("freeform", Names.Shape)} {id - 1}")}<p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>{PageXml.Transform(new ShapeBox(left, top, width, height))}"
            + $"<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l=\"0\" t=\"0\" r=\"r\" b=\"b\"/><a:pathLst>{path}</a:pathLst></a:custGeom></p:spPr>{ShapeStyles.New}<p:txBody><a:bodyPr rtlCol=\"0\" anchor=\"ctr\"/><a:lstStyle/><a:p><a:pPr algn=\"ctr\"/><a:endParaRPr lang=\"{NewLanguage}\"/></a:p></p:txBody></p:sp>");
    }

    /// <summary>A copy of the selected shapes, moved by an offset.</summary>
    public void DuplicateShapes(long dx, long dy)
    {
        var page = FrontPage;
        var chosen = InOrder(page, Selection.Shapes);
        if (chosen.Count == 0) return;
        var link = new Relinker(Package, page.Part, Package, page.Part);
        var baker = new LookBaker(Resolver(page), literal: false);
        var copies = ShapeCopies.Fresh(chosen.Select(s => link.Move(OnPage(page, baker.Bake(s)))), page.FreeId()).Select(s => s.OwnBox is { } b ? Placement.WithBox(s, b with { X = b.X + dx, Y = b.Y + dy }) : s).ToList();
        Apply(SlideEditKind.Insert, page.With(page.Shapes.AddRange(copies)), Shapes([.. copies.Select(static c => c.Id)]));
    }

    /// <summary>A shape as it would stand directly on the page: with a place of its own, out of its groups, no placeholder any more.</summary>
    private Shape OnPage(SlidePage page, Shape s)
    {
        var groups = page.GroupsAround(s.Id);
        return groups.Count == 0 && s.OwnBox is not null ? s : Placement.WithBox(s, Placement.ToPage(Resolver(page).BoxOf(s), groups));
    }

    /// <summary>Shapes of a page from back to front; of a group and its members only the group.</summary>
    private static List<Shape> InOrder(SlidePage page, IReadOnlyCollection<int> ids)
    {
        var list = new List<Shape>();
        Walk(page.Shapes);
        return list;

        void Walk(ImmutableArray<Shape> shapes)
        {
            foreach (var s in shapes)
                if (ids.Contains(s.Id)) list.Add(s);
                else if (s is GroupShape g) Walk(g.Children);
        }
    }

    // ───────────── deleting ─────────────

    public void DeleteShapes() => DeleteShapes(SlideEditKind.Delete);

    /// <summary>A filled placeholder becomes an empty one first; an empty one goes.</summary>
    private void DeleteShapes(SlideEditKind kind)
    {
        var page = FrontPage;
        var gone = new List<int>();
        var kept = new List<int>();
        foreach (var s in InOrder(page, Selection.Shapes))
        {
            if (page is Slide slide && s.Placeholder is { IsFooter: false } ph && !(s is AutoShape { Text: null or { IsEmpty: true } }) && Presentation.LayoutOf(slide) is { } layout && Resolve.PageResolver.Match(ph, layout, true) is { } pattern)
            {
                var empty = EmptyPlaceholder(pattern, s.Id, s.Name);
                page = Forget(page, [.. s.Descendants().Select(static x => x.Id)], keepGlue: true).WithShape(s.Id, _ => empty);
                kept.Add(s.Id);
            }
            else gone.Add(s.Id);
        }
        page = Remove(page, gone);
        Apply(kind, page, Shapes([.. kept]));
    }

    /// <summary>A placeholder of a slide as a new slide has it: it takes everything from the layout.</summary>
    private Shape EmptyPlaceholder(Shape pattern, int id, string name)
    {
        var ph = pattern.Placeholder!;
        var type = ph.Type;
        return ShapeReader.Read(PageXml.Placeholder(id, name, PageXml.Ph(type, ph.Index, ph.Size, ph.Vertical), "", (pattern as AutoShape)?.Text?.Properties?["vert"] is { } vert ? $"<a:bodyPr vert=\"{vert}\"/>" : "<a:bodyPr/>", "", $"<a:p><a:endParaRPr lang=\"{NewLanguage}\"/></a:p>"));
    }

    /// <summary>The page without some shapes: groups that lose all but one member dissolve, connectors let go, their animations go.</summary>
    private static SlidePage Remove(SlidePage page, IReadOnlyCollection<int> ids)
    {
        if (ids.Count == 0) return page;
        var gone = ids.Select(page.Find).OfType<Shape>().SelectMany(static s => s.Descendants()).Select(static s => s.Id).ToHashSet();
        foreach (var id in ids)
        {
            var groups = page.GroupsAround(id);
            page = page.WithShape(id, static _ => null);
            for (var i = groups.Count - 1; i >= 0; i--)
            {
                var group = groups[i].Id;
                if (page.Find(group) is not GroupShape g) continue;
                if (g.Children.IsEmpty)
                {
                    gone.Add(group);
                    page = page.WithShape(group, static _ => null);
                }
                else page = page.WithShape(group, static s => Placement.Refit((GroupShape)s));
            }
        }
        return Forget(page, gone, keepGlue: false);
    }

    private static SlidePage Forget(SlidePage page, HashSet<int> gone, bool keepGlue)
    {
        page = page.Change((e, root) => TimingEdit.RemoveTargets(e, root, gone));
        return keepGlue ? page : Connectors.LetGo(page, gone);
    }

    // ───────────── place ─────────────

    /// <summary>Where a shape is on the slide, group transforms applied.</summary>
    public ShapeBox BoxOnPage(int shape) => Page is { } page && page.Find(shape) is { } s ? BoxOnPage(page, s) : default;

    private ShapeBox BoxOnPage(SlidePage page, Shape s) => Placement.ToPage(Resolver(page).BoxOf(s), page.GroupsAround(s.Id));

    /// <summary>Moves the selected shapes by EMU of the slide; connectors that stick to them follow. Arrow keys: steps join.</summary>
    public void MoveShapes(long dx, long dy, bool joins = false)
    {
        var page = FrontPage;
        if (dx == 0 && dy == 0) return;
        SetBoxes(page, Selection.Shapes.Select(page.Find).OfType<Shape>().ToDictionary(static s => s.Id, s => BoxOnPage(page, s) is var b ? b with { X = b.X + dx, Y = b.Y + dy } : default), SlideEditKind.Move, joins ? "move" : null);
    }

    /// <summary>New places in measures of the slide (also for members of groups); connectors follow.</summary>
    public void SetBoxes(IReadOnlyDictionary<int, ShapeBox> boxes, SlideEditKind kind = SlideEditKind.Resize) => SetBoxes(FrontPage, boxes, kind, null);

    private void SetBoxes(SlidePage page, IReadOnlyDictionary<int, ShapeBox> boxes, SlideEditKind kind, string? joins) => Apply(kind, Placed(page, boxes), Selection, joins);

    private SlidePage Placed(SlidePage page, IReadOnlyDictionary<int, ShapeBox> boxes)
    {
        var was = page;
        var moved = new HashSet<int>();
        foreach (var (id, box) in boxes)
        {
            if (page.Find(id) is not { } s) continue;
            var groups = page.GroupsAround(id);
            var local = Placement.FromPage(box with { Width = Math.Max(box.Width, 0), Height = Math.Max(box.Height, 0) }, groups);
            if (s.OwnBox == local) continue;
            page = page.WithShape(id, x => Placement.WithBox(x, local));
            moved.UnionWith(s.Descendants().Select(static x => x.Id));
        }
        if (moved.Count == 0) return was;
        page = Placement.RefitGroups(page, boxes.Keys);
        // a connector that is moved for itself lets go of shapes that stay
        foreach (var id in boxes.Keys)
            if (page.Find(id) is ConnectorShape c)
            {
                if (c.Start is { } s && !moved.Contains(s.Shape)) page = page.WithShape(id, static x => Connectors.WithGlue(x, false, null));
                if (c.End is { } e && !moved.Contains(e.Shape)) page = page.WithShape(id, static x => Connectors.WithGlue(x, true, null));
            }
        return Connectors.Follow(page, Resolver(page), moved);
    }

    private void Place(SlideEditKind kind, Func<ShapeBox, ShapeBox> change)
    {
        var page = FrontPage;
        SetBoxes(page, Selection.Shapes.Select(page.Find).OfType<Shape>().ToDictionary(static s => s.Id, s => change(BoxOnPage(page, s))), kind, null);
    }

    /// <summary>Turns the selected shapes by degrees, each around its middle.</summary>
    public void RotateShapes(double by) => Place(SlideEditKind.Rotate, b => b with { Rotation = ((b.Rotation + by) % 360 + 360) % 360 });

    /// <summary>Mirrors the selected shapes as they are seen, each around its middle.</summary>
    public void FlipShapes(bool vertical) => Place(SlideEditKind.Rotate, b => vertical ? b with { FlipV = !b.FlipV, Rotation = (360 - b.Rotation) % 360 } : b with { FlipH = !b.FlipH, Rotation = (360 - b.Rotation) % 360 });

    /// <summary>Against each other, or a single one (and with <paramref name="toSlide"/> all) against the slide.</summary>
    public void AlignShapes(AlignKind kind, bool toSlide = false)
    {
        var page = FrontPage;
        var boxes = Selection.Shapes.Select(page.Find).OfType<Shape>().ToDictionary(static s => s.Id, s => BoxOnPage(page, s));
        if (boxes.Count == 0) return;
        var frame = toSlide || boxes.Count == 1 ? new ShapeBox(0, 0, Presentation.SlideSize.Width, Presentation.SlideSize.Height) : Placement.Union(boxes.Values);
        SetBoxes(page, boxes.ToDictionary(static b => b.Key, b =>
        {
            var o = b.Value.Bounds;
            var (dx, dy) = kind switch
            {
                AlignKind.Left => (frame.X - o.X, 0L), AlignKind.Center => ((long)Math.Round(frame.CenterX - o.CenterX), 0L), AlignKind.Right => (frame.Right - o.Right, 0L),
                AlignKind.Top => (0L, frame.Y - o.Y), AlignKind.Middle => (0L, (long)Math.Round(frame.CenterY - o.CenterY)), _ => (0L, frame.Bottom - o.Bottom),
            };
            return b.Value with { X = b.Value.X + dx, Y = b.Value.Y + dy };
        }), SlideEditKind.Align, null);
    }

    /// <summary>The same space between all of them.</summary>
    public void DistributeShapes(bool vertical, bool toSlide = false)
    {
        var page = FrontPage;
        var boxes = Selection.Shapes.Select(page.Find).OfType<Shape>().Select(s => (s.Id, Box: BoxOnPage(page, s))).Select(b => (b.Id, b.Box, Outer: b.Box.Bounds)).OrderBy(b => vertical ? b.Outer.CenterY : b.Outer.CenterX).ToList();
        if (boxes.Count < (toSlide ? 2 : 3)) return;
        double from = toSlide ? 0 : boxes.Min(b => vertical ? b.Outer.Y : b.Outer.X), to = toSlide ? vertical ? Presentation.SlideSize.Height : Presentation.SlideSize.Width : boxes.Max(b => vertical ? b.Outer.Bottom : b.Outer.Right);
        var free = to - from - boxes.Sum(b => (double)(vertical ? b.Outer.Height : b.Outer.Width));
        var gap = toSlide ? free / (boxes.Count + 1) : free / (boxes.Count - 1);
        var at = toSlide ? from + gap : from;
        var next = new Dictionary<int, ShapeBox>();
        foreach (var (id, box, outer) in boxes)
        {
            next[id] = vertical ? box with { Y = box.Y + (long)Math.Round(at - outer.Y) } : box with { X = box.X + (long)Math.Round(at - outer.X) };
            at += (vertical ? outer.Height : outer.Width) + gap;
        }
        SetBoxes(page, next, SlideEditKind.Align, null);
    }

    // ───────────── order and groups ─────────────

    /// <summary>Changes the list a shape stands in: that of the page or of its group.</summary>
    private static SlidePage WithSiblings(SlidePage page, int id, Func<ImmutableArray<Shape>, ImmutableArray<Shape>> change)
    {
        var groups = page.GroupsAround(id);
        return groups.Count == 0 ? page.With(change(page.Shapes)) : page.WithShape(groups[^1].Id, s => ((GroupShape)s).With(change(((GroupShape)s).Children)));
    }

    public void OrderShapes(OrderMove move)
    {
        var page = FrontPage;
        var chosen = InOrder(page, Selection.Shapes).Select(static s => s.Id).ToList();
        if (chosen.Count == 0) return;
        foreach (var siblings in chosen.GroupBy(id => page.GroupsAround(id) is { Count: > 0 } g ? g[^1].Id : 0).ToList())
        {
            var ids = siblings.ToHashSet();
            page = WithSiblings(page, siblings.First(), list => Moved(list, ids, move));
        }
        if (!ReferenceEquals(page, FrontPage)) Apply(SlideEditKind.Arrange, page, Selection);
    }

    private static ImmutableArray<Shape> Moved(ImmutableArray<Shape> list, HashSet<int> ids, OrderMove move)
    {
        if (move is OrderMove.ToFront) return [.. list.Where(s => !ids.Contains(s.Id)), .. list.Where(s => ids.Contains(s.Id))];
        if (move is OrderMove.ToBack) return [.. list.Where(s => ids.Contains(s.Id)), .. list.Where(s => !ids.Contains(s.Id))];
        var a = list.ToArray();
        if (move == OrderMove.Forward)
        {
            for (var i = a.Length - 2; i >= 0; i--)
                if (ids.Contains(a[i].Id) && !ids.Contains(a[i + 1].Id)) (a[i], a[i + 1]) = (a[i + 1], a[i]);
        }
        else
            for (var i = 1; i < a.Length; i++)
                if (ids.Contains(a[i].Id) && !ids.Contains(a[i - 1].Id)) (a[i], a[i - 1]) = (a[i - 1], a[i]);
        return [.. a];
    }

    /// <summary>A shape to a place in the order of its page or group (0 = back), for the selection pane.</summary>
    public void OrderShape(int shape, int index)
    {
        var page = FrontPage;
        if (page.Find(shape) is not { } s) return;
        Apply(SlideEditKind.Arrange, WithSiblings(page, shape, list => list.Remove(s) is var rest ? rest.Insert(Math.Clamp(index, 0, rest.Length), s) : list), Selection);
    }

    /// <summary>The selected shapes as a group; its id. Placeholders cannot be in a group and stay out.</summary>
    public int GroupShapes()
    {
        var page = FrontPage;
        var chosen = InOrder(page, Selection.Shapes).Where(static s => s.Placeholder is null).ToList();
        if (chosen.Count < 2) throw new SlideEditException(SlideEditProblem.NothingSelected);
        var id = page.FreeId();
        // the group takes the place of its frontmost member; members of other groups come out of them
        var last = chosen[^1];
        var top = page.GroupsAround(last.Id) is { Count: > 0 } g ? g[0].Id : last.Id;
        var members = chosen.Select(s => OnPage(page, s)).ToList();
        var box = Placement.Union(members.Select(static m => m.OwnBox ?? default));
        var xml = $"<p:grpSp><p:nvGrpSpPr>{PageXml.Names(id, $"{Names.Group} {id - 1}")}<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>" + string.Create(CultureInfo.InvariantCulture,
            $"<a:xfrm><a:off x=\"{box.X}\" y=\"{box.Y}\"/><a:ext cx=\"{box.Width}\" cy=\"{box.Height}\"/><a:chOff x=\"{box.X}\" y=\"{box.Y}\"/><a:chExt cx=\"{box.Width}\" cy=\"{box.Height}\"/></a:xfrm></p:grpSpPr></p:grpSp>");
        var group = ((GroupShape)ShapeReader.Read(xml)).With([.. members]);
        var at = page.Shapes.TakeWhile(s => s.Id != top).Count(s => !chosen.Contains(s));
        if (!chosen.Exists(s => s.Id == top)) at++;
        foreach (var s in chosen)
        {
            var around = page.GroupsAround(s.Id);
            page = page.WithShape(s.Id, static _ => null);
            for (var i = around.Count - 1; i >= 0; i--)
                if (page.Find(around[i].Id) is GroupShape { Children.IsEmpty: true }) page = page.WithShape(around[i].Id, static _ => null);
                else page = page.WithShape(around[i].Id, static x => Placement.Refit((GroupShape)x));
        }
        // members cannot be animated for themselves any more
        page = page.With(page.Shapes.Insert(Math.Min(at, page.Shapes.Length), group)).Change((e, root) => TimingEdit.RemoveTargets(e, root, chosen.Select(static s => s.Id).ToHashSet()));
        Apply(SlideEditKind.Group, page, Shapes(id));
        return id;
    }

    public void UngroupShapes()
    {
        var page = FrontPage;
        var free = new List<int>();
        var any = false;
        foreach (var s in InOrder(page, Selection.Shapes))
        {
            if (s is not GroupShape g)
            {
                free.Add(s.Id);
                continue;
            }
            any = true;
            var (box, child) = (g.OwnBox ?? default, g.ChildBox);
            var fill = g.Properties?.Children.FirstOrDefault(static c => Orders.Fills.Contains(c.Name)) is { } f ? g.Source.Whole.Slice(f) : null;
            var members = g.Children.Select(m =>
            {
                if (m.OwnBox is { } b) m = Placement.WithBox(m, Placement.ToParent(b, box, child));
                // what was painted with the group's fill keeps it
                return fill is not null && m.Properties?.Child("a:grpFill") is not null ? m.Change((e, x) => e.Replace(x.Child("p:spPr")!.Child("a:grpFill")!, fill)) : m;
            }).ToList();
            page = WithSiblings(page, g.Id, list => list.IndexOf(g) is var i ? list.RemoveAt(i).InsertRange(i, members) : list);
            page = Forget(page, [g.Id], keepGlue: false);
            free.AddRange(members.Select(static m => m.Id));
        }
        if (any) Apply(SlideEditKind.Ungroup, page, Shapes([.. free]));
    }

    // ───────────── look ─────────────

    /// <summary>Changes the selected shapes; members of selected groups one by one.</summary>
    private void ChangeShapes(SlideEditKind kind, Func<Shape, Shape> change, bool intoGroups = true, bool follow = false)
    {
        var page = FrontPage;
        var was = page;
        var ids = SelectedShapes.SelectMany(s => intoGroups ? s.Descendants().Where(static x => x is not GroupShape) : [s]).Select(static s => s.Id).ToList();
        foreach (var id in ids) page = page.WithShape(id, change);
        if (ReferenceEquals(page, was)) return;
        if (follow) page = Connectors.Follow(page, Resolver(page), ids.ToHashSet());
        Apply(kind, page, Selection);
    }

    private static Shape ChangeProperties(Shape s, Action<XmlEdit, XElem> change) => s.Properties is null ? s : s.Change((e, x) =>
    {
        if (x.Child("p:spPr") is { } p) change(e, p);
    });

    /// <summary>PowerPoint does not open a file in which a connector has the form of another shape.</summary>
    private static bool IsConnector(string preset) => preset == "line" || preset.Contains("Connector", StringComparison.Ordinal);

    /// <summary>Another geometry; text and look stay. Connectors take only forms of connectors.</summary>
    public void SetGeometry(string preset) => ChangeShapes(SlideEditKind.Geometry, s => s is AutoShape or PictureShape || (s is ConnectorShape && IsConnector(preset))
        ? ChangeProperties(s, (e, p) => e.SetOne(p, Orders.Geometry, SpecXml.Geometry(preset), Orders.ShapeProperties)) : s, follow: true);

    /// <summary>A yellow handle: an adjust value of the geometry.</summary>
    public void SetAdjusts(int shape, IReadOnlyDictionary<string, double> values)
    {
        var page = FrontPage;
        if (page.Find(shape) is not { } s) return;
        var look = Resolver(page).LookOf(s);
        if (look.Preset is not { } preset) return;
        var all = new Dictionary<string, double>(look.Adjusts);
        foreach (var (name, value) in values) all[name] = value;
        page = page.WithShape(shape, x => ChangeProperties(x, (e, p) => e.SetOne(p, Orders.Geometry, SpecXml.Geometry(preset, all), Orders.ShapeProperties)));
        Apply(SlideEditKind.Geometry, Connectors.Follow(page, Resolver(page), new HashSet<int> { shape }), Selection);
    }

    public void SetFill(FillSpec fill)
    {
        var xml = Specs(Selection.Page).Fill(fill);
        ChangeShapes(SlideEditKind.ShapeStyle, s => s is AutoShape or PictureShape ? ChangeProperties(s, (e, p) => e.SetOne(p, Orders.Fills, xml, Orders.ShapeProperties)) : s);
    }

    public void SetLine(LineSpec line)
    {
        var specs = Specs(Selection.Page);
        ChangeShapes(SlideEditKind.ShapeStyle, s => s is AutoShape or PictureShape or ConnectorShape ? ChangeProperties(s, (e, p) =>
            e.Set(p, "a:ln", specs.Line(line, p.Child("a:ln") is { } old ? new Fragment(e.Of.Source, old) : null, s.Style?.Child("a:lnRef")?.Int("idx") is > 0), Orders.ShapeProperties)) : s);
    }

    public void SetEffects(EffectSpec effects) => ChangeShapes(SlideEditKind.ShapeStyle, s => s is AutoShape or PictureShape or ConnectorShape
        ? ChangeProperties(s, (e, p) => e.SetOne(p, Orders.Effects, SpecXml.Effects(effects, p.Child("a:effectLst") is { } old ? new Fragment(e.Of.Source, old) : null), Orders.ShapeProperties)) : s);

    /// <summary>A look of the gallery: what the shape said itself about fill, line and effects gives way.</summary>
    public void SetShapeStyle(ShapeStyleSpec style) => ChangeShapes(SlideEditKind.ShapeStyle, s => s is not (AutoShape or PictureShape or ConnectorShape) ? s : s.Change((e, x) =>
    {
        e.Set(x, "p:style", ShapeStyles.Of(style, s is ConnectorShape), Orders.ShapeParts);
        foreach (var c in x.Child("p:spPr")?.Children ?? [])
            if (Orders.Fills.Contains(c.Name) || Orders.Effects.Contains(c.Name) || (c.Name == "a:ln" && s is not ConnectorShape)) e.Remove(c);
        if (s is ConnectorShape || x.Child("p:spPr") is not { } p) return;
        foreach (var own in ShapeStyles.OwnLook(style)) e.Add(p, own, Orders.ShapeProperties);
    }));

    public void SetConnection(int connector, bool end, Glue? glue, (long X, long Y) at)
    {
        var page = FrontPage;
        if (page.Find(connector) is not ConnectorShape c) return;
        var ends = Connectors.EndsOf(BoxOnPage(page, c));
        var (start, stop) = end ? (ends.Start, ((double)at.X, (double)at.Y)) : (((double)at.X, (double)at.Y), ends.End);
        page = page.WithShape(connector, s => Connectors.WithGlue(s, end, glue));
        // the free end goes where it was dropped; glued ones find their place themselves
        var box = Placement.Around((start.Item1 + stop.Item1) / 2, (start.Item2 + stop.Item2) / 2, Math.Abs(stop.Item1 - start.Item1), Math.Abs(stop.Item2 - start.Item2), 0, stop.Item1 < start.Item1, stop.Item2 < start.Item2);
        page = page.WithShape(connector, s => Placement.WithBox(s, Placement.FromPage(box, page.GroupsAround(connector))));
        Apply(SlideEditKind.Arrange, Connectors.Reroute(page, Resolver(page), (ConnectorShape)page.Find(connector)!), Shapes(connector));
    }

    // ───────────── names ─────────────

    private void ChangeNames(int shape, SlideEditKind kind, Action<XmlEdit, XElem> change)
    {
        var page = FrontPage;
        Apply(kind, page.WithShape(shape, s => s.Change((e, x) =>
        {
            if (Shape.NamesOf(x) is { } n) change(e, n);
        }, true)), Selection);
    }

    public void SetName(int shape, string name) => ChangeNames(shape, SlideEditKind.AltText, (e, n) => e.SetAttribute(n, "name", name));

    private const string DecorativeUri = "{C183D7F6-B498-43B3-948B-1728B52AA6E4}";

    public void SetDescription(int shape, string description, bool decorative = false) => ChangeNames(shape, SlideEditKind.AltText, (e, n) =>
    {
        e.SetAttribute(n, "descr", description.Length == 0 || decorative ? null : description);
        var list = n.Child("a:extLst");
        var old = list?.Children.FirstOrDefault(static x => x["uri"] == DecorativeUri);
        var mark = decorative ? $"<a:ext uri=\"{DecorativeUri}\"><adec:decorative xmlns:adec=\"http://schemas.microsoft.com/office/drawing/2017/decorative\" val=\"1\"/></a:ext>" : null;
        if (old is not null) e.Replace(old, mark ?? "");
        else if (mark is not null && list is not null) e.Append(list, mark);
        else if (mark is not null) e.Add(n, "<a:extLst>" + mark + "</a:extLst>", Orders.Drawn);
    });

    public void SetHidden(int shape, bool hidden) => ChangeNames(shape, SlideEditKind.Arrange, (e, n) => e.SetAttribute(n, "hidden", hidden ? "1" : null));

    /// <summary>Resizing keeps the proportions.</summary>
    public void SetAspectLock(bool on) => SetLocks(on, "noChangeAspect");

    /// <summary>The shape cannot be selected on the slide (moved, changed by accident).</summary>
    public void SetLocked(bool on) => SetLocks(on, "noSelect", "noMove", "noResize");

    private void SetLocks(bool on, params string[] names) => ChangeShapes(SlideEditKind.Arrange, s => s.Change((e, x) =>
    {
        var nature = x.Children.FirstOrDefault(static c => c.Local.StartsWith("nv", StringComparison.Ordinal))?.Children.FirstOrDefault(static c => c.Local.StartsWith("cNv", StringComparison.Ordinal) && c.Local != "cNvPr");
        if (nature is null) return;
        if (nature.Children.FirstOrDefault(static c => c.Local.EndsWith("Locks", StringComparison.Ordinal)) is { } locks)
        {
            foreach (var n in names) e.SetAttribute(locks, n, on ? "1" : null);
            return;
        }
        if (!on) return;
        var name = nature.Local switch { "cNvPicPr" => "a:picLocks", "cNvSpPr" => "a:spLocks", "cNvCxnSpPr" => "a:cxnSpLocks", "cNvGrpSpPr" => "a:grpSpLocks", _ => "a:graphicFrameLocks" };
        e.Add(nature, $"<{name}{string.Concat(names.Select(static n => $" {n}=\"1\""))}/>", [name, "a:stCxn", "a:endCxn", "a:extLst"]);
    }), intoGroups: false);
}
