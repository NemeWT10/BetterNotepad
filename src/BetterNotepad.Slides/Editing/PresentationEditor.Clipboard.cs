using System.Collections.Immutable;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Resolve;
using BetterNotepad.Slides.Writing;

namespace BetterNotepad.Slides.Editing;

// Copying and pasting, also from one presentation to another.
public sealed partial class PresentationEditor
{
    /// <summary>What is selected (text, cells, shapes or slides) to be pasted anywhere in the program; null when nothing is.</summary>
    public SlideFragment? Copy()
    {
        if (Selection.Text is { } range)
        {
            if (range.IsEmpty || TextOf(range.Text) is not { } body) return null;
            var paragraphs = ParagraphEdit.Slice(body, range.Start, range.End);
            return Fragment(string.Join('\n', paragraphs.Select(static p => p.PlainText))) with { Paragraphs = paragraphs };
        }
        if (Selection.Cells is { } cells && SelectedShapes is [TableShape shape])
        {
            var edit = new TableEdit(shape.Table);
            if (cells.LastRow + 1 < edit.RowCount) edit.DeleteRows(cells.LastRow + 1, edit.RowCount - 1);
            if (cells.FirstRow > 0) edit.DeleteRows(0, cells.FirstRow - 1);
            if (cells.LastColumn + 1 < edit.Columns.Count) edit.DeleteColumns(cells.LastColumn + 1, edit.Columns.Count - 1);
            if (cells.FirstColumn > 0) edit.DeleteColumns(0, cells.FirstColumn - 1);
            var part = Resized((TableShape)OnPage(FrontPage, shape), edit.Build());
            return Fragment(PlainOf(part.Table)) with { Shapes = [part], IsCells = true };
        }
        if (!Selection.Shapes.IsEmpty && Page is { } page)
        {
            var chosen = InOrder(page, Selection.Shapes);
            return Fragment(string.Join('\n', chosen.SelectMany(static s => s.Descendants()).Select(static s => s switch { AutoShape { Text: { } t } => t.PlainText, TableShape t => PlainOf(t.Table), _ => "" }).Where(static t => t.Length > 0))) with { Shapes = [.. chosen.Select(s => OnPage(page, s))] };
        }
        var slides = SelectedSlides.Where(static s => s.Problem is null).ToImmutableArray();
        return slides.IsEmpty ? null : Fragment(string.Join('\n', slides.SelectMany(static s => TextsOf(s)).Select(static t => t.Body.PlainText).Where(static t => t.Length > 0))) with { Slides = slides };

        SlideFragment Fragment(string text) => new() { Source = Presentation, Package = Package, Page = Selection.Page, PlainText = text };

        static string PlainOf(Table t) => string.Join('\n', t.Rows.Select(static r => string.Join('\t', r.Cells.Select(static c => c.IsCovered ? "" : c.Text.PlainText.Replace('\n', ' ')))));
    }

    public SlideFragment? Cut()
    {
        var copy = Copy();
        if (copy is not null) DeleteSelection(SlideEditKind.Cut);
        return copy;
    }

    public void Paste(SlideFragment fragment, PasteOptions? options = null)
    {
        options ??= new PasteOptions();
        if (!fragment.Slides.IsEmpty) PasteSlides(fragment, options);
        else if (fragment.IsText) PasteText(fragment, options);
        else if (fragment.IsCells && Selection.Shapes is [var id] && Page?.Find(id) is TableShape && (Selection.Text is not null || Selection.Cells is not null)) PasteCells(((TableShape)fragment.Shapes[0]).Table, fragment, options);
        else if (!fragment.Shapes.IsEmpty) PasteShapes(fragment, options);
    }

    /// <summary>What a pasted piece needs to look as before, and links that work here.</summary>
    private Func<string, string> Taken(SlideFragment f, string toPage, PasteOptions options)
    {
        var link = new Relinker(f.Package, f.Page, Package, toPage);
        var bake = options.Look == PasteLook.Source && !ReferenceEquals(f.Package, Package) && f.Source.Page(f.Page) is { } from ? new LookBaker(PageResolver.Of(f.Source, from), literal: true) : null;
        return xml =>
        {
            xml = link.Move(bake?.Fixed(xml) ?? xml);
            return options.Language is { } language ? InLanguage(xml, language) : xml;
        };
    }

    // ───────────── text ─────────────

    private void PasteText(SlideFragment f, PasteOptions options) => Group(SlideEditKind.Paste, () =>
    {
        if (!TryTarget(out var range, out var body))
        {
            var (w, h) = Presentation.SlideSize;
            AddTextBox(new ShapeBox(w / 4, h / 3, w / 2, 0));
            if (!TryTarget(out range, out body)) return;
        }
        var take = Taken(f, range.Text.Page, options);
        var arrangement = body.Paragraphs[range.Start.Paragraph].Props;
        // a piece of one paragraph takes the arrangement it comes into
        ImmutableArray<TextParagraph> what = [.. f.Paragraphs.Select(p => new TextParagraph(Model.Fragment.Parse(take(p.Xml)))).Select(p => f.Paragraphs.Length == 1 ? ParagraphEdit.With(p, arrangement) : p)];
        body = ParagraphEdit.Delete(body, range.Start, range.End);
        (body, var end) = ParagraphEdit.Insert(body, range.Start, what);
        Apply(SlideEditKind.Paste, WithText(Presentation, range.Text, body), At(end));
    });

    /// <summary>Cells over cells, from the first selected one on; the table does not grow.</summary>
    private void PasteCells(Table from, SlideFragment f, PasteOptions options)
    {
        if (!TryTable(out var shape, out var cells)) return;
        var take = Taken(f, Selection.Page, options);
        var table = shape.Table;
        for (var r = 0; r < from.Rows.Length && cells.FirstRow + r < table.Rows.Length; r++)
            for (var c = 0; c < from.Columns.Length && cells.FirstColumn + c < table.Columns.Length; c++)
            {
                var target = table[cells.FirstRow + r, cells.FirstColumn + c];
                if (from[r, c].IsCovered || target.IsCovered) continue;
                table = table.With(cells.FirstRow + r, cells.FirstColumn + c, target.With(target.Text.With([.. from[r, c].Text.Paragraphs.Select(p => new TextParagraph(Model.Fragment.Parse(take(p.Xml))))])));
            }
        Apply(SlideEditKind.Paste, FrontPage.WithShape(shape.Id, s => ((TableShape)s).With(table)), Selection);
    }

    // ───────────── shapes ─────────────

    private void PasteShapes(SlideFragment f, PasteOptions options)
    {
        var page = FrontPage;
        var foreign = !ReferenceEquals(f.Package, Package);
        var baker = f.Source.Page(f.Page) is { } from ? new LookBaker(PageResolver.Of(f.Source, from), options.Look == PasteLook.Source && foreign) : null;
        var take = Taken(f, page.Part, options with { Look = PasteLook.Target });
        var shapes = f.Shapes.Select(s => baker?.Bake(s) ?? s).Select(s => take(s.Xml) is var xml && xml == s.Xml ? s : ShapeReader.Read(xml)).ToList();
        shapes = ShapeCopies.Fresh(shapes, page.FreeId());
        if (foreign && options.Look == PasteLook.Source && f.Source.Page(f.Page) is { } home)
            foreach (var c in shapes.SelectMany(static s => s.Descendants()).OfType<ChartShape>()) KeepColors(c, page.Part, f.Source, home);
        var box = Placement.Union(shapes.Select(static s => s.OwnBox ?? default));
        var (dx, dy) = options.At is { } at ? (at.X - box.X, at.Y - box.Y) : (0L, 0L);
        // from a sheet or a larger slide: what would lie outside comes into the middle
        if (options.At is null && foreign && Presentation.SlideSize is var (w, h) && (box.X < 0 || box.Y < 0 || box.Right > w || box.Bottom > h)) (dx, dy) = ((w - box.Width) / 2 - box.X, (h - box.Height) / 2 - box.Y);
        // not exactly on top of the original
        if (options.At is null)
            while (shapes.Exists(s => page.Shapes.Any(x => x.OwnBox is { } o && s.OwnBox is { } b && o.X == b.X + dx && o.Y == b.Y + dy))) (dx, dy) = (dx + 152400, dy + 152400);
        if (dx != 0 || dy != 0) shapes = [.. shapes.Select(s => s.OwnBox is { } b ? Placement.WithBox(s, b with { X = b.X + dx, Y = b.Y + dy }) : s)];
        var d = foreign ? WithStylesOf(Presentation, f, shapes) : Presentation;
        Apply(SlideEditKind.Paste, d.With(page.With(page.Shapes.AddRange(shapes))), Shapes([.. shapes.Select(static s => s.Id)]));
    }

    /// <summary>Table styles of the other presentation that its tables need and this one does not have.</summary>
    private static Presentation WithStylesOf(Presentation d, SlideFragment f, IEnumerable<Shape> shapes)
    {
        foreach (var id in shapes.SelectMany(static s => s.Descendants()).OfType<TableShape>().Select(static t => t.Table.StyleId).OfType<string>().Distinct())
        {
            if (d.TableStyles.Element.Children.Any(s => string.Equals(s["styleId"], id, StringComparison.OrdinalIgnoreCase))) continue;
            if (f.Source.TableStyles.Element.Children.FirstOrDefault(s => string.Equals(s["styleId"], id, StringComparison.OrdinalIgnoreCase)) is { } style) d = d with { TableStyles = d.TableStyles.Change((e, root) => e.Append(root, f.Source.TableStyles.Fragment.Slice(style))) };
            else d = WithTableStyle(d, id);
        }
        return d;
    }

    // ───────────── slides ─────────────

    private void PasteSlides(SlideFragment f, PasteOptions options)
    {
        var foreign = !ReferenceEquals(f.Package, Package);
        var d = Presentation;
        var index = Selection.InsertAt ?? (SelectedSlides is [.., var last] ? d.IndexOf(last.Part) + 1 : d.Slides.Length);
        var id = FreeSlideId();
        // the look they take is that of the slide in front of the place
        var front = d.Slides.Take(Math.Min(index, d.Slides.Length)).LastOrDefault(static s => s.Problem is null) is { } before && d.MasterOf(before) is { Problem: null } m ? m : d.Masters.FirstOrDefault(static x => x.Problem is null) ?? d.Masters[0];
        // names first: links between the pasted slides stay
        var parts = f.Slides.Select(_ => Reserve("ppt/slides/slide", ContentTypes.Slide)).ToList();
        var map = f.Slides.Select((s, i) => (s.Part, Made: parts[i])).ToDictionary(static x => x.Part, static x => x.Made, StringComparer.OrdinalIgnoreCase);
        var made = new List<Slide>();
        foreach (var (s, part) in f.Slides.Zip(parts))
        {
            var link = new Relinker(f.Package, s.Part, Package, part) { Slides = map };
            var content = Copied(s, link);
            if (options.Language is { } language) content = content.Rewrite(xml => InLanguage(xml, language));
            NotesPage? notes = null;
            if (s.Notes is { Problem: null } n)
            {
                d = WithNotesMaster(d);
                var notesPart = Reserve("ppt/notesSlides/notesSlide", ContentTypes.Notes);
                notes = new NotesPage(notesPart, new PageLoader<PageContent>(Copied(n, new Relinker(f.Package, n.Part, Package, notesPart))));
            }
            // with our look they have none of their own
            if (foreign && options.Look == PasteLook.Target && content.Override is not null)
                content = content.WithOverride(null).Change(static (e, root) => e.Set(root, "p:clrMapOvr", "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>", Orders.Page));
            var layout = s.LayoutPart;
            if (foreign && f.Source.LayoutOf(s) is { } theirs)
            {
                if (options.Look == PasteLook.Source) (d, layout) = WithLayoutOf(d, f, theirs);
                else layout = LikeLayout(front, theirs).Part;
            }
            var slide = new Slide(part, id++, new PageLoader<Slide.Parts>(new Slide.Parts(content, layout, notes, [])));
            if (foreign && options.Look == PasteLook.Target && d.Page(layout) is SlideLayout own)
            {
                // the slide has to be in the presentation to be looked at with its new layout
                var whole = Presentation;
                Presentation = d with { Slides = d.Slides.Add(slide) };
                try
                {
                    slide = WithPlaceholders(slide, own);
                }
                finally
                {
                    Presentation = whole;
                }
            }
            if (foreign) d = WithStylesOf(d, f, slide.Shapes);
            // comments come along where their authors can be named here
            var (withAuthors, comments) = foreign ? CommentsOf(d, f, s) : (d, s.Comments);
            d = withAuthors;
            made.Add(slide.With(slide.Loaded with { Comments = comments }));
        }
        Apply(SlideEditKind.Paste, Inserted(d, Math.Clamp(index, 0, d.Slides.Length), made), new SlideSelection { Page = made[0].Part, Slides = [.. parts] });
    }

    private static (Presentation, ImmutableArray<SlideComment>) CommentsOf(Presentation d, SlideFragment f, Slide s)
    {
        // authors of the new kind have an id of their own everywhere; numbers of old ones mean something else here
        var comments = s.Comments.Where(static c => c.Modern).ToImmutableArray();
        var needed = comments.SelectMany(static c => c.Replies.Select(static r => r.AuthorId).Append(c.AuthorId)).ToHashSet();
        var missing = f.Source.Authors.Where(a => a.Modern && needed.Contains(a.Id) && d.Authors.All(x => x.Id != a.Id)).ToList();
        return (missing.Count == 0 ? d : d with { Authors = d.Authors.AddRange(missing) }, comments);
    }

    /// <summary>The layout of this master that is meant for the same: by kind, then by name, then one with the same placeholders.</summary>
    private static SlideLayout LikeLayout(SlideMaster master, SlideLayout theirs)
    {
        var all = master.Layouts.ToList();
        string Kinds(SlideLayout l) => string.Join(' ', l.AllShapes().Select(static s => s.Placeholder).OfType<Placeholder>().Where(static p => !p.IsFooter).Select(static p => p.IsTitle ? "title" : p.Type));
        return all.Find(l => l.LayoutType == theirs.LayoutType && theirs.LayoutType != "cust") ?? all.Find(l => l.Name == theirs.Name) ?? all.Find(l => Kinds(l) == Kinds(theirs)) ?? all.Find(static l => l.LayoutType == "obj") ?? all[0];
    }

    // ───────────── masters that come along ─────────────

    /// <summary>
    /// The other presentation's layout in this one: an equal master (compared by what it holds, not by its name) is used again, else theirs
    /// comes along, once, with the layout needed.
    /// </summary>
    private (Presentation, string) WithLayoutOf(Presentation d, SlideFragment f, SlideLayout theirs)
    {
        var master = f.Source.MasterOf(theirs)!;
        string wanted = Signature(f.Package, master), layout = Signature(f.Package, theirs);
        var there = d.Masters.FirstOrDefault(m => m.Problem is null && Signature(Package, m) == wanted);
        if (there?.Layouts.FirstOrDefault(l => l.Problem is null && Signature(Package, l) == layout) is { } same) return (d, same.Part);

        var ids = d.Masters.Select(static m => m.Id).Concat(d.Masters.SelectMany(static m => m.Layouts).Select(static l => l.Id)).DefaultIfEmpty(2147483647u).Max();
        var layoutPart = Reserve("ppt/slideLayouts/slideLayout", ContentTypes.Layout);
        var made = new SlideLayout(layoutPart, (there is null ? ids + 1 : ids) + 1, new PageLoader<PageContent>(Copied(theirs, new Relinker(f.Package, theirs.Part, Package, layoutPart))));
        if (there is not null) return (d.With(there.With(there.Loaded with { Layouts = there.Layouts.Add(made) })), layoutPart);

        var masterPart = Reserve("ppt/slideMasters/slideMaster", ContentTypes.Master);
        var content = Copied(master, new Relinker(f.Package, master.Part, Package, masterPart) { Ignore = static r => r.Kind == "slideLayout" });
        var theme = Reserve("ppt/theme/theme", ContentTypes.Theme);
        // pictures in the theme's fills
        var themeText = new Relinker(f.Package, master.Theme.Part, Package, theme).Move(master.Theme.Fragment.Xml);
        var prolog = PresentationWriter.Declaration;
        return (d with { Masters = d.Masters.Add(new SlideMaster(masterPart, ids + 1, new PageLoader<SlideMaster.Parts>(new SlideMaster.Parts(content, new ThemePart(theme, () => prolog + themeText), [made])))) }, layoutPart);
    }

    private static readonly Regex Unsaying = new(" xmlns(:\\w+)?=\"[^\"]*\"|<p:sldLayoutIdLst>.*?</p:sldLayoutIdLst>|<p14:(?:creationId|modId)[^>]*/>|<a16:creationId[^>]*/>|(?<=<p:cSld) name=\"[^\"]*\"|(?<=<a:(?:theme|clrScheme|fontScheme|fmtScheme)) name=\"[^\"]*\"| lang=\"[^\"]*\"| (?:dirty|preserve|userDrawn)=\"[^\"]*\"|<thm15:themeFamily[^>]*/>",
        RegexOptions.CultureInvariant | RegexOptions.Singleline), RelationIds = new(" r:(\\w+)=\"([^\"]+)\"", RegexOptions.CultureInvariant);

    /// <summary>A number for what a master (with its theme) or layout looks like; names, ids and languages do not count, pictures by their bytes.</summary>
    private static string Signature(OfficePackage package, SlidePage page)
    {
        var text = Of(page.Part, page.Content.Compose()[page.Content.Prolog.Length..]) + (page is SlideMaster m ? Of(m.Theme.Part, m.Theme.Fragment.Xml) : "");
        return Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(text)));

        string Of(string part, string xml) => RelationIds.Replace(Unsaying.Replace(xml, ""), m => package.RelById(part, m.Groups[2].Value) is not { } r ? "" : r.External ? $" r:{m.Groups[1].Value}=\"{r.Target}\""
            : $" r:{m.Groups[1].Value}=\"{(package.Exists(r.Target) ? Convert.ToHexString(SHA256.HashData(package.ReadBytes(r.Target))) : "")}\"");
    }
}
