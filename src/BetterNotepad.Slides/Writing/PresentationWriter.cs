using System.Collections.Immutable;
using System.Globalization;
using System.Text;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;

namespace BetterNotepad.Slides.Writing;

/// <summary>What a PowerPoint file is, as its main part says; it has to match the extension or PowerPoint refuses the file.</summary>
public enum SlideFormat { Presentation, MacroPresentation, Template, MacroTemplate, Show, MacroShow }

/// <summary>
/// Saves a presentation into its package: parts nobody changed are copied byte for byte, in a changed page only the changed shapes are
/// new. The package given stays as it is, so the open presentation can go on being edited and saved again. Safe on any thread.
/// </summary>
public static class PresentationWriter
{
    internal const string Declaration = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n";

    /// <param name="presentation">Any version of the presentation read from <paramref name="package"/> (or edited from it).</param>
    /// <param name="modified">The time written into the file's properties; null = now.</param>
    /// <param name="format">Another kind of file than it was ("save as"); null = the same. Macros stay only in kinds that can have them.</param>
    public static byte[] Save(Presentation presentation, OfficePackage package, DateTime? modified = null, SlideFormat? format = null)
    {
        using var ms = new MemoryStream();
        SaveTo(ms, presentation, package, modified, format);
        return ms.ToArray();
    }

    public static void SaveTo(Stream to, Presentation presentation, OfficePackage package, DateTime? modified = null, SlideFormat? format = null)
    {
        using var copy = package.Fork();
        new Saving(presentation, package, copy).Run(modified ?? DateTime.UtcNow);
        if (format is { } f) Convert(copy, f);
        copy.SaveTo(to);
    }

    /// <summary>The kind an extension stands for (".pptx", ".pptm", ".potx", ".potm", ".ppsx", ".ppsm"); null for others.</summary>
    public static SlideFormat? FormatOf(string extension) => extension.ToLowerInvariant() switch
    {
        ".pptx" => SlideFormat.Presentation, ".pptm" => SlideFormat.MacroPresentation, ".potx" => SlideFormat.Template, ".potm" => SlideFormat.MacroTemplate, ".ppsx" => SlideFormat.Show, ".ppsm" => SlideFormat.MacroShow, _ => null,
    };

    private static void Convert(OfficePackage p, SlideFormat format)
    {
        var main = p.MainPart;
        var type = ContentTypes.Of(format);
        if (p.ContentTypeOf(main) != type) p.SetPart(main, p.ReadBytes(main), type);
        if (ContentTypes.HasMacros(format) || p.RelsOf(main).FirstOrDefault(static r => r.Kind == "vbaProject") is not { } macros) return;
        var before = p.Reachable();
        p.RemoveRel(main, macros.Id);
        foreach (var part in before.Except(p.Reachable(), StringComparer.OrdinalIgnoreCase).ToList()) p.RemovePart(part);
    }

    /// <summary>
    /// The text of a part put together from pieces: prefixes a piece uses and the root does not declare are declared there, and the
    /// part says UTF-8, which is how it is stored.
    /// </summary>
    internal static string Finish(string text, bool strict)
    {
        var used = new HashSet<string>(StringComparer.Ordinal);
        XmlScan.UsedPrefixes(text, used);
        var start = 0;
        while ((start = text.IndexOf('<', start)) >= 0 && text[start + 1] is '?' or '!') start = text.IndexOf('>', start);
        var prolog = text[..start];
        if (prolog.Contains("encoding=", StringComparison.Ordinal) && !prolog.Contains("utf-8", StringComparison.OrdinalIgnoreCase)) prolog = Declaration;
        used.Remove("");
        if (used.Count == 0 && prolog.Length == start) return text;
        return prolog.TrimStart('\uFEFF') + XmlScan.Declare(text[start..], used.Order(StringComparer.Ordinal).Select(p => (p, (strict ? Namespaces.StrictUriOf(p) : null) ?? Namespaces.UriOf(p) ?? "urn:unknown:" + p)));
    }

    /// <summary>One save: the presentation, the package as opened and the copy that gets the changed parts.</summary>
    private sealed class Saving(Presentation now, OfficePackage package, OfficePackage copy)
    {
        private readonly Presentation _was = now.Origin?.Presentation ?? PresentationReader.Read(package);
        private readonly bool _strict = package.IsStrict;
        private readonly string _main = now.Part;
        private readonly HashSet<string> _changed = new(StringComparer.OrdinalIgnoreCase);
        private readonly List<Slide> _unread = [.. now.Slides.Where(static s => !s.IsLoaded)];
        private bool _any;

        private string Folder => _main[..(_main.LastIndexOf('/') + 1)];

        public void Run(DateTime modified)
        {
            if (!ReferenceEquals(now, _was))
            {
                Slides(modified.ToLocalTime());
                Masters();
                foreach (var (page, old, type) in new[] { (now.NotesMaster, _was.NotesMaster, ContentTypes.NotesMaster), (now.HandoutMaster, _was.HandoutMaster, ContentTypes.HandoutMaster) })
                {
                    if (page is null || ReferenceEquals(page, old)) continue;
                    Page(page, old, type);
                    Theme(page.Part, page.Theme, old?.Theme);
                }
                TextPart(now.Properties, _was.Properties, "presProps", ContentTypes.Properties);
                TextPart(now.TableStyles, _was.TableStyles, "tableStyles", ContentTypes.TableStyles);
                Authors();
                Main();
            }
            var dropped = DropUnused();
            if (_any || dropped) Properties(modified);
            // the titles of all slides were looked at: what nobody had read before is let go of again
            foreach (var s in _unread)
                if (now.Origin?.Holds(s) == true) s.Release();
        }

        private void Set(string part, string text, string? contentType = null)
        {
            _any = true;
            _changed.Add(part);
            copy.SetText(part, Finish(text, _strict), contentType);
        }

        // ───────────── pages ─────────────

        /// <summary>Colors, fonts or formats a page has of its own, in a part beside it.</summary>
        private void Override(string page, ThemePart? own, ThemePart? was)
        {
            if (ReferenceEquals(own, was)) return;
            if (own is not null) Set(own.Part, own.Fragment.Source, package.Exists(own.Part) && !package.IsAddedPart(own.Part) ? null : ContentTypes.ThemeOverride);
            if (own?.Part != was?.Part) Link(page, "themeOverride", own?.Part);
        }

        private void Page(SlidePage page, SlidePage? was, string type, Func<PageContent, PageContent>? change = null)
        {
            var content = page.Content;
            if (content.Problem is null) Override(page.Part, content.Override, was?.Content.Override);
            if (content.Problem is not null) return;
            if (change is null && was is not null && ReferenceEquals(content, was.Content)) return;
            var written = change is null ? content : change(content);
            if (was is not null && ReferenceEquals(written, was.Content)) return;
            Set(page.Part, written.Compose(), package.Exists(page.Part) && !package.IsAddedPart(page.Part) ? null : type);
        }

        /// <summary>The one link of a kind a part has leads to another part.</summary>
        private void Link(string from, string kind, string? target)
        {
            var old = copy.RelsOf(from).Where(r => r.Kind == kind && !r.External).ToList();
            if (old.Count == 1 && string.Equals(old[0].Target, target, StringComparison.OrdinalIgnoreCase)) return;
            foreach (var r in old) copy.RemoveRel(from, r.Id);
            if (!string.IsNullOrEmpty(target)) copy.AddRel(from, kind, target);
            _any = true;
        }

        private void Slides(DateTime today)
        {
            var old = _was.Slides.Select(static (s, i) => (Slide: s, Index: i)).ToDictionary(static x => x.Slide.Part, StringComparer.OrdinalIgnoreCase);
            for (var i = 0; i < now.Slides.Length; i++)
            {
                var s = now.Slides[i];
                var (was, index) = old.TryGetValue(s.Part, out var known) ? (known.Slide, known.Index) : ((Slide?)null, -1);
                // a slide that stands somewhere else now has another number in it, and in its notes
                var number = now.NumberOf(i);
                var renumbered = was is null || number != _was.NumberOf(index);
                if (ReferenceEquals(s, was))
                {
                    if (!renumbered) continue;
                    if (StoredFields.HasNumber(s, package)) Page(s, was, ContentTypes.Slide, Fields(was.Content, number, true));
                    // (asking for the notes reads the slide)
                    if ((s.IsLoaded || StoredFields.HasNumber(package.PartByKind(s.Part, "notesSlide"), package)) && s.Notes is { } same && StoredFields.HasNumber(same, package)) Page(same, same, ContentTypes.Notes, Fields(same.Content, number, true));
                    continue;
                }
                Page(s, was, ContentTypes.Slide, Fields(was?.Content, number, renumbered));
                if (was is null || was.LayoutPart != s.LayoutPart) Link(s.Part, "slideLayout", s.LayoutPart);
                if (s.Notes is { } notes)
                {
                    var before = was?.Notes?.Part == notes.Part ? was.Notes : null;
                    Page(notes, before, ContentTypes.Notes, Fields(before?.Content, number, renumbered));
                    if (was?.Notes?.Part != notes.Part)
                    {
                        Link(s.Part, "notesSlide", notes.Part);
                        // it may have links to other slides besides
                        if (!copy.RelsOf(notes.Part).Any(r => r is { Kind: "slide", External: false } && string.Equals(r.Target, s.Part, StringComparison.OrdinalIgnoreCase))) copy.AddRel(notes.Part, "slide", s.Part);
                        if (now.NotesMaster is { } master) Link(notes.Part, "notesMaster", master.Part);
                    }
                }
                else if (was?.Notes is not null) Link(s.Part, "notesSlide", null);
                if (was is null || was.Comments != s.Comments) Comments(s, was);
            }

            // A page that is written gets all its fields right. One nobody changed is written only for another number, not for a date: otherwise
            // every slide with one would change from day to day.
            Func<PageContent, PageContent> Fields(PageContent? before, int number, bool renumbered) => content =>
            {
                var next = renumbered ? StoredFields.Current(content, number, null) : content;
                return ReferenceEquals(next, before) ? next : StoredFields.Current(next, number, today);
            };
        }

        private void Masters()
        {
            var layouts = _was.Masters.SelectMany(static m => m.Layouts).ToDictionary(static l => l.Part, StringComparer.OrdinalIgnoreCase);
            foreach (var m in now.Masters)
            {
                var was = _was.Masters.FirstOrDefault(x => x.Part == m.Part);
                if (ReferenceEquals(m, was)) continue;
                foreach (var l in m.Layouts)
                {
                    var old = layouts.GetValueOrDefault(l.Part);
                    if (ReferenceEquals(l, old)) continue;
                    Page(l, old, ContentTypes.Layout);
                    if (old is null) Link(l.Part, "slideMaster", m.Part);
                }
                var same = was is not null && m.Layouts.Select(static l => l.Part).SequenceEqual(was.Layouts.Select(static l => l.Part));
                Page(m, was, ContentTypes.Master, same ? null : c => LayoutList(m, c));
                Theme(m.Part, m.Theme, was?.Theme);
            }
        }

        /// <summary>The list of layouts in a master with links to them.</summary>
        private PageContent LayoutList(SlideMaster m, PageContent content)
        {
            var parts = m.Layouts.Select(static l => l.Part).ToHashSet(StringComparer.OrdinalIgnoreCase);
            foreach (var r in copy.RelsOf(m.Part).Where(r => r.Kind == "slideLayout" && !parts.Contains(r.Target)).ToList()) copy.RemoveRel(m.Part, r.Id);
            var kept = Entries(content.Root.Child("p:sldLayoutIdLst"), content.Frame, m.Part);
            var list = string.Concat(m.Layouts.Select(l => kept.GetValueOrDefault(l.Part) ?? string.Create(CultureInfo.InvariantCulture, $"<p:sldLayoutId id=\"{l.Id}\" r:id=\"{copy.AddRel(m.Part, "slideLayout", l.Part)}\"/>")));
            return content.Change((e, root) => e.Set(root, "p:sldLayoutIdLst", m.Layouts.IsEmpty ? null : "<p:sldLayoutIdLst>" + list + "</p:sldLayoutIdLst>", Orders.Page));
        }

        /// <summary>The entries of a list of parts as the file has them, by the part they lead to.</summary>
        private Dictionary<string, string> Entries(XElem? list, Fragment of, string part)
        {
            var d = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (var e in list?.Children ?? [])
                if (copy.RelById(part, e["r:id"]) is { External: false } r) d.TryAdd(r.Target, of.Slice(e));
            return d;
        }

        private void Theme(string owner, ThemePart theme, ThemePart? was)
        {
            if (theme.Part.Length == 0) return;
            if (!ReferenceEquals(theme, was)) Set(theme.Part, theme.Fragment.Source, package.Exists(theme.Part) && !package.IsAddedPart(theme.Part) ? null : ContentTypes.Theme);
            if (was?.Part != theme.Part) Link(owner, "theme", theme.Part);
        }

        private void TextPart(TextPart part, TextPart was, string kind, string type)
        {
            if (ReferenceEquals(part, was)) return;
            Set(part.Part, part.Text, part.Exists ? null : type);
            if (!part.Exists) copy.AddRel(_main, kind, part.Part);
        }

        // ───────────── presentation.xml ─────────────

        private void Main()
        {
            var root = now.Root;
            var edit = new XmlEdit(root);
            var e = root.Element;
            // also when the file lists a slide it does not have: PowerPoint would call it damaged
            if (!now.Slides.Select(static s => (s.Part, s.Id)).SequenceEqual(_was.Slides.Select(static s => (s.Part, s.Id))) || copy.RelsOf(_main).Any(r => r is { Kind: "slide", External: false } && !copy.Exists(r.Target)))
            {
                var kept = Entries(e.Child("p:sldIdLst"), root, _main);
                var parts = now.Slides.Select(static s => s.Part).ToHashSet(StringComparer.OrdinalIgnoreCase);
                var gone = copy.RelsOf(_main).Where(r => r is { Kind: "slide", External: false } && !parts.Contains(r.Target)).ToList();
                foreach (var r in gone) copy.RemoveRel(_main, r.Id);
                // shows that name a slide which is gone
                foreach (var x in e.Child("p:custShowLst")?.Descendants() ?? [])
                    if (x.Name == "p:sld" && gone.Any(r => r.Id == x["r:id"])) edit.Remove(x);
                var list = string.Concat(now.Slides.Select(s =>
                    kept.TryGetValue(s.Part, out var old) && uint.TryParse(XmlParser.ParseFragment(old)["id"], out var id) && id == s.Id ? old : string.Create(CultureInfo.InvariantCulture, $"<p:sldId id=\"{s.Id}\" r:id=\"{copy.AddRel(_main, "slide", s.Part)}\"/>")));
                edit.Set(e, "p:sldIdLst", now.Slides.IsEmpty ? null : "<p:sldIdLst>" + list + "</p:sldIdLst>", Orders.Presentation);
            }
            if (!now.Masters.Select(static m => m.Part).SequenceEqual(_was.Masters.Select(static m => m.Part)))
            {
                var kept = Entries(e.Child("p:sldMasterIdLst"), root, _main);
                foreach (var r in copy.RelsOf(_main).Where(r => r.Kind == "slideMaster" && !now.Masters.Any(m => m.Part == r.Target)).ToList()) copy.RemoveRel(_main, r.Id);
                var list = string.Concat(now.Masters.Select(m => kept.GetValueOrDefault(m.Part) ?? string.Create(CultureInfo.InvariantCulture, $"<p:sldMasterId id=\"{m.Id}\" r:id=\"{copy.AddRel(_main, "slideMaster", m.Part)}\"/>")));
                edit.Set(e, "p:sldMasterIdLst", "<p:sldMasterIdLst>" + list + "</p:sldMasterIdLst>", Orders.Presentation);
            }
            if (now.NotesMaster is { } notes && notes.Part != _was.NotesMaster?.Part)
                edit.Set(e, "p:notesMasterIdLst", $"<p:notesMasterIdLst><p:notesMasterId r:id=\"{copy.AddRel(_main, "notesMaster", notes.Part)}\"/></p:notesMasterIdLst>", Orders.Presentation);
            if (now.HandoutMaster is { } handout && handout.Part != _was.HandoutMaster?.Part)
                edit.Set(e, "p:handoutMasterIdLst", $"<p:handoutMasterIdLst><p:handoutMasterId r:id=\"{copy.AddRel(_main, "handoutMaster", handout.Part)}\"/></p:handoutMasterIdLst>", Orders.Presentation);
            if (now.Sections != _was.Sections) Sections(edit, root);
            if (!edit.Any && ReferenceEquals(root, _was.Root)) return;
            var text = edit.Any ? edit.Apply() : root.Xml;
            // the declaration in front of the root belongs to the text that was read
            Set(_main, _was.Root.Source[.._was.Root.Element.Start] + text);
        }

        private void Sections(XmlEdit edit, Fragment root)
        {
            var old = root.Element.Child("p:extLst")?.ChildrenNamed("p:ext").FirstOrDefault(static x => x.Child("p14:sectionLst") is not null);
            var xml = now.Sections.IsEmpty ? null : $"<p:ext uri=\"{PresentationReader.SectionsUri}\"><p14:sectionLst xmlns:p14=\"{Namespaces.UriOf("p14")}\">" + string.Concat(now.Sections.Select(static s =>
                $"<p14:section name=\"{XmlText.Attr(s.Name)}\" id=\"{XmlText.Attr(s.Id)}\"><p14:sldIdLst>" + string.Concat(s.Slides.Select(static id => string.Create(CultureInfo.InvariantCulture, $"<p14:sldId id=\"{id}\"/>"))) + "</p14:sldIdLst></p14:section>")) + "</p14:sectionLst></p:ext>";
            SetExtension(edit, root.Element, old, xml, Orders.Presentation);
        }

        // ───────────── comments ─────────────

        private void Comments(Slide slide, Slide? was)
        {
            foreach (var modern in new[] { false, true })
            {
                var list = slide.Comments.Where(c => c.Modern == modern).ToList();
                if (was is not null && list.SequenceEqual(was.Comments.Where(c => c.Modern == modern))) continue;
                var links = copy.RelsOf(slide.Part).Where(static r => r is { Kind: "comments", External: false }).Where(r => IsModern(r) == modern).ToList();
                if (list.Count == 0)
                {
                    foreach (var r in links) copy.RemoveRel(slide.Part, r.Id);
                    _any |= links.Count > 0;
                    continue;
                }
                var part = links.Count > 0 ? links[0].Target : modern ? ModernName(slide) : copy.FreePartName(Folder + "comments/comment", ".xml");
                var root = modern ? "p188:cmLst" : "p:cmLst";
                var text = new StringBuilder(Declaration).Append('<').Append(root);
                foreach (var p in modern ? new[] { "a", "r", "p188" } : ["a", "r", "p"]) text.Append(" xmlns:").Append(p).Append("=\"").Append(((_strict ? Namespaces.StrictUriOf(p) : null) ?? Namespaces.UriOf(p))!).Append('"');
                text.Append('>');
                foreach (var c in list) text.Append(c.Raw ?? CommentXml.Write(c, slide));
                Set(part, text.Append("</").Append(root).Append('>').ToString(), modern ? ContentTypes.Comments : ContentTypes.OldComments);
                if (links.Count == 0) copy.AddRel(slide.Part, modern ? ContentTypes.CommentsLink : "comments", part);
                foreach (var r in links.Skip(1)) copy.RemoveRel(slide.Part, r.Id);
            }

            // named after the slide's two numbers, as PowerPoint does
            string ModernName(Slide s)
            {
                var name = $"{Folder}comments/modernComment_{s.Id:X}_{(uint.TryParse(s.Element.Path("p:cSld", "p:extLst")?.Descendant("p14:creationId")?["val"], out var mark) ? mark : 0):X}";
                return copy.Exists(name + ".xml") ? copy.FreePartName(name + "_", ".xml") : name + ".xml";
            }

            bool IsModern(Relationship r) => r.Type == ContentTypes.CommentsLink || copy.ContentTypeOf(r.Target) == ContentTypes.Comments;
        }

        private void Authors()
        {
            if (now.Authors == _was.Authors) return;
            foreach (var modern in new[] { false, true })
            {
                var list = now.Authors.Where(a => a.Modern == modern).ToList();
                if (list.SequenceEqual(_was.Authors.Where(a => a.Modern == modern))) continue;
                var kind = modern ? "authors" : "commentAuthors";
                var part = copy.PartByKind(_main, kind);
                var made = part is null;
                part ??= Folder + kind + ".xml";
                var text = new StringBuilder(Declaration).Append(modern ? "<p188:authorLst" : "<p:cmAuthorLst");
                foreach (var p in modern ? new[] { "a", "r", "p188" } : ["a", "r", "p"]) text.Append(" xmlns:").Append(p).Append("=\"").Append(((_strict ? Namespaces.StrictUriOf(p) : null) ?? Namespaces.UriOf(p))!).Append('"');
                text.Append('>');
                foreach (var a in list)
                    text.Append(modern
                        ? $"<p188:author id=\"{XmlText.Attr(a.Id)}\" name=\"{XmlText.Attr(a.Name)}\" initials=\"{XmlText.Attr(a.Initials)}\" userId=\"{XmlText.Attr(a.UserId.Length > 0 ? a.UserId : a.Name)}\" providerId=\"{XmlText.Attr(a.ProviderId)}\"/>"
                        : string.Create(CultureInfo.InvariantCulture, $"<p:cmAuthor id=\"{XmlText.Attr(a.Id)}\" name=\"{XmlText.Attr(a.Name)}\" initials=\"{XmlText.Attr(a.Initials)}\" lastIdx=\"{a.LastIndex}\" clrIdx=\"{a.ColorIndex}\"/>"));
                Set(part, text.Append(modern ? "</p188:authorLst>" : "</p:cmAuthorLst>").ToString(), modern ? ContentTypes.Authors : ContentTypes.OldAuthors);
                if (made) copy.AddRel(_main, modern ? ContentTypes.AuthorsLink : kind, part);
            }
        }

        // ───────────── the rest ─────────────

        /// <summary>
        /// Links (and the pictures, charts… behind them) that no longer appear in a page or theme: those made here and never used in the end, and
        /// those the original page used but the present one does not. Then every part nothing leads to any more.
        /// </summary>
        private bool DropUnused()
        {
            var before = package.Reachable();
            var any = false;
            var owners = now.Slides.Where(static s => s.IsLoaded && s.Notes is not null).ToDictionary(static s => s.Notes!.Part, static s => s.Part, StringComparer.OrdinalIgnoreCase);
            var pages = now.Slides.Select(static s => s.Part).Concat(now.Masters.Select(static m => m.Part)).Concat(now.Masters.SelectMany(static m => m.Layouts).Select(static l => l.Part))
                .Concat(now.Slides.Where(static s => s.IsLoaded).Select(static s => s.Notes?.Part).OfType<string>()).Concat(now.Masters.Select(static m => m.Theme.Part).Where(static p => p.Length > 0));
            foreach (var part in pages.Append(now.NotesMaster?.Part).Append(now.HandoutMaster?.Part).OfType<string>().Distinct(StringComparer.OrdinalIgnoreCase))
            {
                string? text = null, was = null;
                foreach (var r in copy.RelsOf(part))
                {
                    var added = package.IsAddedRel(part, r.Id);
                    if (!added && !_changed.Contains(part)) continue;
                    if (IsStructure(r, part)) continue;
                    text ??= copy.Exists(part) ? copy.ReadText(part) : "";
                    if (Names(text, r.Id)) continue;
                    if (!added && !Names(was ??= package.Exists(part) ? package.ReadText(part) : "", r.Id)) continue;
                    copy.RemoveRel(part, r.Id);
                    any = true;
                }
            }
            var after = copy.Reachable();
            foreach (var p in before)
                if (!after.Contains(p) && copy.Exists(p))
                {
                    copy.RemovePart(p);
                    any = true;
                }
            foreach (var p in copy.PartNames.Where(package.IsAddedPart).Where(p => !after.Contains(p)).ToList()) copy.RemovePart(p);
            return any && _changed.Count > 0;

            static bool Names(string text, string id) => text.Contains("\"" + id + "\"", StringComparison.Ordinal) || text.Contains("'" + id + "'", StringComparison.Ordinal);

            // links a part has without naming them in its text
            bool IsStructure(Relationship r, string part) => r.Kind is "slideLayout" or "slideMaster" or "notesSlide" or "notesMaster" or "theme" or "themeOverride" or "comments" or "tags" or "customXml" or "vmlDrawing" or "diagramDrawing"
                || (r.Kind == "slide" && owners.TryGetValue(part, out var owner) && string.Equals(r.Target, owner, StringComparison.OrdinalIgnoreCase));
        }

        private void Properties(DateTime modified)
        {
            if (package.PartByKind("", "core-properties") is { } core && Parsed(core) is { } c)
            {
                var edit = new XmlEdit(c);
                var time = modified.ToUniversalTime().ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture);
                if (c.Element.Child("dcterms:modified") is { } m && m.ContentStart < m.ContentEnd) edit.Replace(m.ContentStart, m.ContentEnd, time);
                else edit.Set(c.Element, "dcterms:modified", $"<dcterms:modified xmlns:dcterms=\"http://purl.org/dc/terms/\" xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\" xsi:type=\"dcterms:W3CDTF\">{time}</dcterms:modified>", []);
                copy.SetText(core, edit.Apply(0, c.Source.Length));
            }
            if (package.PartByKind("", "extended-properties") is { } app && !ReferenceEquals(now, _was) && Parsed(app) is { } a && AppProperties.Update(a, now, _was) is { } text) copy.SetText(app, text);

            Fragment? Parsed(string part)
            {
                try
                {
                    var t = package.ReadText(part);
                    return new Fragment(t, XmlParser.Parse(t));
                }
                catch (InvalidDataException)
                {
                    return null;
                }
            }
        }
    }

    /// <summary>Puts an entry into an element's p:extLst (null takes the old one out; an empty list goes too).</summary>
    internal static void SetExtension(XmlEdit edit, XElem parent, XElem? old, string? xml, string[] order)
    {
        var list = parent.Child("p:extLst");
        if (old is not null)
        {
            if (xml is null && list!.Children.Count == 1) edit.Remove(list);
            else edit.Replace(old, xml ?? "");
        }
        else if (xml is not null && list is not null) edit.Append(list, xml);
        else if (xml is not null) edit.Add(parent, "<p:extLst>" + xml + "</p:extLst>", order);
    }
}
