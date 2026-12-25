using System.Collections.Immutable;
using System.Globalization;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Reading;

/// <summary>
/// Reads a presentation. Only its main part is read at once; masters, layouts and slides are read when their content is first asked
/// for, so the first slide of a big file is there quickly. A damaged part gives an empty page that says so.
/// </summary>
public static class PresentationReader
{
    internal const string SectionsUri = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}";

    /// <exception cref="InvalidDataException">The file is no presentation or its main part is damaged.</exception>
    public static Presentation Read(OfficePackage package)
    {
        var part = package.MainPart;
        var text = PartNormalizer.Normalize(package.ReadText(part));
        var root = new Fragment(text, XmlParser.Parse(text));
        if (root.Element.Name != "p:presentation") throw new InvalidDataException("This is not a presentation.");

        var slides = ImmutableArray.CreateBuilder<Slide>();
        var ids = new HashSet<uint>();
        foreach (var e in root.Element.Child("p:sldIdLst")?.ChildrenNamed("p:sldId") ?? [])
        {
            if (Target(package, part, e["r:id"]) is not { } target || slides.Any(s => s.Part == target)) continue;
            var id = uint.TryParse(e["id"], NumberStyles.None, CultureInfo.InvariantCulture, out var n) ? n : 0;
            while (id < 256 || !ids.Add(id)) id = Math.Max(ids.Count == 0 ? 255 : ids.Max(), 255) + 1;
            slides.Add(new Slide(target, id, new PageLoader<Slide.Parts>(() => ReadSlide(package, target))));
        }

        var masters = ImmutableArray.CreateBuilder<SlideMaster>();
        foreach (var e in root.Element.Child("p:sldMasterIdLst")?.ChildrenNamed("p:sldMasterId") ?? [])
            if (Target(package, part, e["r:id"]) is { } target) masters.Add(new SlideMaster(target, Id(e), new PageLoader<SlideMaster.Parts>(() => ReadMaster(package, target))));

        var origin = new PresentationOrigin();
        var presentation = new Presentation
        {
            Part = part, Root = root, Slides = slides.ToImmutable(), Masters = masters.ToImmutable(), Sections = ReadSections(root.Element), Authors = Try(() => ReadAuthors(package, part), []),
            NotesMaster = PrintMaster(package, part, root.Element.Path("p:notesMasterIdLst", "p:notesMasterId")?["r:id"], "notesMaster", PageKind.NotesMaster),
            HandoutMaster = PrintMaster(package, part, root.Element.Path("p:handoutMasterIdLst", "p:handoutMasterId")?["r:id"], "handoutMaster", PageKind.HandoutMaster),
            Properties = ReadTextPart(package, part, "presProps", "ppt/presProps.xml", "<p:presentationPr xmlns:a=\"" + Namespaces.A + "\" xmlns:r=\"" + Namespaces.R + "\" xmlns:p=\"" + Namespaces.P + "\"/>"),
            TableStyles = ReadTextPart(package, part, "tableStyles", "ppt/tableStyles.xml", "<a:tblStyleLst xmlns:a=\"" + Namespaces.A + "\" def=\"" + Resolve.TableStyles.MediumStyle2Accent1 + "\"/>"),
            Origin = origin,
        };
        origin.Presentation = presentation;
        return presentation;
    }

    /// <summary>Reads everything that has not been read yet, slide after slide, for a background task. Stops when asked to.</summary>
    public static void ReadAll(Presentation presentation, CancellationToken cancel = default)
    {
        foreach (var s in presentation.Slides)
        {
            cancel.ThrowIfCancellationRequested();
            _ = s.Content;
            _ = s.Notes?.Content;
        }
        foreach (var m in presentation.Masters)
            foreach (var l in m.Layouts)
            {
                cancel.ThrowIfCancellationRequested();
                _ = l.Content;
            }
    }

    private static string? Target(OfficePackage package, string part, string? relId) => package.RelById(part, relId) is { External: false } r && package.Exists(r.Target) ? r.Target : null;

    private static uint Id(XElem e) => uint.TryParse(e["id"], NumberStyles.None, CultureInfo.InvariantCulture, out var n) ? n : 0;

    private static T Try<T>(Func<T> read, T otherwise)
    {
        try
        {
            return read();
        }
        catch (Exception e) when (IsDamage(e))
        {
            return otherwise;
        }
    }

    private static bool IsDamage(Exception e) => e is InvalidDataException or IOException or ArgumentException or IndexOutOfRangeException or NullReferenceException or InvalidOperationException or FormatException or OverflowException;

    // ───────────── pages ─────────────

    internal static PageContent ReadPage(OfficePackage package, string part)
    {
        try
        {
            var text = PartNormalizer.Normalize(package.ReadText(part));
            var root = XmlParser.Parse(text);
            var content = PageContent.Read(new Fragment(text, root), prolog: text[..root.Start]);
            return package.PartByKind(part, "themeOverride") is { } own && package.Exists(own) ? content.WithOverride(new ThemePart(own, () => PartNormalizer.Normalize(package.ReadText(own)))) : content;
        }
        catch (Exception e) when (IsDamage(e))
        {
            var blank = Fragment.Parse("<p:sld><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld></p:sld>");
            var at = blank.Element.Path("p:cSld", "p:spTree")!.ContentEnd;
            return new PageContent { Frame = blank, From = at, To = at, Shapes = [], Problem = e.Message };
        }
    }

    private static Slide.Parts ReadSlide(OfficePackage package, string part)
    {
        var content = ReadPage(package, part);
        var notes = package.PartByKind(part, "notesSlide");
        var comments = ImmutableArray.CreateBuilder<SlideComment>();
        foreach (var r in package.RelsOf(part))
            if (r is { External: false, Kind: "comments" } && package.Exists(r.Target)) comments.AddRange(Try(() => ReadComments(package, r.Target), []));
        return new Slide.Parts(content, package.PartByKind(part, "slideLayout") ?? "", notes is null ? null : new NotesPage(notes, new PageLoader<PageContent>(() => ReadPage(package, notes))), comments.ToImmutable());
    }

    private static SlideMaster.Parts ReadMaster(OfficePackage package, string part)
    {
        var content = ReadPage(package, part);
        var layouts = ImmutableArray.CreateBuilder<SlideLayout>();
        foreach (var e in content.Root.Child("p:sldLayoutIdLst")?.ChildrenNamed("p:sldLayoutId") ?? [])
            if (Target(package, part, e["r:id"]) is { } target) layouts.Add(new SlideLayout(target, Id(e), new PageLoader<PageContent>(() => ReadPage(package, target))));
        // a damaged master still has its layouts
        if (layouts.Count == 0)
            foreach (var r in package.RelsOf(part))
                if (r is { External: false, Kind: "slideLayout" } && package.Exists(r.Target)) layouts.Add(new SlideLayout(r.Target, 0, new PageLoader<PageContent>(() => ReadPage(package, r.Target))));
        return new SlideMaster.Parts(content, Theme(package, part), layouts.ToImmutable());
    }

    private static ThemePart Theme(OfficePackage package, string part) =>
        package.PartByKind(part, "theme") is { } theme ? new ThemePart(theme, () => PartNormalizer.Normalize(package.ReadText(theme))) : new ThemePart("", () => "");

    private static PrintMaster? PrintMaster(OfficePackage package, string part, string? relId, string kind, PageKind page) =>
        (Target(package, part, relId) ?? package.PartByKind(part, kind)) is { } target
            ? new PrintMaster(target, page, new PageLoader<PrintMaster.Parts>(() => new PrintMaster.Parts(ReadPage(package, target), Theme(package, target)))) : null;

    private static TextPart ReadTextPart(OfficePackage package, string part, string kind, string name, string empty)
    {
        try
        {
            if (package.PartByKind(part, kind) is { } found)
            {
                var t = new TextPart(found, PartNormalizer.Normalize(package.ReadText(found)), true);
                _ = t.Element;
                return t;
            }
        }
        catch (Exception e) when (IsDamage(e))
        {
            // as if it were not there
        }
        return new TextPart(name, "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n" + empty, false);
    }

    // ───────────── sections ─────────────

    private static ImmutableArray<SlideSection> ReadSections(XElem root) =>
        [.. (root.Child("p:extLst")?.ChildrenNamed("p:ext").FirstOrDefault(static e => e.Child("p14:sectionLst") is not null)?.Child("p14:sectionLst")?.ChildrenNamed("p14:section") ?? [])
            .Select(static s => new SlideSection(s["id"] ?? "", s["name"] ?? "", [.. (s.Child("p14:sldIdLst")?.ChildrenNamed("p14:sldId") ?? []).Select(Id)]))];

    // ───────────── comments ─────────────

    private static ImmutableArray<CommentAuthor> ReadAuthors(OfficePackage package, string part)
    {
        var list = ImmutableArray.CreateBuilder<CommentAuthor>();
        foreach (var r in package.RelsOf(part))
        {
            if (r.External || r.Kind is not ("commentAuthors" or "authors") || !package.Exists(r.Target)) continue;
            foreach (var a in XmlParser.Parse(package.ReadText(r.Target)).Children)
                if (a.Name == "p:cmAuthor")
                    list.Add(new CommentAuthor(a["id"] ?? "0", a["name"] ?? "", a["initials"] ?? "") { ColorIndex = a.Int("clrIdx") ?? 0, LastIndex = a.Int("lastIdx") ?? 0 });
                else if (a.Name == "p188:author")
                    list.Add(new CommentAuthor(a["id"] ?? "", a["name"] ?? "", a["initials"] ?? "") { Modern = true, UserId = a["userId"] ?? "", ProviderId = a["providerId"] ?? "None" });
        }
        return list.ToImmutable();
    }

    /// <summary>Positions of old comments count in 576ths of an inch.</summary>
    internal const double OldCommentUnit = 914400.0 / 576;

    private static ImmutableArray<SlideComment> ReadComments(OfficePackage package, string part)
    {
        var text = PartNormalizer.Normalize(package.ReadText(part));
        var root = new Fragment(text, XmlParser.Parse(text));
        var list = new List<SlideComment>();
        foreach (var c in root.Element.Children)
            if (c.Name == "p:cm")
            {
                var pos = c.Child("p:pos");
                var one = new SlideComment(OldId(c["authorId"], c["idx"]), c["authorId"] ?? "0", Time(c["dt"]), c.Child("p:text")?.Text ?? "")
                {
                    Index = c.Int("idx") ?? 0, Position = pos is null ? null : ((long)((pos.Double("x") ?? 0) * OldCommentUnit), (long)((pos.Double("y") ?? 0) * OldCommentUnit)), Raw = root.Slice(c),
                };
                // an answer names the comment it belongs to
                var parent = c.Child("p:extLst")?.Descendant("p15:parentCm");
                var at = parent is null ? -1 : list.FindIndex(x => x.Id == OldId(parent["authorId"], parent["idx"]));
                if (at < 0) list.Add(one);
                else list[at] = list[at] with { Replies = list[at].Replies.Add(new CommentReply(one.Id, one.AuthorId, one.Time, one.Text)), Raw = list[at].Raw + one.Raw };
            }
            else if (c.Name == "p188:cm")
            {
                var pos = c.Child("p188:pos");
                list.Add(new SlideComment(c["id"] ?? "", c["authorId"] ?? "", Time(c["created"]), Words(c))
                {
                    Modern = true, Resolved = c["status"] is "resolved" or "closed", Raw = root.Slice(c), Shape = c.Child("ac:deMkLst")?.Child("ac:spMk")?.Int("id") ?? c.Child("ac:txMkLst")?.Child("ac:spMk")?.Int("id"),
                    Position = pos is null ? null : (ShapeBox.Emu(pos, "x"), ShapeBox.Emu(pos, "y")),
                    Replies = [.. (c.Child("p188:replyLst")?.ChildrenNamed("p188:reply") ?? []).Select(r => new CommentReply(r["id"] ?? "", r["authorId"] ?? "", Time(r["created"]), Words(r)))],
                });
            }
        return [.. list];

        string Words(XElem holder) => holder.Child("p188:txBody") is { } body ? TextBody.Read(new Fragment(root.Source, body)).PlainText : "";
    }

    internal static string OldId(string? author, string? index) => (author ?? "0") + "." + (index ?? "0");

    private static DateTime? Time(string? s) => DateTime.TryParse(s, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out var t) ? DateTime.SpecifyKind(t, DateTimeKind.Unspecified) : null;
}
