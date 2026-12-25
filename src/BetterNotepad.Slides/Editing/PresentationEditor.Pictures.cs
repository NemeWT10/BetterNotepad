using System.Globalization;
using System.Collections.Immutable;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Timing;
using BetterNotepad.Slides.Resolve;
using BetterNotepad.Slides.Writing;

namespace BetterNotepad.Slides.Editing;

// Pictures, films and sounds.
public sealed partial class PresentationEditor
{
    private const string SvgUri = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}";

    /// <summary>a:blip for a picture stored now; an SVG hangs on its stand-in.</summary>
    private string Blip(string page, ImageData image)
    {
        var id = XmlText.Attr(AddImage(page, image));
        if (image.Svg is not { } svg) return $"<a:blip r:embed=\"{id}\"/>";
        var sharp = Package.AddRel(page, "image", MediaParts.Store(Package, svg, ".svg"));
        return $"<a:blip r:embed=\"{id}\"><a:extLst><a:ext uri=\"{SvgUri}\"><asvg:svgBlip xmlns:asvg=\"{Namespaces.UriOf("asvg")}\" r:embed=\"{XmlText.Attr(sharp)}\"/></a:ext></a:extLst></a:blip>";
    }

    private ShapeBox WholeSlide => new(0, 0, Presentation.SlideSize.Width, Presentation.SlideSize.Height);

    /// <summary>A picture's own size, at most as large as a box, in the middle of it.</summary>
    private static ShapeBox Fitted((double Width, double Height) points, ShapeBox into, bool grow)
    {
        double w = Units.PtToEmu(Math.Max(points.Width, 1)), h = Units.PtToEmu(Math.Max(points.Height, 1)), scale = Math.Min(into.Width / w, into.Height / h);
        if (!grow) scale = Math.Min(scale, 1);
        return Placement.Around(into.CenterX, into.CenterY, w * scale, h * scale);
    }

    /// <summary>What to cut off so that a picture fills a box without being stretched; "" = nothing.</summary>
    private static string FillCrop((double Width, double Height) size, ShapeBox box)
    {
        if (size.Width <= 0 || size.Height <= 0 || box.Width <= 0 || box.Height <= 0) return "";
        double own = size.Width / size.Height, frame = box.Width / (double)box.Height;
        if (Math.Abs(own / frame - 1) < 0.001) return "";
        var cut = SpecXml.Share(own > frame ? (1 - frame / own) / 2 : (1 - own / frame) / 2);
        return own > frame ? $"<a:srcRect l=\"{cut}\" r=\"{cut}\"/>" : $"<a:srcRect t=\"{cut}\" b=\"{cut}\"/>";
    }

    /// <summary>A picture; without a box in its own size in the middle, at most as large as the slide. With an empty picture or content placeholder selected it goes into that.</summary>
    public int AddPicture(ImageData image, ShapeBox? box = null)
    {
        var page = FrontPage;
        var (target, place) = PlaceFor(page, box, "pic");
        var id = target?.Id ?? page.FreeId();
        var name = target?.Name is { Length: > 0 } n ? n : $"{Names.Picture} {id - 1}";
        // a picture placeholder is filled, in a content placeholder the picture lies whole
        var fills = target?.Placeholder is { Type: "pic" };
        if (box is null && !fills) place = Fitted(image.Size, target is null ? WholeSlide : place, target is not null);
        var ph = target?.Placeholder is { } own ? $"<p:nvPr>{PageXml.Ph(own.Type, own.Index, own.Size, own.Vertical)}</p:nvPr>" : "<p:nvPr/>";
        var alt = image.Description.Length > 0 ? $" descr=\"{XmlText.Attr(image.Description)}\"" : "";
        var shape = ShapeReader.Read($"<p:pic><p:nvPicPr>{PageXml.Names(id, name, alt)}<p:cNvPicPr><a:picLocks{(target is null ? "" : " noGrp=\"1\"")} noChangeAspect=\"1\"/></p:cNvPicPr>{ph}</p:nvPicPr>"
            + $"<p:blipFill>{Blip(page.Part, image)}{(fills ? FillCrop(image.Size, place) : "")}<a:stretch><a:fillRect/></a:stretch></p:blipFill>{(fills ? "<p:spPr/>" : $"<p:spPr>{PageXml.Transform(place)}{SpecXml.Geometry("rect")}</p:spPr>")}</p:pic>");
        page = target is null ? page.With(page.Shapes.Add(shape)) : page.WithShape(id, _ => shape);
        Apply(SlideEditKind.Picture, page, Shapes(id));
        return id;
    }

    /// <summary>Another picture in the same frame.</summary>
    /// <param name="keepSize">The frame stays and the picture is cut to fill it; else the frame takes the picture's proportions inside the old one.</param>
    public void ReplacePicture(int shape, ImageData image, bool keepSize = true)
    {
        var page = FrontPage;
        if (page.Find(shape) is not PictureShape picture) return;
        var blip = Blip(page.Part, image);
        var box = BoxOnPage(page, picture);
        page = page.WithShape(shape, s => s.Change((e, x) =>
        {
            if (x.Child("p:blipFill") is not { } fill) return;
            // recoloring and transparency belong to the frame, not to the old picture
            var effects = string.Concat(fill.Child("a:blip")?.Children.Where(static c => c.Name != "a:extLst").Select(e.Of.Slice) ?? []);
            var made = Fragment.Parse(blip);
            var inner = new XmlEdit(made);
            if (effects.Length > 0 && made.Element.Child("a:extLst") is { } list) inner.InsertBefore(list, effects);
            else if (effects.Length > 0) inner.Append(made.Element, effects);
            e.Set(fill, "a:blip", inner.Apply(), Orders.BlipFill);
            e.Set(fill, "a:srcRect", keepSize && FillCrop(image.Size, box) is { Length: > 0 } crop ? crop : null, Orders.BlipFill);
            if (Shape.NamesOf(x) is { } names) e.SetAttribute(names, "descr", image.Description.Length == 0 ? null : image.Description);
        }));
        if (!keepSize) page = Placed(page, new Dictionary<int, ShapeBox> { [shape] = Fitted(image.Size, box, true) with { Rotation = box.Rotation, FlipH = box.FlipH, FlipV = box.FlipV } });
        Apply(SlideEditKind.Picture, page, Selection);
    }

    /// <summary>What is cut off (parts of the whole picture) and the frame that shows the rest.</summary>
    public void CropPicture(int shape, double left, double top, double right, double bottom, ShapeBox? box = null)
    {
        var sides = string.Concat(new (string Side, double Cut)[] { ("l", left), ("t", top), ("r", right), ("b", bottom) }.Where(static s => Math.Abs(s.Cut) >= 0.000005).Select(static s => $" {s.Side}=\"{SpecXml.Share(s.Cut)}\""));
        var page = FrontPage.WithShape(shape, s => s is PictureShape ? s.Change((e, x) =>
        {
            if (x.Child("p:blipFill") is { } fill) e.Set(fill, "a:srcRect", sides.Length == 0 ? null : $"<a:srcRect{sides}/>", Orders.BlipFill);
        }) : s);
        if (box is { } b) page = Placed(page, new Dictionary<int, ShapeBox> { [shape] = b });
        Apply(SlideEditKind.Picture, page, Selection);
    }

    /// <summary>The size a stored picture has by itself, in points; null when it does not say.</summary>
    private (double Width, double Height)? NaturalSize(string page, string? relId) =>
        Package.RelById(page, relId) is { External: false } r && Package.Exists(r.Target) ? ImageInfo.Read(Package.ReadBytes(r.Target))?.Points : null;

    /// <summary>The picture as it is in its file, with its natural size too when wished.</summary>
    public void ResetPicture(int shape, bool size)
    {
        var page = FrontPage;
        if (page.Find(shape) is not PictureShape picture) return;
        var box = BoxOnPage(page, picture);
        // without the crop the frame has to show the whole picture again
        var (l, t, r, b) = picture.Crop;
        var whole = Placement.Around(box.CenterX, box.CenterY, box.Width / Math.Max(1 - l - r, 0.01), box.Height / Math.Max(1 - t - b, 0.01));
        if (size && NaturalSize(page.Part, picture.ImageRelId) is { } natural && Fitted(natural, WholeSlide, false) is var own) whole = Placement.Around(box.CenterX, box.CenterY, own.Width, own.Height);
        page = page.WithShape(shape, static s => s.Change(static (e, x) =>
        {
            if (x.Child("p:style") is { } style) e.Remove(style);
            foreach (var c in x.Child("p:spPr")?.Children ?? [])
                if (c.Name is not ("a:xfrm" or "a:prstGeom" or "a:extLst")) e.Remove(c);
                else if (c.Name == "a:prstGeom" && c["prst"] != "rect") e.Replace(c, SpecXml.Geometry("rect"));
            if (x.Child("p:blipFill") is not { } fill) return;
            e.Set(fill, "a:srcRect", null, Orders.BlipFill);
            foreach (var c in fill.Child("a:blip")?.Children ?? [])
                if (c.Name != "a:extLst") e.Remove(c);
                else if (c.Children.Count > 0 && c.Children.All(static u => u.Descendant("a14:imgProps") is not null)) e.Remove(c);
                else
                    foreach (var u in c.Children)
                        if (u.Descendant("a14:imgProps") is not null) e.Remove(u);
        }));
        Apply(SlideEditKind.Picture, Placed(page, new Dictionary<int, ShapeBox> { [shape] = whole }), Selection);
    }

    /// <summary>Brightness and contrast (−1 … 1), transparency (0 … 1), "none", "grayscale", "sepia", "washout", "blackwhite", "accent1" … "accent6"; null stays.</summary>
    public void AdjustPicture(int shape, double? brightness = null, double? contrast = null, string? recolor = null, double? transparency = null)
    {
        Apply(SlideEditKind.Picture, FrontPage.WithShape(shape, s => s is PictureShape ? s.Change(Adjust) : s), Selection);

        void Adjust(XmlEdit e, XElem x)
        {
            if (x.Child("p:blipFill")?.Child("a:blip") is not { } blip) return;
            string[] order = ["a:alphaModFix", "a:biLevel", "a:duotone", "a:grayscl", "a:lum", "a:extLst"];
            var washout = recolor == "washout";
            if (brightness is not null || contrast is not null || washout)
            {
                var lum = blip.Child("a:lum");
                double b = washout ? 0.7 : brightness ?? (lum?.Double("bright") ?? 0) / 100000, c = washout ? -0.7 : contrast ?? (lum?.Double("contrast") ?? 0) / 100000;
                e.Set(blip, "a:lum", b == 0 && c == 0 ? null : $"<a:lum{(b == 0 ? "" : $" bright=\"{SpecXml.Share(b)}\"")}{(c == 0 ? "" : $" contrast=\"{SpecXml.Share(c)}\"")}/>", order);
            }
            if (transparency is { } t) e.Set(blip, "a:alphaModFix", t <= 0 ? null : $"<a:alphaModFix amt=\"{SpecXml.Share(1 - Math.Min(t, 1))}\"/>", order);
            if (recolor is null) return;
            e.SetOne(blip, ["a:grayscl", "a:biLevel", "a:duotone"], recolor switch
            {
                "grayscale" => "<a:grayscl/>",
                "blackwhite" => "<a:biLevel thresh=\"50000\"/>",
                "sepia" => "<a:duotone><a:prstClr val=\"black\"/><a:srgbClr val=\"D9C3A5\"><a:tint val=\"50000\"/><a:satMod val=\"180000\"/></a:srgbClr></a:duotone>",
                _ when recolor.StartsWith("accent", StringComparison.Ordinal) => $"<a:duotone><a:prstClr val=\"black\"/><a:schemeClr val=\"{recolor}\"><a:tint val=\"45000\"/><a:satMod val=\"400000\"/></a:schemeClr></a:duotone>",
                _ => null,
            }, order);
        }
    }

    // ───────────── what is stored ─────────────

    private static IEnumerable<SlidePage> AllPages(Presentation p) => p.Slides.Cast<SlidePage>().Concat(p.Slides.Select(static s => s.Notes).OfType<NotesPage>()).Concat(p.Masters).Concat(p.Masters.SelectMany(static m => m.Layouts))
        .Concat(new[] { p.NotesMaster, p.HandoutMaster }.OfType<PrintMaster>());

    /// <summary>All pictures of the file with their stored and shown sizes.</summary>
    public static IReadOnlyList<PictureUse> Pictures(Presentation presentation, OfficePackage package)
    {
        var found = new Dictionary<string, (long W, long H, List<(string, int)> Places)>(StringComparer.OrdinalIgnoreCase);
        foreach (var page in AllPages(presentation))
        {
            var look = PageResolver.Of(presentation, page);
            foreach (var s in page.AllShapes())
            {
                var box = Placement.ToPage(look.BoxOf(s), page.GroupsAround(s.Id));
                if (s is PictureShape p)
                {
                    var (l, t, r, b) = p.Crop;
                    Use(page, p.ImageRelId, s.Id, box.Width / Math.Max(1 - l - r, 0.01), box.Height / Math.Max(1 - t - b, 0.01));
                    Use(page, p.SvgRelId, s.Id, box.Width, box.Height);
                }
                foreach (var blip in s.Properties?.Descendants().Where(static d => d.Name == "a:blip") ?? []) Use(page, blip["r:embed"], s.Id, box.Width, box.Height);
            }
            if (page.Background?.Fill?.Child("a:blip")?["r:embed"] is { } background) Use(page, background, 0, presentation.SlideSize.Width, presentation.SlideSize.Height);
        }
        return [.. found.Select(f => new PictureUse(f.Key, package.SizeOf(f.Key), ImageInfo.Read(package.ReadBytes(f.Key)) is { Extension: not (".emf" or ".wmf") } i ? ((int)i.Width, (int)i.Height) : null, (f.Value.W, f.Value.H), f.Value.Places)).OrderByDescending(static u => u.Bytes)];

        void Use(SlidePage page, string? relId, int shape, double w, double h)
        {
            if (package.RelById(page.Part, relId) is not { External: false } r || !package.Exists(r.Target)) return;
            var had = found.TryGetValue(r.Target, out var x) ? x : (0, 0, []);
            had.Places.Add((page.Part, shape));
            found[r.Target] = (Math.Max(had.W, (long)w), Math.Max(had.H, (long)h), had.Places);
        }
    }

    /// <summary>Smaller versions in place of stored pictures, everywhere they are used, as one step.</summary>
    public void StoreSmaller(IReadOnlyDictionary<string, ImageData> pictures)
    {
        var d = Presentation;
        foreach (var page in AllPages(d).ToList())
        {
            if (page.Problem is not null) continue;
            var ids = Package.RelsOf(page.Part).Where(r => !r.External && pictures.ContainsKey(r.Target)).ToDictionary(static r => r.Id, r => AddImage(page.Part, pictures[r.Target]));
            if (ids.Count > 0) d = d.With(WithRelations(page, ids));
        }
        Apply(SlideEditKind.Picture, d, Selection);
    }

    /// <summary>The page with other relationships in place of some it names.</summary>
    private static SlidePage WithRelations(SlidePage page, IReadOnlyDictionary<string, string> ids)
    {
        var shapes = page.Shapes.Select(s =>
        {
            var xml = s.Xml;
            if (!ids.Keys.Any(i => xml.Contains($"\"{i}\"", StringComparison.Ordinal))) return s;
            var f = Fragment.Parse(xml);
            var edit = new XmlEdit(f);
            Rename(edit, f.Element.Descendants());
            return edit.Any ? ShapeReader.Read(edit.Apply()) : s;
        }).ToImmutableArray();
        if (!shapes.AsSpan().SequenceEqual(page.Shapes.AsSpan())) page = page.With(shapes);
        return page.Change((e, root) => Rename(e, root.Path("p:cSld", "p:bg")?.Descendants() ?? []));

        void Rename(XmlEdit edit, IEnumerable<XElem> elements)
        {
            foreach (var x in elements)
                foreach (var a in x.Attrs)
                    if (a.Name.StartsWith("r:", StringComparison.Ordinal) && ids.TryGetValue(a.Value, out var id)) edit.SetAttribute(x, a.Name, id);
        }
    }

    // ───────────── films and sounds ─────────────

    /// <summary>A film or sound, stored in the file. A click on it starts it.</summary>
    public int AddMedia(MediaData media, ShapeBox? box = null)
    {
        var page = FrontPage;
        var (target, place) = PlaceFor(page, box, "media");
        if (box is null) place = Fitted(media.Poster.Size, place, false);
        var id = target?.Id ?? page.FreeId();
        var part = MediaParts.Store(Package, media.Bytes, media.Extension, "ppt/media/", "media");
        string link = Package.AddRel(page.Part, media.IsVideo ? "video" : "audio", part), embed = Package.AddRel(page.Part, ContentTypes.MediaLink, part);
        var ph = target?.Placeholder is { } own ? PageXml.Ph(own.Type, own.Index, own.Size, own.Vertical) : "";
        var names = PageXml.Names(id, media.Name.Length > 0 ? media.Name : $"{Names.Media} {id - 1}").Replace("><a:extLst>", "><a:hlinkClick r:id=\"\" action=\"ppaction://media\"/><a:extLst>", StringComparison.Ordinal);
        var shape = ShapeReader.Read($"<p:pic><p:nvPicPr>{names}<p:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></p:cNvPicPr><p:nvPr>{ph}<a:{(media.IsVideo ? "video" : "audio")}File r:link=\"{XmlText.Attr(link)}\"/>"
            + $"<p:extLst><p:ext uri=\"{{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}}\"><p14:media xmlns:p14=\"{Namespaces.UriOf("p14")}\" r:embed=\"{XmlText.Attr(embed)}\"/></p:ext></p:extLst></p:nvPr></p:nvPicPr>"
            + $"<p:blipFill>{Blip(page.Part, media.Poster)}<a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>{PageXml.Transform(place)}{SpecXml.Geometry("rect")}</p:spPr></p:pic>");
        page = target is null ? page.With(page.Shapes.Add(shape)) : page.WithShape(id, _ => shape);
        // on a slide whose animations are not in the usual form it still plays when it is clicked
        if (page.Timing is { IsReadable: true, Effects: var effects })
            page = WithTiming(page, effects.Insert(media.PlaysAtOnce ? TimingWriter.AtOnce(effects) : effects.Length, TimingWriter.Play(id, media.PlaysAtOnce ? EffectStart.AfterPrevious : EffectStart.OnClick, media.Length)), TimingWriter.MediaNode(id, media.IsVideo));
        Apply(SlideEditKind.Media, page, Shapes(id));
        return id;
    }

    private static SlidePage WithTiming(SlidePage page, IReadOnlyList<AnimationEffect> effects, string besides) => page.Change((e, root) => e.Set(root, "p:timing", TimingWriter.Write(page.Content.Frame, page.Timing, effects, [], besides), Orders.Page));

    private static bool Plays(AnimationEffect e, int shape) => e.Class == EffectClass.Media && e.Target.Shape == shape;

    /// <summary>How a film or sound of the page in front plays; null when the shape is none.</summary>
    public MediaSettings? GetMedia(int shape)
    {
        if (Page is not { } page || page.Find(shape) is not PictureShape { Media: { } media }) return null;
        var node = page.Timing.Media.FirstOrDefault(n => n.Shape == shape) ?? new MediaNode(shape, media.IsVideo);
        var start = page.Timing.Effects.FirstOrDefault(e => Plays(e, shape)) is { } play ? play.Start == EffectStart.OnClick ? MediaStart.InSequence : MediaStart.AtOnce : MediaStart.OnClick;
        return new MediaSettings(start, node.Volume, node.Muted, node.Loops, node.FullScreen, node.Slides > 1, !node.ShownWhenStopped);
    }

    /// <summary>Changes how a film or sound plays in the show.</summary>
    public void ChangeMedia(int shape, MediaChange change)
    {
        var page = FrontPage;
        if (page.Find(shape) is not PictureShape { Media: { } media } || GetMedia(shape) is not { } now) return;
        var besides = page.Timing.Media.Any(n => n.Shape == shape) ? "" : TimingWriter.MediaNode(shape, media.IsVideo);
        var effects = page.Timing.Effects;
        if (change.Start is { } start && start != now.Start)
        {
            var at = effects.ToList().FindIndex(e => Plays(e, shape));
            var how = start == MediaStart.InSequence ? EffectStart.OnClick : EffectStart.AfterPrevious;
            if (start == MediaStart.OnClick)
            {
                effects = effects.RemoveAll(e => Plays(e, shape));
                if (!page.Timing.Triggered.Any(t => t.Trigger == shape && t.Effects.Any(e => Plays(e, shape)))) besides += TimingWriter.PlayOnClick(shape);
            }
            else if (at >= 0) effects = effects.SetItem(at, TimingWriter.Change(effects[at], new EffectChange { Start = how }));
            else effects = effects.Insert(start == MediaStart.AtOnce ? TimingWriter.AtOnce(effects) : effects.Length, TimingWriter.Play(shape, how, change.Length));
        }
        if (besides.Length > 0 || effects != page.Timing.Effects)
        {
            if (!page.Timing.IsReadable) throw new SlideEditException(SlideEditProblem.AnimationsNotReadable);
            page = WithTiming(page, effects, besides);
        }
        page = page.Change((e, root) =>
        {
            foreach (var node in root.Child("p:timing")?.Descendants().Where(static d => d.Name is "p:video" or "p:audio") ?? [])
            {
                if (node.Child("p:cMediaNode") is not { } m || m.Path("p:tgtEl", "p:spTgt")?.Int("spid") != shape) continue;
                if (change.Volume is { } volume) e.SetAttribute(m, "vol", ((int)Math.Round(Math.Clamp(volume, 0, 1) * 100000)).ToString(CultureInfo.InvariantCulture));
                if (change.Muted is { } muted) e.SetAttribute(m, "mute", muted ? "1" : null);
                if (change.AcrossSlides is { } across && across != now.AcrossSlides) e.SetAttribute(m, "numSld", across ? "999" : null);
                if (change.Hidden is { } hidden) e.SetAttribute(m, "showWhenStopped", hidden ? "0" : null);
                if (change.Loops is { } loops && loops != now.Loops && m.Child("p:cTn") is { } time) e.SetAttribute(time, "repeatCount", loops ? "indefinite" : null);
                if (change.FullScreen is { } full && node.Name == "p:video") e.SetAttribute(node, "fullScrn", full ? "1" : null);
            }
        });
        Apply(SlideEditKind.Media, page, Selection);
    }

    public static IReadOnlyList<MediaUse> Media(Presentation presentation, OfficePackage package)
    {
        var list = new List<MediaUse>();
        foreach (var page in AllPages(presentation))
            foreach (var p in page.AllShapes().OfType<PictureShape>())
            {
                if (p.Media is not { } m) continue;
                // newer files keep an embedded copy besides the link
                var r = package.RelById(page.Part, m.EmbedRelId) ?? package.RelById(page.Part, m.RelId);
                list.Add(new MediaUse(page.Part, p.Id, m.IsVideo, r is null or { External: true } || !package.Exists(r.Target), r?.Target ?? ""));
            }
        return list;
    }
}
