using System.Collections.Immutable;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Reading;

namespace BetterNotepad.Word.Writing;

/// <summary>What a Word file is, as its main part says; it has to match the extension or Word refuses the file.</summary>
public enum WordFormat { Document, MacroDocument, Template, MacroTemplate }

/// <summary>
/// Saves a document into its package: parts nobody changed are copied byte for byte, in a changed part only the changed blocks are
/// new. The package given stays as it is, so the open document can go on being edited and saved again. Safe on any thread.
/// </summary>
public static class WordWriter
{
    private const string Word = "application/vnd.openxmlformats-officedocument.wordprocessingml.", Ms = "http://schemas.microsoft.com/office/2011/relationships/";

    /// <param name="document">Any version of the document read from <paramref name="package"/> (or edited from it).</param>
    /// <param name="modified">The time written into the file's properties; null = now.</param>
    /// <param name="format">Another kind of file than it was ("save as"); null = the same. Macros stay only in kinds that can have them.</param>
    public static byte[] Save(WordDocument document, OfficePackage package, DateTime? modified = null, WordFormat? format = null)
    {
        using var ms = new MemoryStream();
        SaveTo(ms, document, package, modified, format);
        return ms.ToArray();
    }

    public static void SaveTo(Stream to, WordDocument document, OfficePackage package, DateTime? modified = null, WordFormat? format = null)
    {
        using var copy = package.Fork();
        new Saving(document, package, copy).Run(modified ?? DateTime.UtcNow);
        if (format is { } f) Convert(copy, f);
        copy.SaveTo(to);
    }

    /// <summary>The kind an extension stands for (".docx", ".docm", ".dotx", ".dotm"); null for others.</summary>
    public static WordFormat? FormatOf(string extension) => extension.ToLowerInvariant() switch
    {
        ".docx" => WordFormat.Document, ".docm" => WordFormat.MacroDocument, ".dotx" => WordFormat.Template, ".dotm" => WordFormat.MacroTemplate, _ => null,
    };

    private static void Convert(OfficePackage p, WordFormat format)
    {
        var main = p.MainPart;
        var type = format switch
        {
            WordFormat.MacroDocument => "application/vnd.ms-word.document.macroEnabled.main+xml", WordFormat.Template => Word + "template.main+xml",
            WordFormat.MacroTemplate => "application/vnd.ms-word.template.macroEnabledTemplate.main+xml", _ => Word + "document.main+xml",
        };
        if (p.ContentTypeOf(main) != type) p.SetPart(main, p.ReadBytes(main), type);
        if (format is WordFormat.MacroDocument or WordFormat.MacroTemplate || p.RelsOf(main).FirstOrDefault(r => r.Kind == "vbaProject") is not { } macros) return;
        var before = p.Reachable();
        p.RemoveRel(main, macros.Id);
        foreach (var part in before.Except(p.Reachable(), StringComparer.OrdinalIgnoreCase).ToList()) p.RemovePart(part);
    }

    /// <summary>One save: the document, the package as opened and the copy that gets the changed parts.</summary>
    private sealed class Saving(WordDocument doc, OfficePackage package, OfficePackage copy)
    {
        private readonly DocumentOrigin _origin = doc.Origin ?? WordReader.Read(package).Origin!;
        private readonly bool _strict = package.IsStrict;
        private readonly string _main = doc.Part;
        private readonly HashSet<string> _changed = new(StringComparer.OrdinalIgnoreCase);
        private PartText? _mainText;
        private bool _any;

        private WordDocument Was => _origin.Document;

        private PartText MainText => _mainText ??= new PartText(package.ReadText(_main));

        public void Run(DateTime modified)
        {
            Body();
            foreach (var part in doc.Stories.Values.Where(s => s.Id.Kind is StoryKind.Header or StoryKind.Footer && !Same(s, Was.Get(s.Id))).GroupBy(s => s.Part, StringComparer.OrdinalIgnoreCase))
                HeaderPart(part.First());
            var settings = doc.Settings;
            settings = Notes(StoryKind.Footnote, "footnote", settings);
            settings = Notes(StoryKind.Endnote, "endnote", settings);
            Comments();
            if (!ReferenceEquals(doc.Styles, Was.Styles)) Edit("styles", "styles+xml", Templates.Root("w:styles", _strict), (e, _) => new StylesWriter(e, _strict).Write(doc.Styles, Was.Styles));
            if (!ReferenceEquals(doc.Numbering, Was.Numbering)) Edit("numbering", "numbering+xml", Templates.Root("w:numbering", _strict), (e, _) => new NumberingWriter(e,
                _strict).Write(doc.Numbering, UsedLists()));
            var pageColor = doc.Background is not null && doc.Background != Was.Background;
            if (settings != Was.Settings || pageColor) Edit("settings", "settings+xml", Templates.Root("w:settings", _strict), (e, _) => SettingsWriter.Write(e, settings, Was.Settings, pageColor));
            var dropped = DropUnused();
            if (_any || dropped) Properties(modified);
        }

        private void Set(string part, string text, string? contentType = null)
        {
            _any = true;
            _changed.Add(part);
            copy.SetText(part, text, contentType);
        }

        /// <summary>Changes the part linked with a kind, making it when there is none.</summary>
        private void Edit(string kind, string contentType, string empty, Action<PartEdit, string> change, string? relationship = null)
        {
            var part = package.PartByKind(_main, kind);
            var name = part ?? Folder + kind + ".xml";
            var edit = new PartEdit(new PartText(part is null ? empty : package.ReadText(part)), _strict);
            change(edit, name);
            if (!edit.Any) return;
            if (part is null) copy.AddRel(_main, relationship ?? kind, name);
            Set(name, edit.Finish(FindUri), part is null ? Word + contentType : null);
        }

        private string Folder => _main[..(_main.LastIndexOf('/') + 1)];

        /// <summary>The address of a prefix that is neither usual nor declared in the part being written: the main part knows it.</summary>
        private string? FindUri(string prefix)
        {
            if (MainText.Declared.TryGetValue(prefix, out var uri)) return uri;
            var mark = "xmlns:" + prefix + "=\"";
            var at = MainText.Text.IndexOf(mark, StringComparison.Ordinal);
            if (at < 0) return null;
            at += mark.Length;
            return XmlText.Decode(MainText.Text.AsSpan(at, MainText.Text.IndexOf('"', at) - at));
        }

        private static bool Same(Story now, Story? was) => ReferenceEquals(now, was) || (was is not null && Same(now.Blocks, was.Blocks));

        private static bool Same(ImmutableArray<Block> a, ImmutableArray<Block> b)
        {
            if (a == b) return true;
            if (a.Length != b.Length) return false;
            for (var i = 0; i < a.Length; i++)
                if (!ReferenceEquals(a[i], b[i])) return false;
            return true;
        }

        private static Block[] Array(ImmutableArray<Block> blocks) => ImmutableCollectionsMarshal.AsArray(blocks) ?? [];

        // ───────────── body ─────────────

        private void Body()
        {
            var sameSection = ReferenceEquals(doc.LastSection, Was.LastSection) || (doc.LastSection.Raw is not null && doc.LastSection.Raw == Was.LastSection.Raw);
            if (Same(doc.Body.Blocks, Was.Body.Blocks) && sameSection && doc.Background == Was.Background) return;
            var part = MainText;
            var edit = new PartEdit(part, _strict);
            var story = new StoryWriter(part, _strict);
            if (doc.Background != Was.Background)
            {
                var xml = doc.Background is not { } b ? "" : edit.Made("<w:background w:color=\"" + (b.Rgb?.Hex ?? "auto") + "\"" + (b.Theme is null ? "" : " w:themeColor=\"" + XmlText.Attr(b.Theme)
                    + "\"")
                    + (b.Tint is null ? "" : " w:themeTint=\"" + b.Tint + "\"") + (b.Shade is null ? "" : " w:themeShade=\"" + b.Shade + "\"") + "/>");
                if (_origin.Background.Exists) edit.Replace(_origin.Background.Start, _origin.Background.End, xml);
                else edit.Insert(part.RootTagEnd, xml);
            }
            var o = new StringBuilder(part.Text.Length + 4096);
            var was = Array(Was.Body.Blocks);
            if (!_origin.Body.Exists)
            {
                // the body was empty: <w:body/> or <w:body></w:body>
                var p = new XmlParser(part.Text);
                p.EnterRoot();
                while (p.PeekChild() is { } name && name != "w:body") p.NextChild();
                if (p.NextChild() is not { } body) throw new InvalidDataException("The document has no body.");
                story.Blocks(o, Array(doc.Body.Blocks), [], 0, 0);
                edit.Replace(body.Start, body.End, edit.Made("<w:body>") + o + story.Section(doc.LastSection) + "</w:body>");
            }
            else
            {
                var section = _origin.LastSection;
                var lastBlock = was.Length == 0 ? 0 : was.Max(b => b.Origin.End);
                var orderly = !section.Exists || section.Start >= lastBlock;
                var to = section.Exists && orderly ? section.Start : _origin.Body.End;
                story.Blocks(o, Array(doc.Body.Blocks), was, _origin.Body.Start, to);
                if (orderly)
                {
                    if (!sameSection) o.Append(story.Section(doc.LastSection));
                    else if (section.Exists) o.Append(part.Text, section.Start, section.End - section.Start);
                    if (section.Exists) o.Append(part.Text, section.End, _origin.Body.End - section.End);
                }
                edit.Replace(_origin.Body.Start, _origin.Body.End, o.ToString());
            }
            edit.Used.UnionWith(story.Used);
            Set(_main, edit.Finish(_ => null));
        }

        // ───────────── headers, notes, comments ─────────────

        private void HeaderPart(Story s)
        {
            var footer = s.Id.Kind == StoryKind.Footer;
            var exists = package.Exists(s.Part);
            var part = new PartText(exists ? package.ReadText(s.Part) : Templates.Root(footer ? "w:ftr" : "w:hdr", _strict));
            var story = new StoryWriter(part, _strict);
            var edit = new PartEdit(part, _strict);
            var o = new StringBuilder();
            story.Blocks(o, Array(s.Blocks), exists && Was.Get(s.Id) is { } was ? Array(was.Blocks) : [], part.RootTagEnd, part.RootContentEnd);
            edit.Replace(part.RootTagEnd, part.RootContentEnd, o.ToString());
            edit.Used.UnionWith(story.Used);
            Set(s.Part, edit.Finish(FindUri), exists ? null : Word + (footer ? "footer+xml" : "header+xml"));
        }

        /// <summary>The notes or comments of one part: kept, changed, removed and new ones. Returns whether anything changed.</summary>
        private bool Shared(StoryKind kind, PartEdit edit, Func<Story, string> startTag, string endTag)
        {
            var now = doc.Stories.Values.Where(s => s.Id.Kind == kind).ToDictionary(s => s.Id);
            var part = edit.Part;
            foreach (var was in Was.Stories.Values.Where(s => s.Id.Kind == kind).OrderBy(s => s.Source.Start))
            {
                if (!now.Remove(was.Id, out var s)) edit.Replace(was.Source.Start, was.Source.End, "");
                else if (!Same(s, was))
                {
                    var e = part.ElementAt(was.Source.Start);
                    var story = new StoryWriter(part, _strict);
                    var o = new StringBuilder();
                    var closed = e.ContentStart < e.End;
                    o.Append(closed ? part.Text[e.Start..e.ContentStart] : part.Text[e.Start..(e.End - 2)] + ">");
                    story.Blocks(o, Array(s.Blocks), Array(was.Blocks), e.ContentStart, e.ContentEnd);
                    o.Append(closed ? part.Text[e.ContentEnd..e.End] : endTag);
                    edit.Replace(e.Start, e.End, o.ToString());
                    edit.Used.UnionWith(story.Used);
                }
            }
            foreach (var s in now.Values.OrderBy(s => int.TryParse(s.Id.Key, CultureInfo.InvariantCulture, out var n) ? n : int.MaxValue))
            {
                var story = new StoryWriter(part, _strict);
                var o = new StringBuilder(edit.Made(startTag(s)));
                story.Blocks(o, Array(s.Blocks), [], 0, 0);
                edit.Append(o.Append(endTag).ToString());
                edit.Used.UnionWith(story.Used);
            }
            return edit.Any;
        }

        private DocSettings Notes(StoryKind kind, string element, DocSettings settings)
        {
            var made = package.PartByKind(_main, element + "s") is null;
            Edit(element + "s", element + "s+xml", Templates.Notes(element, _strict), (e, _) => Shared(kind, e, s => "<w:" + element + " w:id=\"" + s.Id.Key + "\">", "</w:" + element + ">"));
            if (!made || !copy.Exists(Folder + element + "s.xml")) return settings;
            // the separator lines the new part brings along have to be named in the settings
            var refs = "<w:" + element + " w:id=\"-1\"/><w:" + element + " w:id=\"0\"/>";
            return kind == StoryKind.Footnote ? settings with { FootnotePr = settings.FootnotePr ?? "<w:footnotePr>" + refs + "</w:footnotePr>" }
                : settings with { EndnotePr = settings.EndnotePr ?? "<w:endnotePr>" + refs + "</w:endnotePr>" };
        }

        private void Comments()
        {
            if (doc.Comments.Count == 0 && Was.Comments.Count == 0) return;
            Edit("comments", "comments+xml", Templates.Root("w:comments", _strict), (e, _) => Shared(StoryKind.Comment, e, s =>
            {
                var i = int.TryParse(s.Id.Key, CultureInfo.InvariantCulture, out var id) ? doc.Comments.GetValueOrDefault(id) : null;
                var tag = "<w:comment w:id=\"" + s.Id.Key + "\" w:author=\"" + XmlText.Attr(i?.Author ?? "") + "\"";
                if (i?.Date is { } d) tag += " w:date=\"" + d.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture) + "\"";
                return tag + " w:initials=\"" + XmlText.Attr(i?.Initials ?? "") + "\">";
            }, "</w:comment>"));
            if (!ReferenceEquals(doc.Comments, Was.Comments)) Extended();
            var authors = doc.Comments.Values.Where(c => !Was.Comments.ContainsKey(c.Id) && c.Author.Length > 0).Select(c => c.Author).Distinct().ToList();
            if (authors.Count > 0)
                Edit("people", "people+xml", Templates.Root("w15:people", _strict), (e, _) =>
                {
                    var known = XmlParser.Parse(e.Part.Text).Children.Select(p => p["w15:author"]).ToHashSet();
                    foreach (var a in authors.Where(a => !known.Contains(a)))
                        e.Append(e.Made("<w15:person w15:author=\"" + XmlText.Attr(a) + "\"><w15:presenceInfo w15:providerId=\"None\" w15:userId=\"" + XmlText.Attr(a) + "\"/></w15:person>"));
                }, Ms + "people");
        }

        /// <summary>commentsExtended.xml (answers, resolved) and the two id lists newer versions of Word keep.</summary>
        private void Extended()
        {
            var gone = Was.Comments.Keys.Where(id => !doc.Comments.ContainsKey(id)).Select(id => ParaIdOf(Was, id)).OfType<string>().ToHashSet(StringComparer.OrdinalIgnoreCase);
            var want = doc.Comments.Values.Where(c => ParaIdOf(doc, c.Id) is not null).ToDictionary(c => ParaIdOf(doc, c.Id)!, c => (Parent: c.ReplyTo is { } r ? ParaIdOf(doc, r) : null, c.Resolved),
                StringComparer.OrdinalIgnoreCase);
            if (package.PartByKind(_main, "commentsExtended") is not null || want.Values.Any(w => w.Parent is not null || w.Resolved))
                Edit("commentsExtended", "commentsExtended+xml", Templates.Root("w15:commentsEx", _strict), (e, _) =>
                {
                    foreach (var x in XmlParser.Parse(e.Part.Text).ChildrenNamed("w15:commentEx"))
                    {
                        if (x["w15:paraId"] is not { } id) continue;
                        if (gone.Contains(id)) e.Remove(x);
                        else if (want.Remove(id, out var w) && ((x["w15:paraIdParent"] ?? "") != (w.Parent ?? "") || (x.Bool("w15:done") ?? false) != w.Resolved)) e.Replace(x.Start, x.End,
                            e.Made(Entry(id, w)));
                    }
                    foreach (var (id, w) in want) e.Append(e.Made(Entry(id, w)));
                }, Ms + "commentsExtended");
            if (gone.Count == 0) return;
            var durable = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (package.PartByKind(_main, "commentsIds") is not null)
                Edit("commentsIds", "", "", (e, _) =>
                {
                    foreach (var x in XmlParser.Parse(e.Part.Text).Children)
                        if (x["w16cid:paraId"] is { } id && gone.Contains(id))
                        {
                            if (x["w16cid:durableId"] is { } d) durable.Add(d);
                            e.Remove(x);
                        }
                });
            if (package.PartByKind(_main, "commentsExtensible") is not null)
                Edit("commentsExtensible", "", "", (e, _) =>
                {
                    foreach (var x in XmlParser.Parse(e.Part.Text).Children)
                        if (x["w16cex:durableId"] is { } d && durable.Contains(d)) e.Remove(x);
                });

            static string Entry(string id, (string? Parent, bool Resolved) w) =>
                "<w15:commentEx w15:paraId=\"" + id + "\"" + (w.Parent is null ? "" : " w15:paraIdParent=\"" + w.Parent + "\"") + " w15:done=\"" + (w.Resolved ? "1" : "0") + "\"/>";
        }

        // ───────────── the rest ─────────────

        /// <summary>Lists any paragraph or style refers to.</summary>
        private HashSet<int> UsedLists()
        {
            var used = new HashSet<int>();
            foreach (var s in doc.Styles.All)
                if (s.Para.NumId is { } n) used.Add(n);
            foreach (var s in doc.AllStories()) Walk(Array(s.Blocks));
            return used;

            void Walk(Block[] blocks)
            {
                foreach (var b in blocks)
                    if (b is Paragraph p)
                    {
                        if (p.Props.NumId is { } n) used.Add(n);
                    }
                    else if (b is Table t)
                        foreach (var r in t.Rows)
                            foreach (var c in r.Cells) Walk(c.Blocks);
            }
        }

        /// <summary>
        /// Links (and the pictures, headers… behind them) that no longer appear in the text: those made here and never used in the end,
        /// and those the original text used but the present one does not.
        /// </summary>
        private bool DropUnused()
        {
            var before = copy.Reachable();
            var any = false;
            foreach (var part in doc.Stories.Values.Select(s => s.Part).Concat(Was.Stories.Values.Select(s => s.Part)).Append(_main).Distinct(StringComparer.OrdinalIgnoreCase))
            {
                string? now = null, was = null;
                foreach (var r in copy.RelsOf(part))
                {
                    if (r.Kind is not ("image" or "hyperlink" or "header" or "footer" or "chart" or "chartEx" or "oleObject" or "package" or "video" or "audio" or "media" or "control" or "aFChunk" or "subDocument"
                        or "diagramData" or "diagramLayout" or "diagramQuickStyle" or "diagramColors" or "diagramDrawing" or "customXml" or "ink")) continue;
                    var added = package.IsAddedRel(part, r.Id);
                    if (!added && !_changed.Contains(part)) continue;
                    now ??= copy.Exists(part) ? copy.ReadText(part) : "";
                    if (Names(now, r.Id)) continue;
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
        }

        /// <summary>docProps/core.xml: the time of the change; everything else in it stays.</summary>
        private void Properties(DateTime modified)
        {
            if (package.PartByKind("", "core-properties") is not { } part) return;
            var text = new PartText(package.ReadText(part));
            var edit = new PartEdit(text, false);
            var root = XmlParser.Parse(text.Text);
            var time = modified.ToUniversalTime().ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture);
            if (root.Child("dcterms:modified") is { } m && m.ContentStart < m.ContentEnd) edit.Replace(m.ContentStart, m.ContentEnd, time);
            else
            {
                if (root.Child("dcterms:modified") is { } empty) edit.Remove(empty);
                edit.Append(edit.Made("<dcterms:modified xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\" xsi:type=\"dcterms:W3CDTF\">" + time + "</dcterms:modified>"));
            }
            copy.SetText(part, edit.Finish(_ => null));
        }
    }

    /// <summary>The id commentsExtended.xml knows a comment by: that of its last paragraph.</summary>
    internal static string? ParaIdOf(WordDocument doc, int comment) =>
        doc.Get(StoryId.Comment(comment)) is { } s && s.Blocks.LastOrDefault(b => b is Paragraph) is Paragraph { Attributes: { } a } ? ParaId(a) : null;

    internal static string? ParaId(string attributes)
    {
        var at = attributes.IndexOf("paraId=", StringComparison.Ordinal);
        if (at < 0 || at + 8 >= attributes.Length) return null;
        var end = attributes.IndexOf(attributes[at + 7], at + 8);
        return end < 0 ? null : attributes[(at + 8)..end];
    }
}
