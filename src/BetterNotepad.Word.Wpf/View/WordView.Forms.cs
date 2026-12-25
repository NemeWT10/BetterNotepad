using System.Globalization;
using System.Text.RegularExpressions;
using BetterNotepad.Office.Equations;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Equations;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.Layout;
using BetterNotepad.Word.Writing;

namespace BetterNotepad.Word.Wpf.View;

// The small forms behind "…" commands. Each is a few fields as data; what they change is one step.
public sealed partial class WordView
{
    private static readonly string[] DateFormats = ["d MMMM yyyy", "dd.MM.yyyy", "yyyy-MM-dd", "dddd, d MMMM yyyy", "MMMM yyyy", "d MMM yyyy", "HH:mm", "dd.MM.yyyy HH:mm"];

    private void Form(string title, Action<IReadOnlyDictionary<string, object>> done, params FormField[] fields) => OpenForm(new FormSpec(Labels[title], fields, Labels["ok"], v => Edit(() => done(v))));

    private FormNumber Cm(string key, string label, double points, double min = 0, double max = 55) => new(key, Labels[label], points, RibbonUnit.Centimeters, min, max);

    private FormNumber Pt(string key, string label, double value, double min = 0, double max = 1584) => new(key, Labels[label], value, RibbonUnit.Points, min, max);

    private FormNumber Number(string key, string label, double value, double min, double max) => new(key, Labels[label], value, RibbonUnit.None, min, max);

    private FormChoice Choice(string key, string label, string[] texts, int value) => new(key, Labels[label], [.. texts.Select(t => Labels[t])], Math.Max(0, value));

    // ───────────── font, paragraph, styles ─────────────

    private void OpenFontForm()
    {
        var f = Format;
        var spacing = Document.Styles.Resolve(Editor.TypingFormat(Editor.Caret), f.ParagraphStyle);
        Form("font.title", v =>
        {
            var name = ((string)v["font"]).Trim();
            Editor.Format(new TextFormat
            {
                Font = name.Length > 0 && name != f.Font ? name : null, Size = (double)v["size"] is var s && s != f.Size ? s : null, Bold = Changed("bold", f.Bold), Italic = Changed("italic", f.Italic), Strike = Changed("strike", f.Strike),
                SmallCaps = Changed("small", f.SmallCaps), Caps = Changed("caps", f.Caps), Hidden = Changed("hidden", f.Hidden), Spacing = (double)v["spacing"] is var x && x != spacing.Spacing ? x : null,
            });

            bool? Changed(string key, bool? was) => (bool)v[key] != (was == true) ? (bool)v[key] : null;
        }, new FormText("font", Labels["font.name"], f.Font ?? ""), Pt("size", "font.size", f.Size ?? 11, 1, 1638), new FormCheck("bold", Labels["font.bold"], f.Bold == true), new FormCheck("italic", Labels["font.italic"], f.Italic == true),
            new FormCheck("strike", Labels["font.strike"], f.Strike == true), new FormCheck("small", Labels["font.small"], f.SmallCaps == true), new FormCheck("caps", Labels["font.caps"], f.Caps == true), new FormCheck("hidden", Labels["font.hidden"], f.Hidden == true),
            Pt("spacing", "font.spacing", spacing.Spacing, -100, 100));
    }

    private void OpenParagraphForm()
    {
        var p = Format.Paragraph;
        ParaAlign[] aligns = [ParaAlign.Left, ParaAlign.Center, ParaAlign.Right, ParaAlign.Justify];
        var multiple = p.LineRule == LineRule.Auto;
        Form("paragraph.title", v => Editor.FormatParagraphs(x => x with
        {
            Align = aligns[(int)v["align"]], IndentStart = Twips((double)v["left"]), IndentEnd = Twips((double)v["right"]), IndentFirst = Twips((double)v["first"]), IndentStartChars = null, IndentEndChars = null, IndentFirstChars = null,
            SpaceBefore = Twips((double)v["before"]), SpaceAfter = Twips((double)v["after"]), SpaceBeforeLines = null, SpaceAfterLines = null, SpaceBeforeAuto = null, SpaceAfterAuto = null,
            Line = (int)v["rule"] == 0 ? (int)Math.Round((double)v["line"] * 240) : Twips((double)v["line"]), LineRule = (int)v["rule"] switch { 0 => LineRule.Auto, 1 => LineRule.AtLeast, _ => LineRule.Exact },
            KeepNext = Flag(v, "next", p.KeepNext, x.KeepNext), KeepLines = Flag(v, "lines", p.KeepLines, x.KeepLines), PageBreakBefore = Flag(v, "page", p.PageBreakBefore, x.PageBreakBefore), WidowControl = Flag(v, "widow", p.WidowControl, x.WidowControl),
            SuppressHyphens = Flag(v, "hyphens", p.Props.SuppressHyphens == true, x.SuppressHyphens),
        }), Choice("align", "paragraph.align", ["align.left", "align.center", "align.right", "align.justify"], Array.IndexOf(aligns, p.Align)),
            Cm("left", "paragraph.left", p.IndentStart, -10), Cm("right", "paragraph.right", p.IndentEnd, -10), Cm("first", "paragraph.first", p.IndentFirst, -20), Pt("before", "paragraph.before", p.SpaceBefore), Pt("after", "paragraph.after", p.SpaceAfter),
            Choice("rule", "paragraph.rule", ["rule.multiple", "rule.least", "rule.exact"], multiple ? 0 : p.LineRule == LineRule.AtLeast ? 1 : 2), Number("line", "paragraph.line", Math.Round(p.Line, 2), 0.1, 1584),
            new FormCheck("next", Labels["paragraph.next"], p.KeepNext), new FormCheck("lines", Labels["paragraph.lines"], p.KeepLines), new FormCheck("page", Labels["paragraph.page"], p.PageBreakBefore), new FormCheck("widow", Labels["paragraph.widow"], p.WidowControl), new FormCheck("hyphens", Labels["paragraph.hyphens"], p.Props.SuppressHyphens == true));
    }

    /// <summary>A check box that was not touched leaves the property to the style.</summary>
    private static bool? Flag(IReadOnlyDictionary<string, object> v, string key, bool was, bool? own) => (bool)v[key] == was ? own : (bool)v[key];

    private string StyleIdOf(string choice) => Document.Styles.Get(choice) is not null ? choice : Editor.EnsureStyle(choice);

    private IReadOnlyList<RibbonChoice> StyleChoices()
    {
        var sheet = Document.Styles;
        string[] usual = ["Normal", "No Spacing", "heading 1", "heading 2", "heading 3", "Title", "Subtitle", "Quote", "Intense Quote", "Strong", "Emphasis", "List Paragraph", "caption"];
        var list = new List<RibbonChoice>();
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        // a document of another program may bring hardly any styles: the most common ones are offered all the same and added when chosen
        if (!usual[2..5].Any(name => sheet.ByName(name) is not null))
            foreach (var name in usual[..7]) sheet = BuiltInStyles.Ensure(sheet, name, out _);
        // the user's own styles come first after the usual ones, as Word orders its gallery by priority
        foreach (var name in usual)
            if ((sheet.ByName(name) ?? sheet.ByName(name, StyleKind.Character)) is { } s) Add(s);
        foreach (var s in sheet.All.Where(static s => s.Kind is StyleKind.Paragraph or StyleKind.Character && !s.Hidden && !s.SemiHidden && (s.Quick || s.Custom)).OrderBy(static s => s.Priority).ThenBy(static s => s.Name, StringComparer.CurrentCultureIgnoreCase)) Add(s);
        return list;

        void Add(Style s)
        {
            if (!seen.Add(s.Name) || s.Name == "Default Paragraph Font") return;
            var f = s.Kind == StyleKind.Character ? sheet.Resolve(new RunProps { Style = s.Id }, sheet.DefaultParagraphStyle) : sheet.Resolve(RunProps.Empty, s.Id);
            list.Add(new RibbonChoice(Document.Styles.Get(s.Id) is { } own && own.Name == s.Name ? s.Id : s.Name, StyleName(s.Name), new TextLook(f.Ascii, f.Size, f.Bold, f.Italic, f.Underline is not (null or "none"), f.Color) { Caps = f.Caps }));
        }
    }

    /// <summary>Built-in names in the language of the program; own names as they are.</summary>
    private string StyleName(string name)
    {
        if (name.StartsWith("heading ", StringComparison.OrdinalIgnoreCase)) return Labels.Format("style.heading", name[8..]);
        if (name.StartsWith("toc ", StringComparison.OrdinalIgnoreCase)) return Labels.Format("style.toc", name[4..]);
        var key = "style." + name.ToLowerInvariant().Replace(" ", "", StringComparison.Ordinal);
        return Labels[key] is var text && text != key ? text : name;
    }

    private void OpenStylesMenu() => OpenPopupAt(new RibbonPopup(new ChoicesPart("word.style", 1, 230, 34), new EntriesPart(RibbonEntry.Line, new RibbonEntry("word.style.new") { Icon = "plus" })), new System.Windows.Point(Math.Max(0, _surface.ActualWidth - 260), 8));

    private void OpenNewStyleForm() => OpenForm(new FormSpec(Labels["newstyle.title"], [new FormText("name", Labels["newstyle.name"]), new FormNote(Labels["newstyle.note"])], Labels["ok"], v => Edit(() => Editor.Group(EditKind.Style, () =>
    {
        var s = Editor.StyleFromSelection(((string)v["name"]).Trim());
        if (Document.Styles.Get(s.Id) is null) Editor.SetStyle(s);
        Editor.ApplyStyle(s.Id);
    })))
    {
        Check = v => ((string)v["name"]).Trim() is not { Length: > 0 } n ? Labels["error.empty"] : Document.Styles.ByName(n) is not null ? Labels["newstyle.taken"] : null,
    });

    // ───────────── lists, borders ─────────────

    private static string BulletOf(string id) => id switch { "circle" => "o", "square" => "▪", "dash" => "–", "arrow" => "➢", "check" => "✓", "diamond" => "❖", "star" => "★", "triangle" => "▶", _ => "•" };

    private static string NumberOf(string id) => id switch { "decimal.paren" => "1)", "roman.upper" => "I.", "letter.upper" => "A.", "letter.paren" => "a)", "letter.dot" => "a.", "roman.lower" => "i.", _ => "1." };

    private void SetMultilevel(string v)
    {
        if (v == "none")
        {
            Editor.RemoveList();
            return;
        }
        var all = ListTemplates.MultiLevel;
        Editor.SetList(all[Math.Min(all.Count - 1, v switch { "paren" => 0, "decimal" => 1, "bullets" => 2, _ => 3 })]);
    }

    private void OpenListForm()
    {
        var l = Format.List;
        var bullet = l is { Format: "bullet" };
        string[] formats = ["decimal", "lowerLetter", "upperLetter", "lowerRoman", "upperRoman"];
        Form("list.title", v =>
        {
            var at = l?.Index ?? 0;
            var mark = ((string)v["mark"]).Trim();
            if ((int)v["kind"] == 0)
            {
                Editor.SetList(ListTemplates.Bullet(mark.Length == 0 || mark.Contains('%') ? "•" : mark));
                return;
            }
            var format = formats[(int)v["kind"] - 1];
            var pattern = mark.Contains('%') ? mark : "%1" + (mark is ")" or "." or "-" ? mark : ".");
            var levels = (ListTemplates.ByName("1.") ?? ListTemplates.Numbers[0]).Levels.ToArray();
            levels[at] = levels[at] with { Format = format, Text = pattern.Replace("%1", "%" + (at + 1), StringComparison.Ordinal), Start = (int)(double)v["start"], Raw = null };
            Editor.SetList(new ListTemplate(pattern, levels));
        }, Choice("kind", "list.kind", ["list.bullet", "list.decimal", "list.lower", "list.upper", "list.roman", "list.bigroman"], bullet || l is null ? 0 : Array.IndexOf(formats, l.Format) + 1),
            new FormText("mark", Labels["list.mark"], l is null ? "•" : bullet ? "•" : Regex.Replace(l.Text, "%\\d", "%1")), Number("start", "list.start", l?.Start ?? 1, 0, 9999), new FormNote(Labels["list.note"]));
    }

    private static BorderSides SidesOf(string v) => v switch
    {
        "bottom" => BorderSides.Bottom, "top" => BorderSides.Top, "left" => BorderSides.Left, "right" => BorderSides.Right, "outside" => BorderSides.Outside, "inside" => BorderSides.Inside, "insideh" => BorderSides.InsideH, "insidev" => BorderSides.InsideV,
        "diagdown" => BorderSides.DiagonalDown, "diagup" => BorderSides.DiagonalUp, _ => BorderSides.All,
    };

    private void OpenBorderForm(bool table)
    {
        string[] styles = ["single", "dotted", "dashed", "double", "thick", "wave"], sides = table ? ["all", "outside", "inside", "bottom", "top", "none"] : ["outside", "bottom", "top", "left", "right", "none"];
        double[] widths = [0.25, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6];
        Form("border.title", v =>
        {
            _borderLine = _borderLine with { Style = styles[(int)v["style"]], Size = (int)Math.Round((double)v["width"] * 8) };
            var side = sides[(int)v["sides"]];
            if (table) Editor.SetCellBorders(SidesOf(side), side == "none" ? null : _borderLine);
            else Editor.SetParagraphBorders(SidesOf(side), side == "none" ? null : _borderLine);
        }, Choice("sides", "border.sides", [.. sides.Select(static s => "border." + s)], 0), Choice("style", "border.style", [.. styles.Select(static s => "line." + s)], Array.IndexOf(styles, _borderLine.Style)), Pt("width", "border.width", _borderLine.Size / 8.0, widths[0], widths[^1]));
    }

    /// <summary>A line across the page: the lower border of an empty paragraph, as typing "---" makes in Word.</summary>
    private void InsertRule() => Editor.Group(EditKind.ParagraphFormat, () =>
    {
        if (Document.ParagraphAt(Editor.Caret).Text.Length > 0) Editor.InsertParagraph();
        Editor.SetParagraphBorders(BorderSides.Bottom, _borderLine);
        Editor.InsertParagraph();
        Editor.SetParagraphBorders(BorderSides.All, null);
    });

    // ───────────── go to, count ─────────────

    private void OpenGoToForm() => OpenForm(new FormSpec(Labels["goto.title"], [Number("page", "goto.page", CurrentPage + 1, 1, Math.Max(1, _host.Pages.Count)), new FormNote(Labels.Format("goto.note", _host.Pages.Count))], Labels["goto.go"], v =>
    {
        var page = (int)(double)v["page"] - 1;
        if (Layout is not { } l || page < 0 || page >= l.Pages.Count) return;
        ScrollToPage(page);
        var hit = l.HitTest(page, l.Pages[page].Body.TopLeft);
        if (hit.Kind != HitKind.None) Select(new DocRange(hit.Position));
        FocusDocument();
    }));

    private void OpenCountForm()
    {
        var (words, characters, all, paragraphs) = Count(Document);
        string Line(string key, int n) => Labels[key] + "  " + n.ToString("N0", Labels.Culture);
        var fields = new List<FormField> { new FormNote(Line("count.pages", _host.Pages.Count)), new FormNote(Line("count.words", words)), new FormNote(Line("count.characters", characters)), new FormNote(Line("count.all", all)), new FormNote(Line("count.paragraphs", paragraphs)) };
        if (Status.SelectedWords > 0) fields.Add(new FormNote(Line("count.selected", Status.SelectedWords)));
        OpenForm(new FormSpec(Labels["count.title"], fields, Labels["close"], static _ => { }));
    }

    // ───────────── links, bookmarks, references ─────────────

    private void OpenLinkForm()
    {
        var s = Editor.Selection;
        var link = Document.IsValid(s.Start) ? Editor.LinkAt(s.Start) : null;
        var text = link?.Text ?? (s.Start.Path == s.End.Path ? Document.ParagraphAt(s.Start).Text[s.Start.Offset..s.End.Offset] : "");
        // an address on the clipboard is most likely the one wanted
        var address = link is null ? _services.GetClipboard() is { } d && d.GetData(System.Windows.DataFormats.UnicodeText) is string { Length: < 2000 } t && Uri.TryCreate(t.Trim(), UriKind.Absolute, out var u) && u.Scheme is "http" or "https" ? t.Trim() : "" : link.Address ?? (link.Bookmark is { } b ? "#" + b : "");
        var several = s.Start.Path != s.End.Path;
        var fields = new List<FormField> { new FormText("address", Labels["link.address"], address) };
        if (!several) fields.Insert(0, new FormText("text", Labels["link.text"], text.Replace('\uFFFC', ' ')));
        fields.Add(new FormNote(Labels["link.note"]));
        OpenForm(new FormSpec(Labels[link is null ? "link.title" : "link.edit"], fields, Labels["ok"], v =>
        {
            var to = ((string)v["address"]).Trim();
            var shown = several ? null : ((string)v["text"]).Trim();
            if (shown?.Length == 0 || shown == text.Trim()) shown = s.IsEmpty && link is null ? null : text;
            string? mark = null;
            if (to.StartsWith('#')) (to, mark) = ("", to[1..]);
            else if (Document.IsValid(s.Start) && Editor.Bookmarks().FirstOrDefault(x => x.Name.Equals(to, StringComparison.OrdinalIgnoreCase)) is { } known) (to, mark) = ("", known.Name);
            else to = WithScheme(to);
            Edit(() => Editor.SetLink(to.Length == 0 ? null : to, mark, several ? null : shown));
            FocusDocument();
        })
        {
            Check = v => ((string)v["address"]).Trim().Length == 0 ? Labels["error.empty"] : null,
            Other = link is null ? null : (Labels["link.remove"], () => Edit(Editor.RemoveLink)),
        });
    }

    /// <summary>"example.com" → "https://example.com", "me@example.com" → "mailto:me@example.com".</summary>
    internal static string WithScheme(string s) => s.Length == 0 || Regex.IsMatch(s, "^[A-Za-z][A-Za-z0-9+.-]*:") ? s : s.Contains('@') && !s.Contains('/') ? "mailto:" + s : "https://" + s;

    private void OpenBookmarkForm()
    {
        var marks = Editor.Bookmarks();
        var fields = new List<FormField> { new FormText("name", Labels["bookmark.name"]) };
        if (marks.Count > 0) fields.Add(new FormChoice("go", Labels["bookmark.existing"], [Labels["bookmark.new"], .. marks.Select(static m => m.Name)], 0));
        OpenForm(new FormSpec(Labels["bookmark.title"], fields, Labels["ok"], v =>
        {
            if (v.TryGetValue("go", out var i) && (int)i > 0)
            {
                GoTo(marks[(int)i - 1].Start);
                return;
            }
            Edit(() => Editor.AddBookmark(((string)v["name"]).Trim()));
        })
        {
            Check = v => v.TryGetValue("go", out var i) && (int)i > 0 || DocumentEditor.IsBookmarkName(((string)v["name"]).Trim()) ? null : Labels["bookmark.bad"],
        });
    }

    private void OpenReferenceForm()
    {
        var all = new[] { ReferenceKind.Caption, ReferenceKind.Heading, ReferenceKind.NumberedItem, ReferenceKind.Footnote, ReferenceKind.Bookmark }.SelectMany(k => Editor.ReferenceTargets(k)).Take(400).ToList();
        if (all.Count == 0)
        {
            _services.Notify(Labels["reference.none"], false);
            return;
        }
        ReferenceShow[] shows = [ReferenceShow.LabelAndNumber, ReferenceShow.Text, ReferenceShow.Number, ReferenceShow.Page, ReferenceShow.AboveBelow];
        Form("reference.title", v =>
        {
            var target = all[(int)v["target"]];
            var show = shows[(int)v["show"]];
            // only captions have a label in front of their number
            if (show == ReferenceShow.LabelAndNumber && target.Kind != ReferenceKind.Caption) show = target.Kind is ReferenceKind.Footnote or ReferenceKind.NumberedItem ? ReferenceShow.Number : ReferenceShow.Text;
            Editor.InsertReference(target, show, true, PageTextOf);
        }, new FormChoice("target", Labels["reference.target"], [.. all.Select(static t => t.Text.Length > 60 ? t.Text[..59] + "…" : t.Text)], 0), Choice("show", "reference.show", ["reference.label", "reference.text", "reference.number", "reference.page", "reference.above"], 0));
    }

    // ───────────── contents, fields ─────────────

    /// <summary>The page number shown at a place, for contents and references.</summary>
    private string? PageTextOf(DocPosition at) => Layout is { } l && l.PageOf(at) is >= 0 and var p ? l.Pages[p].NumberText : null;

    private void InsertContents(bool dots) => InsertContents(new ContentsOptions { Title = Labels["toc.title"], Leader = dots ? "dot" : null });

    /// <summary>Page numbers come from the layout; the table itself moves pages, so they are looked up again when it stands.</summary>
    private async void InsertContents(ContentsOptions options)
    {
        Editor.InsertContents(options, PageTextOf);
        try
        {
            await _host.WhenComplete();
        }
        catch (Exception ex) when (ex is not OutOfMemoryException)
        {
            return;
        }
        if (_disposed || Editor.UndoKind != EditKind.Contents) return;
        await RefreshFieldsAsync();
    }

    private void OpenContentsForm() => Form("toc.form", v => InsertContents(new ContentsOptions
    {
        Title = ((string)v["title"]).Trim() is { Length: > 0 } t ? t : null, ToLevel = (int)(double)v["levels"], PageNumbers = (bool)v["numbers"], Links = (bool)v["links"], Leader = (int)v["leader"] switch { 0 => "dot", 1 => "hyphen", 2 => "underscore", _ => null },
    }), new FormText("title", Labels["toc.heading"], Labels["toc.title"]), Number("levels", "toc.levels", 3, 1, 9), Choice("leader", "toc.leader", ["leader.dot", "leader.hyphen", "leader.line", "leader.none"], 0), new FormCheck("numbers", Labels["toc.numbers"], true), new FormCheck("links", Labels["toc.links"], true));

    private void InsertFigureList()
    {
        var label = Editor.CaptionLabels().FirstOrDefault() ?? Labels["caption.figure"];
        InsertContents(new ContentsOptions { CaptionLabel = label });
    }

    private void RemoveContents()
    {
        var blocks = Document.Body.Blocks;
        for (var i = 0; i < blocks.Length; i++)
        {
            if (blocks[i] is not Paragraph p || p.Marks.FirstOrDefault(static m => m.Mark.FieldType == "TOC").Mark is not { } start) continue;
            var end = i;
            while (end < blocks.Length && !(blocks[end] is Paragraph q && q.Marks.Any(m => m.Mark.Kind == MarkKind.FieldEnd && m.Mark.Id == start.Id))) end++;
            if (end == blocks.Length) return;
            // the title above belongs to it
            var first = i > 0 && blocks[i - 1] is Paragraph t && Document.Styles.Get(t.Props.Style)?.Name == "TOC Heading" ? i - 1 : i;
            var last = new DocPosition(StoryId.Body, BlockPath.Of(end), ((Paragraph)blocks[end]).Text.Length);
            var next = CaretNext(end);
            Editor.Delete(new DocRange(new DocPosition(StoryId.Body, BlockPath.Of(first), 0), next ?? last), EditKind.Contents);
            return;
        }

        DocPosition? CaretNext(int block)
        {
            for (var k = block + 1; k < blocks.Length; k++)
                if (blocks[k] is Paragraph) return new DocPosition(StoryId.Body, BlockPath.Of(k), 0);
                else if (blocks[k] is Table) return null;
            return null;
        }
    }

    private void SetHeadingLevel(string v)
    {
        if (v == "0")
        {
            if (Document.Styles.DefaultParagraphStyle is { } plain) Editor.ApplyStyle(plain);
        }
        else Editor.ApplyStyle(Editor.EnsureStyle("heading " + v));
    }

    /// <summary>F9: also in an unedited document; pages that move by it are looked up once more.</summary>
    private async void UpdateFields()
    {
        if (!Editor.UpdateFields(PageTextOf, _host.Pages.Count, always: true).Changed) return;
        try
        {
            await RefreshFieldsAsync();
        }
        catch (Exception ex) when (ex is not OutOfMemoryException)
        {
            // the pages could not be laid out: that is told elsewhere
        }
    }

    // ───────────── notes, numbers ─────────────

    private void ShowNotes()
    {
        if (Layout is not { } l) return;
        for (var i = CurrentPage; i < l.Pages.Count; i++)
            foreach (var p in l.Pages[i].Paragraphs)
                if (p.Story.Kind is StoryKind.Footnote or StoryKind.Endnote)
                {
                    GoTo(p.At(0));
                    return;
                }
    }

    private static readonly string[] NumberFormats = ["decimal", "lowerLetter", "upperLetter", "lowerRoman", "upperRoman", "chicago"];
    private static readonly string[] NumberSamples = ["1, 2, 3", "a, b, c", "A, B, C", "i, ii, iii", "I, II, III", "*, †, ‡"];

    private void OpenNoteForm()
    {
        var raw = Document.Settings.FootnotePr ?? "";
        var now = Regex.Match(raw, "numFmt[^>]*val=\"(\\w+)\"") is { Success: true } m ? Math.Max(0, Array.IndexOf(NumberFormats, m.Groups[1].Value)) : 0;
        Form("notes.title", v => Editor.ChangeSettings(s => s with { FootnotePr = Notes("w:footnotePr", s.FootnotePr, NumberFormats[(int)v["foot"]]), EndnotePr = Notes("w:endnotePr", s.EndnotePr, NumberFormats[(int)v["end"]]) }),
            new FormChoice("foot", Labels["notes.foot"], NumberSamples, now), new FormChoice("end", Labels["notes.end"], NumberSamples, 3));

        static string Notes(string element, string? raw, string format)
        {
            var fmt = "<w:numFmt w:val=\"" + format + "\"/>";
            if (raw is null) return "<" + element + ">" + fmt + "</" + element + ">";
            if (raw.Contains("<w:numFmt", StringComparison.Ordinal)) return Regex.Replace(raw, "<w:numFmt[^>]*/>", fmt);
            // behind the position, in front of everything else
            var at = Regex.Match(raw, "<w:pos[^>]*/>") is { Success: true } p ? p.Index + p.Length : raw.IndexOf('>') + 1;
            return raw.EndsWith("/>", StringComparison.Ordinal) && at >= raw.Length ? "<" + element + ">" + fmt + "</" + element + ">" : raw.Insert(at, fmt);
        }
    }

    private void OpenNumberForm()
    {
        var s = Section;
        Form("number.title", v => Editor.ChangeSection(x => x with { PageNumberFormat = NumberFormats[(int)v["format"]] is "decimal" ? null : NumberFormats[(int)v["format"]], PageNumberStart = (bool)v["own"] ? (int)(double)v["start"] : null, Raw = null }),
            new FormChoice("format", Labels["number.format"], NumberSamples[..5], Math.Max(0, Array.IndexOf(NumberFormats, s.PageNumberFormat ?? "decimal"))), new FormCheck("own", Labels["number.own"], s.PageNumberStart is not null), Number("start", "number.start", s.PageNumberStart ?? 1, 0, 9999));
    }

    private void OpenTableForm() => Form("table.title", v =>
    {
        Editor.InsertTable((int)(double)v["rows"], (int)(double)v["columns"]);
        if ((bool)v["header"]) Editor.SetHeaderRow(true);
    }, Number("columns", "table.columns", 3, 1, 63), Number("rows", "table.rows", 3, 1, 1000), new FormCheck("header", Labels["table.header"], false));

    /// <summary>Every selected line becomes a row; tabs, semicolons or commas divide its cells.</summary>
    private void TableFromText()
    {
        var parts = Document.PartsOf(Editor.Selection);
        if (parts.Count == 0 || InTable) return;
        var lines = parts.ConvertAll(static p => p.Paragraph.Text[p.From..p.To]);
        var by = new[] { '\t', ';', '|', ',' }.FirstOrDefault(c => lines.Count(l => l.Contains(c)) > lines.Count / 2, '\t');
        var rows = lines.ConvertAll(l => l.Split(by));
        var columns = Math.Clamp(rows.Max(static r => r.Length), 1, 63);
        Editor.Group(EditKind.Table, () =>
        {
            Editor.DeleteSelection();
            Editor.InsertTable(rows.Count, columns);
            var table = Editor.Caret.Path.Table;
            for (var r = 0; r < rows.Count; r++)
                for (var c = 0; c < Math.Min(columns, rows[r].Length); c++)
                {
                    var text = rows[r][c].Trim().Trim('\uFFFC');
                    if (text.Length == 0) continue;
                    Editor.Select(Document.FirstIn(Editor.Caret.Story, table.CellOf(r, c)));
                    Editor.InsertPlainText(text.Replace('\n', ' '), EditKind.Table);
                }
            Editor.Select(Document.FirstIn(Editor.Caret.Story, table.CellOf(0, 0)));
        });
    }

    private ChoiceLook EquationPicture(string linear) => new PieceLook((_services.Math as MathFactory ?? new MathFactory()).Create(new MathEquation(LinearParser.Parse(linear)), 13, Skin.ColorOf(Skin.Of(this).Text), true, double.PositiveInfinity));
}
