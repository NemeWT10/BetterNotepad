using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Editing;

// Lists: switching on and off, levels, restarting and continuing.
public sealed partial class DocumentEditor
{
    /// <summary>Paragraph properties without the list. Where a style brings the list, it is switched off explicitly.</summary>
    private static ParaProps WithoutList(WordDocument d, ParaProps props, bool keepIndent)
    {
        var was = d.Styles.Resolve(props);
        var p = props with { NumId = null, NumLevel = null, Extra = WithoutRaw(props.Extra, "w:numPr") };
        if (d.Styles.Resolve(p).NumId > 0) p = p with { NumId = 0 };
        p = p with { IndentStart = null, IndentFirst = null, IndentStartChars = null, IndentFirstChars = null };
        if (keepIndent) return (int)Math.Round(was.IndentStart * 20) is var i && (int)Math.Round(d.Styles.Resolve(p).IndentStart * 20) == i ? p : p with { IndentStart = i };
        return d.Styles.Get(p.Style)?.Name.Equals("List Paragraph", StringComparison.OrdinalIgnoreCase) == true ? p with { Style = null } : p;
    }

    internal static WordDocument WithNumbering(WordDocument d, Numbering numbering) => d with { Numbering = numbering, Styles = d.Styles.With([], numbering: numbering) };

    /// <summary>The paragraphs a list command works on: of several, empty ones are left out.</summary>
    private List<RangePart> ListParts()
    {
        var parts = Document.PartsOf(Selection);
        var filled = parts.Where(p => p.Paragraph.Text.Length > 0).ToList();
        return filled.Count > 0 && parts.Count > 1 ? filled : parts;
    }

    private NumberLevel? LevelOf(Paragraph p) => Document.Styles.Resolve(p.Props).List;

    /// <summary>Bullets on or off; a character ("–", "✓") chooses which. Changes numbers to bullets.</summary>
    public void ToggleBullets(string? bullet = null)
    {
        var template = ListTemplates.Bullet(bullet ?? "•");
        if (ListParts().TrueForAll(p => LevelOf(p.Paragraph) is { Format: "bullet" } l && (bullet is null || l.Index > 0 || l.Text == template.Levels[0].Text))) RemoveList();
        else SetList(template);
    }

    /// <summary>Numbers on or off; <paramref name="format"/>: a name from <see cref="ListTemplates.Numbers"/> ("1.", "a)").</summary>
    public void ToggleNumbering(string? format = null)
    {
        var template = ListTemplates.ByName(format ?? "1.") ?? ListTemplates.Numbers[0];
        if (ListParts().TrueForAll(p => LevelOf(p.Paragraph) is { } l && l.Format != "bullet" && (format is null || l.Index > 0 || (l.Format == template.Levels[0].Format
            && l.Text == template.Levels[0].Text)))) RemoveList();
        else SetList(template);
    }

    public void RemoveList() => Apply(EditKind.List, Change(Document, Selection.Story, ListParts(), p => LevelOf(p.Paragraph) is null ? p.Paragraph
        : p.Paragraph.With(props: WithoutList(Document, p.Paragraph.Props, false))), Selection);

    /// <summary>
    /// Makes the selected paragraphs a list. Next to a list of the same looks it goes on there; else a definition the document already
    /// has is used again (numbers then begin anew), so that the file does not fill up with equal ones.
    /// </summary>
    public void SetList(ListTemplate template)
    {
        var parts = ListParts();
        var d = Document;
        var story = Selection.Story;
        var levels = template.Levels;
        if (levels.Any(l => l.ParagraphStyle is not null))
        {
            foreach (var l in levels) d = WithBuiltIn(d, l.ParagraphStyle!, out _);
            var sheet = d.Styles;
            levels = [.. levels.Select(l => l with { ParagraphStyle = sheet.ByName(l.ParagraphStyle!)!.Id })];
        }
        var numId = Neighbor(parts[0], -1) ?? Neighbor(parts[^1], 1);
        if (numId is null) (d, numId) = WithList(d, levels, template.MultiLevel);
        if (levels[0].ParagraphStyle is not null)
        {
            // the list belongs to the heading styles: they get it, not the paragraphs
            var changed = levels.Select(l => d.Styles.Get(l.ParagraphStyle!)!).Select((s, i) => s with { Para = s.Para with { NumId = numId, NumLevel = i == 0 ? null : i }, Raw = null }).ToList();
            d = d with { Styles = d.Styles.With(changed) };
            Apply(EditKind.List, d, Selection);
            return;
        }
        d = WithBuiltIn(d, "List Paragraph", out var listStyle);
        d = Change(d, story, parts, part =>
        {
            var p = part.Paragraph.Props;
            var was = Document.Styles.Resolve(p);
            var style = was.StyleId == Document.Styles.DefaultParagraphStyle ? listStyle : p.Style;
            return part.Paragraph.With(props: p with
            {
                Style = style, NumId = numId, NumLevel = was.List is null ? 0 : was.NumLevel, IndentStart = null, IndentFirst = null, IndentStartChars = null, IndentFirstChars = null,
                    Extra = WithoutRaw(p.Extra, "w:numPr"),
            });
        });
        Apply(EditKind.List, d, Selection);

        int? Neighbor(RangePart part, int step)
        {
            var blocks = Document.ContainerArray(story, part.Path.Container);
            var i = part.Path.Last + step;
            if (i < 0 || i >= blocks.Length || blocks[i] is not Paragraph q) return null;
            var f = Document.Styles.Resolve(q.Props);
            return f.NumId > 0 && Matches(Document.Numbering.DefinitionOf(f.NumId)!, levels) ? f.NumId : null;
        }
    }

    internal static bool Matches(AbstractList a, NumberLevel[] levels) =>
        levels.All(l => a.Levels.FirstOrDefault(x => x.Index == l.Index) is { } x && x.Format == l.Format && x.Text == l.Text && x.Para.IndentStart == l.Para.IndentStart
            && x.Para.IndentFirst == l.Para.IndentFirst
            && x.ParagraphStyle == l.ParagraphStyle);

    /// <summary>A list with these levels: of a matching definition if there is one, else of a new one.</summary>
    private static (WordDocument, int) WithList(WordDocument d, NumberLevel[] levels, bool multiLevel)
    {
        var n = d.Numbering;
        var id = n.Lists.Count == 0 ? 1 : Math.Max(1, n.Lists.Keys.Max() + 1);
        if (n.Definitions.Values.FirstOrDefault(a => Matches(a, levels)) is { } have)
        {
            var existing = n.Lists.Values.Where(l => l.AbstractId == have.Id && l.LevelOverrides.Count == 0).OrderBy(l => l.Id).FirstOrDefault();
            if (existing is not null && (levels[0].Format == "bullet" || !IsUsed(d, existing.AbstractId))) return (d, existing.Id);
            return (WithNumbering(d, n.With([], [new ListInstance(id, have.Id, levels[0].Format == "bullet" ? new Dictionary<int, int>() : new Dictionary<int, int> { [0] = levels[0].Start },
                new Dictionary<int, NumberLevel>(), null)])), id);
        }
        var definition = new AbstractList(n.Definitions.Count == 0 ? 0 : n.Definitions.Keys.Max() + 1, levels, multiLevel ? "multilevel" : "hybridMultilevel", null, null, null);
        return (WithNumbering(d, n.With([definition], [new ListInstance(id, definition.Id, new Dictionary<int, int>(), new Dictionary<int, NumberLevel>(), null)])), id);
    }

    private static bool IsUsed(WordDocument d, int definition) =>
        d.AllStories().Any(s => BlockTree.Paragraphs(s.Blocks, BlockPath.Root).Any(x => d.Styles.Resolve(x.Paragraph.Props) is { NumId: > 0 } f
            && d.Numbering.Lists[f.NumId].AbstractId == definition));

    /// <summary>
    /// Moves list items a level down (+1) or up (−1); numbered headings become the heading of that level. Paragraphs without a list
    /// stay as they are.
    /// </summary>
    public void ChangeListLevel(int by)
    {
        var d = Change(Document, Selection.Story, Document.PartsOf(Selection), part =>
        {
            var p = part.Paragraph;
            var f = Document.Styles.Resolve(p.Props);
            if (f.NumId == 0) return p;
            var level = Math.Clamp(f.NumLevel + by, 0, 8);
            if (level == f.NumLevel || Document.Numbering.Level(f.NumId, level) is not { } to) return p;
            if (to.ParagraphStyle is { } style && Document.Styles.Get(style) is not null && f.List!.ParagraphStyle == f.StyleId)
                return p.With(props: p.Props with { Style = style, NumId = null, NumLevel = null });
            return p.With(props: p.Props with { NumId = f.NumId, NumLevel = level, IndentStart = null, IndentFirst = null, IndentStartChars = null, IndentFirstChars = null,
                Extra = WithoutRaw(p.Props.Extra, "w:numPr") });
        });
        Apply(EditKind.List, d, Selection);
    }

    /// <summary>The numbering begins again at the caret's paragraph, for it and all that follow in the same list: at 1, or at a number of choice.</summary>
    public void RestartNumbering(int start = 1)
    {
        var at = Selection.Start;
        var f = Document.Styles.Resolve(Document.ParagraphAt(at).Props);
        if (f.List is null || f.List.Format == "bullet") return;
        var n = Document.Numbering;
        var id = n.Lists.Keys.Max() + 1;
        var old = n.Lists[f.NumId];
        var d = WithNumbering(Document, n.With([], [new ListInstance(id, old.AbstractId, new Dictionary<int, int> { [f.NumLevel] = start }, old.LevelOverrides, null)]));
        Apply(EditKind.List, Renumbered(d, at, f.NumId, id), Selection);
    }

    /// <summary>The list at the caret goes on counting from the one before it with the same kind of numbers.</summary>
    public void ContinueNumbering()
    {
        if (ListBefore() is { } before) Apply(EditKind.List, Renumbered(Document, Selection.Start, Document.Styles.Resolve(Document.ParagraphAt(Selection.Start).Props).NumId, before), Selection);
    }

    /// <summary>Is there an earlier list the one at the caret could go on from?</summary>
    public bool CanContinueNumbering => ListBefore() is not null;

    private int? ListBefore()
    {
        var at = Selection.Start;
        var f = Document.Styles.Resolve(Document.ParagraphAt(at).Props);
        if (f.List is null || f.List.Format == "bullet") return null;
        int? before = null;
        foreach (var (path, p) in Document.Paragraphs(at.Story))
        {
            if (path.CompareTo(at.Path) >= 0) break;
            var g = Document.Styles.Resolve(p.Props);
            if (g.NumId > 0 && g.NumId != f.NumId && Document.Numbering.Level(g.NumId, f.NumLevel) is { } l && l.Format == f.List.Format && l.Text == f.List.Text) before = g.NumId;
        }
        return before;
    }

    /// <summary>This paragraph and the following ones of a list moved to another list.</summary>
    private static WordDocument Renumbered(WordDocument d, DocPosition from, int oldId, int newId)
    {
        var parts = d.Paragraphs(from.Story).Where(x => x.Path.CompareTo(from.Path) >= 0 && d.Styles.Resolve(x.Paragraph.Props).NumId == oldId)
            .Select(x => new RangePart(x.Path, x.Paragraph, 0, x.Paragraph.Text.Length, true)).ToList();
        return Change(d, from.Story, parts, part =>
        {
            var f = d.Styles.Resolve(part.Paragraph.Props);
            return part.Paragraph.With(props: part.Paragraph.Props with { NumId = newId, NumLevel = f.NumLevel, Extra = WithoutRaw(part.Paragraph.Props.Extra, "w:numPr") });
        });
    }

    /// <summary>
    /// Makes a list of a paragraph that begins like one ("1. ", "- ", "* ", "a) "): call it after a typed space. A step of its own, so
    /// one undo gives back what was typed.
    /// </summary>
    public bool AutoList()
    {
        if (!Selection.IsEmpty || Caret.Offset is < 2 or > 4) return false;
        var p = Document.ParagraphAt(Caret);
        if (p.Text[Caret.Offset - 1] != ' ' || LevelOf(p) is not null || p.Objects.Length > 0) return false;
        var template = p.Text[..(Caret.Offset - 1)] switch
        {
            "*" or "•" => ListTemplates.Bullet("•"), "-" or "–" => ListTemplates.Bullet("–"), ">" => ListTemplates.Bullet("➢"),
            "1." => ListTemplates.ByName("1."), "1)" => ListTemplates.ByName("1)"), "a)" => ListTemplates.ByName("a)"), "a." => ListTemplates.ByName("a."), "I." => ListTemplates.ByName("I."),
                "A." => ListTemplates.ByName("A."),
            _ => null,
        };
        if (template is null) return false;
        Group(EditKind.List, () =>
        {
            Delete(new DocRange(Caret.At(0), Caret));
            SetList(template);
        });
        return true;
    }
}
