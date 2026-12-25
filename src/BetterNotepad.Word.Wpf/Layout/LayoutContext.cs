using System.Collections.Concurrent;
using System.Runtime.CompilerServices;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Office.Xml;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Wpf.Layout;

/// <summary>Everything one layout pass needs to know besides the text: the document, its drawings, numbers computed beforehand.</summary>
internal sealed class LayoutContext
{
    public required WordDocument Document { get; init; }
    public required OfficePackage? Package { get; init; }
    public required IDrawingFactory Drawings { get; init; }
    public required IMathFactory Math { get; init; }
    /// <summary>Labels of the list paragraphs.</summary>
    public required ListLabels Labels { get; init; }
    public required NoteNumbers Notes { get; init; }
    /// <summary>Shapes kept from the pass before.</summary>
    public required ShapeCache Cache { get; init; }

    public StyleSheet Styles => Document.Styles;
    public DocSettings Settings => Document.Settings;
    /// <summary>Null = the document does not divide words.</summary>
    public HyphenRules? Hyphens { get; init; }
    public double DefaultTab => Settings.DefaultTab / 20.0;
    /// <summary>Rules of Word 2013 and later.</summary>
    public bool Modern => Settings.Compatibility >= 15;

    /// <summary>Changing what these fields show changes only the paragraphs that hold them.</summary>
    public PageFacts Page = new("1", 1, 1, 1);

    /// <summary>Set when a value depending on the number of pages was used: that page is made again once the number is known.</summary>
    public bool UsedTotals;

    /// <summary>The story being laid out: relationship ids in it belong to its part.</summary>
    public Story Story = null!;

    /// <summary>Text boxes whose text goes on in others.</summary>
    public LinkedBoxes Links => _links ??= new LinkedBoxes(Document);
    private LinkedBoxes? _links;

    /// <summary>How deep text boxes are nested: a guard against files that contain themselves.</summary>
    public int Depth;

    public CancellationToken Cancel;
}

/// <summary>Values of the fields Word keeps up to date by itself.</summary>
internal readonly record struct PageFacts(string Page, int Pages, int SectionPages, int Section);

/// <summary>
/// Shaped paragraphs by instance: an edit makes new paragraphs only where something changed, everything else is found here again.
/// Entries go with their paragraph (weak keys).
/// </summary>
internal sealed class ShapeCache
{
    private readonly ConditionalWeakTable<Paragraph, Entry> _table = [];

    public sealed class Entry
    {
        public readonly record struct Key(StyleSheet Styles, TableContext? Table, string? Label, string? Fields, StoryId Story, HyphenRules? Hyphens);
        public Key What;
        public ShapedText? Shaped;
    }

    public ShapedText Get(Paragraph p, Entry.Key key, Func<ShapedText> make)
    {
        var e = _table.GetOrCreateValue(p);
        lock (e)
        {
            if (e.Shaped is { } s && ReferenceEquals(e.What.Styles, key.Styles) && ReferenceEquals(e.What.Table, key.Table) && e.What.Label == key.Label && e.What.Fields == key.Fields && e.What.Story == key.Story && ReferenceEquals(e.What.Hyphens, key.Hyphens)) return s;
            e.What = key;
            return e.Shaped = make();
        }
    }

    public void Clear() => _table.Clear();
}

/// <summary>The numbers and bullets of all list paragraphs of a story, counted once in document order.</summary>
internal sealed class ListLabels
{
    private readonly ConditionalWeakTable<Paragraph, string> _labels = [];
    private readonly HashSet<StoryId> _done = [];
    private readonly WordDocument _document;

    public ListLabels(WordDocument document) => _document = document;

    public string? Of(Paragraph p) => _labels.TryGetValue(p, out var l) ? l : null;

    /// <summary>Counts through a story (once).</summary>
    public void Count(Story story)
    {
        if (!_done.Add(story.Id) || _document.Numbering.Lists.Count == 0) return;
        var counter = new ListCounter(_document.Numbering);
        foreach (var b in story.Blocks) Walk(b, counter);
    }

    private void Walk(Block b, ListCounter counter)
    {
        switch (b)
        {
            case Paragraph p:
                var f = _document.Styles.Resolve(p.Props);
                // a paragraph shared by two places keeps the label of the last one: only an editor bug would share one
                if (f.NumId > 0 && counter.Next(f.NumId, f.NumLevel) is { } label && !(f.List?.Format == "none" && label.Length == 0)) _labels.AddOrUpdate(p, label);
                break;
            case Table t:
                foreach (var r in t.Rows)
                    foreach (var c in r.Cells)
                        foreach (var x in c.Blocks) Walk(x, counter);
                break;
        }
    }
}

/// <summary>How notes are numbered and where they stand: what a section says, else the document (w:footnotePr, w:endnotePr).</summary>
/// <param name="Restart">"eachSect" or "eachPage"; anything else = counted through.</param>
/// <param name="Place">"beneathText" or "sectEnd"; null = at the end of the page or the document.</param>
internal readonly record struct NoteSettings(string Format, int Start, string? Restart, string? Place)
{
    public static NoteSettings Of(SectionProps? section, DocSettings all, bool endnote)
    {
        var own = Parse(endnote ? section?.EndnotePr : section?.FootnotePr);
        var rest = Parse(endnote ? all.EndnotePr : all.FootnotePr);
        return new NoteSettings(Val("w:numFmt") ?? (endnote ? "lowerRoman" : "decimal"), own?.IntVal("w:numStart") ?? rest?.IntVal("w:numStart") ?? 1, Val("w:numRestart"), Val("w:pos"));

        string? Val(string name) => own?.Val(name) ?? rest?.Val(name);

        static XElem? Parse(string? raw) => raw is null ? null : XmlParser.Parse(Fragment.Wrap(raw)).Children.FirstOrDefault();
    }
}

/// <summary>What footnote and endnote references show, by note id.</summary>
internal sealed class NoteNumbers
{
    private readonly Dictionary<(bool Endnote, int Id), string> _marks = [];

    public string Of(bool endnote, int id) => _marks.GetValueOrDefault((endnote, id), "");

    public void Set(bool endnote, int id, string mark) => _marks[(endnote, id)] = mark;

    /// <summary>All marks in order: equal lists mean nothing to shape again.</summary>
    public string Key(Paragraph p, StoryId story)
    {
        if (p.Objects.Length == 0) return "";
        var s = "";
        foreach (var o in p.Objects)
            if (o.Object is NoteReference r) s += Of(r.Endnote, r.Id) + "|";
            else if (o.Object is NoteNumber n && int.TryParse(story.Key, out var id)) s += Of(n.Endnote, id) + "|";
        return s;
    }

    /// <summary>Footnotes counted anew on every page: only the layout of the page tells their number.</summary>
    private readonly Dictionary<int, NoteSettings> _byPage = [];

    public bool IsByPage(int footnote) => _byPage.ContainsKey(footnote);

    /// <summary>Numbers the notes of a page that are counted by page. True when one of them got another number than it was laid out with.</summary>
    public bool CountPage(IEnumerable<int> footnotes)
    {
        if (_byPage.Count == 0) return false;
        var changed = false;
        var n = 0;
        foreach (var id in footnotes)
        {
            if (!_byPage.TryGetValue(id, out var rules)) continue;
            var mark = Numbering.FormatNumber(rules.Start + n++, rules.Format);
            changed |= Of(false, id) != mark;
            Set(false, id, mark);
        }
        return changed;
    }

    /// <summary>Numbers all notes in the order of their references in the body.</summary>
    public static NoteNumbers Count(WordDocument document)
    {
        var n = new NoteNumbers();
        var sections = new List<SectionProps>();
        foreach (var b in document.Body.Blocks)
            if (b is Paragraph { Section: { } s }) sections.Add(s);
        sections.Add(document.LastSection);
        var section = 0;
        var (foot, end) = Rules();
        // where numbers do not begin anew, all notes of the document so far count
        int feet = 0, ends = 0, allFeet = 0, allEnds = 0;
        foreach (var b in document.Body.Blocks) Walk(b);
        return n;

        (NoteSettings Foot, NoteSettings End) Rules() => (NoteSettings.Of(sections[section], document.Settings, false), NoteSettings.Of(sections[section], document.Settings, true));

        void Walk(Block b)
        {
            if (b is Paragraph p)
            {
                foreach (var o in p.Objects)
                {
                    if (o.Object is not NoteReference { CustomMark: false } r) continue;
                    if (r.Endnote) n.Set(true, r.Id, Numbering.FormatNumber(end.Start + (end.Restart == "eachSect" ? ends : allEnds), end.Format));
                    else if (foot.Restart == "eachPage")
                    {
                        n._byPage[r.Id] = foot;
                        n.Set(false, r.Id, Numbering.FormatNumber(foot.Start, foot.Format));
                    }
                    else n.Set(false, r.Id, Numbering.FormatNumber(foot.Start + (foot.Restart == "eachSect" ? feet : allFeet), foot.Format));
                    if (r.Endnote) (ends, allEnds) = (ends + 1, allEnds + 1);
                    else (feet, allFeet) = (feet + 1, allFeet + 1);
                }
                if (p.Section is null || section + 1 >= sections.Count) return;
                section++;
                (foot, end) = Rules();
                feet = ends = 0;
            }
            else if (b is Table t)
                foreach (var row in t.Rows)
                    foreach (var c in row.Cells)
                        foreach (var x in c.Blocks) Walk(x);
        }
    }
}
