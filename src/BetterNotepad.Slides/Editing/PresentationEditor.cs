using System.Collections.Immutable;
using BetterNotepad.Office.Package;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;

namespace BetterNotepad.Slides.Editing;

/// <summary>
/// Edits a presentation: holds the current version, the selection and the way back. Every public operation is one undo step and raises
/// <see cref="Changed"/> once. Operations without an explicit target work on the selection: shapes on <see cref="SlideSelection.Page"/>,
/// the slides of the panel. Meant for one thread (the UI's); the versions it hands out are immutable and safe anywhere.
/// </summary>
public sealed partial class PresentationEditor
{
    private const int MaxSteps = 1000, TypingPauseMs = 2000, TypingRun = 80;

    private sealed class Step
    {
        public required Presentation Before { get; set; }
        public required SlideSelection SelectionBefore { get; init; }
        public required Presentation After { get; set; }
        public required SlideSelection SelectionAfter { get; set; }
        public required SlideEditKind Kind { get; init; }
        /// <summary>More of the same may join: typed text, arrow keys that move a shape.</summary>
        public string? Joins { get; set; }
        public long Time { get; set; }
        public int Count { get; set; }
    }

    private readonly List<Step> _undo = [], _redo = [];
    private readonly TimeProvider _clock;
    private Presentation _saved;
    private RunProps? _pending;
    private int _group;
    private SlideEditKind _groupKind;
    private Step? _groupStep;

    public PresentationEditor(Presentation presentation, OfficePackage package, TimeProvider? clock = null)
    {
        Presentation = _saved = presentation;
        Package = package;
        _clock = clock ?? TimeProvider.System;
        Selection = SlideSelection.Of(presentation.Slides.FirstOrDefault()?.Part ?? presentation.Masters.FirstOrDefault()?.Part ?? "");
    }

    /// <summary>The current version. Immutable: keep it to show, print or save it in the background.</summary>
    public Presentation Presentation { get; private set; }

    /// <summary>The file it came from. New pictures, slides and links are put in at once (saving leaves out what is not used in the end).</summary>
    public OfficePackage Package { get; }

    public SlideSelection Selection { get; private set; }

    /// <summary>The page shapes and text are selected on; null only in a presentation without any page.</summary>
    public SlidePage? Page => Presentation.Page(Selection.Page);

    /// <summary>The selected shapes, in the order they were selected.</summary>
    public IReadOnlyList<Shape> SelectedShapes => Page is { } p ? [.. Selection.Shapes.Select(p.Find).OfType<Shape>()] : [];

    /// <summary>Names new shapes get ("Rectangle", "Prostokąt"); the app fills it.</summary>
    public SlideNames Names { get; set; } = new();

    /// <summary>Spelling language of new text; null = that of the text around, else of the presentation.</summary>
    public string? Language { get; set; }

    /// <summary>Formatting chosen without a selection, for the next typed text; null = as the text around.</summary>
    public RunProps? PendingFormat => _pending;

    /// <summary>After every step, also undone ones, with what changed.</summary>
    public event Action<PresentationChange>? Changed;

    /// <summary>The selection or the pending formatting is another one (after <see cref="Changed"/> when both happen).</summary>
    public event Action? SelectionChanged;

    /// <summary>What a page's shapes look like, in the current version.</summary>
    public PageResolver Resolver(SlidePage page) => PageResolver.Of(Presentation, page);

    // ───────────── selection ─────────────

    /// <summary>Makes a selection the current one; what does not exist (any more) is left out of it.</summary>
    public void Select(SlideSelection selection)
    {
        selection = Valid(Presentation, selection);
        if (selection.Equals(Selection)) return;
        Selection = selection;
        _pending = null;
        Seal();
        SelectionChanged?.Invoke();
    }

    /// <summary>Another page in front, nothing on it selected.</summary>
    public void SelectPage(string page) => Select(SlideSelection.Of(page));

    /// <summary>Several slides in the panel; the last one comes in front.</summary>
    public void SelectSlides(IReadOnlyList<string> slides)
    {
        if (slides.Count > 0) Select(new SlideSelection { Page = slides[^1], Slides = [.. slides] });
    }

    public void SelectShapes(params ReadOnlySpan<int> shapes) => Select(Selection with { Shapes = [.. shapes], Text = null, Cells = null, InsertAt = null });

    public void Select(TextPosition at) => Select(new TextRange(at));

    /// <summary>Selects text; its shape is selected with it.</summary>
    public void Select(TextRange range)
    {
        var page = range.Text.Page;
        // notes belong to the slide they are of: the panel's selection stays
        Select(Selection with { Page = page, Slides = Presentation.Page(page) is NotesPage || Selection.Slides.Contains(page) ? Selection.Slides : [page], Shapes = [range.Text.Shape], Text = range, Cells = null, InsertAt = null });
    }

    /// <summary>Selects whole cells of a table on the page in front.</summary>
    public void SelectCells(int table, CellRange cells) => Select(Selection with { Shapes = [table], Text = null, Cells = cells, InsertAt = null });

    /// <summary>The next typed text starts a new undo step.</summary>
    public void Seal()
    {
        if (_undo.Count > 0) _undo[^1].Joins = null;
    }

    internal static SlideSelection Valid(Presentation p, SlideSelection s)
    {
        var page = p.Page(s.Page);
        if (page is null)
        {
            page = s.Slides.Select(p.Page).FirstOrDefault(static x => x is not null) ?? p.Slides.FirstOrDefault() ?? (SlidePage?)p.Masters.FirstOrDefault();
            return page is null ? new SlideSelection { Page = "" } : SlideSelection.Of(page.Part);
        }
        ImmutableArray<string> slides = [.. s.Slides.Where(x => p.Page(x) is not null)];
        if (slides.IsEmpty && page is not NotesPage) slides = [page.Part];
        ImmutableArray<int> shapes = [.. s.Shapes.Distinct().Where(x => page.Find(x) is not null)];
        // of a group and its members only the group
        if (shapes.Length > 1) shapes = [.. shapes.Where(x => !page.GroupsAround(x).Any(g => shapes.Contains(g.Id)))];
        var text = s.Text;
        var cells = s.Cells;
        if (text is { } t)
        {
            if (t.Text.Page != page.Part || TextOf(p, t.Text) is not { } body) text = null;
            else
            {
                var focus = Nearest(body, t.Focus.Text == t.Anchor.Text ? t.Focus : t.Anchor);
                text = new TextRange(Nearest(body, t.Anchor), focus);
                shapes = [t.Text.Shape];
                cells = null;
            }
        }
        if (cells is { } c)
        {
            if (shapes.Length != 1 || page.Find(shapes[0]) is not TableShape { Table: { Rows.Length: > 0, Columns.Length: > 0 } table }) cells = null;
            else cells = Covering(table, new CellRange(Math.Clamp(c.FirstRow, 0, table.Rows.Length - 1), Math.Clamp(c.FirstColumn, 0, table.Columns.Length - 1), Math.Clamp(c.LastRow, 0, table.Rows.Length - 1), Math.Clamp(c.LastColumn, 0, table.Columns.Length - 1)));
        }
        return s with { Slides = slides, Shapes = shapes, Text = text, Cells = cells, InsertAt = s.InsertAt is { } at && at >= 0 && at <= p.Slides.Length ? at : null };
    }

    private static TextPosition Nearest(TextBody body, TextPosition at)
    {
        var paragraph = Math.Clamp(at.Paragraph, 0, body.Paragraphs.Length - 1);
        var text = body.Paragraphs[paragraph].Text;
        var offset = at.Paragraph > paragraph ? text.Length : Math.Clamp(at.Offset, 0, text.Length);
        if (offset > 0 && offset < text.Length && char.IsLowSurrogate(text[offset]) && char.IsHighSurrogate(text[offset - 1])) offset--;
        return at with { Paragraph = paragraph, Offset = offset };
    }

    /// <summary>The rectangle grown so that it cuts no merged cell.</summary>
    internal static CellRange Covering(Table table, CellRange range)
    {
        while (true)
        {
            var next = range;
            for (var r = range.FirstRow; r <= range.LastRow; r++)
                for (var c = range.FirstColumn; c <= range.LastColumn; c++)
                {
                    var (row, column) = table.Owner(r, c);
                    var cell = table[row, column];
                    next = new CellRange(Math.Min(next.FirstRow, row), Math.Min(next.FirstColumn, column), Math.Max(next.LastRow, Math.Min(row + cell.RowSpan, table.Rows.Length) - 1),
                        Math.Max(next.LastColumn, Math.Min(column + cell.ColumnSpan, table.Columns.Length) - 1));
                }
            if (next == range) return range;
            range = next;
        }
    }

    // ───────────── texts ─────────────

    /// <summary>The text a reference names; null when there is none.</summary>
    public TextBody? TextOf(TextRef text) => TextOf(Presentation, text);

    public static TextBody? TextOf(Presentation presentation, TextRef text) => presentation.Page(text.Page)?.Find(text.Shape) switch
    {
        AutoShape s when !text.InCell => s.Text,
        TableShape { Table: var t } when text.InCell && text.Row < t.Rows.Length && text.Column >= 0 && text.Column < t.Columns.Length => t[text.Row, text.Column].Text,
        _ => null,
    };

    /// <summary>Every text of a page in reading order: shapes from back to front, tables cell by cell.</summary>
    public static IEnumerable<(TextRef Ref, TextBody Body)> TextsOf(SlidePage page)
    {
        foreach (var s in page.AllShapes())
            if (s is AutoShape { Text: { } text }) yield return (new TextRef(page.Part, s.Id), text);
            else if (s is TableShape { Table: var t })
                for (var r = 0; r < t.Rows.Length; r++)
                    for (var c = 0; c < t.Columns.Length; c++)
                        if (!t[r, c].IsCovered) yield return (new TextRef(page.Part, s.Id, r, c), t[r, c].Text);
    }

    // ───────────── history ─────────────

    public bool CanUndo => _undo.Count > 0;
    public bool CanRedo => _redo.Count > 0;
    public SlideEditKind? UndoKind => _undo.Count > 0 ? _undo[^1].Kind : null;
    public SlideEditKind? RedoKind => _redo.Count > 0 ? _redo[^1].Kind : null;

    /// <summary>Is the presentation different from the one last saved (or opened)? Undoing back to it makes it unmodified again.</summary>
    public bool IsModified => !ReferenceEquals(Presentation, _saved);

    public void MarkSaved() => MarkSaved(Presentation);

    /// <summary>The version that was written to disk (saving in the background may finish after more was typed).</summary>
    public void MarkSaved(Presentation version)
    {
        _saved = version;
        Seal();
    }

    public bool Undo() => Move(_undo, _redo, ChangeCause.Undo);

    public bool Redo() => Move(_redo, _undo, ChangeCause.Redo);

    private bool Move(List<Step> from, List<Step> to, ChangeCause cause)
    {
        if (from.Count == 0 || _group > 0) return false;
        var step = from[^1];
        from.RemoveAt(from.Count - 1);
        step.Joins = null;
        to.Add(step);
        var before = Presentation;
        (Presentation, Selection) = cause == ChangeCause.Undo ? (step.Before, step.SelectionBefore) : (step.After, step.SelectionAfter);
        _pending = null;
        Raise(before, step.Kind, cause);
        SelectionChanged?.Invoke();
        return true;
    }

    /// <summary>Several operations as one undo step and one change event.</summary>
    public void Group(SlideEditKind kind, Action operations)
    {
        if (_group++ == 0)
        {
            _groupKind = kind;
            _groupStep = new Step { Before = Presentation, SelectionBefore = Selection, After = Presentation, SelectionAfter = Selection, Kind = kind };
        }
        try
        {
            operations();
        }
        catch
        {
            // half of a group must not stay behind
            if (_group == 1) (Presentation, Selection) = (_groupStep!.Before, _groupStep.SelectionBefore);
            throw;
        }
        finally
        {
            if (--_group == 0)
            {
                var step = _groupStep!;
                _groupStep = null;
                if (!ReferenceEquals(Presentation, step.Before))
                {
                    step.After = Presentation;
                    step.SelectionAfter = Selection;
                    Push(step);
                    Raise(step.Before, _groupKind, ChangeCause.Edit);
                    SelectionChanged?.Invoke();
                }
                else if (!Selection.Equals(step.SelectionBefore)) SelectionChanged?.Invoke();
            }
        }
    }

    /// <summary>
    /// What the operations change joins the last undo step: no step of its own, what can be redone stays. For what the layout finds out
    /// after a change (a shape that grows with its text, a row that needs more height), which undo has to take back together with it.
    /// False when nothing changed — also when there is no step to join: a presentation that was only opened is not changed behind the
    /// user's back.
    /// </summary>
    public bool Amend(Action operations)
    {
        if (_group == 0 && _undo.Count == 0) return false;
        var (before, selection, pending) = (Presentation, Selection, _pending);
        if (_group > 0)
        {
            operations();
            return !ReferenceEquals(before, Presentation);
        }
        var last = _undo[^1];
        var joins = last.Joins;
        _group++;
        try
        {
            operations();
        }
        catch
        {
            (Presentation, Selection) = (before, selection);
            throw;
        }
        finally
        {
            _group--;
            last.Joins = joins; // typing goes on in the same step
        }
        if (Selection.Equals(selection)) _pending = pending;
        var changed = !ReferenceEquals(before, Presentation);
        if (changed)
        {
            last.After = Presentation;
            last.SelectionAfter = Selection;
            if (_redo.Count > 0) _redo[^1].Before = Presentation;
            Raise(before, last.Kind, ChangeCause.Edit);
        }
        if (!Selection.Equals(selection)) SelectionChanged?.Invoke();
        return changed;
    }

    private void Push(Step step)
    {
        _redo.Clear();
        _undo.Add(step);
        if (_undo.Count > MaxSteps) _undo.RemoveAt(0);
    }

    /// <summary>Makes a new version the current one. <paramref name="joins"/>: steps with the same word melt into one while the selection is where the last one left it.</summary>
    private void Apply(SlideEditKind kind, Presentation after, SlideSelection? selection = null, string? joins = null)
    {
        var before = Presentation;
        after = WithoutLostTies(before, after);
        selection = Valid(after, selection ?? Selection);
        if (ReferenceEquals(before, after))
        {
            if (selection.Equals(Selection)) return;
            Selection = selection;
            if (_group == 0) SelectionChanged?.Invoke();
            return;
        }
        var was = Selection;
        Presentation = after;
        Selection = selection;
        if (_group > 0) return;
        var now = _clock.GetTimestamp();
        if (joins is not null && _undo.Count > 0 && _undo[^1] is { Joins: { } j } last && j == joins && _redo.Count == 0 && last.SelectionAfter.Equals(was) && last.Count < TypingRun
            && _clock.GetElapsedTime(last.Time, now).TotalMilliseconds < TypingPauseMs)
        {
            last.After = after;
            last.SelectionAfter = selection;
            last.Time = now;
            last.Count++;
        }
        else Push(new Step { Before = before, SelectionBefore = was, After = after, SelectionAfter = selection, Kind = kind, Joins = joins, Time = now, Count = 1 });
        Raise(before, kind, ChangeCause.Edit);
        if (!selection.Equals(was)) SelectionChanged?.Invoke();
    }

    /// <summary>A comment on a shape that is gone belongs to the slide from now on.</summary>
    private static Presentation WithoutLostTies(Presentation before, Presentation after)
    {
        if (before.Slides == after.Slides) return after;
        for (var i = 0; i < after.Slides.Length; i++)
        {
            var s = after.Slides[i];
            if ((i < before.Slides.Length && ReferenceEquals(s, before.Slides[i])) || !s.IsLoaded || s.Comments.All(c => c.Shape is not { } id || s.Find(id) is not null)) continue;
            after = after.With(s.With(s.Loaded with { Comments = [.. s.Comments.Select(c => c.Shape is { } id && s.Find(id) is null ? c with { Shape = null, Raw = null } : c)] }));
        }
        return after;
    }

    /// <summary>A new version of one page. A damaged page cannot be changed.</summary>
    private void Apply(SlideEditKind kind, SlidePage page, SlideSelection? selection = null, string? joins = null) => Apply(kind, Presentation.With(page), selection, joins);

    // ───────────── what changed ─────────────

    private void Raise(Presentation before, SlideEditKind kind, ChangeCause cause)
    {
        if (Changed is { } changed) changed(Difference(before, Presentation, kind, cause));
    }

    /// <summary>The changed pages: what is the same object at both ends did not change.</summary>
    internal static PresentationChange Difference(Presentation before, Presentation after, SlideEditKind kind, ChangeCause cause)
    {
        var pages = new List<PageChange>();
        var look = !ReferenceEquals(before.DefaultTextStyle, after.DefaultTextStyle) && !ReferenceEquals(before.Root, after.Root) && before.DefaultTextStyle?.ToString() != after.DefaultTextStyle?.ToString()
            || before.SlideSize != after.SlideSize || before.FirstNumber != after.FirstNumber || !ReferenceEquals(before.TableStyles, after.TableStyles);
        var order = before.Sections != after.Sections || before.Slides.Length != after.Slides.Length;
        if (before.Slides != after.Slides)
        {
            var was = before.Slides.ToDictionary(static s => s.Part);
            for (var i = 0; i < after.Slides.Length; i++)
            {
                var s = after.Slides[i];
                order |= i >= before.Slides.Length || before.Slides[i].Part != s.Part;
                if (!was.Remove(s.Part, out var old)) pages.Add(new PageChange(s.Part, PageChangeKind.Added, [], true));
                else if (!ReferenceEquals(old, s))
                {
                    pages.Add(Between(old, s, old.Loaded.LayoutPart != s.Loaded.LayoutPart || !ReferenceEquals(old.Notes, s.Notes) || old.Comments != s.Comments));
                    if (!ReferenceEquals(old.Notes, s.Notes) && s.Notes is { } notes) pages.Add(old.Notes is { } oldNotes ? Between(oldNotes, notes, false) : new PageChange(notes.Part, PageChangeKind.Added, [], true));
                }
            }
            foreach (var gone in was.Values) pages.Add(new PageChange(gone.Part, PageChangeKind.Removed, [], true));
        }
        if (before.Masters != after.Masters)
        {
            look = true;
            Compare(before.Masters, after.Masters);
            Compare([.. before.Masters.SelectMany(static m => m.Layouts)], [.. after.Masters.SelectMany(static m => m.Layouts)]);
        }
        foreach (var (a, b) in new[] { (before.NotesMaster, after.NotesMaster), (before.HandoutMaster, after.HandoutMaster) })
            if (!ReferenceEquals(a, b)) Compare(a is null ? [] : [a], b is null ? [] : [b]);
        return new PresentationChange { Before = before, After = after, Kind = kind, Cause = cause, Pages = pages, Order = order, Look = look };

        void Compare(IReadOnlyList<SlidePage> old, IReadOnlyList<SlidePage> now)
        {
            var was = old.ToDictionary(static p => p.Part);
            foreach (var p in now)
                if (!was.Remove(p.Part, out var o)) pages.Add(new PageChange(p.Part, PageChangeKind.Added, [], true));
                else if (!ReferenceEquals(o, p) && !ReferenceEquals(o.Content, p.Content)) pages.Add(Between(o, p, false));
            foreach (var gone in was.Values) pages.Add(new PageChange(gone.Part, PageChangeKind.Removed, [], true));
        }
    }

    private static PageChange Between(SlidePage was, SlidePage now, bool frame)
    {
        var shapes = new List<int>();
        Walk(was.Shapes, now.Shapes);
        return new PageChange(now.Part, PageChangeKind.Changed, shapes, frame || !ReferenceEquals(was.Content.Frame, now.Content.Frame));

        void Walk(ImmutableArray<Shape> a, ImmutableArray<Shape> b)
        {
            if (a == b) return;
            var old = new Dictionary<int, Shape>();
            foreach (var s in a) old.TryAdd(s.Id, s);
            foreach (var s in b)
            {
                old.Remove(s.Id, out var o);
                if (ReferenceEquals(o, s)) continue;
                shapes.Add(s.Id);
                if (s is GroupShape g) Walk(o is GroupShape og ? og.Children : [], g.Children);
            }
            shapes.AddRange(old.Keys);
        }
    }
}

/// <summary>Names of new shapes and sections ("Rectangle 4"); English unless the app fills them.</summary>
public sealed record SlideNames
{
    public string Shape { get; init; } = "Shape";
    public string TextBox { get; init; } = "TextBox";
    public string Line { get; init; } = "Connector";
    public string Picture { get; init; } = "Picture";
    public string Media { get; init; } = "Media";
    public string Table { get; init; } = "Table";
    public string Chart { get; init; } = "Chart";
    /// <summary>In the sample data of a new chart: "Category 1", "Series 1".</summary>
    public string ChartCategory { get; init; } = "Category";
    public string ChartSeries { get; init; } = "Series";
    /// <summary>Over the sizes of a bubble chart.</summary>
    public string ChartSize { get; init; } = "Size";
    public string Group { get; init; } = "Group";
    public string Title { get; init; } = "Title";
    public string Content { get; init; } = "Content Placeholder";
    public string Notes { get; init; } = "Notes Placeholder";
    public string SlideImage { get; init; } = "Slide Image Placeholder";
    public string Date { get; init; } = "Date Placeholder";
    public string Footer { get; init; } = "Footer Placeholder";
    public string Header { get; init; } = "Header Placeholder";
    public string Number { get; init; } = "Slide Number Placeholder";
    /// <summary>The section that holds the slides before the first named one.</summary>
    public string DefaultSection { get; init; } = "Default Section";
    /// <summary>What names of shapes say per preset ("rect" → "Rectangle"); a missing one is "Shape".</summary>
    public IReadOnlyDictionary<string, string> Presets { get; init; } = new Dictionary<string, string>();
}
