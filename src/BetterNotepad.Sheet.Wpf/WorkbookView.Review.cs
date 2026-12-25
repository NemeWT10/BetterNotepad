using System.Windows;
using System.Windows.Controls;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Sheet.Formulas;
using BetterNotepad.Sheet.Wpf.Controls;

namespace BetterNotepad.Sheet.Wpf;

/// <summary>Spell checking supplied by the app. Called on a background thread, one call at a time.</summary>
public interface ISheetSpelling
{
    /// <summary>The words it does not know: where they stand in the text.</summary>
    IReadOnlyList<(int Start, int Length)> Check(string text);

    /// <param name="text">The whole text of the cell: it shows which language the word belongs to.</param>
    IReadOnlyList<string> Suggest(string word, string text);

    void AddToDictionary(string word, string text);

    /// <summary>Not to be told again until the program ends.</summary>
    void Ignore(string word);
}

/// <summary>Reviewing a workbook: conversations, notes, errors, values that are not allowed, spelling, how much there is; and outlines made from formulas.</summary>
public sealed partial class WorkbookView
{
    // ───────────── conversations ─────────────

    /// <summary>A conversation of newer Excel: read, answered, closed or deleted.</summary>
    private async Task OpenConversationAsync(Worksheet sheet, CellRef cell)
    {
        if (!await SignedAsync(sheet)) return;
        var thread = sheet.ThreadAt(cell.Row, cell.Column);
        if (thread.Count == 0) return;
        var list = new StackPanel { Width = 340 };
        foreach (var c in thread)
        {
            var head = new DockPanel { Margin = new Thickness(0, list.Children.Count == 0 ? 0 : 10, 0, 2) };
            if (c.ParentId is not null)
            {
                // an answer can be taken away alone, the first comment only with all of them
                var delete = Kit.Flat(Kit.Label(_l["talk.deleteAnswer"], "TextFaint", 11), null, () =>
                {
                    Forms.Popups.CloseAll();
                    if (Try(() => Editor.DeleteComment(sheet, c.Id))) _ = OpenConversationAsync(sheet, cell);
                }, height: 18);
                (delete.Focusable, delete.Padding) = (true, new Thickness(4, 0, 4, 0));
                DockPanel.SetDock(delete, Dock.Right);
                head.Children.Add(delete);
            }
            var who = Kit.Label(c.Author, "AccentText", 12.5);
            who.FontWeight = FontWeights.SemiBold;
            head.Children.Add(who);
            if (c.Time is { } time)
            {
                var when = Kit.Label(Local(time), "TextFaint", 11);
                when.Margin = new Thickness(8, 1, 0, 0);
                head.Children.Add(when);
            }
            list.Children.Add(head);
            var text = FormFields.Note(c.Text, 330);
            text.FontSize = 13;
            text.HorizontalAlignment = HorizontalAlignment.Left;
            text.SetResourceReference(TextBlock.ForegroundProperty, "Brush.Text");
            list.Children.Add(text);
        }
        var scroll = new ScrollViewer { Content = list, MaxHeight = 240, VerticalScrollBarVisibility = ScrollBarVisibility.Auto, Width = 358, Focusable = false };
        scroll.Loaded += (_, _) => scroll.ScrollToEnd();
        var answer = FormFields.Lines("", 340, 70);
        var done = thread[0].Done;
        List<FormField> fields =
        [
            new FormCustom("answer", _l["talk.answer"], answer, () => answer.Text) { Wide = true }, new FormCheck("done", _l["talk.done"], done),
            new FormNote(_l[_options.Author().Length == 0 ? "talk.unsigned" : "note.keys"]),
        ];
        fields.Insert(0, new FormCustom("thread", "", scroll, static () => "") { Wide = true, Quiet = true });
        OpenForm(new FormSpec(_l.Format("talk", cell), fields, _l["ok"], v => TryAll("Comment", () =>
        {
            if (((string)v["answer"]).Trim().ReplaceLineEndings("\n") is { Length: > 0 } t) Editor.Reply(sheet, thread[0].Id, t, _options.Author());
            if ((bool)v["done"] != done) Editor.SetDone(sheet, thread[0].Id, !done);
        }))
        {
            Other = (_l["talk.delete"], () => Try(() => Editor.DeleteComment(sheet, thread[0].Id))),
        });
    }

    /// <summary>The app may ask how to sign; false = given up, or the view shows something else meanwhile.</summary>
    private async Task<bool> SignedAsync(Worksheet sheet)
    {
        if (_signing) return false; // the question is open already
        _signing = true;
        try
        {
            if (!await _options.Sign()) return false;
        }
        finally
        {
            _signing = false;
        }
        return !_disposed && !_readOnly && !IsEditing && sheet.Index >= 0 && ReferenceEquals(Sheet, sheet);
    }

    /// <summary>Times in files are those of Greenwich.</summary>
    private string Local(DateTime utc) => DateTime.SpecifyKind(utc, DateTimeKind.Utc).ToLocalTime().ToString("g", _l.Culture);

    // ───────────── notes that stay in view ─────────────

    /// <summary>All notes of the sheet are shown beside their cells.</summary>
    public bool ShowsAllNotes => Sheet is { } s && ((IEnumerable<CellNote>)s.Notes).Where(static n => !n.IsConversation).ToArray() is { Length: > 0 } all && all.All(static n => n.Visible);

    public void ToggleAllNotes()
    {
        var on = !ShowsAllNotes;
        TryAll("Note", () =>
        {
            foreach (var n in Sheet!.Notes)
                if (!n.IsConversation && n.Visible != on) Editor.SetNoteVisible(Sheet, n.Cell, on);
        });
    }

    // ───────────── errors ─────────────

    /// <summary>Explains the error of the active cell, or goes to the next one and explains that.</summary>
    public void ExplainError()
    {
        if (_state is null) return;
        if (ErrorAt(Selection!.Active) is null)
        {
            NextError();
            if (ErrorAt(Selection.Active) is null) return;
        }
        Reveal(Selection.Active);
        ShowCard(Selection.Active);
    }

    // ───────────── values that are not allowed ─────────────

    public bool HasCircles => _surface.Circles.Count > 0;

    /// <summary>Circles the values that the validation of their cells does not allow.</summary>
    public void CircleInvalid()
    {
        if (_state is null || UsedArea is not { } used) return;
        var found = new HashSet<CellRef>();
        const int most = 5000;
        foreach (var v in Sheet!.Validations)
            foreach (var r in v.Ranges)
            {
                if (!r.Intersects(used) || found.Count >= most) continue;
                Sheet.ForEachCell(r, (in SheetCell c) =>
                {
                    if (found.Count < most && !c.Value.IsEmpty) found.Add(new CellRef(c.Row, c.Column));
                });
            }
        found.RemoveWhere(c => !IsInvalid(c));
        _surface.Circles = found;
        if (found.Count == 0) Message?.Invoke(_l["circles.none"], false);
        SelectionChanged?.Invoke();
    }

    private bool IsInvalid(CellRef c) => Editor.BrokenValidation(Sheet!, c.Row, c.Column, Sheet!.Value(c.Row, c.Column)) is not null;

    public void ClearCircles()
    {
        if (!HasCircles) return;
        _surface.Circles = [];
        SelectionChanged?.Invoke();
    }

    /// <summary>A corrected value loses its circle, and circles go along when rows or columns move.</summary>
    private void CirclesAfter(WorkbookChangedEventArgs e)
    {
        if (!HasCircles) return;
        var now = _surface.Circles.ToHashSet();
        foreach (var (sheet, shift) in e.Shifts)
            if (ReferenceEquals(sheet, Sheet)) now = [.. now.Select(shift.Map).OfType<CellRef>()];
        now.RemoveWhere(c => !IsInvalid(c));
        if (!now.SetEquals(_surface.Circles)) _surface.Circles = now;
    }

    // ───────────── outlines ─────────────

    /// <summary>Groups the rows and columns that formulas next to them sum up, with groups inside of groups.</summary>
    public void AutoOutline()
    {
        if (_state is null || UsedArea is not { } used) return;
        var sheet = Sheet!;
        HashSet<(int First, int Last)> rows = [], columns = [];
        var heads = new Dictionary<(bool Rows, int At), int>(); // a row that sums up → the first one it covers
        sheet.ForEachCell(used, (in SheetCell c) =>
        {
            if (!c.HasFormula || sheet.Formula(c.Row, c.Column) is not { } f) return;
            CellRange? all = null;
            foreach (var t in Tokenizer.Tokenize(f))
                if (t.Ref is { Sheet: null, Book: null } r && new Editing.TypedReference(0, 0, r, 0).Range is { } x) all = all is { } a ? a.Union(x) : x;
            if (all is not { } range || range.Rows == CellRef.MaxRows || range.Columns == CellRef.MaxColumns) return;
            if (range.Bottom == c.Row - 1 && range.Left == c.Column && range.Right == c.Column) Take(true, c.Row, range.Top, range.Bottom);
            if (range.Right == c.Column - 1 && range.Top == c.Row && range.Bottom == c.Row) Take(false, c.Column, range.Left, range.Right);
        });

        void Take(bool ofRows, int at, int first, int last)
        {
            // =B6+B11: what the totals in these rows cover belongs in as well
            if (heads.TryGetValue((ofRows, first), out var deeper)) first = deeper;
            if (first == last && !heads.ContainsKey((ofRows, first))) return;
            heads[(ofRows, at)] = Math.Min(first, heads.GetValueOrDefault((ofRows, at), first));
            (ofRows ? rows : columns).Add((first, last));
        }
        if (rows.Count + columns.Count == 0)
        {
            Say("error.NothingToDo");
            return;
        }
        TryAll("Group", () =>
        {
            Unfold();
            foreach (var (first, last) in rows) Editor.GroupRows(sheet, first, last);
            foreach (var (first, last) in columns) Editor.GroupColumns(sheet, first, last);
        });
    }

    /// <summary>All groups of the sheet go; what was folded away comes back into view.</summary>
    public void ClearOutline()
    {
        if (_state is null) return;
        if (_state.Content is { MaxRowOutline: 0, MaxColumnOutline: 0 }) Say("error.NothingToDo");
        else TryAll("Ungroup", Unfold);
    }

    private void Unfold()
    {
        var sheet = Sheet!;
        foreach (var (first, last) in Runs(UsedArea?.Bottom ?? 0, sheet.RowOutline))
        {
            Editor.SetRowsHidden(sheet, first, last, false);
            Editor.GroupRows(sheet, first, last, -7);
        }
        foreach (var (first, last) in Runs(CellRef.MaxColumns - 1, c => sheet.Column(c)?.Outline ?? 0))
        {
            Editor.SetColumnsHidden(sheet, first, last, false);
            Editor.GroupColumns(sheet, first, last, -7);
        }

        static List<(int First, int Last)> Runs(int end, Func<int, int> level)
        {
            List<(int, int)> runs = [];
            for (int i = 0, start = -1; i <= end + 1; i++)
            {
                var grouped = i <= end && level(i) > 0;
                if (grouped && start < 0) start = i;
                if (grouped || start < 0) continue;
                runs.Add((start, i - 1));
                start = -1;
            }
            return runs;
        }
    }

    // ───────────── statistics ─────────────

    /// <summary>How much there is in the sheet and in the workbook.</summary>
    private async Task OpenStatisticsAsync()
    {
        var book = _book!;
        var sheet = Sheet!;
        await book.LoadAllAsync();
        if (_disposed || !ReferenceEquals(book, _book) || sheet.Index < 0) return;
        long[] Of(IEnumerable<Worksheet> sheets)
        {
            long filled = 0, formulas = 0, tables = 0, charts = 0, pictures = 0, notes = 0;
            foreach (var s in sheets)
            {
                if (s.UsedRange is { } used)
                    s.ForEachCell(used, (in SheetCell c) =>
                    {
                        if (!c.Value.IsEmpty || c.HasFormula) filled++;
                        if (c.HasFormula) formulas++;
                    });
                tables += s.Tables.Count;
                charts += ((IEnumerable<SheetDrawing>)s.Drawings).Count(static d => d.Kind == DrawingKind.Chart);
                pictures += ((IEnumerable<SheetDrawing>)s.Drawings).Count(static d => d.Kind != DrawingKind.Chart);
                notes += ((IEnumerable<CellNote>)s.Notes).Count(static n => !n.IsConversation) + ((IEnumerable<ThreadedComment>)s.Comments).Count(static c => c.ParentId is null);
            }
            return [filled, formulas, tables, charts, pictures, notes];
        }
        long[] here = Of([sheet]), all = Of(book.Sheets);
        var grid = new Grid { Width = 360 };
        grid.ColumnDefinitions.Add(new ColumnDefinition());
        for (var i = 0; i < 2; i++) grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(110) });
        void Row(string label, string first, string second, bool head = false)
        {
            grid.RowDefinitions.Add(new RowDefinition { Height = new GridLength(26) });
            foreach (var (text, column) in new[] { (label, 0), (first, 1), (second, 2) })
            {
                var t = Kit.Label(text, head || column == 0 ? "TextDim" : "Text", 13);
                t.HorizontalAlignment = column == 0 ? HorizontalAlignment.Left : HorizontalAlignment.Right;
                Grid.SetRow(t, grid.RowDefinitions.Count - 1);
                Grid.SetColumn(t, column);
                grid.Children.Add(t);
            }
        }
        string N(long n) => n.ToString("N0", _l.Culture);
        Row("", _l["stats.sheet"], _l["stats.book"], head: true);
        Row(_l["stats.sheets"], "", N(book.Sheets.Count));
        Row(_l["stats.end"], sheet.UsedRange is { } u ? new CellRef(u.Bottom, u.Right).ToString() : "—", "");
        string[] names = ["stats.cells", "stats.formulas", "stats.tables", "stats.charts", "stats.pictures", "stats.notes"];
        for (var i = 0; i < names.Length; i++) Row(_l[names[i]], N(here[i]), N(all[i]));
        OpenForm(new FormSpec(_l["stats"], [new FormCustom("stats", "", grid, () => all) { Wide = true, Quiet = true }], _l["ok"], static _ => { }));
    }

    // ───────────── spelling ─────────────

    /// <summary>Cells whose word was left as it is in this round.</summary>
    private int _spellingRound;

    public bool CanSpell => _options.Spelling is not null;

    /// <summary>Looks through the texts of the sheet from the active cell on; every unknown word opens a small form.</summary>
    public void CheckSpelling()
    {
        if (_state is null || _options.Spelling is null) return;
        if (_readOnly)
        {
            Say("error.readOnly");
            return;
        }
        var a = Selection!.Active;
        var cells = new List<CellRef>();
        if (UsedArea is { } used)
            Sheet!.ForEachCell(Selection.IsSingleCell ? used : Selection.Current, (in SheetCell c) =>
            {
                if (c.Value.Kind == ValueKind.Text && !c.HasFormula) cells.Add(new CellRef(c.Row, c.Column));
            });
        var start = Selection.IsSingleCell ? cells.FindIndex(c => c.CompareTo(a) >= 0) : 0;
        if (start > 0) cells = [.. cells[start..], .. cells[..start]];
        _ = SpellOnAsync(Sheet!, cells, 0, 0, ++_spellingRound, 0);
    }

    private async Task SpellOnAsync(Worksheet sheet, List<CellRef> cells, int at, int from, int round, int found)
    {
        var spelling = _options.Spelling!;
        var texts = new string[Math.Max(0, cells.Count - at)];
        for (var i = 0; i < texts.Length; i++) texts[i] = sheet.Value(cells[at + i].Row, cells[at + i].Column).Text ?? "";
        var hit = await Task.Run(() =>
        {
            for (var i = 0; i < texts.Length; i++)
            {
                if (round != Volatile.Read(ref _spellingRound)) return default;
                foreach (var (start, length) in spelling.Check(texts[i]))
                    if ((i > 0 || start >= from) && start + length <= texts[i].Length)
                        return (Index: at + i, Start: start, Word: texts[i].Substring(start, length), Text: texts[i], Better: spelling.Suggest(texts[i].Substring(start, length), texts[i]));
            }
            return default;
        });
        if (_disposed || round != _spellingRound || !ReferenceEquals(Sheet, sheet)) return;
        if (hit.Word is null)
        {
            Message?.Invoke(_l[found == 0 ? "spell.fine" : "spell.done"], false);
            return;
        }
        var cell = cells[hit.Index];
        Selection!.Select(cell);
        Reveal(cell);
        void Next(int position) => _ = SpellOnAsync(sheet, cells, hit.Index, position, round, found + 1);

        var with = FieldOf(hit.Better.Count > 0 ? hit.Better[0] : hit.Word, 300);
        var list = FormFields.List(hit.Better.Take(8), hit.Better.Count > 0 ? 0 : -1, 300, 130);
        list.SelectionChanged += (_, _) => with.Text = list.SelectedItem as string ?? with.Text;
        var tools = new StackPanel { Orientation = Orientation.Horizontal };
        foreach (var (id, run) in new (string, Action)[]
        {
            ("spell.all", () => spelling.Ignore(hit.Word)), ("spell.learn", () => spelling.AddToDictionary(hit.Word, hit.Text)),
        })
        {
            var b = Kit.Secondary(_l[id], () =>
            {
                Forms.Popups.CloseAll();
                run();
                Next(hit.Start + hit.Word.Length);
            });
            b.Margin = new Thickness(0, 0, 8, 0);
            tools.Children.Add(b);
        }
        OpenForm(new FormSpec(_l.Format("spell", cell),
        [
            new FormNote(_l.Format("spell.unknown", hit.Word)), new FormCustom("list", _l["spell.suggestions"], list, () => list.SelectedIndex),
            new FormCustom("with", _l["spell.with"], with, () => with.Text), new FormCustom("tools", "", tools, static () => "") { Wide = true },
        ], _l["spell.change"], v =>
        {
            var word = (string)v["with"];
            var text = string.Concat(hit.Text.AsSpan(0, hit.Start), word, hit.Text.AsSpan(hit.Start + hit.Word.Length));
            // a corrected word stays text, whatever it looks like, and keeps the fonts around it
            if (word != hit.Word)
                Try(() =>
                {
                    if (sheet.RichText(cell.Row, cell.Column) is { } rich && Merge(rich, text) is { } kept) Editor.SetRichText(sheet, cell.Row, cell.Column, kept);
                    else Editor.SetValue(sheet, cell.Row, cell.Column, CellValue.Of(text));
                });
            Next(hit.Start + word.Length);
        })
        {
            Other = (_l["spell.skip"], () => Next(hit.Start + hit.Word.Length)),
        });
    }
}
