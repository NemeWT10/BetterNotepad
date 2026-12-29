using BetterNotepad.Sheet.Pivots;

namespace BetterNotepad.Sheet;

/// <summary>A first layout for a source.</summary>
public sealed record PivotSuggestion(string Title, Func<PivotTable, PivotTable> Arrange);

/// <summary>
/// Pivot tables. Every method is one undo step and throws a <see cref="PivotException"/> with the reason when it cannot be done. A
/// <see cref="PivotTable"/> handed in is only used for its <see cref="PivotTable.Key"/>, except for <see cref="SetPivot"/>, which takes all of it.
/// After each step <see cref="Workbook.Changed"/> tells the changed cells and <see cref="ChangeKind.Pivots"/>; read the table again with
/// <see cref="Workbook.Pivot"/>.
/// </summary>
public sealed partial class WorkbookEditor
{
    /// <summary>
    /// A report may grow over cells with content and replace them. Off, such an operation is refused with <see cref="PivotRefusal.CoversCells"/>:
    /// ask the user, switch this on and repeat it.
    /// </summary>
    public bool PivotsMayCover { get; set; }

    /// <summary>The day filters like "this week" count from; null = today (tests compare with files Excel saved on another day).</summary>
    internal DateTime? PivotsToday { get; set; }

    // ───────────── making and removing ─────────────

    /// <summary>What a new pivot table would read for a selection: the table it is in, else the range (one cell: the block around it).</summary>
    public PivotSource PivotSourceFor(Worksheet s, CellRange selection)
    {
        s.WaitLoaded();
        if (s.TableAt(selection.Top, selection.Left) is { } t && Covers(t.Range, selection)) return new PivotNamedSource(t.Name);
        return new PivotRangeSource(s.Name, Limit(s, selection.IsSingle ? CurrentRegion(s, selection.Top, selection.Left) : selection));
    }

    /// <summary>"Sheet1!$A$1:$C$20", a table or a name as typed in the dialog; null when it is none of them.</summary>
    public PivotSource? ParsePivotSource(string text, Worksheet from)
    {
        text = text.Trim().TrimStart('=').Trim();
        if (text.Length == 0) return null;
        if (_book.Table(text, out _) is { } t) return new PivotNamedSource(t.Name);
        if (_book.Name(text, from) is { } name) return new PivotNamedSource(name.Name) { Sheet = name.Sheet?.Name };
        try
        {
            text = Formulas.FormulaText.ToFile(text, _book.FormulaLocale, null, n => _book.Table(n, out _) is not null);
        }
        catch (Formulas.FormulaException)
        {
            return null;
        }
        return PivotSourceReader.Reference(_book, text, from) is { } at ? new PivotRangeSource(at.Sheet.Name, at.Range) : null;
    }

    /// <summary>Throws when the source cannot be read.</summary>
    public void CheckPivotSource(PivotSource source)
    {
        var (s, range) = PivotSourceReader.Find(_book, source);
        PivotSourceReader.Names(s, range);
        if (range.Rows < 2) throw new PivotException(PivotRefusal.SourceEmpty, range);
    }

    public IReadOnlyList<PivotSuggestion> SuggestPivots(PivotSource source) => PivotSuggestions.For(PivotRefresh.First(_book, source, 0));

    /// <summary>A new pivot table with its upper left corner at a cell; empty, or as <paramref name="arrange"/> makes it.</summary>
    public PivotTable CreatePivot(PivotSource source, Worksheet to, CellRef at, Func<PivotTable, PivotTable>? arrange = null, string? name = null)
    {
        PivotTable made = null!;
        Allow(to);
        Edit("Edit.PivotCreate", to, () => made = AddPivot(PivotTable.Empty(name ?? FreePivotName(to), CacheFor(source), _book.NewPivotKey()), to, at, arrange));
        return made;
    }

    /// <summary>The data of a source: that of another pivot table when it says the same, so both are refreshed together and can share slicers.</summary>
    private PivotCache CacheFor(PivotSource source)
    {
        LoadPivotSheets();
        var fresh = PivotRefresh.First(_book, source, _book.FreeCacheId());
        foreach (var p in _book.PivotTables)
            if (p.Table.Cache is { State: PivotCacheState.Ready } c && _book.SourceNow(c) == source && c.Fields.IndexOf(f => f.Column < 0 || f.Group is not null) < 0 && c.Records is { } r && r.Same(fresh.Records!)
                && ((IEnumerable<PivotCacheField>)c.Fields).Select(f => f.Name).SequenceEqual(((IEnumerable<PivotCacheField>)fresh.Fields).Select(f => f.Name))) return c;
        return fresh;
    }

    private string FreePivotName(Worksheet s)
    {
        var word = _book.Culture.PolishTerms ? "Tabela przestawna" : "PivotTable";
        for (var i = 1;; i++)
            if (_book.Sheets.All(x => x.Pivots.IndexOf(p => string.Equals(p.Name, word + i, StringComparison.OrdinalIgnoreCase)) < 0)) return word + i;
    }

    private PivotTable AddPivot(PivotTable t, Worksheet to, CellRef at, Func<PivotTable, PivotTable>? arrange)
    {
        // an empty one first: it has no cells and needs only room among the other pivot tables
        if (arrange is not null) t = arrange(t);
        ChangePivots(to, to.Pivots.Add(new PivotArea(t.Name, new CellRange(at))), new CellRange(at));
        return Write(to, to.Pivots.Count - 1, t, at);
    }

    /// <summary>The same on a new sheet put before <paramref name="before"/>.</summary>
    public PivotTable CreatePivotOnNewSheet(PivotSource source, Worksheet before, Func<PivotTable, PivotTable>? arrange = null, string? name = null)
    {
        PivotTable made = null!;
        CheckPivotSource(source);
        Edit("Edit.PivotCreate", null, () => made = CreatePivot(source, AddSheet(before.Index), new CellRef(2, 0), arrange, name));
        return made;
    }

    /// <summary>Another pivot table over the same data at another place; both are refreshed together.</summary>
    public PivotTable CopyPivot(PivotTable table, Worksheet to, CellRef at)
    {
        PivotTable made = null!;
        var (_, _, state) = Find(table);
        Allow(to);
        Edit("Edit.PivotCopy", to, () => 
        {
            made = AddPivot(state.Table with { Key = _book.NewPivotKey(), Name = FreePivotName(to) }, to, at, null);
            ShareFilters(table.Key, made.Key);
        });
        return made;
    }

    /// <summary>Its table corner (below the page filters) goes to a cell.</summary>
    public void MovePivot(PivotTable table, Worksheet to, CellRef at)
    {
        var (s, i, state) = Find(table);
        Allow(to);
        Edit("Edit.PivotMove", to, () =>
        {
            s.WaitLoaded();
            var area = s.Pivots[i];
            if (s != to)
            {
                ClearReport(s, area, state);
                ChangePivots(s, s.Pivots.RemoveAt(i), area.Range);
                AddPivot(state.Table, to, at, null);
                if (to.Pivots[^1].State?.Value is { } moved) UpdatePivotCharts(s.Name, area.Name, to, to.Pivots[^1], moved);
                return;
            }
            if (at != new CellRef(area.Range.Top + area.PageRows, area.Range.Left)) Write(s, i, state.Table, at);
        });
    }

    /// <summary>Takes the pivot table and its cells away.</summary>
    public void DeletePivot(PivotTable table)
    {
        var (s, i, state) = Find(table);
        Edit("Edit.PivotDelete", s, () =>
        {
            ClearReport(s, s.Pivots[i], state);
            DropPivots(s, p => p.State?.Value?.Table.Key == table.Key);
        });
    }

    /// <summary>Takes pivot tables from a sheet, their cells stay as they are. Charts keep what they show, slicers of nothing else go. Part of an open step.</summary>
    private void DropPivots(Worksheet s, Func<PivotArea, bool> gone)
    {
        for (var i = s.Pivots.Count - 1; i >= 0; i--)
        {
            var area = s.Pivots[i];
            if (!gone(area)) continue;
            _book.SlicersTouched = true;
            ChangePivots(s, s.Pivots.RemoveAt(i), area.Range);
            EachPivotChart(s.Name, area.Name, PivotCharts.Freeze);
            if (area.State?.Value is not { } state) continue;
            var key = state.Table.Key;
            foreach (var f in ((IEnumerable<SlicerFilter>)_book.SlicerFilters).Where(f => f.Tables.IndexOf(k => k == key) >= 0).ToArray())
                if (f.Tables.Count > 1) SetFilters(s, _book.SlicerFilters.SetAt(_book.SlicerFilters.IndexOf(x => x.Name == f.Name), f with { Tables = f.Tables.Where(k => k != key) }));
                else DropSlicers(f.Name);
            foreach (var f in ((IEnumerable<TimelineFilter>)_book.TimelineFilters).Where(f => f.Tables.IndexOf(k => k == key) >= 0).ToArray())
                if (f.Tables.Count > 1) SetFilters(s, _book.TimelineFilters.SetAt(_book.TimelineFilters.IndexOf(x => x.Name == f.Name), f with { Tables = f.Tables.Where(k => k != key) }));
                else DropSlicers(f.Name);
        }
    }

    /// <summary>All slicers and timelines of a filter.</summary>
    private void DropSlicers(string filter)
    {
        foreach (var s in _book.Sheets)
            foreach (var name in ((IEnumerable<SheetSlicer>)s.Slicers).Where(x => Same(x.Filter, filter)).Select(x => x.Name).Concat(((IEnumerable<SheetTimeline>)s.Timelines).Where(x => Same(x.Filter, filter)).Select(x => x.Name)).ToArray()) DeleteSlicer(s, name);
    }

    /// <summary>The slicers and timelines of a pivot table filter its copy as well: it shows the same and goes on doing so.</summary>
    private void ShareFilters(int key, int copy, HashSet<string>? except = null)
    {
        for (var i = 0; i < _book.SlicerFilters.Count; i++)
            if (_book.SlicerFilters[i] is var f && f.Tables.IndexOf(k => k == key) >= 0 && except?.Contains(f.Name) != true) SetFilters(null, _book.SlicerFilters.SetAt(i, f with { Tables = f.Tables.Add(copy) }));
        for (var i = 0; i < _book.TimelineFilters.Count; i++)
            if (_book.TimelineFilters[i] is var f && f.Tables.IndexOf(k => k == key) >= 0 && except?.Contains(f.Name) != true) SetFilters(null, _book.TimelineFilters.SetAt(i, f with { Tables = f.Tables.Add(copy) }));
    }

    /// <summary>
    /// The pivot tables of a copied sheet: over the same data, under the same names. Slicers lying on the sheet are copied with a filter
    /// of their own, so both sheets are used independently; those on other sheets filter the copies too.
    /// </summary>
    private void CopyPivots(Worksheet from, Worksheet to)
    {
        var here = ((IEnumerable<SheetSlicer>)from.Slicers).Select(x => x.Filter).Concat(((IEnumerable<SheetTimeline>)from.Timelines).Select(x => x.Filter)).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var copies = new Dictionary<int, int>();
        foreach (var p in (IEnumerable<PivotArea>)from.Pivots)
        {
            if (p.State?.Value is not { } state) continue; // of a damaged one the cells are copied
            var table = state.Table with { Key = _book.NewPivotKey() };
            var made = new Lazy<PivotState?>(new PivotState(table, state.Lines));
            _ = made.Value;
            ChangePivots(to, to.Pivots.Add(p with { Part = "", State = made }), p.Range);
            ShareFilters(state.Table.Key, table.Key, here);
            copies[state.Table.Key] = table.Key;
        }
        CopySlicers(from, to, copies);
    }

    private void CopySlicers(Worksheet from, Worksheet to, Dictionary<int, int> copies)
    {
        var filters = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        // a filter with nothing on this sheet is shared: the copy of the slicer shows the same one
        string Filter(string old, Seq<int> tables, Action<string, Seq<int>> make)
        {
            if (filters.TryGetValue(old, out var known)) return known;
            var mine = Seq<int>.Of(((IEnumerable<int>)tables).Where(copies.ContainsKey).Select(k => copies[k]));
            if (mine.Count == 0) return filters[old] = old;
            var name = FreeSlicerName(old, true);
            make(name, mine);
            SetNames(_book.Names.Add(new DefinedName(name, "#N/A")));
            return filters[old] = name;
        }
        foreach (var x in from.Slicers)
        {
            if (_book.SlicerFilters.IndexOf(f => Same(f.Name, x.Filter)) is not (>= 0 and var i) || from.Drawings.IndexOf(d => d.Kind == DrawingKind.Slicer && Same(d.Name, x.Name)) is not (>= 0 and var at)) continue;
            var f = _book.SlicerFilters[i];
            var filter = Filter(f.Name, f.Tables, (name, mine) => SetFilters(to, _book.SlicerFilters.Add(new SlicerFilter(name, f.FieldName) { Cache = f.Cache, Tables = mine, Descending = f.Descending, SortByCustomLists = f.SortByCustomLists, CrossFilter = f.CrossFilter, ShowMissing = f.ShowMissing })));
            var name = FreeSlicerName(x.Name, false);
            SetSlicers(to, to.Slicers.Add(new SheetSlicer(name, filter) { Caption = x.Caption, ShowCaption = x.ShowCaption, Columns = x.Columns, RowHeight = x.RowHeight, StyleName = x.StyleName, FirstItem = x.FirstItem, Locked = x.Locked }));
            SetDrawings(to, to.Drawings.Add(FilterDrawing(to, from.Drawings[at].Anchor, name, false)));
        }
        foreach (var x in from.Timelines)
        {
            if (_book.TimelineFilters.IndexOf(f => Same(f.Name, x.Filter)) is not (>= 0 and var i) || from.Drawings.IndexOf(d => d.Kind == DrawingKind.Timeline && Same(d.Name, x.Name)) is not (>= 0 and var at)) continue;
            var f = _book.TimelineFilters[i];
            var filter = Filter(f.Name, f.Tables, (name, mine) => SetFilters(to, _book.TimelineFilters.Add(new TimelineFilter(name, f.FieldName) { Cache = f.Cache, Tables = mine, From = f.From, To = f.To, First = f.First, Last = f.Last })));
            var name = FreeSlicerName(x.Name, false);
            SetTimelines(to, to.Timelines.Add(new SheetTimeline(name, filter) { Caption = x.Caption, Level = x.Level, ShowCaption = x.ShowCaption, ShowSelection = x.ShowSelection, ShowLevel = x.ShowLevel, ShowScrollBar = x.ShowScrollBar, StyleName = x.StyleName, ScrolledTo = x.ScrolledTo }));
            SetDrawings(to, to.Drawings.Add(FilterDrawing(to, from.Drawings[at].Anchor, name, true)));
        }
    }

    public void RenamePivot(PivotTable table, string name)
    {
        var (_, _, state) = Find(table);
        name = name.Trim();
        if (name.Length is 0 or > 255) throw new PivotException(PivotRefusal.NameInvalid, name: name);
        foreach (var p in _book.PivotTables)
            if (p.Table.Key != table.Key && string.Equals(p.Table.Name, name, StringComparison.OrdinalIgnoreCase)) throw new PivotException(PivotRefusal.NameTaken, name: name);
        SetPivot(state.Table with { Name = name }, "Edit.PivotRename");
    }

    // ───────────── changing ─────────────

    /// <summary>
    /// Makes a changed copy of a pivot table the present one: the report is computed and written anew. For everything that does not
    /// change the shared data (fields, filters, order, layout, options, style). Gives it as it is now (items in their order).
    /// </summary>
    public PivotTable SetPivot(PivotTable changed, string action = "Edit.Pivot")
    {
        var (s, i, state) = Find(changed);
        var old = state.Table;
        if (!ReferenceEquals(changed.Cache, old.Cache)) changed = changed with { Cache = old.Cache };
        if (changed == old) return old;
        var made = changed;
        Edit(action, s, () =>
        {
            // a name or a style does not touch the cells
            if (changed with { Name = old.Name, Style = old.Style } == old)
            {
                made = changed with { };
                var area = s.Pivots[i];
                var lazy = new Lazy<PivotState?>(new PivotState(made, state.Lines));
                ChangePivots(s, s.Pivots.SetAt(i, area with { Name = made.Name, State = lazy, Layout = PivotLines.Look(made, state.Lines) }), area.Range);
                if (made.Name != old.Name) UpdatePivotCharts(s.Name, old.Name, s, s.Pivots[i], lazy.Value!);
                return;
            }
            if (!old.Cache.HasRecords) throw new PivotException(PivotRefusal.NoRecords, name: old.Name);
            made = Write(s, i, changed);
            Synchronize(old, made);
        });
        return made;
    }

    // ───────────── data ─────────────

    /// <summary>Reads the source again; all pivot tables with the same data follow.</summary>
    public void RefreshPivot(PivotTable table)
    {
        var (s, _, state) = Find(table);
        LoadPivotSheets();
        Edit("Edit.PivotRefresh", s, () => Reread(state.Table.Cache, _book.SourceNow(state.Table.Cache)));
    }

    /// <summary>New data for a cache: all pivot tables made of it are written again.</summary>
    private void Reread(PivotCache cache, PivotSource source)
    {
        var fresh = PivotRefresh.Again(_book, cache, source);
        Replace(cache, fresh.Cache, fresh.Follow);
    }

    /// <summary>Another version of a cache; <paramref name="follow"/> brings each of its pivot tables along.</summary>
    private void Replace(PivotCache old, PivotCache now, Func<PivotTable, PivotTable> follow)
    {
        var bytes = old.Rows is { IsValueCreated: true, Value: { } r } && !ReferenceEquals(old.Rows, now.Rows) ? r.Bytes : 0;
        foreach (var s in _book.Sheets)
        {
            var mine = Enumerable.Range(0, s.Pivots.Count).Where(i => s.Pivots[i].State?.Value is { } x && x.Table.Cache.Id == old.Id).ToArray();
            // the lowest and rightmost first: one that grows may only stand in the way of those that did not move yet
            foreach (var i in mine.OrderByDescending(i => s.Pivots[i].Range.Top))
            {
                Allow(s);
                Write(s, i, follow(s.Pivots[i].State!.Value!.Table), null, bytes);
                bytes = 0;
            }
        }
    }

    /// <summary>Refreshes all; gives those that could not be (their names and why).</summary>
    public IReadOnlyList<(string Table, PivotRefusal Reason)> RefreshPivots()
    {
        LoadPivotSheets();
        var refused = new List<(string, PivotRefusal)>();
        var caches = new HashSet<int>();
        Edit("Edit.PivotRefreshAll", null, () =>
        {
            foreach (var p in _book.PivotTables.ToArray())
            {
                if (!caches.Add(p.Table.Cache.Id)) continue;
                try
                {
                    // a part of its own: one that cannot be refreshed leaves the others as they come out
                    Edit("Edit.PivotRefreshAll", null, () => Reread(p.Table.Cache, _book.SourceNow(p.Table.Cache)));
                }
                catch (PivotException e)
                {
                    refused.Add((p.Table.Name, e.Reason));
                }
            }
        });
        return refused;
    }

    /// <summary>After opening: those whose file asks for it. No undo step and no change of the document when nothing came out different.</summary>
    public void RefreshLoadedPivots()
    {
        LoadPivotSheets();
        var asking = _book.PivotTables.Select(p => p.Table.Cache).Where(c => c.State == PivotCacheState.RefreshOnOpen || (c.State == PivotCacheState.NoRecords && c.RefreshOnOpen)).DistinctBy(c => c.Id).ToArray();
        if (asking.Length == 0) return;
        var (saved, steps) = (_saved, _done.Count);
        using (Group("Edit.PivotRefreshAll"))
            foreach (var c in asking)
                try
                {
                    Edit("Edit.PivotRefreshAll", null, () => Reread(c, _book.SourceNow(c)));
                }
                catch (PivotException) { } // the report stays as it was saved
        // like calculating a file that came without results: no change of the document and nothing to take back
        if (_done.Count > steps)
        {
            _done.RemoveRange(steps, _done.Count - steps);
            if (steps == 0) _first = new object();
            _saved = saved is null ? null : SavePoint;
        }
    }

    /// <summary>Another source for this pivot table (it gets data of its own when others share them now).</summary>
    public void ChangePivotSource(PivotTable table, PivotSource source)
    {
        var (s, i, state) = Find(table);
        LoadPivotSheets();
        Edit("Edit.PivotSource", s, () =>
        {
            var old = state.Table.Cache;
            var alone = _book.PivotTables.Count(p => p.Table.Cache.Id == old.Id) == 1;
            var fresh = PivotRefresh.Again(_book, old, source);
            if (alone) Replace(old, fresh.Cache, fresh.Follow);
            else
            {
                var own = fresh.Cache with { Id = _book.FreeCacheId() };
                Write(s, i, fresh.Follow(state.Table) with { Cache = own, Sliced = default });
            }
        });
    }

    /// <summary>Refresh on opening, keep the data in the file, keep vanished items (null = automatic).</summary>
    public void SetPivotData(PivotTable table, bool refreshOnOpen, bool saveRecords, int? keepMissing)
    {
        var (s, _, state) = Find(table);
        LoadPivotSheets();
        var old = state.Table.Cache;
        if (old.RefreshOnOpen == refreshOnOpen && old.SaveRecords == saveRecords && old.KeepMissingItems == keepMissing) return;
        Edit("Edit.PivotOptions", s, () =>
        {
            var now = old with { RefreshOnOpen = refreshOnOpen, SaveRecords = saveRecords, KeepMissingItems = keepMissing, Written = null };
            foreach (var x in _book.Sheets)
                for (var i = 0; i < x.Pivots.Count; i++)
                    if (x.Pivots[i].State?.Value is { } st && st.Table.Cache.Id == old.Id)
                        ChangePivots(x, x.Pivots.SetAt(i, x.Pivots[i] with { State = new Lazy<PivotState?>(new PivotState(st.Table with { Cache = now }, st.Lines)) }), x.Pivots[i].Range);
        });
    }
}
