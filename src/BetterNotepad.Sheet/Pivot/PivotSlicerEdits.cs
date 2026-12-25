using BetterNotepad.Office.Xml;
using BetterNotepad.Sheet.Pivots;

namespace BetterNotepad.Sheet;

/// <summary>Slicers and timelines: making, choosing, connecting, their look. What they choose are the filters of the pivot tables themselves.</summary>
public sealed partial class WorkbookEditor
{
    private const string SlicerUri = "http://schemas.microsoft.com/office/drawing/2010/slicer", TimelineUri = "http://schemas.microsoft.com/office/drawing/2012/timeslicer";

    private void SetSlicers(Worksheet s, Seq<SheetSlicer> v) => Set(s, ChangeKind.Slicers, () => s.Slicers, x => s.Slicers = x, v);
    private void SetTimelines(Worksheet s, Seq<SheetTimeline> v) => Set(s, ChangeKind.Slicers, () => s.Timelines, x => s.Timelines = x, v);

    private void SetFilters(Worksheet? on, Seq<SlicerFilter> v)
    {
        _book.SlicersTouched = true;
        Set(on ?? _book.Active, ChangeKind.Slicers, () => _book.SlicerFilters, x => _book.SlicerFilters = x, v);
    }

    private void SetFilters(Worksheet? on, Seq<TimelineFilter> v)
    {
        _book.SlicersTouched = true;
        Set(on ?? _book.Active, ChangeKind.Slicers, () => _book.TimelineFilters, x => _book.TimelineFilters = x, v);
    }

    private SlicerFilter FilterOf(SheetSlicer s) => _book.SlicerFilters.IndexOf(f => Same(f.Name, s.Filter)) is >= 0 and var i ? _book.SlicerFilters[i] : throw new PivotException(PivotRefusal.Damaged, name: s.Name);

    private TimelineFilter FilterOf(SheetTimeline s) => _book.TimelineFilters.IndexOf(f => Same(f.Name, s.Filter)) is >= 0 and var i ? _book.TimelineFilters[i] : throw new PivotException(PivotRefusal.Damaged, name: s.Name);

    private static bool Same(string a, string b) => string.Equals(a, b, StringComparison.OrdinalIgnoreCase);

    /// <summary>A name neither a slicer, a timeline nor a defined name has.</summary>
    private string FreeSlicerName(string wished, bool filter)
    {
        var taken = filter ? ((IEnumerable<SlicerFilter>)_book.SlicerFilters).Select(f => f.Name).Concat(((IEnumerable<TimelineFilter>)_book.TimelineFilters).Select(f => f.Name)).Concat(((IEnumerable<DefinedName>)_book.Names).Select(n => n.Name)).ToHashSet(StringComparer.OrdinalIgnoreCase)
            : _book.Sheets.SelectMany(s => ((IEnumerable<SheetSlicer>)s.Slicers).Select(x => x.Name).Concat(((IEnumerable<SheetTimeline>)s.Timelines).Select(x => x.Name))).ToHashSet(StringComparer.OrdinalIgnoreCase);
        // the name of a filter is a name of the workbook as well: only letters, digits, _ and .
        if (filter) wished = string.Concat(wished.Select(c => char.IsLetterOrDigit(c) || c is '_' or '.' ? c : '_'));
        if (!taken.Contains(wished)) return wished;
        for (var i = 1;; i++)
            if (!taken.Contains(wished + (filter ? "" : " ") + i)) return wished + (filter ? "" : " ") + i;
    }

    /// <summary>Slicers know their data by a number that stands in the cache.</summary>
    private void NumberCache(PivotTable table)
    {
        if (table.Cache.SlicerId != 0) return;
        var used = _book.PivotTables.Select(p => p.Table.Cache.SlicerId).ToHashSet();
        uint id = 1;
        while (used.Contains(id)) id++;
        SwapCache(table.Cache, table.Cache with { SlicerId = id, Written = null });
    }

    /// <summary>Another version of a cache that changes nothing in the reports.</summary>
    private void SwapCache(PivotCache old, PivotCache now)
    {
        foreach (var x in _book.Sheets)
            for (var i = 0; i < x.Pivots.Count; i++)
                if (x.Pivots[i].State?.Value is { } st && st.Table.Cache.Id == old.Id)
                    ChangePivots(x, x.Pivots.SetAt(i, x.Pivots[i] with { State = new Lazy<PivotState?>(new PivotState(st.Table with { Cache = now }, st.Lines)) }), x.Pivots[i].Range);
    }

    private SheetDrawing FilterDrawing(Worksheet on, DrawingAnchor anchor, string name, bool timeline)
    {
        var id = NextDrawingId(on);
        var (prefix, uri, element) = timeline ? ("tsle", TimelineUri, "timeslicer") : ("sle", SlicerUri, "slicer");
        var n = XmlText.Attr(name);
        var frame = $"<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"{id}\" name=\"{n}\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm>"
            + $"<a:graphic><a:graphicData uri=\"{uri}\"><{prefix}:{element} xmlns:{prefix}=\"{uri}\" name=\"{n}\"/></a:graphicData></a:graphic></xdr:graphicFrame>";
        var choice = timeline ? $"xmlns:tsle=\"{TimelineUri}\" Requires=\"tsle\"" : "xmlns:a14=\"http://schemas.microsoft.com/office/drawing/2010/main\" Requires=\"a14\"";
        return _book.LooseDrawing(anchor, _ => $"<mc:AlternateContent xmlns:mc=\"{Namespaces.Mc}\"><mc:Choice {choice}>{frame}</mc:Choice><mc:Fallback><xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr><xdr:cNvPr id=\"0\" name=\"\"/><xdr:cNvSpPr><a:spLocks noTextEdit=\"1\"/></xdr:cNvSpPr></xdr:nvSpPr>"
            + "<xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"1828800\" cy=\"2381250\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:solidFill><a:prstClr val=\"white\"/></a:solidFill><a:ln w=\"1\"><a:solidFill><a:prstClr val=\"green\"/></a:solidFill></a:ln></xdr:spPr>"
            + "</xdr:sp></mc:Fallback></mc:AlternateContent><xdr:clientData/>");
    }

    private static int NextDrawingId(Worksheet s) => ((IEnumerable<SheetDrawing>)s.Drawings).Select(d => d.Id).DefaultIfEmpty(1).Max() + 1;

    /// <summary>Puts a slicer for a field on a sheet.</summary>
    public SheetSlicer AddSlicer(PivotTable table, int field, Worksheet on, DrawingAnchor anchor)
    {
        var (_, _, state) = Find(table);
        var c = state.Table.Cache;
        if (c.Fields[field].IsCalculated) throw new PivotException(PivotRefusal.CalculatedFieldOnlyValue, name: state.Table.NameOf(field));
        if (!c.HasRecords) throw new PivotException(PivotRefusal.NoRecords, name: state.Table.Name);
        SheetSlicer made = null!;
        Edit("Edit.SlicerAdd", on, () =>
        {
            NumberCache(state.Table);
            var name = c.Fields[field].Name;
            // another slicer of the same field and table shares the filter: they always show the same
            var filter = _book.SlicerFilters.IndexOf(f => Same(f.FieldName, name) && f.Tables.IndexOf(k => k == table.Key) >= 0) is >= 0 and var i ? _book.SlicerFilters[i] : null;
            if (filter is null)
            {
                filter = new SlicerFilter(FreeSlicerName((_book.Culture.PolishTerms ? "Fragmentator_" : "Slicer_") + name, true), name) { Cache = c.Id, Tables = [table.Key] };
                SetFilters(on, _book.SlicerFilters.Add(filter));
                SetNames(_book.Names.Add(new DefinedName(filter.Name, "#N/A")));
                Slice(table.Key, field, true);
            }
            made = new SheetSlicer(FreeSlicerName(name, false), filter.Name) { Caption = state.Table.NameOf(field) };
            SetSlicers(on, on.Slicers.Add(made));
            SetDrawings(on, on.Drawings.Add(FilterDrawing(on, anchor, made.Name, false)));
        });
        return made;
    }

    /// <summary>A field that a slicer filters keeps its check marks also while it is not placed.</summary>
    private void Slice(int key, int field, bool on)
    {
        if (_book.Pivot(key) is not { } p) return;
        var (s, i, state) = Find(p.Table);
        var t = state.Table;
        if (on == t.KeepsItems(field)) return;
        var f = t.Fields[field];
        var next = t with { Sliced = on ? t.Sliced.Add(field) : t.Sliced.Where(x => x != field), Fields = f.Items.Count == 0 && on ? t.Fields.SetAt(field, f with { Items = t.FirstItems(field) }) : t.Fields };
        if (next.Fields[field].HasHidden && f.Axis == PivotAxis.None) Write(s, i, next);
        else ChangePivots(s, s.Pivots.SetAt(i, s.Pivots[i] with { State = new Lazy<PivotState?>(new PivotState(next, state.Lines)) }), s.Pivots[i].Range);
    }

    /// <summary>Chooses the buttons of a slicer; empty = all ("Clear Filter").</summary>
    public void SelectInSlicer(SheetSlicer slicer, IReadOnlyCollection<int> items)
    {
        var filter = FilterOf(slicer);
        Edit("Edit.Slicer", null, () =>
        {
            foreach (var key in (IEnumerable<int>)filter.Tables)
            {
                if (_book.Pivot(key) is not { } p || p.Table.Cache.FieldIndex(filter.FieldName) is not (>= 0 and var field)) continue;
                var (s, i, state) = Find(p.Table);
                var t = state.Table;
                var next = items.Count == 0 ? t.ClearFilter(field) : t.ShowItems(field, items.ToHashSet());
                if (next != t) Write(s, i, next);
            }
            _book.SlicersTouched = true;
        });
    }

    /// <summary>Tables sharing a slicer or timeline always show the same: a choice made in one of them holds for all. Part of an open step.</summary>
    private void Synchronize(PivotTable old, PivotTable now)
    {
        foreach (var filter in ((IEnumerable<SlicerFilter>)_book.SlicerFilters).Where(f => f.Tables.Count > 1 && f.Tables.IndexOf(k => k == now.Key) >= 0).ToArray())
        {
            if (now.Cache.FieldIndex(filter.FieldName) is not (>= 0 and var field) || Chosen(now, field) is var chosen && chosen.SetEquals(Chosen(old, field))) continue;
            foreach (var key in ((IEnumerable<int>)filter.Tables).Where(k => k != now.Key))
                if (_book.Pivot(key) is { } p && Find(p.Table) is var (s, i, state)) Write(s, i, chosen.Count == now.Cache.Items(field).Count ? state.Table.ClearFilter(field) : state.Table.ShowItems(field, chosen));
        }
        foreach (var filter in ((IEnumerable<TimelineFilter>)_book.TimelineFilters).Where(f => f.From is not null && f.Tables.IndexOf(k => k == now.Key) >= 0).ToArray())
        {
            if (now.Cache.FieldIndex(filter.FieldName) is not (>= 0 and var field) || now.Filters.IndexOf(f => f.Field == field && f.Timeline is not null) >= 0) continue;
            // the filter was cleared in the table
            SetFilters(null, _book.TimelineFilters.SetAt(_book.TimelineFilters.IndexOf(f => Same(f.Name, filter.Name)), filter with { From = null, To = null }));
            foreach (var key in ((IEnumerable<int>)filter.Tables).Where(k => k != now.Key))
                if (_book.Pivot(key) is { } p) Unbind(p.Table, field);
        }
    }

    /// <summary>The items a slicer of the field shows as chosen.</summary>
    internal static HashSet<int> Chosen(PivotTable t, int field)
    {
        if (t.PageFields.IndexOf(p => p.Field == field && p.Item >= 0) is >= 0 and var page) return [t.PageFields[page].Item];
        var hidden = ((IEnumerable<PivotItem>)t.Fields[field].Items).Where(i => i.Hidden).Select(i => i.Item).ToHashSet();
        return Enumerable.Range(0, t.Cache.Items(field).Count).Where(i => !hidden.Contains(i)).ToHashSet();
    }

    /// <summary>Another look of a slicer (found by its name).</summary>
    public void SetSlicer(Worksheet s, SheetSlicer slicer) => Edit("Edit.SlicerLook", s, () =>
    {
        if (s.Slicers.IndexOf(x => Same(x.Name, slicer.Name)) is >= 0 and var i) SetSlicers(s, s.Slicers.SetAt(i, slicer));
    });

    /// <summary>Order, cross filtering and connected pivot tables; tables with other data are refused.</summary>
    public void SetSlicerFilter(SlicerFilter filter)
    {
        if (_book.SlicerFilters.IndexOf(f => Same(f.Name, filter.Name)) is not (>= 0 and var at)) throw new PivotException(PivotRefusal.Damaged, name: filter.Name);
        var old = _book.SlicerFilters[at];
        Edit("Edit.SlicerSettings", null, () =>
        {
            SetFilters(null, _book.SlicerFilters.SetAt(at, filter));
            Connect(old.Tables, filter.Tables, filter.FieldName, (t, field, from) =>
            {
                // a table that joins shows what the others show
                if (from is null) return t;
                var hidden = ((IEnumerable<PivotItem>)from.Fields[field].Items).Where(i => i.Hidden).Select(i => i.Item).ToHashSet();
                return hidden.Count == 0 ? t.ClearFilter(field) : t.ShowItems(field, Enumerable.Range(0, t.Cache.Items(field).Count).Where(i => !hidden.Contains(i)).ToHashSet());
            }, true);
        });
    }

    private void Connect(Seq<int> before, Seq<int> now, string name, Func<PivotTable, int, PivotTable?, PivotTable> join, bool slicer)
    {
        var from = before.Count > 0 ? _book.Pivot(before[0])?.Table : null;
        foreach (var key in ((IEnumerable<int>)now).Except(before))
        {
            if (_book.Pivot(key) is not { } p) continue;
            if (from is not null && p.Table.Cache.Id != from.Cache.Id) throw new PivotException(PivotRefusal.SourceOutside, name: p.Table.Name);
            var field = p.Table.Cache.FieldIndex(name);
            if (slicer) Slice(key, field, true);
            var (s, i, state) = Find(p.Table);
            var next = join(state.Table, field, from);
            if (next != state.Table) Write(s, i, next);
        }
        foreach (var key in ((IEnumerable<int>)before).Except(now))
            if (_book.Pivot(key) is { } p && p.Table.Cache.FieldIndex(name) is >= 0 and var field)
                if (slicer) Slice(key, field, false);
                else Unbind(p.Table, field);
    }

    /// <summary>Takes the filter of a timeline out of a pivot table.</summary>
    private void Unbind(PivotTable table, int field)
    {
        var (s, i, state) = Find(table);
        var next = state.Table with { Filters = state.Table.Filters.Where(f => f.Field != field || f.Timeline is null) };
        if (next != state.Table) Write(s, i, next);
    }

    public SheetTimeline AddTimeline(PivotTable table, int field, Worksheet on, DrawingAnchor anchor)
    {
        var (_, _, state) = Find(table);
        var c = state.Table.Cache;
        if (!c.HasRecords) throw new PivotException(PivotRefusal.NoRecords, name: state.Table.Name);
        if (!c.HasOnlyDates(field)) throw new PivotException(PivotRefusal.NeedsDates, name: state.Table.NameOf(field));
        SheetTimeline made = null!;
        Edit("Edit.SlicerTimelineAdd", on, () =>
        {
            NumberCache(state.Table);
            var name = c.Fields[field].Name;
            var filter = _book.TimelineFilters.IndexOf(f => Same(f.FieldName, name) && f.Tables.IndexOf(k => k == table.Key) >= 0) is >= 0 and var i ? _book.TimelineFilters[i] : null;
            if (filter is null)
            {
                var (first, last) = Years(c, field);
                filter = new TimelineFilter(FreeSlicerName((_book.Culture.PolishTerms ? "OśCzasu_" : "NativeTimeline_") + name, true), name) { Cache = c.Id, Tables = [table.Key], First = first, Last = last };
                SetFilters(on, _book.TimelineFilters.Add(filter));
                SetNames(_book.Names.Add(new DefinedName(filter.Name, "#N/A")));
            }
            made = new SheetTimeline(FreeSlicerName(name, false), filter.Name) { Caption = state.Table.NameOf(field), ScrolledTo = filter.First };
            SetTimelines(on, on.Timelines.Add(made));
            SetDrawings(on, on.Drawings.Add(FilterDrawing(on, anchor, made.Name, true)));
        });
        return made;
    }

    /// <summary>Whole years around the dates of a field.</summary>
    private static (DateTime First, DateTime Last) Years(PivotCache c, int field)
    {
        var days = c.Items(field).Where(v => v.IsNumeric).Select(v => SheetDates.FromSerial(v.Number, c.Region.Date1904)).OfType<DateTime>().DefaultIfEmpty(DateTime.Today).ToArray();
        return (new DateTime(days.Min().Year, 1, 1), new DateTime(days.Max().Year, 1, 1).AddYears(1));
    }

    /// <summary>The stretch of days a timeline lets through; null = all.</summary>
    public void SelectInTimeline(SheetTimeline timeline, DateTime? from, DateTime? to)
    {
        var filter = FilterOf(timeline);
        if (from is null || to is null) (from, to) = (null, null);
        else if (from > to) (from, to) = (to, from);
        Edit("Edit.SlicerTimeline", null, () =>
        {
            var next = filter with { From = from?.Date, To = to?.Date };
            SetFilters(null, _book.TimelineFilters.SetAt(_book.TimelineFilters.IndexOf(f => Same(f.Name, filter.Name)), next));
            foreach (var key in (IEnumerable<int>)filter.Tables)
                if (_book.Pivot(key) is { } p && p.Table.Cache.FieldIndex(filter.FieldName) is >= 0 and var field)
                {
                    var (s, i, state) = Find(p.Table);
                    var changed = Bind(state.Table, field, next);
                    if (changed != state.Table) Write(s, i, changed);
                }
        });
    }

    /// <summary>A pivot table with the filter of a timeline as it stands now.</summary>
    private static PivotTable Bind(PivotTable t, int field, TimelineFilter f)
    {
        var others = t.Filters.Where(x => x.Field != field || !x.IsDate);
        if (f is not { From: { } from, To: { } to }) return t with { Filters = others };
        string Text(DateTime d) => SheetDates.ToSerial(d, t.Cache.Region.Date1904).ToString("R", System.Globalization.CultureInfo.InvariantCulture);
        return t with { Filters = others.Add(new PivotFilter(field, PivotFilterKind.DateBetween) { Value1 = Text(from), Value2 = Text(to), Timeline = f.FieldName }) };
    }

    public void SetTimeline(Worksheet s, SheetTimeline timeline) => Edit("Edit.SlicerTimelineLook", s, () =>
    {
        if (s.Timelines.IndexOf(x => Same(x.Name, timeline.Name)) is >= 0 and var i) SetTimelines(s, s.Timelines.SetAt(i, timeline));
    });

    /// <summary>The pivot tables a timeline is connected with.</summary>
    public void SetTimelineFilter(TimelineFilter filter)
    {
        if (_book.TimelineFilters.IndexOf(f => Same(f.Name, filter.Name)) is not (>= 0 and var at)) throw new PivotException(PivotRefusal.Damaged, name: filter.Name);
        var old = _book.TimelineFilters[at];
        Edit("Edit.SlicerTimelineSettings", null, () =>
        {
            SetFilters(null, _book.TimelineFilters.SetAt(at, filter));
            Connect(old.Tables, filter.Tables, filter.FieldName, (t, field, _) => Bind(t, field, filter), false);
        });
    }

    /// <summary>Takes a slicer or timeline off its sheet; the last one of a filter takes the filter along (check marks of a placed field stay, as in Excel).</summary>
    public void DeleteSlicer(Worksheet s, string name) => Edit("Edit.SlicerDelete", s, () =>
    {
        if (s.Slicers.IndexOf(x => Same(x.Name, name)) is >= 0 and var i)
        {
            var filter = s.Slicers[i].Filter;
            SetSlicers(s, s.Slicers.RemoveAt(i));
            if (!_book.Sheets.Any(x => x.Slicers.IndexOf(y => Same(y.Filter, filter)) >= 0) && _book.SlicerFilters.IndexOf(f => Same(f.Name, filter)) is >= 0 and var at)
            {
                Connect(_book.SlicerFilters[at].Tables, default, _book.SlicerFilters[at].FieldName, (t, _, _) => t, true);
                SetFilters(s, _book.SlicerFilters.RemoveAt(at));
                SetNames(_book.Names.Where(n => !Same(n.Name, filter) || n.Formula != "#N/A"));
            }
        }
        else if (s.Timelines.IndexOf(x => Same(x.Name, name)) is >= 0 and var k)
        {
            var filter = s.Timelines[k].Filter;
            SetTimelines(s, s.Timelines.RemoveAt(k));
            if (!_book.Sheets.Any(x => x.Timelines.IndexOf(y => Same(y.Filter, filter)) >= 0) && _book.TimelineFilters.IndexOf(f => Same(f.Name, filter)) is >= 0 and var at)
            {
                Connect(_book.TimelineFilters[at].Tables, default, _book.TimelineFilters[at].FieldName, (t, _, _) => t, false);
                SetFilters(s, _book.TimelineFilters.RemoveAt(at));
                SetNames(_book.Names.Where(n => !Same(n.Name, filter) || n.Formula != "#N/A"));
            }
        }
        SetDrawings(s, s.Drawings.Where(d => d.Kind is not (DrawingKind.Slicer or DrawingKind.Timeline) || !Same(d.Name, name)));
    });
}
