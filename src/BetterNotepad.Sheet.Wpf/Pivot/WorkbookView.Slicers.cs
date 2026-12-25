using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Sheet.Pivots;
using BetterNotepad.Sheet.Wpf.Controls;
using BetterNotepad.Sheet.Wpf.Pivoting;
using BetterNotepad.Sheet.Wpf.View;

namespace BetterNotepad.Sheet.Wpf;

/// <summary>
/// Slicers and timelines on the sheet: their buttons take clicks, everything else of them is a drawing like others (moved, sized,
/// ordered, deleted). With the keyboard: Enter goes in, arrows move, Space chooses, Esc goes out.
/// </summary>
public sealed partial class WorkbookView
{
    /// <summary>What the screen remembers of the slicers of the sheet in front, by name.</summary>
    private readonly Dictionary<string, (SlicerState State, IPiece? Piece, Size Size, object? Of)> _slicers = new(StringComparer.OrdinalIgnoreCase);
    private string? _overSlicer;
    private int _slicerAnchor = -1;
    private (SheetDrawing Item, SlicerPart Part, int From, int Fixed)? _slicerDrag;

    /// <summary>The piece for a slicer or timeline as it is now; made again when its state, size or data changed.</summary>
    private IPiece? SlicerPieceOf(SheetDrawing d, Size size)
    {
        var known = _slicers.GetValueOrDefault(d.Name, (new SlicerState(), null, default, null));
        if (known.Piece is not null && known.Size == size && ReferenceEquals(known.Of, d)) return known.Piece;
        IPiece? made;
        try
        {
            made = SlicerArt.Make(Sheet!, d, size, _l, known.State);
        }
        catch (PivotException)
        {
            made = null; // what it filters cannot be read: a quiet box stands for it
        }
        _slicers[d.Name] = (known.State, made, size, d);
        return made;
    }

    private void SetSlicerState(string name, Func<SlicerState, SlicerState> change)
    {
        if (!_slicers.TryGetValue(name, out var k) || change(k.State) is var next && next == k.State) return;
        _slicers[name] = (next, null, k.Size, k.Of);
        _surface.InvalidateObjects();
    }

    /// <summary>Reports, slicers or the theme changed: the pieces are made again, what is scrolled stays.</summary>
    private void SlicersChanged()
    {
        foreach (var (name, k) in _slicers.ToArray()) _slicers[name] = (k.State with { Pending = null, PendingRange = null }, null, k.Size, k.Of);
        if (_slicers.Count > 0) _surface.InvalidateObjects();
    }

    /// <summary>A point of the surface in points from the corner of a slicer.</summary>
    private Point InSlicer(SheetDrawing d, Point pixels)
    {
        var box = _surface.PlaceOf(d.Anchor);
        var at = _surface.OnSheet(pixels);
        return new Point((at.X - box.X) / _surface.Scale * 72 / 96, (at.Y - box.Y) / _surface.Scale * 72 / 96);
    }

    private IPiece? PieceNow(SheetDrawing d) => _slicers.TryGetValue(d.Name, out var k) && k.Piece is { } p ? p : SlicerPieceOf(d, PointsOf(d));

    private Size PointsOf(SheetDrawing d) => _surface.PlaceOf(d.Anchor).Size is var s ? new Size(Math.Round(s.Width / _surface.Scale * 72 / 96, 1), Math.Round(s.Height / _surface.Scale * 72 / 96, 1)) : default;

    // ───────────── mouse ─────────────

    /// <summary>A press on a slicer that was just selected; false = it is held as a drawing.</summary>
    private bool PressSlicer(SheetDrawing d, Point pixels, bool shift, bool ctrl)
    {
        if (!SlicerArt.Is(d) || SlicersAreFixed(d)) return false;
        var p = InSlicer(d, pixels);
        var (part, index) = PieceNow(d) switch { SlicerPiece s => s.At(p), TimelinePiece t => t.At(p), _ => (SlicerPart.None, -1) };
        if (part is SlicerPart.None or SlicerPart.Head) return false;
        if (part == SlicerPart.Track)
        {
            _slicerDrag = (d, part, index, 0);
            DragSlicer(pixels);
            Begin(Drag.Slicer);
            return true;
        }
        if (part == SlicerPart.Several)
        {
            SetSlicerState(d.Name, static s => s with { Several = !s.Several });
            return true;
        }
        if (part == SlicerPart.Clear)
        {
            ClearSlicer(d);
            return true;
        }
        if (part == SlicerPart.Level)
        {
            ChooseLevel(d);
            return true;
        }
        var fixedEnd = index;
        if (PieceNow(d) is TimelinePiece line)
        {
            if (line.Chosen is var (a, b))
                if (part == SlicerPart.HandleFrom) fixedEnd = b;
                else if (part == SlicerPart.HandleTo) fixedEnd = a;
                else if (shift) fixedEnd = index < a ? b : a;
        }
        else if (shift && _slicerAnchor >= 0) fixedEnd = _slicerAnchor;
        else _slicerAnchor = index;
        _slicerDrag = (d, part, index, fixedEnd);
        _slicerAdds = ctrl || StateOf(d).Several;
        PendSlicer(index);
        Begin(Drag.Slicer);
        return true;
    }

    private bool _slicerAdds;

    private SlicerState StateOf(SheetDrawing d) => _slicers.TryGetValue(d.Name, out var k) ? k.State : new SlicerState();

    /// <summary>A protected sheet leaves its locked slicers alone unless it allows using pivot tables.</summary>
    private bool SlicersAreFixed(SheetDrawing d) => _readOnly || Sheet?.Protection is { Enabled: true, PivotTables: false } && d.Locked;

    private void DragSlicer(Point pixels)
    {
        if (_slicerDrag is not { } d) return;
        var p = InSlicer(d.Item, pixels);
        switch (PieceNow(d.Item))
        {
            case SlicerPiece s when d.Part == SlicerPart.Track: SetSlicerState(d.Item.Name, x => x with { Scroll = s.ScrollAt(p.Y) }); break;
            case TimelinePiece t when d.Part == SlicerPart.Track: SetSlicerState(d.Item.Name, x => x with { Scroll = t.ScrollAt(p.X) }); break;
            case SlicerPiece s: PendSlicer(s.Nearest(p)); break;
            case TimelinePiece t:
                // held beyond an end the band goes on
                if (p.X < 0 || p.X > t.Width) SetSlicerState(d.Item.Name, x => x with { Scroll = Math.Clamp(t.Scroll + (p.X < 0 ? -t.PeriodWidth : t.PeriodWidth), 0, t.MaxScroll) });
                PendSlicer(PieceNow(d.Item) is TimelinePiece now ? now.Nearest(p) : 0);
                break;
        }
    }

    /// <summary>Shows what would be chosen if the button were let go now.</summary>
    private void PendSlicer(int to)
    {
        if (_slicerDrag is not { } d) return;
        int low = Math.Min(d.Fixed, to), high = Math.Max(d.Fixed, to);
        if (PieceNow(d.Item) is TimelinePiece)
        {
            SetSlicerState(d.Item.Name, x => x with { PendingRange = (low, high) });
            return;
        }
        if (PieceNow(d.Item) is not SlicerPiece s) return;
        var set = Enumerable.Range(low, high - low + 1).ToHashSet();
        if (_slicerAdds)
        {
            // what was on goes off and the other way round
            var now = Enumerable.Range(0, s.Buttons.Count).Where(i => s.Buttons[i].Selected).ToHashSet();
            now.SymmetricExceptWith(set);
            set = now;
        }
        if (StateOf(d.Item).Pending is { } old && old.SetEquals(set)) return;
        SetSlicerState(d.Item.Name, x => x with { Pending = set });
    }

    private void EndSlicerDrag(bool commit)
    {
        var d = _slicerDrag;
        _slicerDrag = null;
        if (d is not { } drag) return;
        var state = StateOf(drag.Item);
        var piece = PieceNow(drag.Item);
        SetSlicerState(drag.Item.Name, static x => x with { Pending = null, PendingRange = null });
        if (!commit || drag.Part == SlicerPart.Track) return;
        if (piece is SlicerPiece s && state.Pending is { } chosen) ChooseInSlicer(drag.Item, s, chosen);
        else if (piece is TimelinePiece t && state.PendingRange is var (from, to)) ChooseInTimeline(drag.Item, t.StartOf(from), t.EndOf(to));
    }

    private void ChooseInSlicer(SheetDrawing d, SlicerPiece s, IReadOnlySet<int> chosen)
    {
        if (SlicerArt.SlicerOf(Sheet!, d.Name) is not { } slicer) return;
        // none is the same as all
        int[] items = chosen.Count == 0 || chosen.Count == s.Buttons.Count ? [] : [.. chosen.Order().Select(i => s.Buttons[i].Item)];
        if (items.Length == 0 && !s.IsFiltered || items.Length > 0 && items.ToHashSet().SetEquals(s.Buttons.Where(static b => b.Selected).Select(static b => b.Item))) return;
        EditPivot(null, () => Editor.SelectInSlicer(slicer, items));
        KeepObject(d);
    }

    private void ChooseInTimeline(SheetDrawing d, DateTime? from, DateTime? to)
    {
        if (SlicerArt.TimelineOf(Sheet!, d.Name) is not { } line) return;
        EditPivot(null, () => Editor.SelectInTimeline(line, from, to));
        KeepObject(d);
    }

    /// <summary>The slicer stays selected although the cells under it changed.</summary>
    private void KeepObject(SheetDrawing d)
    {
        if (_surface.SelectedObject is null && ((IEnumerable<SheetDrawing>)Sheet!.Drawings).FirstOrDefault(x => x.Name == d.Name && x.Kind == d.Kind) is { } now) SelectObject(now);
    }

    /// <summary>"Clear filter" of a slicer or timeline.</summary>
    private void ClearSlicer(SheetDrawing d)
    {
        if (d.Kind == DrawingKind.Timeline)
        {
            if (PieceNow(d) is TimelinePiece { Filter.From: not null }) ChooseInTimeline(d, null, null);
        }
        else if (SlicerArt.SlicerOf(Sheet!, d.Name) is { } s && PieceNow(d) is SlicerPiece { IsFiltered: true })
        {
            EditPivot(null, () => Editor.SelectInSlicer(s, []));
            KeepObject(d);
        }
    }

    private void ChooseLevel(SheetDrawing d)
    {
        if (SlicerArt.TimelineOf(Sheet!, d.Name) is not { } line) return;
        var place = _surface.PlaceOf(d.Anchor);
        var m = new ContextMenu { PlacementTarget = _surface, Placement = PlacementMode.Bottom, PlacementRectangle = _surface.ToDips(_surface.OnView(new Rect(place.Right - 90 * _surface.Scale, place.Y, 80 * _surface.Scale, 55 * _surface.Scale))) };
        foreach (var level in Enum.GetValues<TimelineLevel>())
        {
            var i = Item("pivot.timeline." + level.ToString().ToLowerInvariant(), () => SetLevel(line, level));
            i.IsChecked = line.Level == level;
            m.Items.Add(i);
        }
        Open(m);
    }

    internal void SetLevel(SheetTimeline line, TimelineLevel level)
    {
        SetSlicerState(line.Name, static s => s with { Scroll = -1 }); // the chosen stretch comes into view
        EditPivot(null, () => Editor.SetTimeline(Sheet!, line with { Level = level, ScrolledTo = null }));
    }

    /// <summary>Lights up what the mouse is over.</summary>
    private Cursor? HoverSlicer(SheetDrawing? d, Point pixels)
    {
        if (_overSlicer is { } old && old != d?.Name) SetSlicerState(old, static s => s with { Over = SlicerPart.None, OverIndex = -1 });
        _overSlicer = null;
        if (d is null || !SlicerArt.Is(d) || SlicersAreFixed(d)) return null;
        _overSlicer = d.Name;
        var p = InSlicer(d, pixels);
        var (part, index) = PieceNow(d) switch { SlicerPiece s => s.At(p), TimelinePiece t => t.At(p), _ => (SlicerPart.None, -1) };
        SetSlicerState(d.Name, s => s with { Over = part, OverIndex = index });
        return part switch { SlicerPart.None or SlicerPart.Head => null, SlicerPart.HandleFrom or SlicerPart.HandleTo => Cursors.SizeWE, SlicerPart.Track => Cursors.Arrow, _ => Cursors.Hand };
    }

    /// <summary>The wheel over a slicer with more buttons than room scrolls it, not the sheet.</summary>
    private bool WheelSlicer(Point pixels, int delta)
    {
        if (Sheet is not { } sheet || sheet.Slicers.Count + sheet.Timelines.Count == 0 || _surface.ObjectAt(pixels).Item is not { } d || !SlicerArt.Is(d)) return false;
        switch (PieceNow(d))
        {
            case SlicerPiece { MaxScroll: > 0 } s: SetSlicerState(d.Name, x => x with { Scroll = Math.Clamp(s.FirstRow - Math.Sign(delta) * Math.Max(1, Math.Min(3, s.RowsInView - 1)), 0, s.MaxScroll) }); return true;
            case TimelinePiece { MaxScroll: > 0 } t: SetSlicerState(d.Name, x => x with { Scroll = Math.Clamp(t.Scroll - Math.Sign(delta) * t.PeriodWidth * 2, 0, t.MaxScroll) }); return true;
        }
        return false;
    }

    // ───────────── keyboard ─────────────

    /// <summary>Keys for a selected slicer.</summary>
    private bool SlicerKey(SheetDrawing d, Key key, bool shift, bool ctrl, bool alt)
    {
        if (!SlicerArt.Is(d) || SlicersAreFixed(d)) return false;
        if (alt && key is Key.C or Key.S)
        {
            if (key == Key.C) ClearSlicer(d);
            else if (d.Kind == DrawingKind.Slicer) SetSlicerState(d.Name, static s => s with { Several = !s.Several });
            return true;
        }
        var state = StateOf(d);
        var piece = PieceNow(d);
        var (count, columns) = piece switch { SlicerPiece s => (s.Buttons.Count, s.Columns), TimelinePiece t => (t.Count, 1), _ => (0, 1) };
        if (count == 0) return false;
        if (state.Focus < 0)
        {
            if (key is not (Key.Enter or Key.Space or Key.F2)) return false;
            GoTo(piece is SlicerPiece s ? Math.Max(0, s.Buttons.ToList().FindIndex(static b => b.Selected)) : (piece as TimelinePiece)?.Chosen?.From ?? 0);
            return true;
        }
        switch (key)
        {
            case Key.Escape: SetSlicerState(d.Name, static s => s with { Focus = -1 }); TellObject(); return true;
            case Key.Left: GoTo(state.Focus - 1); return true;
            case Key.Right: GoTo(state.Focus + 1); return true;
            case Key.Up: GoTo(state.Focus - columns); return true;
            case Key.Down: GoTo(state.Focus + columns); return true;
            case Key.Home: GoTo(0); return true;
            case Key.End: GoTo(count - 1); return true;
            case Key.Enter or Key.Space:
                var from = shift && _slicerAnchor >= 0 ? _slicerAnchor : state.Focus;
                if (!shift) _slicerAnchor = state.Focus;
                _slicerDrag = (d, SlicerPart.Button, state.Focus, from);
                _slicerAdds = ctrl || state.Several;
                PendSlicer(state.Focus);
                EndSlicerDrag(commit: true);
                TellObject();
                return true;
        }
        return key is Key.PageUp or Key.PageDown or Key.Tab;

        void GoTo(int to)
        {
            to = Math.Clamp(to, 0, count - 1);
            SetSlicerState(d.Name, s => s with
            {
                Focus = to, Scroll = piece switch
                {
                    SlicerPiece x => Math.Clamp(x.FirstRow, Math.Max(0, to / columns - x.RowsInView + 1), to / columns), TimelinePiece t => Math.Clamp(t.Scroll, Math.Max(0, (to + 1) * t.PeriodWidth - t.View), to * t.PeriodWidth), _ => s.Scroll,
                },
            });
            TellObject();
        }
    }

    private void TellObject()
    {
        if (System.Windows.Automation.Peers.UIElementAutomationPeer.FromElement(this) is WorkbookPeer peer) peer.ActiveCellChanged();
    }

    /// <summary>What a screen reader says of the selected slicer: its name, the button the keyboard is on, whether it is chosen.</summary>
    internal string? SpokenSlicer
    {
        get
        {
            if (_surface.SelectedObject is not { } d || !SlicerArt.Is(d)) return null;
            var focus = StateOf(d).Focus;
            return PieceNow(d) switch
            {
                SlicerPiece s when focus >= 0 && focus < s.Buttons.Count => $"{s.Caption}, {s.Buttons[focus].Text}, {_l[s.Buttons[focus].Selected ? "pivot.slicer.on" : "pivot.slicer.off"]}",
                SlicerPiece s => $"{_l["pivot.slicer"]} {s.Caption}, " + (s.IsFiltered ? string.Join(", ", s.Buttons.Where(static b => b.Selected).Take(12).Select(static b => b.Text)) : _l["pivot.slicer.all"]),
                TimelinePiece t => $"{_l["pivot.timeline"]} {t.Caption}, {(focus >= 0 ? t.StartOf(focus).ToString("d", _l.Culture) : t.Selection)}", _ => d.Name,
            };
        }
    }

    // ───────────── making, settings ─────────────

    /// <summary>"Insert slicers" (or timelines): check marks for the fields.</summary>
    internal void OpenSlicers(bool timeline)
    {
        if (ActivePivot is not { } t) return;
        var fields = Enumerable.Range(0, t.Fields.Count).Where(f => !t.Cache.Fields[f].IsCalculated && (!timeline || t.Cache.HasOnlyDates(f))).ToArray();
        if (fields.Length == 0)
        {
            Say(timeline ? "pivot.no.NeedsDates" : "pivot.no.NothingToDo");
            return;
        }
        var list = FormFields.Checks(fields.Select(f => (t.NameOf(f), fields.Length == 1)), 280, Math.Clamp(14 + fields.Length * 26, 90, 260));
        AskPivot(_l[timeline ? "pivot.insertTimeline" : "pivot.insertSlicer"], [new FormCustom("fields", _l["pivot.pane.list"], list, () => FormFields.Checked(list)) { Wide = true }], t,
            v => PutSlicers(t, [.. ((IReadOnlyList<int>)v["fields"]).Select(i => fields[i])], timeline), check: v => ((IReadOnlyList<int>)v["fields"]).Count == 0 ? _l["pivot.chooseField"] : null);
    }

    internal void AddSlicers(IReadOnlyList<int> fields, bool timeline)
    {
        if (PanePivot is { } t) EditPivot(t, () => PutSlicers(t, fields, timeline));
    }

    private void PutSlicers(PivotTable t, IReadOnlyList<int> fields, bool timeline)
    {
        if (_book!.Pivot(t.Key) is not { } place) return;
        string? last = null;
        Together(timeline ? "Edit.SlicerTimeline" : "Edit.Slicer", () =>
        {
            foreach (var (field, i) in fields.Select(static (f, i) => (f, i)))
            {
                var at = BesideReport(place, timeline ? 262.5 : 144, timeline ? 108.75 : 187.5, i);
                last = timeline ? Editor.AddTimeline(t, field, place.Sheet, at).Name : Editor.AddSlicer(t, field, place.Sheet, at).Name;
            }
        });
        if (last is not null && ((IEnumerable<SheetDrawing>)Sheet!.Drawings).FirstOrDefault(d => d.Name == last) is { } made) SelectObject(made);
    }

    /// <summary>A free place right of the report when it is in view there, else in the middle of the view. Sizes in points.</summary>
    private DrawingAnchor BesideReport(PivotPlace place, double width, double height, int index)
    {
        if (!ReferenceEquals(place.Sheet, Sheet)) return InTheMiddle(width, height);
        double w = width * 96 / 72 * _surface.Scale, h = height * 96 / 72 * _surface.Scale, step = 18 * _surface.Scale * index;
        var l = _surface.Layout;
        double x = l.Columns.Offset(place.Range.Right + 1) + 20 * _surface.Scale + step, y = Math.Max(l.Rows.Offset(place.Range.Top), l.MainRows.Scroll) + 8 * _surface.Scale + step;
        // not over the ones that are there
        foreach (var d in place.Sheet.Drawings)
            if (!d.Hidden && _surface.PlaceOf(d.Anchor) is var r && r.IntersectsWith(new Rect(x, y, w, h))) x = r.Right + 10 * _surface.Scale;
        if (x + w > l.MainColumns.Scroll + l.MainColumns.Length)
        {
            // no room at the right: under the report, when that is in view
            (x, y) = (l.Columns.Offset(place.Range.Left) + step + 8 * _surface.Scale, l.Rows.Offset(place.Range.Bottom + 1) + 12 * _surface.Scale + step);
            foreach (var d in place.Sheet.Drawings)
                if (!d.Hidden && _surface.PlaceOf(d.Anchor) is var r && r.IntersectsWith(new Rect(x, y, w, h))) x = r.Right + 10 * _surface.Scale;
            if (y + h / 2 > l.MainRows.Scroll + l.MainRows.Length || x + w > l.MainColumns.Scroll + l.MainColumns.Length) return InTheMiddle(width, height);
        }
        return _surface.AnchorAt(new DrawingAnchor(AnchorKind.TwoCell, default, default, 0, 0), new Rect(Math.Round(x), Math.Round(y), w, h));
    }

    private DrawingAnchor ChartPlace(PivotPlace place) => BesideReport(place, 360, 216, 0);

    public SheetSlicer? SelectedSlicer => _surface.SelectedObject is { Kind: DrawingKind.Slicer } d ? SlicerArt.SlicerOf(Sheet!, d.Name) : null;

    public SheetTimeline? SelectedTimeline => _surface.SelectedObject is { Kind: DrawingKind.Timeline } d ? SlicerArt.TimelineOf(Sheet!, d.Name) : null;

    /// <summary>The heading of the selected slicer or timeline as it is shown.</summary>
    public string? SelectedCaption => SelectedSlicer is { } s ? s.Caption ?? SlicerArt.FilterOf(_book!, s)?.FieldName : SelectedTimeline is { } t ? t.Caption ?? SlicerArt.FilterOf(_book!, t)?.FieldName : null;

    /// <summary>The clicks in the selected slicer add up.</summary>
    public bool ChoosesSeveral => _surface.SelectedObject is { Kind: DrawingKind.Slicer } d && StateOf(d).Several;

    public void ToggleSeveral()
    {
        if (_surface.SelectedObject is not { Kind: DrawingKind.Slicer } d) return;
        SetSlicerState(d.Name, static s => s with { Several = !s.Several });
        SelectionChanged?.Invoke();
    }

    public void ChangeSlicer(Func<SheetSlicer, SheetSlicer> change)
    {
        if (SelectedSlicer is { } s && change(s) is var next && next != s) EditPivot(null, () => Editor.SetSlicer(Sheet!, next));
    }

    public void ChangeTimeline(Func<SheetTimeline, SheetTimeline> change)
    {
        if (SelectedTimeline is { } s && change(s) is var next && next != s) EditPivot(null, () => Editor.SetTimeline(Sheet!, next));
    }

    /// <summary>"Slicer settings".</summary>
    internal void OpenSlicerSettings()
    {
        if (SelectedSlicer is not { } s || SlicerArt.FilterOf(_book!, s) is not { } f) return;
        AskPivot(_l["pivot.slicer.settings"],
        [
            new FormNote(_l.Format("pivot.field.source", f.FieldName)), new FormText("caption", _l["pivot.slicer.caption"], s.Caption ?? f.FieldName), new FormCheck("showCaption", _l["pivot.slicer.showCaption"], s.ShowCaption),
            Pick("order", _l["sort.order"], FormFields.Combo([_l["pivot.filter.az"], _l["pivot.filter.za"]], f.Descending ? 1 : 0, 250)), new FormCheck("customLists", _l["pivot.set.customLists"], f.SortByCustomLists),
            Pick("cross", _l["pivot.slicer.cross"], FormFields.Combo([_l["pivot.slicer.cross.top"], _l["pivot.slicer.cross.mark"], _l["pivot.slicer.cross.none"]], (int)f.CrossFilter, 250)), new FormCheck("missing", _l["pivot.slicer.missing"], f.ShowMissing),
        ], null, v => Together("Edit.Slicer", () =>
        {
            var caption = Given(v["caption"]);
            var look = s with { Caption = caption == f.FieldName ? null : caption, ShowCaption = (bool)v["showCaption"] };
            if (look != s) Editor.SetSlicer(Sheet!, look);
            var next = f with { Descending = (int)v["order"] == 1, SortByCustomLists = (bool)v["customLists"], CrossFilter = (SlicerCrossFilter)(int)v["cross"], ShowMissing = (bool)v["missing"] };
            if (next != f) Editor.SetSlicerFilter(next);
        }));
    }

    /// <summary>"Report connections": of the selected slicer to the reports with the same data.</summary>
    internal void OpenSlicerConnections()
    {
        var slicer = SelectedSlicer is { } s ? SlicerArt.FilterOf(_book!, s) : null;
        var line = SelectedTimeline is { } t ? SlicerArt.FilterOf(_book!, t) : null;
        if (slicer is null && line is null) return;
        var (cache, connected) = slicer is not null ? (slicer.Cache, slicer.Tables) : (line!.Cache, line.Tables);
        var tables = _book!.PivotTables.Where(p => p.Table.Cache.Id == cache).ToArray();
        var list = FormFields.Checks(tables.Select(p => ($"{p.Table.Name}  ({p.Sheet.Name})", connected.IndexOf(k => k == p.Table.Key) >= 0)), 320, 170);
        AskPivot(_l["pivot.connections"], [new FormNote(_l["pivot.connections.note"]), new FormCustom("tables", _l["pivot.connections"], list, () => FormFields.Checked(list)) { Wide = true }], null, v =>
        {
            int[] keys = [.. ((IReadOnlyList<int>)v["tables"]).Select(i => tables[i].Table.Key)];
            if (slicer is not null) Editor.SetSlicerFilter(slicer with { Tables = keys });
            else Editor.SetTimelineFilter(line! with { Tables = keys });
        });
    }

    /// <summary>"Filter connections" of a report: which slicers and timelines filter it.</summary>
    internal void OpenPivotConnections()
    {
        if (ActivePivot is not { } t) return;
        var slicers = _book!.SlicerFilters.Where(f => f.Cache == t.Cache.Id).ToArray();
        var lines = _book.TimelineFilters.Where(f => f.Cache == t.Cache.Id).ToArray();
        if (slicers.Length + lines.Length == 0)
        {
            Say("pivot.connections.none");
            return;
        }
        var list = FormFields.Checks(slicers.Select(f => ($"{_l["pivot.slicer"]}: {f.FieldName}", f.Tables.IndexOf(k => k == t.Key) >= 0)).Concat(lines.Select(f => ($"{_l["pivot.timeline"]}: {f.FieldName}", f.Tables.IndexOf(k => k == t.Key) >= 0))), 320, 170);
        AskPivot(_l["pivot.filterConnections"], [new FormCustom("filters", _l["pivot.filterConnections"], list, () => FormFields.Checked(list)) { Wide = true }], t, v => Together("Edit.Slicer", () =>
        {
            var on = (IReadOnlyList<int>)v["filters"];
            for (var i = 0; i < slicers.Length + lines.Length; i++)
            {
                var tables = i < slicers.Length ? slicers[i].Tables : lines[i - slicers.Length].Tables;
                var was = tables.IndexOf(k => k == t.Key) >= 0;
                if (was == on.Contains(i)) continue;
                tables = was ? tables.Where(k => k != t.Key) : tables.Add(t.Key);
                if (i < slicers.Length) Editor.SetSlicerFilter(slicers[i] with { Tables = tables });
                else Editor.SetTimelineFilter(lines[i - slicers.Length] with { Tables = tables });
            }
        }));
    }

    private List<object> SlicerMenu(SheetDrawing d)
    {
        var can = !SlicersAreFixed(d);
        List<object> m = [];
        var filtered = PieceNow(d) is SlicerPiece { IsFiltered: true } or TimelinePiece { Filter.From: not null };
        m.Add(Item("pivot.slicer.clear", () => ClearSlicer(d), "Alt+C", can && filtered));
        if (d.Kind == DrawingKind.Slicer)
        {
            var several = Item("pivot.slicer.several", () => SetSlicerState(d.Name, static s => s with { Several = !s.Several }), "Alt+S", can);
            several.IsChecked = StateOf(d).Several;
            m.Add(several);
        }
        m.Add(Item("pivot.connections.do", OpenSlicerConnections, null, can));
        m.Add(new Separator());
        m.Add(Item("object.front", () => OrderObject(true), null, can));
        m.Add(Item("object.back", () => OrderObject(false), null, can));
        m.Add(new Separator());
        if (d.Kind == DrawingKind.Slicer) m.Add(Item("pivot.slicer.settings.do", OpenSlicerSettings, null, can));
        m.Add(Item("object.delete", () => DeleteObject(d), "Del", can));
        return m;
    }

    /// <summary>The report on this sheet the selected slicer filters: its fields stay in view while buttons are clicked, so nothing on the sheet moves.</summary>
    private PivotTable? FilteredPivot
    {
        get
        {
            if (_surface.SelectedObject is not { } d || !SlicerArt.Is(d)) return null;
            var tables = SelectedSlicer is { } s ? SlicerArt.FilterOf(_book!, s)?.Tables : SelectedTimeline is { } t ? SlicerArt.FilterOf(_book!, t)?.Tables : null;
            foreach (var key in tables ?? default)
                if (_book!.Pivot(key) is { } p && ReferenceEquals(p.Sheet, Sheet)) return p.Table;
            return null;
        }
    }

    // ───────────── pivot charts ─────────────

    /// <summary>The report behind the selected drawing: a pivot chart, or a slicer with only one report.</summary>
    private PivotTable? PivotOfDrawing(SheetDrawing d) => d.Kind == DrawingKind.Chart && _book is not null ? PivotOfChart(d)?.Table : null;
}
