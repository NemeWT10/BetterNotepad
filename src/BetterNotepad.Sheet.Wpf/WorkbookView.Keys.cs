using System.Windows.Input;
using BetterNotepad.Sheet.Wpf.Selecting;

namespace BetterNotepad.Sheet.Wpf;

/// <summary>Excel's keys on the sheet (nothing with Ctrl + Alt + letter: those type Polish letters).</summary>
public sealed partial class WorkbookView
{
    private bool _endMode, _extendMode, _altDown;
    /// <summary>Where Tab started: Enter goes back under that column.</summary>
    private (CellRef At, int Column)? _tabRun;

    protected override void OnKeyDown(KeyEventArgs e)
    {
        base.OnKeyDown(e);
        if (e.Handled || _state is null || IsEditing || !ReferenceEquals(Keyboard.FocusedElement, this)) return;
        var key = e.Key == Key.System ? e.SystemKey : e.Key;
        var mods = Keyboard.Modifiers;
        if (BelongsToApp(key, mods)) return;
        e.Handled = HandleKey(key, mods.HasFlag(ModifierKeys.Shift), mods.HasFlag(ModifierKeys.Control), mods.HasFlag(ModifierKeys.Alt));
    }

    protected override void OnTextInput(TextCompositionEventArgs e)
    {
        base.OnTextInput(e);
        if (e.Handled || _state is null || IsEditing || e.Text.Length == 0 || char.IsControl(e.Text[0]) || !ReferenceEquals(Keyboard.FocusedElement, this)) return;
        e.Handled = true;
        if (Overlay is not null) return;
        if (_surface.SelectedObject is not null) TypeIntoShape(e.Text);
        else BeginEdit(e.Text);
    }

    /// <summary>A shortcut the user gave to a command of the app. Moving around always stays here.</summary>
    internal bool BelongsToApp(Key key, ModifierKeys mods) =>
        _options.AppKey is { } app && ((mods & (ModifierKeys.Control | ModifierKeys.Alt)) != 0 || key is >= Key.F1 and <= Key.F12)
        && key is not (Key.Up or Key.Down or Key.Left or Key.Right or Key.PageUp or Key.PageDown or Key.Home or Key.End or Key.LeftCtrl or Key.RightCtrl or Key.LeftAlt or Key.RightAlt
            or Key.LeftShift or Key.RightShift) && app(key, mods);

    /// <summary>A key while no cell is edited; false when it means nothing here.</summary>
    internal bool HandleKey(Key key, bool shift, bool ctrl, bool alt)
    {
        if (Overlay is { } over)
        {
            var mods = (shift ? ModifierKeys.Shift : 0) | (ctrl ? ModifierKeys.Control : 0) | (alt ? ModifierKeys.Alt : 0);
            return over.Key(key, mods) || !alt && ScrollByKey(key, ctrl);
        }
        if (_text is not null) return TextKey(key, shift, ctrl, alt);
        if (_picking is not null)
        {
            // only what selects
            if (PickKey(key)) return true;
            if (!(key is Key.Up or Key.Down or Key.Left or Key.Right or Key.PageUp or Key.PageDown or Key.Home or Key.End && !alt || key is Key.A or Key.Space && ctrl || key == Key.Space && shift)) return true;
        }
        if (_state!.Content.IsChart && !(ctrl && key is Key.PageUp or Key.PageDown or Key.Z or Key.Y) && key != Key.F11) return false;
        _altDown = alt;
        if (_surface.SelectedObject is { } item && ObjectKey(item, key, shift, ctrl)) return true;
        shift |= _extendMode && key is Key.Up or Key.Down or Key.Left or Key.Right or Key.PageUp or Key.PageDown or Key.Home or Key.End;
        var s = Selection!;
        switch (key)
        {
            case Key.Up or Key.Down or Key.Left or Key.Right or Key.PageUp or Key.PageDown or Key.Home or Key.End:
                if (alt && key == Key.Down) return OpenPivotFilterHere() || OpenDropDown();
                if (ctrl && key is Key.PageUp or Key.PageDown && !alt)
                {
                    ShowNextSheet(key == Key.PageUp ? -1 : 1);
                    return true;
                }
                if (alt && shift && key is Key.Left or Key.Right)
                {
                    if (GroupPivotByKey(key == Key.Right)) return true;
                    GroupSelected(key == Key.Right ? 1 : -1);
                    return true;
                }
                return MoveByKey(key, shift, ctrl, alt);
            case Key.Enter when ctrl && !shift: return false;
            case Key.Enter: StepAfterEnter(shift); return true;
            case Key.Tab when !ctrl: StepAfterTab(shift); return true;
            case Key.F2 when shift: RequestDialog("comment"); return true;
            case Key.F2: EditSelected(); return true;
            case Key.F3 when !alt && !shift && !ctrl && _search is not null: StepFind(1); return true;
            case Key.F4 when shift: StepFind(ctrl ? -1 : 1); return true;
            case Key.F7 when !ctrl && !alt && !shift && CanSpell: CheckSpelling(); return true;
            case Key.F6 when !ctrl && !alt && !shift && _goal is { } goal: goal.MoveFocus(new TraversalRequest(FocusNavigationDirection.First)); return true;
            case Key.F6 when !ctrl && !alt:
                if (shift || !VisitHint(shown: true) && !EnterPane()) _tabs.Enter();
                return true;
            case Key.F10 when alt && shift: VisitHint(shown: false); return true;
            case Key.Apps or Key.F10 when key == Key.Apps || shift && !ctrl && !alt: OpenMenuByKey(); return true;
            case Key.F8: _extendMode = !_extendMode; return true;
            case Key.F9: Recalculate(); return true;
            case Key.F11 when shift: AddSheet(); return true;
            case Key.F5 when alt && ActivePivot is not null: RefreshPivot(); return true;
            case Key.F5 when ctrl && alt: RefreshAllPivots(); return true;
            case Key.F5: RequestDialog("goTo"); return true;
            case Key.F3 when shift: RequestDialog("insertFunction"); return true;
            case Key.F3 when ctrl: RequestDialog("names"); return true;
            case Key.Escape:
                _extendMode = _endMode = false;
                if (_painter is not null) StopPainter();
                else if (_goal is not null) CloseGoal(keep: false);
                else if (_chip is not null) CloseChip();
                else ClearCopied();
                return true;
            case Key.Delete when !ctrl:
                if (!DeletesPivot()) ClearSelected(ClearParts.Contents);
                return true;
            case Key.Back when ctrl: Reveal(s.Active); return true;
            case Key.Back: BeginEdit(""); return true;
            case Key.Space when ctrl && shift: s.SelectAll(); return true;
            case Key.Space when ctrl: s.SelectWhole(columns: true); return true;
            case Key.Space when shift: s.SelectWhole(columns: false); return true;
            case Key.Add or Key.OemPlus when ctrl && (shift || key == Key.Add): InsertSelected(); return true;
            case Key.Subtract or Key.OemMinus when ctrl: DeleteSelected(); return true;
            case Key.OemPlus when alt && !ctrl: AutoSum(); return true;
            case Key.Multiply when ctrl: s.SelectRegion(); return true;
        }
        if (!ctrl || alt) return false;
        switch (key)
        {
            case Key.A when !shift: s.SelectRegionOrAll(); return true;
            case Key.C when !shift: Copy(); return true;
            case Key.X when !shift: Cut(); return true;
            case Key.V when shift: Paste(PasteKind.Values); return true;
            case Key.V: Paste(); return true;
            case Key.Z when !shift: Undo(); return true;
            case Key.Y or Key.Z: Redo(); return true;
            case Key.D when !shift: Fill(FillDirection.Down); return true;
            case Key.R when !shift: Fill(FillDirection.Right); return true;
            case Key.E when !shift: FillByExample(); return true;
            case Key.B when !shift: Format("bold"); return true;
            case Key.I when !shift: Format("italic"); return true;
            case Key.U when !shift: Format("underline"); return true;
            case Key.D5 or Key.NumPad5 when !shift: Format("strike"); return true;
            case Key.D1 or Key.NumPad1 when !shift: RequestDialog("formatCells"); return true;
            case Key.D9 when shift: HideSelected(rows: true, hide: false); return true;
            case Key.D9: HideSelected(rows: true, hide: true); return true;
            case Key.D0 when shift: HideSelected(rows: false, hide: false); return true;
            case Key.D0: HideSelected(rows: false, hide: true); return true;
            case Key.D8 when shift: s.SelectRegion(); return true;
            case Key.D1 or Key.D2 or Key.D3 or Key.D4 or Key.D5 or Key.D6 when shift: NumberFormatKey(key - Key.D0); return true;
            case Key.D7 when shift: Format("outline"); return true;
            case Key.Oem3 when shift: NumberFormatKey(0); return true;
            case Key.Oem3: ShowsFormulas = !ShowsFormulas; return true;
            case Key.Oem1: InsertNow(time: shift); return true;
            case Key.OemPeriod when !shift: s.NextCorner(); return true;
            case Key.L when shift: ToggleFilter(); return true;
            case Key.F or Key.H or Key.G or Key.K or Key.T when !shift:
                RequestDialog(key switch { Key.F => "find", Key.H => "replace", Key.G => "goTo", Key.K => "link", _ => "makeTable" });
                return true;
        }
        return false;
    }

    /// <summary>Under an overlay the keys that move the active cell move the sheet instead.</summary>
    private bool ScrollByKey(Key key, bool ctrl)
    {
        var l = _surface.Layout;
        Geometry.Track r = l.MainRows, c = l.MainColumns;
        if (Mirrored) key = key switch { Key.Left => Key.Right, Key.Right => Key.Left, _ => key };
        if (ctrl && key is Key.PageUp or Key.PageDown)
        {
            ShowNextSheet(key == Key.PageUp ? -1 : 1);
            return true;
        }
        StopScrolling();
        var end = UsedArea ?? default;
        var moved = key switch
        {
            Key.Up => r.ScrollTo(ctrl ? 0 : r.Axis.Offset(Math.Max(r.From, r.Axis.Previous(r.FirstVisible)))),
                Key.Down => r.ScrollTo(r.Axis.Offset(ctrl ? end.Bottom : Math.Max(r.FirstVisible, r.Axis.Next(r.FirstVisible)))),
            Key.Left => c.ScrollTo(ctrl ? 0 : c.Axis.Offset(Math.Max(c.From, c.Axis.Previous(c.FirstVisible)))),
                Key.Right => c.ScrollTo(c.Axis.Offset(ctrl ? end.Right : Math.Max(c.FirstVisible, c.Axis.Next(c.FirstVisible)))),
            Key.PageUp => r.ScrollTo(r.Scroll - r.Length), Key.PageDown => r.ScrollTo(r.Scroll + r.Length), Key.Home => c.ScrollTo(0) | (ctrl && r.ScrollTo(0)),
                Key.End when ctrl => c.ScrollTo(c.Axis.Offset(end.Right)) | r.ScrollTo(r.Axis.Offset(end.Bottom)), _ => false,
        };
        if (moved) _surface.ScrollMoved();
        return key is Key.Up or Key.Down or Key.Left or Key.Right or Key.PageUp or Key.PageDown or Key.Home or Key.End;
    }

    /// <summary>Arrows, Page Up / Down, Home, End.</summary>
    private bool MoveByKey(Key key, bool shift, bool ctrl, bool alt)
    {
        var s = Selection!;
        var l = _surface.Layout;
        var toEdge = ctrl || _endMode;
        _tabRun = null;
        if (key == Key.End && !ctrl)
        {
            _endMode = !_endMode;
            return true;
        }
        _endMode = false;
        if (key == Key.Left && Mirrored) key = Key.Right;
        else if (key == Key.Right && Mirrored) key = Key.Left;
        switch (key)
        {
            case Key.Up: s.Move(-1, 0, shift, toEdge); break;
            case Key.Down: s.Move(1, 0, shift, toEdge); break;
            case Key.Left: s.Move(0, -1, shift, toEdge); break;
            case Key.Right: s.Move(0, 1, shift, toEdge); break;
            case Key.PageUp or Key.PageDown:
                var forward = key == Key.PageDown;
                var t = alt ? l.MainColumns : l.MainRows;
                var page = Math.Max(1, t.Axis.VisibleCount(t.FirstVisible, t.LastWhole) - 1);
                // the view and the cell move by the same distance, so the cell stays where it was on the screen
                var first = t.FirstVisible;
                for (var i = 0; i < page && (forward ? t.Axis.Next(first) : t.Axis.Previous(first)) is var n && n >= t.From; i++) first = n;
                StopScrolling();
                if (t.ScrollTo(t.Axis.Offset(first))) _surface.ScrollMoved();
                s.MovePage(alt ? 0 : forward ? page : -page, alt ? forward ? page : -page : 0, shift);
                break;
            case Key.Home:
                var home = new CellRef(ctrl ? l.MainRows.Axis.NearestVisible(l.MainRows.From) : (shift ? s.Cursor : s.Active).Row, l.MainColumns.Axis.NearestVisible(l.MainColumns.From));
                if (shift) s.ExtendTo(home);
                else s.Select(home);
                break;
            case Key.End:
                var used = UsedArea is { } u ? new CellRef(u.Bottom, u.Right) : default;
                if (shift) s.ExtendTo(used);
                else s.Select(used);
                break;
            default: return false;
        }
        Reveal(shift ? s.Cursor : s.Active);
        return true;
    }

    private void StepAfterEnter(bool back)
    {
        var s = Selection!;
        if (s.IsSingleCell && !back && _tabRun is { } run && run.At == s.Active)
        {
            // after a row typed with Tab, Enter begins the next one
            _tabRun = null;
            s.Select(new CellRef(Math.Max(0, _state!.Content.Rows.Next(s.Active.Row)), run.Column));
        }
        else s.Cycle(byColumn: false, back);
        Reveal(s.Active);
    }

    private void StepAfterTab(bool back)
    {
        var s = Selection!;
        var start = _tabRun is { } run && run.At == s.Active ? run.Column : s.Active.Column;
        s.Cycle(byColumn: true, back);
        _tabRun = s.IsSingleCell ? (s.Active, Math.Min(start, s.Active.Column)) : null;
        Reveal(s.Active);
    }

    /// <summary>
    /// Alt + Shift + F10: the keyboard goes to what can be clicked beside the cell, the note about the last input or the card of the
    /// cell, which opens for it. F6 goes there only when something is shown already.
    /// </summary>
    private bool VisitHint(bool shown)
    {
        _visit = null;
        foreach (var chip in new[] { _chip, _columnChip })
            if (chip is { Visibility: System.Windows.Visibility.Visible } && (_visit = Controls.KeyboardVisit.Begin(chip, Leave)) is not null) return true;
        if (_card is null && !shown) ShowCard(Selection!.Active);
        if (_card?.Child is not System.Windows.FrameworkElement card) return false;
        _cardTimer?.Stop();
        _visit = Controls.KeyboardVisit.Begin(card, Leave);
        return _visit is not null;

        void Leave(Key key)
        {
            if (key == Key.F6) _tabs.Enter();
            else
            {
                CloseCard();
                Focus();
            }
        }
    }

    private Controls.KeyboardVisit? _visit;

    /// <summary>The menu key: the same menu as with the right button, beside the active cell or the selected drawing.</summary>
    private void OpenMenuByKey()
    {
        CloseHover();
        var item = _surface.SelectedObject;
        if (item is null) Reveal(Selection!.Active);
        _surface.UpdateLayout();
        var a = Selection!.Active;
        var place = item is null ? _surface.CellRect(_state!.Content.MergeAt(a.Row, a.Column) ?? new CellRange(a)) : _surface.CellRect(new CellRange(item.Anchor.From.Row, item.Anchor.From.Column,
            item.Anchor.From.Row, item.Anchor.From.Column));
        var menu = new System.Windows.Controls.ContextMenu { PlacementTarget = _surface, Placement = System.Windows.Controls.Primitives.PlacementMode.Bottom,
            PlacementRectangle = _surface.ToDips(place) };
        foreach (var i in _text is not null ? TextMenu() : item is null ? PivotMenu() ?? CellMenu() : ObjectMenu(item)) menu.Items.Add(i);
        Open(menu);
    }

    private bool ObjectKey(SheetDrawing item, Key key, bool shift, bool ctrl)
    {
        if (SlicerKey(item, key, shift, ctrl, _altDown)) return true;
        if (IsCropping)
        {
            if (key is not (Key.Escape or Key.Enter)) return key is Key.Delete or Key.Back or Key.Tab or Key.Up or Key.Down or Key.Left or Key.Right;
            EndCrop(apply: key == Key.Enter);
            return true;
        }
        switch (key)
        {
            case Key.Escape:
                _surface.SelectedObject = null;
                AfterSelection();
                return true;
            case Key.Delete or Key.Back: DeleteObject(item); return true;
            case Key.Enter or Key.F2 when !shift && !ctrl && HoldsText(item):
                BeginText(item);
                return true;
            case Key.Up or Key.Down or Key.Left or Key.Right when !_readOnly:
                // by a pixel with Ctrl, else by a visible step
                var step = (ctrl ? 1 : 8) * _surface.Scale;
                var frame = _surface.FrameOf(item);
                double x = key == Key.Left ? -step : key == Key.Right ? step : 0, y = key == Key.Up ? -step : key == Key.Down ? step : 0;
                MoveObject(item, frame with { Box = System.Windows.Rect.Offset(frame.Box, Math.Max(-frame.Place.X, Mirrored ? -x : x), Math.Max(-frame.Place.Y, y)) });
                return true;
            case Key.Tab:
                var all = Sheet!.Drawings;
                if (all.Count < 2) return true;
                var i = all.IndexOf(d => ReferenceEquals(d, item));
                SelectObject(all[(i + (shift ? all.Count - 1 : 1)) % all.Count]);
                return true;
        }
        return false;
    }
}
