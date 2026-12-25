using BetterNotepad.Office.Wpf.Controls;
using System.Windows;
using System.Windows.Input;
using BetterNotepad.Sheet.Wpf.Controls;
using BetterNotepad.Sheet.Wpf.Editing;
using BetterNotepad.Sheet.Wpf.Geometry;

namespace BetterNotepad.Sheet.Wpf;

/// <summary>What tests reach into: the same steps the mouse and the keyboard take, without a window.</summary>
public sealed partial class WorkbookView
{
    internal FormulaBox EditorBox => _editor;

    internal string BarText => _bar.Box.Text;

    internal string NameText => _bar.NameText;

    internal int MarkCount => _surface.Marks.Count;

    internal IEnumerable<string> SuggestionTexts => _suggest.IsOpen ? _suggest.Items.Select(i => i.Text) : [];

    /// <summary>The panel of a form as the popup would hold it.</summary>
    internal FormPanel PanelOf(FormSpec form) => new(form, Forms);

    /// <summary>The frame of the open form, null = none is open.</summary>
    internal FrameworkElement? OpenFormFrame => _forms?.Popups is { IsOpen: true } p ? p.FrameAt(0) : null;

    /// <summary>What resting the mouse on a cell shows.</summary>
    internal void ShowCardAt(CellRef cell) => ShowCard(cell);

    internal bool IsSearching => _searching is not null;

    internal List<object> ObjectMenuOf(SheetDrawing d) => ObjectMenu(d);

    internal void FilterBy(bool color) => FilterByCell(color);

    internal void SortRange(CellRange range, params SortKey[] keys) => SortCells(range, keys, hasHeader: true);

    internal Controls.KeyboardVisit? Visit => _visit;

    internal Controls.SheetTabStrip Tabs => _tabs;

    internal void ReplaceAllFound() => ReplaceFound(all: true);

    internal string? SelectedSuggestion => _suggest.Selected?.Text;

    internal IEnumerable<System.Windows.Controls.Primitives.Popup> OpenPopups => new[] { _suggest.Window, _hint, _filterPopup?.Window, _card,
        _sizeTip }.OfType<System.Windows.Controls.Primitives.Popup>().Where(p => p.IsOpen);

    internal Task FilterCollecting => _filterPopup?.Collecting ?? Task.CompletedTask;

    /// <summary>Opens the list behind the filter arrow of a header cell.</summary>
    internal void ShowFilterAt(CellRef cell)
    {
        if (FilterButtonAt(cell, new Point(-1, -1)) is { } b) OpenFilter(b.Sheet, b.Table, b.Column, b.Place);
    }

    /// <summary>Letters from the keyboard while a drawing is selected or written in.</summary>
    internal void TypeLetters(string letters) => TypeIntoShape(letters);

    /// <summary>Enter in the goal seeking panel.</summary>
    internal void HandleKeyInGoal(Key key)
    {
        if (key == Key.Enter) GoalTask = AcceptGoalAsync();
    }

    /// <summary>Replaces in a range what the find bar would; how many cells changed.</summary>
    internal int ReplaceIn(CellRange range, string what, string with, bool whole, bool matchCase)
    {
        var q = new Search(what, matchCase, whole, Formulas: true, Book: false);
        Selection!.Select(range);
        var n = 0;
        using (Editor.Group("Edit.Replace"))
            foreach (var at in Places(q).OfType<(Worksheet Sheet, CellRef Cell)>().ToArray())
                if (ReplaceIn(at.Sheet, at.Cell, q, with)) n++;
        return n;
    }

    internal bool HintShown => _hint.IsOpen;

    internal View.SheetSurface Surface => _surface;

    /// <summary>A key in the cell editor; false when the text box would take it.</summary>
    internal bool PressInEditor(Key key, bool shift = false, bool ctrl = false, bool alt = false) => EditorKey(ActiveBox, key, shift, ctrl, alt);

    /// <summary>A click on a cell while a formula is typed.</summary>
    internal bool PointAt(CellRef cell) => PointAt(new Hit(Zone.Cell, cell.Row, cell.Column), shift: false, ctrl: false);

    /// <summary>A click (or several) in the middle of something, given in pixels of the surface.</summary>
    internal void Click(Point pixels, int clicks = 1, ModifierKeys mods = ModifierKeys.None) => DragMouse(pixels, pixels, clicks, mods);

    /// <summary>Button down, moved, up.</summary>
    internal void DragMouse(Point from, Point to, int clicks = 1, ModifierKeys mods = ModifierKeys.None)
    {
        Point Dips(Point p) => new((Mirrored ? _surface.Layout.Width - p.X : p.X) / _surface.PixelsPerDip, p.Y / _surface.PixelsPerDip);
        _modifiers = () => mods;
        try
        {
            if (Overlay is not null)
            {
                PressOverlay(Dips(from), MouseButton.Left);
                if (_drag == Drag.Overlay) DragOn(Dips(to));
                EndDrag(commit: true);
                return;
            }
            Press(Dips(from), clicks);
            if (to != from)
            {
                DragOn(Dips(from + (to - from) / 2));
                DragOn(Dips(to));
            }
            EndDrag(commit: true);
        }
        finally
        {
            _modifiers = static () => Keyboard.Modifiers;
        }
    }

    internal Cursor CursorAt(Point pixels)
    {
        Hover(pixels);
        return _surface.Cursor;
    }

    internal void DragFill(CellRange source, CellRef to) => FillRange(source, FillTarget(source, to), other: false);

    /// <summary>The filter list of a column of the sheet's filter, collected but not shown.</summary>
    internal FilterPopup FilterFor(int column)
    {
        var filter = Sheet!.Filter!;
        var sheet = Sheet;
        var p = new FilterPopup(_l, _book!, sheet, null, filter, column, _surface, new Rect(0, 0, 10, 10)) { Apply = c => Try(() => Editor.SetFilterCriteria(sheet, null, column, c)),
            Sort = _ => { } };
        p.Prepare();
        return p;
    }
}
