using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Shapes;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Sheet.Wpf.Drawing;

namespace BetterNotepad.Sheet.Wpf;

/// <summary>Formula bar with its name box, and what the sheet tabs do.</summary>
public sealed partial class WorkbookView
{
    private void SetUpBar()
    {
        _bar.Cancelled += CancelEdit;
        _bar.Accepted += () => CommitEdit();
        _bar.FunctionRequested += () => RequestDialog("insertFunction");
        _bar.Left += () => Focus();
        _bar.NameEntered += EnterName;
        _bar.NamesRequested += ShowNames;
        _bar.SizeChanged += (_, _) => PlaceEditor();
    }

    /// <summary>Puts the keyboard into the name box.</summary>
    public void FocusNameBox() => _bar.FocusName();

    /// <summary>Goes to an address, a range ("Sheet2!B3:D9", "A:C") or a name; false (with a message) when there is no such thing.</summary>
    public bool GoTo(string text)
    {
        if (_book is null || _state is null) return false;
        text = text.Trim();
        var (sheet, ranges) = Resolve(text);
        if (sheet is null || ranges.Count == 0)
        {
            Say("error.name");
            return false;
        }
        GoTo(sheet, ranges[0]);
        foreach (var r in ranges.Skip(1)) Selection!.Add(r, toggle: false);
        return true;
    }

    private (Worksheet? Sheet, List<CellRange> Ranges) Resolve(string text)
    {
        List<CellRange> ranges = [];
        Worksheet? sheet = null;
        foreach (var part in text.Split(text.Contains(';') ? ';' : ',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
        {
            (Worksheet Sheet, CellRange Range)? at = RangeOf(part);
            if (at is null && _book!.Name(part, Sheet) is { } n) at = RangeOf(n.Formula);
            if (at is null && _book!.Table(part, out var on) is { } t && on is not null) at = (on, t.Body);
            if (at is not { } a || (sheet is not null && !ReferenceEquals(sheet, a.Sheet))) return (null, []);
            sheet = a.Sheet;
            ranges.Add(a.Range);
        }
        return (sheet, ranges);
    }

    /// <summary>Name box: goes there, or gives the selection this name when nothing is called so yet.</summary>
    private void EnterName(string text)
    {
        if (_book is null || IsEditing && !CommitEdit()) return;
        if (Resolve(text) is { Sheet: { } sheet, Ranges: { Count: > 0 } ranges })
        {
            GoTo(sheet, ranges[0]);
            foreach (var r in ranges.Skip(1)) Selection!.Add(r, toggle: false);
            return;
        }
        if (!WorkbookEditor.IsValidName(text))
        {
            Say("error.name");
            return;
        }
        var range = _state!.Content.MergeAt(Selection!.Active.Row, Selection.Active.Column) is { } m && m == Selection.Current ? new CellRange(m.TopLeft) : Selection.Current;
        Try(() => Editor.SetName(new DefinedName(text, WorkbookEditor.SheetRef(Sheet!, range))));
    }

    private void ShowNames(FrameworkElement at)
    {
        if (_book is null) return;
        var menu = new ContextMenu { PlacementTarget = at, Placement = PlacementMode.Bottom, MaxHeight = 420 };
        foreach (var n in _book.Names)
            if (!n.IsBuiltIn && !n.Hidden && RangeOf(n.Formula) is { } r) menu.Items.Add(Plain(n.Name, r.Range.ToString(), () => GoTo(r.Sheet, r.Range)));
        foreach (var s in _book.Sheets)
            foreach (var t in s.Tables) menu.Items.Add(Plain(t.Name, t.Range.ToString(), () => GoTo(s, t.Body)));
        if (menu.Items.Count == 0) menu.Items.Add(new MenuItem { Header = _l["namebox.none"], IsEnabled = false });
        Open(menu);
    }

    /// <summary>An entry whose name is data, not a text of ours ("_" must not become an access key).</summary>
    private static MenuItem Plain(string name, string? detail, Action run, bool isChecked = false)
    {
        var item = new MenuItem { Header = new TextBlock { Text = name }, InputGestureText = detail ?? "", IsChecked = isChecked };
        item.Click += (_, _) => run();
        return item;
    }

    private MenuItem Item(string id, Action run, string? gesture = null, bool enabled = true)
    {
        var item = new MenuItem { Header = _l[id], InputGestureText = gesture ?? "", IsEnabled = enabled };
        item.Click += (_, _) => run();
        return item;
    }

    private ContextMenu? _menu;

    /// <summary>Opens a menu made on the spot; the view closes it when it goes away itself.</summary>
    private void Open(ContextMenu menu)
    {
        if (_menu is not null) _menu.IsOpen = false;
        _menu = menu;
        menu.Closed += (_, _) =>
        {
            if (ReferenceEquals(_menu, menu)) _menu = null;
        };
        if (PresentationSource.FromVisual(this) is not null) menu.IsOpen = true;
    }

    /// <summary>Nothing may stay open over a view that shows another workbook or is gone: an open menu keeps the mouse.</summary>
    private void CloseWindows()
    {
        CloseGoal(keep: true);
        if (_menu is not null) _menu.IsOpen = false;
        if (_surface.ContextMenu is { } own) own.IsOpen = false;
        CloseHover();
        CloseChip();
        CloseColumnChip();
        CloseOffer();
        _filterPopup?.Close();
        _suggest.Close();
        _hint.IsOpen = false;
        if (_sizeTip is not null) _sizeTip.IsOpen = false;
        Forms.Popups.CloseAll();
    }

    /// <summary>The open menu (tests).</summary>
    internal ContextMenu? CurrentMenu => _menu;

    // ───────────── sheets ─────────────

    private void SetUpTabs()
    {
        _tabs.Chosen += s =>
        {
            // while a formula is typed the other sheet is there to be pointed at
            if (IsEditing && !(FormulaIsOpen && Editing.FormulaAssist.IsFormula(ActiveBox.Text)) && !CommitEdit()) return;
            ShowSheet(s);
            if (IsEditing) FocusEditor();
            else Focus();
        };
        _tabs.AddRequested += AddSheet;
        _tabs.Renamed += (s, name) => RenameSheet(s, name);
        _tabs.Moved += (s, before) => MoveSheet(s, before);
        _tabs.MenuRequested += ShowTabMenu;
        _tabs.Left += () => Focus();
    }

    private bool FormulaIsOpen => _edit is { } e && (e.Point is not null || Editing.FormulaAssist.TakesReference(ActiveBox.Text, ActiveBox.SelectionStart, Locale));

    public void AddSheet()
    {
        if (IsEditing && !CommitEdit()) return;
        if (_book is null || Sheet is null) return;
        Worksheet? made = null;
        if (Try(() => made = Editor.AddSheet(Sheet.Index + 1), cells: false) && made is not null) ShowSheet(made);
    }

    public bool RenameSheet(Worksheet s, string name)
    {
        if (_book is null) return false;
        if (Editor.CheckSheetName(name, s) is { } error)
        {
            Say("error." + error);
            return false;
        }
        return Try(() => Editor.RenameSheet(s, name), cells: false);
    }

    /// <summary>Starts renaming a sheet in its tab.</summary>
    public void BeginRenameSheet()
    {
        if (Sheet is { } s && !RefusesStructure()) _tabs.BeginRename(s);
    }

    private void MoveSheet(Worksheet s, Worksheet? before)
    {
        var to = before is null ? _book!.Sheets.Count - 1 : before.Index > s.Index ? before.Index - 1 : before.Index;
        Try(() => Editor.MoveSheet(s, to), cells: false);
    }

    public async void DeleteSheet()
    {
        if (Sheet is not { } s || _readOnly || RefusesStructure()) return;
        if (s.UsedRange is not null && !await _options.Ask(_l.Format("deleteSheet", s.Name), _l["tab.delete"])) return;
        Try(() => Editor.DeleteSheet(s), cells: false);
    }

    public void SetTabColor(SheetColor color) => Try(() => Editor.SetTabColor(Sheet!, color), cells: false);

    /// <param name="at">Where the menu opens when it was asked for with the keyboard.</param>
    private void ShowTabMenu(Worksheet? sheet, Rect? at)
    {
        if (_book is null || IsEditing && !CommitEdit()) return;
        if (sheet is not null) ShowSheet(sheet);
        var menu = new ContextMenu { PlacementTarget = _tabs, Placement = at is null ? PlacementMode.MousePoint : PlacementMode.Top, PlacementRectangle = at ?? Rect.Empty };
        var can = !_readOnly;
        menu.Items.Add(Item("tab.insert", AddSheet, "Shift+F11", can));
        if (Sheet is { } s && sheet is not null)
        {
            var visible = _book.Sheets.Count(x => x.Visibility == SheetVisibility.Visible);
            menu.Items.Add(Item("tab.rename", () => _tabs.BeginRename(s), null, can));
            menu.Items.Add(Item("tab.copy", () =>
            {
                Worksheet? made = null;
                if (Try(() => made = Editor.CopySheet(s, s.Index + 1), cells: false) && made is not null) ShowSheet(made);
            }, null, can));
            menu.Items.Add(new Separator());
            menu.Items.Add(Item("tab.left", () => StepSheet(-1), null, can && _book.Sheets.Take(s.Index).Any(x => x.Visibility == SheetVisibility.Visible)));
            menu.Items.Add(Item("tab.right", () => StepSheet(1), null, can && _book.Sheets.Skip(s.Index + 1).Any(x => x.Visibility == SheetVisibility.Visible)));
            menu.Items.Add(ColorMenu(can));
            menu.Items.Add(new Separator());
            menu.Items.Add(Item("tab.hide", () => Try(() => Editor.SetVisibility(s, SheetVisibility.Hidden), cells: false), null, can && visible > 1));
        }
        var hidden = _book.Sheets.Where(x => x.Visibility == SheetVisibility.Hidden).ToArray();
        if (hidden.Length > 0)
        {
            var show = new MenuItem { Header = _l["tab.unhide"], IsEnabled = can };
            foreach (var h in hidden)
                show.Items.Add(Plain(h.Name, null, () =>
                {
                    if (Try(() => Editor.SetVisibility(h, SheetVisibility.Visible), cells: false)) ShowSheet(h);
                }));
            menu.Items.Add(show);
        }
        if (_book.Sheets.Count > 1)
        {
            var all = new MenuItem { Header = _l["allSheets"] };
            foreach (var x in _book.Sheets)
                if (x.Visibility == SheetVisibility.Visible) all.Items.Add(Plain(x.Name, null, () => ShowSheet(x), ReferenceEquals(x, Sheet)));
            menu.Items.Add(all);
        }
        if (sheet is not null)
        {
            menu.Items.Add(new Separator());
            menu.Items.Add(Item("tab.delete", DeleteSheet, null, can && _book.Sheets.Count(x => x.Visibility == SheetVisibility.Visible) > 1));
        }
        Open(menu);
    }

    private void StepSheet(int step)
    {
        if (Sheet is not { } s) return;
        var to = s.Index + step;
        while (to >= 0 && to < _book!.Sheets.Count && _book.Sheets[to].Visibility != SheetVisibility.Visible) to += step;
        if (to >= 0 && to < _book!.Sheets.Count) Try(() => Editor.MoveSheet(s, to), cells: false);
    }

    /// <summary>The theme's colors in a row of small discs, and "no color".</summary>
    private MenuItem ColorMenu(bool can)
    {
        var menu = new MenuItem { Header = _l["tab.color"], IsEnabled = can };
        var grid = new UniformGrid { Columns = 5, Margin = new Thickness(2) };
        SheetColor[] colors = [.. Enumerable.Range(4, 6).Select(i => SheetColor.Theme(i)), SheetColor.Rgb(0xC00000), SheetColor.Rgb(0xFFC000), SheetColor.Rgb(0x00B050), SheetColor.Rgb(0x7030A0)];
        foreach (var c in colors)
        {
            var rgb = _book!.Palette.Resolve(c) ?? Rgba.Black;
            var dot = new Ellipse { Width = 18, Height = 18, Margin = new Thickness(4), Fill = Ink.Brush(rgb), Cursor = Cursors.Hand, ToolTip = "#" + rgb.Hex };
            dot.MouseLeftButtonUp += (_, _) =>
            {
                SetTabColor(c);
                if (menu.Parent is ContextMenu m) m.IsOpen = false;
            };
            grid.Children.Add(dot);
        }
        menu.Items.Add(new MenuItem { Header = grid, StaysOpenOnClick = true, Focusable = false });
        menu.Items.Add(Item("tab.nocolor", () => SetTabColor(SheetColor.None)));
        return menu;
    }
}
