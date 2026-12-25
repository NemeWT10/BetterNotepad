using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Sheet.Pivots;
using BetterNotepad.Sheet.Wpf.Controls;

namespace BetterNotepad.Sheet.Wpf.Pivoting;

/// <summary>What the pane with the fields asks of the sheet view around it.</summary>
internal interface IFieldPaneHost
{
    SheetLabels Labels { get; }
    PivotMemory Memory { get; }
    /// <summary>Makes a changed table the present one; gives the sentence that says why not, null = done.</summary>
    string? Apply(PivotTable changed, string action);
    string Explain(PivotException refusal);
    /// <summary>Puts a field of dates onto an axis for the first time: it is grouped by months, quarters and years there.</summary>
    string? PlaceDates(int field, PivotAxis area, int position);
    void FieldSettings(int field);
    void ValueSettings(int index);
    void OpenFilter(int field, FrameworkElement anchor);
    void AddSlicer(int field, bool timeline);
    void Refresh();
    void ClosePane();
    void FocusSheet();
    void Open(ContextMenu menu);
}

/// <summary>
/// The pane "PivotTable fields": the list of fields with check marks and search, and the four boxes they are dragged between. It shows
/// the table it is given and hands every change to the sheet at once, or, with the layout update deferred, when asked to.
/// </summary>
internal sealed partial class FieldPane : Grid
{
    private readonly IFieldPaneHost _host;
    private readonly SheetLabels _l;
    private readonly ObservableCollection<FieldRow> _rows = [];
    private readonly TextBox _search = Kit.Field();
    private readonly ListBox _fields = new();
    private readonly TextBlock _nothing;
    private readonly Dictionary<PivotAxis, AreaBox> _areas = [];
    private readonly Grid _body = new(), _fieldsPart = new(), _areasPart = new();
    private readonly Canvas _over = new() { IsHitTestVisible = false, ClipToBounds = true };
    private readonly Border _stale, _note;
    private readonly TextBlock _noteText;
    private readonly CheckBox _defer;
    private readonly Button _update, _tools;
    private readonly Dictionary<int, (PivotTable Base, PivotTable Draft)> _drafts = [];
    private PivotTable? _table;
    private Seq<PivotCacheField> _listed;
    private bool _sorted, _readOnly, _filling;

    public FieldPane(IFieldPaneHost host)
    {
        _host = host;
        _l = host.Labels;
        SetResourceReference(BackgroundProperty, "Brush.Bg");
        AutomationProperties.SetName(this, _l["pivot.pane"]);
        KeyboardNavigation.SetTabNavigation(this, KeyboardNavigationMode.Cycle);
        RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        RowDefinitions.Add(new RowDefinition());
        RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });

        var head = new DockPanel { Margin = new Thickness(14, 9, 8, 4) };
        var close = Kit.Flat(new IconView("close", 14), _l["pivot.pane.close"], host.ClosePane, 26);
        _tools = Kit.Flat(new IconView("more", 16), _l["pivot.pane.tools"], () => host.Open(ToolsMenu()), 26);
        foreach (var b in new[] { close, _tools })
        {
            Reachable(b);
            DockPanel.SetDock(b, Dock.Right);
            head.Children.Add(b);
        }
        var title = Kit.Label(_l["pivot.pane"], size: 14);
        title.FontWeight = FontWeights.SemiBold;
        head.Children.Add(title);
        Children.Add(head);

        var refresh = Kit.Flat(Kit.Label(_l["pivot.refresh"], "AccentText"), _l["pivot.refresh"], host.Refresh);
        refresh.Padding = new Thickness(8, 0, 8, 0);
        Reachable(refresh);
        _stale = Bar(_l["pivot.pane.stale"], refresh);
        SetRow(_stale, 1);
        Children.Add(_stale);

        SetRow(_body, 2);
        Children.Add(_body);
        _nothing = Kit.Label(_l["pivot.pane.none"], "TextFaint");
        BuildFields();
        foreach (var a in PivotMoves.Areas) _areas[a] = new AreaBox(this, a);

        _noteText = Kit.Label("", "Text", 12);
        (_noteText.TextWrapping, _noteText.TextTrimming) = (TextWrapping.Wrap, TextTrimming.None);
        AutomationProperties.SetLiveSetting(_noteText, AutomationLiveSetting.Assertive);
        _note = new Border { Child = _noteText, CornerRadius = new CornerRadius(6), Padding = new Thickness(10, 6, 10, 6), Margin = new Thickness(12, 6, 12, 0), BorderThickness = new Thickness(1), Visibility = Visibility.Collapsed };
        _note.SetResourceReference(Border.BorderBrushProperty, "Brush.Danger");
        _defer = new CheckBox { Content = Kit.Label(_l["pivot.pane.defer"], size: 12), Template = FilterPopup.CheckTemplate, FocusVisualStyle = Ring, VerticalAlignment = VerticalAlignment.Center };
        AutomationProperties.SetName(_defer, _l["pivot.pane.defer"]);
        _defer.Click += (_, _) =>
        {
            if (_defer.IsChecked != true) Take();
            ShowFoot();
        };
        _update = Kit.Secondary(_l["pivot.pane.update"], Take);
        _update.FocusVisualStyle = Ring;
        _update.MinWidth = 0;
        var foot = new DockPanel { Margin = new Thickness(14, 8, 12, 10), MinHeight = 28 };
        DockPanel.SetDock(_update, Dock.Right);
        foot.Children.Add(_update);
        foot.Children.Add(_defer);
        var bottom = new StackPanel();
        bottom.Children.Add(_note);
        bottom.Children.Add(foot);
        SetRow(bottom, 3);
        Children.Add(bottom);

        SetRowSpan(_over, 4);
        SetZIndex(_over, 10);
        Children.Add(_over);
        SetUpDragging();
        PreviewKeyDown += OnKeys;
        Arrange(host.Memory.Layout);
        ShowFoot();
    }

    /// <summary>The ring of what has the keyboard, for controls with their own templates.</summary>
    internal static readonly Style Ring = KeyboardVisit.Ring;

    private static void Reachable(Button b) => (b.Focusable, b.FocusVisualStyle) = (true, Ring);

    private static Border Bar(string text, Button act)
    {
        var row = new DockPanel();
        DockPanel.SetDock(act, Dock.Right);
        row.Children.Add(act);
        row.Children.Add(Kit.Label(text, size: 12));
        var b = new Border { Child = row, CornerRadius = new CornerRadius(6), Padding = new Thickness(10, 1, 2, 1), Margin = new Thickness(12, 2, 12, 6), Visibility = Visibility.Collapsed };
        b.SetResourceReference(Border.BackgroundProperty, "Brush.AccentSoft");
        return b;
    }

    // ───────────── what is shown ─────────────

    /// <summary>The table with the changes that wait for "Update".</summary>
    internal PivotTable? Shown => _table is { } t && _drafts.TryGetValue(t.Key, out var d) ? d.Draft : _table;

    internal bool HasPending => _table is { } t && _drafts.ContainsKey(t.Key);

    internal IReadOnlyList<FieldRow> Rows => _rows;

    internal string? Note => _note.Visibility == Visibility.Visible ? _noteText.Text : null;

    internal IReadOnlyList<string> NamesIn(PivotAxis area) => [.. _areas[area].Chips.Select(static c => c.Name)];

    internal AreaBox Area(PivotAxis area) => _areas[area];

    internal ListBox FieldList => _fields;

    /// <summary>Shows a table as it is now. Cheap when nothing changed: it is asked at every step of the selection.</summary>
    public void Show(PivotTable table, bool readOnly, bool stale)
    {
        _stale.Visibility = stale && !readOnly ? Visibility.Visible : Visibility.Collapsed;
        if (ReferenceEquals(_table, table) && _readOnly == readOnly) return;
        if (_drafts.TryGetValue(table.Key, out var d) && !ReferenceEquals(d.Base, table)) _drafts.Remove(table.Key); // it was changed some other way
        (_table, _readOnly) = (table, readOnly);
        Say(null);
        Fill();
    }

    /// <summary>Everything as the table says: a change that was asked for did not happen.</summary>
    public void Again() => Fill();

    /// <summary>Lets go of the tables (another workbook, the pane is closed).</summary>
    public void Clear()
    {
        EndDrag(false);
        _drafts.Clear();
        _table = null;
        _listed = default;
        _rows.Clear();
        foreach (var a in _areas.Values) a.Chips.Clear();
    }

    private void Fill()
    {
        if (Shown is not { } t) return;
        var focus = Focused();
        _filling = true;
        if (!_listed.Equals(t.Cache.Fields) || _sorted != t.Options.SortFieldList || _rows.Count == 0 || _rows.Any(r => r.Name != t.NameOf(r.Field)))
        {
            (_listed, _sorted) = (t.Cache.Fields, t.Options.SortFieldList);
            List();
        }
        foreach (var r in _rows) r.Update(t, _l);
        foreach (var a in _areas.Values) a.Fill(t);
        _filling = false;
        ShowFoot();
        if (focus is { } f) GiveFocus(f);
    }

    private void List()
    {
        _rows.Clear();
        if (Shown is not { } t) return;
        var needle = _search.Text.Trim();
        var fields = Enumerable.Range(0, t.Cache.Fields.Count).Where(f => needle.Length == 0 || t.NameOf(f).Contains(needle, StringComparison.CurrentCultureIgnoreCase));
        if (_sorted) fields = fields.OrderBy(t.NameOf, StringComparer.CurrentCultureIgnoreCase);
        foreach (var f in fields)
        {
            var row = new FieldRow(f, t.NameOf(f));
            row.Update(t, _l);
            row.Ticked = on => Tick(row, on);
            _rows.Add(row);
        }
        _nothing.Visibility = _rows.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
    }

    private void ShowFoot()
    {
        _update.IsEnabled = HasPending && !_readOnly;
        _defer.IsEnabled = !_readOnly;
        _update.ToolTip = HasPending ? _l["pivot.pane.pending"] : null;
    }

    private void Say(string? note)
    {
        _noteText.Text = note ?? "";
        var on = note is { Length: > 0 };
        if (on && _note.Visibility != Visibility.Visible) OfficeMotion.Appear(_note, 4, 1, 160);
        _note.Visibility = on ? Visibility.Visible : Visibility.Collapsed;
    }

    // ───────────── changes ─────────────

    /// <summary>Changes the table: at once, or in the copy that waits.</summary>
    internal bool Change(Func<PivotTable, PivotTable> change, string action = "Edit.PivotFields")
    {
        if (Shown is not { } t || _readOnly) return false;
        Say(null);
        PivotTable next;
        try
        {
            next = change(t);
        }
        catch (PivotException ex)
        {
            Say(_host.Explain(ex));
            Fill();
            return false;
        }
        if (ReferenceEquals(next, t)) return true;
        if (_defer.IsChecked == true)
        {
            _drafts[t.Key] = (_table!, next);
            Fill();
            return true;
        }
        return Hand(next, action);
    }

    /// <summary>Moves a field to a place in a box.</summary>
    internal bool Move(PivotPart from, PivotAxis to, int position)
    {
        // groups are new data behind the table: they cannot wait for "Update"
        if (_readOnly || _defer.IsChecked == true || from.Area != PivotAxis.None || to is not (PivotAxis.Row or PivotAxis.Column) || Shown is not { } t || t.Cache.Fields[from.Field].Group is not null || !t.Cache.HasOnlyDates(from.Field)
            || t.AxisOf(from.Field) != PivotAxis.None) return Change(x => x.Move(from, to, position));
        Say(null);
        var refused = _host.PlaceDates(from.Field, to, position);
        if (refused is null) return true;
        Say(refused);
        Fill();
        return false;
    }

    private bool Hand(PivotTable next, string action)
    {
        var refused = _host.Apply(next, action); // the view shows the new table from inside
        if (refused is null) return true;
        Say(refused);
        Fill();
        return false;
    }

    /// <summary>"Update": the collected changes as one step.</summary>
    internal void Take()
    {
        if (_table is not { } t || !_drafts.Remove(t.Key, out var d)) return;
        Say(null);
        if (!Hand(d.Draft, "Edit.PivotFields")) _drafts[t.Key] = d; // still there to be corrected
        Fill();
    }

    internal bool Defers
    {
        get => _defer.IsChecked == true;
        set => _defer.IsChecked = value;
    }

    private void Tick(FieldRow row, bool on)
    {
        if (_filling) return;
        if (on && Shown is { } t && t.Cache.HasOnlyDates(row.Field)) Move(new PivotPart(PivotAxis.None, row.Field), PivotAxis.Row, -1);
        else Change(t => t.Tick(row.Field, on));
    }

    // ───────────── the list of fields ─────────────

    private void BuildFields()
    {
        _fieldsPart.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        _fieldsPart.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        _fieldsPart.RowDefinitions.Add(new RowDefinition());
        _fieldsPart.Children.Add(Hint("pivot.pane.choose"));
        var field = new Grid { Margin = new Thickness(12, 2, 12, 6) };
        AutomationProperties.SetName(_search, _l["pivot.pane.search"]);
        field.Children.Add(_search);
        var hint = Kit.Label(_l["pivot.pane.search"], "TextFaint");
        (hint.Margin, hint.IsHitTestVisible) = (new Thickness(9, 0, 0, 0), false);
        var icon = new IconView("find", 14) { HorizontalAlignment = HorizontalAlignment.Right, Margin = new Thickness(0, 0, 9, 0) };
        _search.TextChanged += (_, _) =>
        {
            hint.Visibility = _search.Text.Length == 0 ? Visibility.Visible : Visibility.Collapsed;
            _filling = true;
            List();
            _filling = false;
        };
        field.Children.Add(hint);
        field.Children.Add(icon);
        SetRow(field, 1);
        _fieldsPart.Children.Add(field);
        Plain(_fields, FieldStyle.Value);
        _fields.ItemsSource = _rows;
        AutomationProperties.SetName(_fields, _l["pivot.pane.list"]);
        SetRow(_fields, 2);
        _fieldsPart.Children.Add(_fields);
        SetRow(_nothing, 2);
        (_nothing.VerticalAlignment, _nothing.Margin, _nothing.Visibility) = (VerticalAlignment.Top, new Thickness(18, 6, 12, 0), Visibility.Collapsed);
        _fieldsPart.Children.Add(_nothing);
        _fields.AddHandler(ButtonBase.ClickEvent, new RoutedEventHandler((_, e) =>
        {
            if (e.OriginalSource is not Button { Name: "F", DataContext: FieldRow row } b) return;
            e.Handled = true;
            _host.OpenFilter(row.Field, b);
        }));
        _fields.PreviewMouseRightButtonUp += (_, e) =>
        {
            if (RowAt<FieldRow>(e.OriginalSource) is not { } row) return;
            _fields.SelectedItem = row;
            e.Handled = true;
            if (!_readOnly) _host.Open(FieldMenu(row.Field));
        };
    }

    internal static void Plain(ListBox list, Style items)
    {
        (list.BorderThickness, list.Background, list.Padding, list.ItemContainerStyle, list.FocusVisualStyle) = (default, Brushes.Transparent, default, items, null);
        list.SetResourceReference(Control.ForegroundProperty, "Brush.Text");
        ScrollViewer.SetHorizontalScrollBarVisibility(list, ScrollBarVisibility.Disabled);
        VirtualizingPanel.SetVirtualizationMode(list, VirtualizationMode.Recycling);
        KeyboardNavigation.SetTabNavigation(list, KeyboardNavigationMode.Once);
    }

    private TextBlock Hint(string id)
    {
        var t = Kit.Label(_l[id], "TextDim", 12);
        (t.TextWrapping, t.TextTrimming, t.Margin) = (TextWrapping.Wrap, TextTrimming.None, new Thickness(14, 2, 12, 4));
        return t;
    }

    /// <summary>The entry a mouse event came from.</summary>
    private static T? RowAt<T>(object source) where T : class
    {
        for (var d = source as DependencyObject; d is not null; d = d is Visual ? VisualTreeHelper.GetParent(d) : LogicalTreeHelper.GetParent(d))
            if (d is ListBoxItem i) return i.DataContext as T;
        return null;
    }

    // ───────────── arrangements ─────────────

    /// <summary>Fields and boxes above each other, side by side, or only one of them.</summary>
    internal void Arrange(PivotPaneLayout layout)
    {
        _body.Children.Clear();
        _body.RowDefinitions.Clear();
        _body.ColumnDefinitions.Clear();
        _areasPart.Children.Clear();
        _areasPart.RowDefinitions.Clear();
        _areasPart.ColumnDefinitions.Clear();
        var single = layout is PivotPaneLayout.SideBySide or PivotPaneLayout.AreasInOneColumn;
        _areasPart.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        var hint = Hint("pivot.pane.drag");
        hint.Margin = new Thickness(6, 2, 6, 4);
        SetColumnSpan(hint, 2);
        _areasPart.Children.Add(hint);
        for (var i = 0; i < (single ? 4 : 2); i++) _areasPart.RowDefinitions.Add(new RowDefinition());
        if (!single) for (var i = 0; i < 2; i++) _areasPart.ColumnDefinitions.Add(new ColumnDefinition());
        _areasPart.Margin = new Thickness(single && layout == PivotPaneLayout.SideBySide ? 0 : 8, 0, 8, 0);
        for (var i = 0; i < 4; i++)
        {
            var box = _areas[PivotMoves.Areas[i]];
            SetRow(box, 1 + (single ? i : i / 2));
            SetColumn(box, single ? 0 : i % 2);
            _areasPart.Children.Add(box);
        }
        switch (layout)
        {
            case PivotPaneLayout.FieldsOnly: _body.Children.Add(_fieldsPart); Put(_fieldsPart, 0, 0); break;
            case PivotPaneLayout.AreasTwoByTwo or PivotPaneLayout.AreasInOneColumn: _body.Children.Add(_areasPart); Put(_areasPart, 0, 0); break;
            default:
                var side = layout == PivotPaneLayout.SideBySide;
                var part = Math.Clamp(_host.Memory.FieldsPart, 0.2, 0.8);
                GridLength a = new(part, GridUnitType.Star), b = new(1 - part, GridUnitType.Star);
                if (side)
                {
                    _body.ColumnDefinitions.Add(new ColumnDefinition { Width = a, MinWidth = 110 });
                    _body.ColumnDefinitions.Add(new ColumnDefinition { Width = b, MinWidth = 100 });
                }
                else
                {
                    _body.RowDefinitions.Add(new RowDefinition { Height = a, MinHeight = 110 });
                    _body.RowDefinitions.Add(new RowDefinition { Height = b, MinHeight = 150 });
                }
                Put(_fieldsPart, 0, 0);
                Put(_areasPart, side ? 0 : 1, side ? 1 : 0);
                _body.Children.Add(_fieldsPart);
                _body.Children.Add(_areasPart);
                var grip = new GridSplitter { ResizeBehavior = GridResizeBehavior.PreviousAndCurrent, Focusable = false, Template = Kit.Template(side
                    ? """<ControlTemplate TargetType="GridSplitter"><Grid Background="Transparent"><Border Width="1" Background="{DynamicResource Brush.Border}"/></Grid></ControlTemplate>"""
                    : """<ControlTemplate TargetType="GridSplitter"><Grid Background="Transparent"><Border Height="1" Margin="12,0" Background="{DynamicResource Brush.Border}"/></Grid></ControlTemplate>""") };
                if (side) (grip.Width, grip.HorizontalAlignment, grip.VerticalAlignment, grip.Margin) = (7, HorizontalAlignment.Left, VerticalAlignment.Stretch, new Thickness(-4, 0, 0, 0));
                else (grip.Height, grip.VerticalAlignment, grip.HorizontalAlignment, grip.Margin) = (7, VerticalAlignment.Top, HorizontalAlignment.Stretch, new Thickness(0, -4, 0, 0));
                Put(grip, side ? 0 : 1, side ? 1 : 0);
                grip.DragCompleted += (_, _) =>
                {
                    var (first, second) = side ? (_fieldsPart.ActualWidth, _areasPart.ActualWidth) : (_fieldsPart.ActualHeight, _areasPart.ActualHeight);
                    if (first + second <= 0) return;
                    _host.Memory.FieldsPart = Math.Round(first / (first + second), 3);
                    _host.Memory.Raise();
                };
                _body.Children.Add(grip);
                break;
        }

        static void Put(UIElement el, int row, int column)
        {
            SetRow(el, row);
            SetColumn(el, column);
        }
    }

    private ContextMenu ToolsMenu()
    {
        var m = new ContextMenu { PlacementTarget = _tools, Placement = PlacementMode.Bottom };
        foreach (var (id, layout) in new[] { ("stacked", PivotPaneLayout.Stacked), ("side", PivotPaneLayout.SideBySide), ("fields", PivotPaneLayout.FieldsOnly), ("areas2", PivotPaneLayout.AreasTwoByTwo), ("areas1", PivotPaneLayout.AreasInOneColumn) })
            m.Items.Add(Entry("pivot.pane." + id, () =>
            {
                _host.Memory.Layout = layout;
                _host.Memory.Raise();
                Arrange(layout);
            }, on: _host.Memory.Layout == layout));
        m.Items.Add(new Separator());
        var sorted = Shown?.Options.SortFieldList == true;
        m.Items.Add(Entry("pivot.pane.az", () => Sorted(true), !_readOnly, sorted));
        m.Items.Add(Entry("pivot.pane.source", () => Sorted(false), !_readOnly, !sorted));
        return m;

        void Sorted(bool on) => Change(t => t.Options.SortFieldList == on ? t : t with { Options = t.Options with { SortFieldList = on } }, "Edit.PivotOptions");
    }

    private MenuItem Entry(string id, Action run, bool enabled = true, bool on = false, string? keys = null)
    {
        var item = new MenuItem { Header = _l[id], IsEnabled = enabled, IsChecked = on, InputGestureText = keys ?? "" };
        item.Click += (_, _) => run();
        return item;
    }

    // ───────────── menus of the fields ─────────────

    /// <summary>A field of the list: into which box it goes.</summary>
    internal ContextMenu FieldMenu(int field)
    {
        var t = Shown!;
        var m = new ContextMenu();
        foreach (var (id, area) in new[] { ("page", PivotAxis.Page), ("row", PivotAxis.Row), ("column", PivotAxis.Column), ("value", PivotAxis.Value) })
            m.Items.Add(Entry("pivot.to." + id, () => Move(new PivotPart(PivotAxis.None, field), area, -1), t.Fits(field, area) && (area == PivotAxis.Value || t.AxisOf(field) != area)));
        m.Items.Add(new Separator());
        var plain = !t.Cache.Fields[field].IsCalculated;
        m.Items.Add(Entry("pivot.to.slicer", () => _host.AddSlicer(field, timeline: false), plain && !HasPending));
        m.Items.Add(Entry("pivot.to.timeline", () => _host.AddSlicer(field, timeline: true), plain && !HasPending && t.Cache.HasOnlyDates(field)));
        return m;
    }

    /// <summary>A field in a box: along the box, into the others, out, its settings.</summary>
    internal ContextMenu ChipMenu(PivotPart p)
    {
        var t = Shown!;
        var all = t.In(p.Area);
        var at = all.ToList().IndexOf(p);
        var m = new ContextMenu();
        void To(string id, int place, bool can) => m.Items.Add(Entry("pivot." + id, () => Change(x => x.Move(p, p.Area, place)), can));
        To("up", at - 1, at > 0);
        To("down", at + 2, at < all.Count - 1);
        To("first", 0, at > 0);
        To("last", all.Count, at < all.Count - 1);
        m.Items.Add(new Separator());
        foreach (var (id, area) in new[] { ("page", PivotAxis.Page), ("row", PivotAxis.Row), ("column", PivotAxis.Column), ("value", PivotAxis.Value) })
            m.Items.Add(Entry("pivot.move." + id, () => Change(x => x.Move(p, area)), area != p.Area && t.Fits(p.Field, area)));
        m.Items.Add(new Separator());
        m.Items.Add(Entry("pivot.remove", () => Change(x => x.Drop(p)), keys: "Del"));
        // the settings change the table on the sheet: what still waits has to go there first
        if (p.Field != PivotTable.Values)
            m.Items.Add(p.Area == PivotAxis.Value ? Entry("pivot.valueSettings", () => _host.ValueSettings(p.Value), !HasPending) : Entry("pivot.fieldSettings", () => _host.FieldSettings(p.Field), !HasPending));
        return m;
    }

    // ───────────── keyboard ─────────────

    /// <summary>Where the keyboard is: a field of the list, or one in a box.</summary>
    private PivotPart? Focused()
    {
        if (_fields.IsKeyboardFocusWithin && _fields.SelectedItem is FieldRow r) return new PivotPart(PivotAxis.None, r.Field);
        foreach (var a in _areas.Values)
            if (a.List.IsKeyboardFocusWithin && a.List.SelectedItem is Chip c) return c.Part;
        return null;
    }

    private void GiveFocus(PivotPart p)
    {
        if (p.Area == PivotAxis.None)
        {
            Focus(_fields, _rows.FirstOrDefault(r => r.Field == p.Field));
            return;
        }
        // the field may have gone to another box, or away
        foreach (var a in _areas.Values.OrderBy(a => a.Area != p.Area))
            if (a.Chips.FirstOrDefault(c => c.Part.Field == p.Field && (a.Area != p.Area || c.Part == p)) is { } chip)
            {
                Focus(a.List, chip);
                return;
            }
        if (_areas[p.Area].Chips.LastOrDefault() is { } last) Focus(_areas[p.Area].List, last);
        else _fields.Focus();
    }

    private static void Focus(ListBox list, object? item)
    {
        if (item is null) return;
        list.SelectedItem = item;
        list.ScrollIntoView(item);
        list.UpdateLayout();
        if (list.ItemContainerGenerator.ContainerFromItem(item) is ListBoxItem c) c.Focus();
        else list.Focus();
    }

    /// <summary>The keyboard comes in from the sheet.</summary>
    public void TakeFocus()
    {
        if (_fieldsPart.Parent is null)
        {
            var a = _areas.Values.FirstOrDefault(static x => x.Chips.Count > 0) ?? _areas[PivotAxis.Page];
            Focus(a.List, a.Chips.FirstOrDefault());
            return;
        }
        if (_rows.Count > 0) Focus(_fields, _fields.SelectedItem ?? _rows[0]);
        else _search.Focus();
    }

    private void OnKeys(object sender, KeyEventArgs e) => e.Handled = Press(e.Key == Key.System ? e.SystemKey : e.Key, Keyboard.Modifiers);

    /// <summary>A key in the pane; false = it is for the control that has the keyboard.</summary>
    internal bool Press(Key key, ModifierKeys mods)
    {
        if (key == Key.Escape && _drag is not null)
        {
            EndDrag(false);
            return true;
        }
        if (key is Key.F6 or Key.Escape && mods == ModifierKeys.None)
        {
            if (key == Key.Escape && _search.IsKeyboardFocused && _search.Text.Length > 0) _search.Clear();
            else _host.FocusSheet();
            return true;
        }
        if (_search.IsKeyboardFocusWithin)
        {
            if (key is not (Key.Down or Key.Enter) || _rows.Count == 0) return false;
            Focus(_fields, _rows[0]);
            return true;
        }
        if (Focused() is not { } at || Shown is null) return false;
        if (at.Area == PivotAxis.None) return ListKey(key, mods, at.Field);
        return !_readOnly && ChipKey(key, mods, at);
    }

    private bool ListKey(Key key, ModifierKeys mods, int field)
    {
        var row = (FieldRow)_fields.SelectedItem;
        var container = _fields.ItemContainerGenerator.ContainerFromItem(row) as FrameworkElement ?? _fields;
        switch (key)
        {
            case Key.Down when mods == ModifierKeys.Alt: _host.OpenFilter(field, container); return true;
            case Key.Space or Key.Enter when mods == ModifierKeys.None && !_readOnly: row.IsChecked = !row.IsChecked; return true;
            case Key.Apps or Key.F10 when !_readOnly && (key == Key.Apps || mods == ModifierKeys.Shift): Beside(FieldMenu(field), container); return true;
        }
        return false;
    }

    private bool ChipKey(Key key, ModifierKeys mods, PivotPart p)
    {
        var t = Shown!;
        if (mods == ModifierKeys.Alt && key is Key.Up or Key.Down or Key.Left or Key.Right)
        {
            var at = t.In(p.Area).ToList().IndexOf(p);
            if (key == Key.Up && at > 0) Step(p.Area, at - 1, at - 1);
            else if (key == Key.Down && at < t.In(p.Area).Count - 1) Step(p.Area, at + 2, at + 1);
            else if (key is Key.Left or Key.Right)
            {
                // the next box it may stand in
                var i = Array.IndexOf(PivotMoves.Areas, p.Area);
                for (var n = 1; n < 4; n++)
                    if (PivotMoves.Areas[(i + (key == Key.Right ? n : 4 - n)) % 4] is var area && t.Fits(p.Field, area))
                    {
                        Step(area, -1, -1);
                        break;
                    }
            }
            return true;
        }
        var list = _areas[p.Area].List;
        var container = list.ItemContainerGenerator.ContainerFromItem(list.SelectedItem) as FrameworkElement ?? list;
        switch (key)
        {
            case Key.Delete or Key.Back when mods == ModifierKeys.None: Change(x => x.Drop(p)); return true;
            case Key.Enter or Key.Space or Key.Apps when mods == ModifierKeys.None: Beside(ChipMenu(p), container); return true;
            case Key.F10 when mods == ModifierKeys.Shift: Beside(ChipMenu(p), container); return true;
        }
        return false;

        void Step(PivotAxis area, int place, int then)
        {
            if (!Change(x => x.Move(p, area, place))) return;
            var chips = _areas[area].Chips;
            Focus(_areas[area].List, then >= 0 && then < chips.Count ? chips[then] : chips.LastOrDefault());
        }
    }

    private void Beside(ContextMenu m, FrameworkElement at)
    {
        (m.PlacementTarget, m.Placement) = (at, PlacementMode.Bottom);
        _host.Open(m);
    }
}

/// <summary>A field in the list of the pane.</summary>
internal sealed class FieldRow(int field, string name) : INotifyPropertyChanged
{
    private bool _checked;

    public int Field { get; } = field;
    public string Name { get; } = name;
    /// <summary>What a screen reader says: the name, and the boxes it is in.</summary>
    public string Spoken { get; private set; } = name;
    public bool IsFiltered { get; private set; }
    public bool CanFilter { get; private set; } = true;
    public Action<bool>? Ticked;

    public bool IsChecked
    {
        get => _checked;
        set
        {
            if (_checked == value) return;
            _checked = value;
            Tell(nameof(IsChecked));
            Ticked?.Invoke(value);
        }
    }

    public void Update(PivotTable t, SheetLabels l)
    {
        var axis = t.AxisOf(Field);
        var value = t.IsValue(Field);
        var on = axis != PivotAxis.None || value;
        if (_checked != on)
        {
            _checked = on;
            Tell(nameof(IsChecked));
        }
        var filtered = t.IsFiltered(Field);
        if (filtered != IsFiltered)
        {
            IsFiltered = filtered;
            Tell(nameof(IsFiltered));
        }
        CanFilter = !t.Cache.Fields[Field].IsCalculated;
        string Area(PivotAxis a) => l["pivot.area." + a.ToString().ToLowerInvariant()];
        var spoken = !on ? Name : l.Format("pivot.pane.field.on", Name, string.Join(", ", new[] { axis, value ? PivotAxis.Value : PivotAxis.None }.Where(static a => a != PivotAxis.None).Select(Area)));
        if (spoken == Spoken) return;
        Spoken = spoken;
        Tell(nameof(Spoken));
    }

    private void Tell(string property) => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(property));

    public event PropertyChangedEventHandler? PropertyChanged;

    public override string ToString() => Name;
}

/// <summary>A field in one of the boxes.</summary>
internal sealed record Chip(PivotPart Part, string Name)
{
    public override string ToString() => Name;
}
