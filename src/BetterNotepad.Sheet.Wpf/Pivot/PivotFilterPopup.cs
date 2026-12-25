using System.Collections.ObjectModel;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Sheet.Pivots;
using BetterNotepad.Sheet.Wpf.Controls;

namespace BetterNotepad.Sheet.Wpf.Pivoting;

/// <summary>
/// Behind the arrow of a field: sorting, filters by labels, values and dates, and the items with check marks and search. A page filter
/// shows a plain list to choose one item from until several are asked for. One popup for all fields of an axis in the compact form.
/// </summary>
internal sealed class PivotFilterPopup
{
    /// <summary>More items than this are only reached by searching.</summary>
    private const int MaxShown = 10_000;

    private readonly SheetLabels _l;
    private readonly PivotTable _table;
    private readonly int[] _fields;
    private readonly bool _page;
    private readonly Popup _popup;
    private readonly ContentControl _holder = new() { Focusable = false };
    private readonly ListBox _list = new() { BorderThickness = default, Background = Brushes.Transparent, Height = 208, Focusable = false };
    private readonly TextBox _search = Kit.Field();
    private readonly CheckBox _all = new() { Focusable = false, Template = FilterPopup.CheckTemplate }, _several = new() { Focusable = false, Template = FilterPopup.CheckTemplate };
    private readonly TextBlock _note = Kit.Label("", "TextFaint", 11.5);
    private readonly Button _ok;
    private readonly ComboBox? _choice;
    private List<(int Item, FilterPopup.Entry Entry)> _items = [];
    private List<FilterPopup.Entry> _shown = [];
    private ObservableCollection<object> _rows = [];
    private readonly Everything _everything = new();
    private int _field;
    private bool _quiet;
    private ContextMenu? _menu;

    public PivotFilterPopup(SheetLabels labels, PivotTable table, IReadOnlyList<int> fields, UIElement target, Rect place)
    {
        (_l, _table, _fields) = (labels, table, [.. fields]);
        _field = _fields[0];
        _page = table.AxisOf(_field) == PivotAxis.Page;
        _ok = Kit.Primary(_l["ok"], Accept);
        _popup = Kit.Popup(_holder, target, padding: 6);
        (_popup.Placement, _popup.PlacementRectangle, _popup.HorizontalOffset) = (PlacementMode.Bottom, place, -10);
        ((FrameworkElement)_popup.Child).Width = 296;
        _popup.PreviewKeyDown += (_, e) =>
        {
            if (e.OriginalSource is ComboBoxItem or ComboBox { IsDropDownOpen: true }) return;
            if (e.Key == Key.Escape) Close();
            else if (e.Key == Key.Enter && _ok.IsEnabled && e.OriginalSource is not Button) Accept();
            else if (!_search.IsKeyboardFocusWithin || !WalkKey(e.Key)) return;
            e.Handled = true;
        };
        _all.Content = Kit.Label("");
        _all.Click += (_, _) => CheckAll(_all.IsChecked == true);
        _several.Content = Kit.Label(_l["pivot.filter.several"]);
        AutomationProperties.SetName(_several, _l["pivot.filter.several"]);
        _several.Click += (_, _) => Search();
        _list.SetResourceReference(Control.ForegroundProperty, "Brush.Text");
        VirtualizingPanel.SetIsVirtualizing(_list, true);
        VirtualizingPanel.SetVirtualizationMode(_list, VirtualizationMode.Recycling);
        ScrollViewer.SetHorizontalScrollBarVisibility(_list, ScrollBarVisibility.Disabled);
        _list.MouseDoubleClick += (_, _) =>
        {
            if (IsSingle && _list.SelectedIndex >= 0) Accept();
        };
        AutomationProperties.SetName(_search, _l["pivot.pane.search"]);
        _search.TextChanged += (_, _) => Search();
        if (_fields.Length > 1)
        {
            _choice = FormFields.Combo(_fields.Select(table.NameOf), 0, double.NaN);
            _choice.Height = 28;
            AutomationProperties.SetName(_choice, _l["pivot.filter.field"]);
            _choice.SelectionChanged += (_, _) =>
            {
                _field = _fields[Math.Max(0, _choice.SelectedIndex)];
                _search.Text = "";
                Load();
            };
        }
        Load();
    }

    public bool IsReadOnly { get; init; }

    /// <summary>Changes the table as chosen; the popup is closed by then.</summary>
    public required Action<Func<PivotTable, PivotTable>, string> Apply { get; init; }

    /// <summary>Asks for the numbers or texts a filter compares with.</summary>
    public required Action<int, PivotFilterKind> Ask { get; init; }

    public required Action<int> MoreSorting { get; init; }

    internal Popup Window => _popup;

    internal int Field => _field;

    internal FrameworkElement Page => (FrameworkElement)_holder.Content;

    internal IReadOnlyList<FilterPopup.Entry> Shown => _shown;

    /// <summary>One item of a page filter is chosen from a plain list.</summary>
    private bool IsSingle => _page && _several.IsChecked != true;

    private PivotField Now => _table.Fields[_field];

    public void Open()
    {
        _popup.IsOpen = true;
        _search.Focus();
    }

    public void Close()
    {
        if (_menu is not null) _menu.IsOpen = false;
        _popup.IsOpen = false;
    }

    // ───────────── items ─────────────

    private void Load()
    {
        var chosen = _page && _table.PageFields.IndexOf(p => p.Field == _field) is >= 0 and var at ? _table.PageFields[at].Item : -1;
        _several.IsChecked = _page && Now.SeveralPageItems;
        _items = [.. _table.ItemsOf(_field).Select(i => (i.Item, new FilterPopup.Entry(i.Text, i.Text.ReplaceLineEndings(" "), -1) { IsChecked = chosen >= 0 ? i.Item == chosen : i.Shown, Changed = OnChecked }))];
        _list.Height = Math.Clamp((_items.Count + (_page ? 1 : 0)) * 25 + 6, 84, 208); // as long as the field needs, and it stays so while something is searched
        Build();
        Search();
    }

    private static string Plain(string s) => s.Replace('\u00A0', ' ').Replace('\u202F', ' ').Trim();

    internal void Find(string text) => _search.Text = text;

    private void Search()
    {
        var needle = Plain(_search.Text);
        _shown = needle.Length == 0 ? [.. _items.Select(static i => i.Entry)] : [.. _items.Where(i => Plain(i.Entry.Text).Contains(needle, StringComparison.CurrentCultureIgnoreCase)).Select(static i => i.Entry)];
        _list.ItemContainerStyle = IsSingle ? SingleStyle.Value : FilterPopup.ItemStyle();
        IEnumerable<object> rows = _shown.Take(MaxShown);
        if (IsSingle && needle.Length == 0) rows = rows.Prepend(_everything);
        if (needle.Length > 0 && !IsSingle)
        {
            _quiet = true;
            foreach (var e in _shown) e.IsChecked = true; // what is found is chosen, as in Excel
            _quiet = false;
        }
        _everything.Shown = _table.Cache.Words.All;
        _rows = [.. rows];
        _list.ItemsSource = _rows;
        if (IsSingle)
        {
            var only = _shown.Where(static e => e.IsChecked == true).Take(2).ToList();
            _list.SelectedItem = needle.Length > 0 ? _shown.FirstOrDefault() : only.Count == 1 && _items.Count > 1 ? only[0] : _everything;
            if (_list.SelectedItem is { } s) _list.ScrollIntoView(s);
        }
        _note.Text = _shown.Count == 0 ? _l["pivot.filter.none"] : _shown.Count > MaxShown ? _l.Format("pivot.filter.more.items", MaxShown.ToString("N0", _l.Culture)) : "";
        _note.Visibility = _note.Text.Length > 0 ? Visibility.Visible : Visibility.Collapsed;
        _all.Visibility = IsSingle ? Visibility.Collapsed : Visibility.Visible;
        ((TextBlock)_all.Content).Text = _l[needle.Length > 0 ? "pivot.filter.found" : "pivot.filter.all"];
        AutomationProperties.SetName(_all, ((TextBlock)_all.Content).Text);
        OnChecked();
    }

    private void CheckAll(bool on)
    {
        _quiet = true;
        foreach (var e in _shown) e.IsChecked = on;
        _quiet = false;
        OnChecked();
    }

    private void OnChecked()
    {
        if (_quiet) return;
        var n = _shown.Count(static e => e.IsChecked == true);
        _all.IsChecked = n == 0 ? false : n == _shown.Count ? true : null;
        _ok.IsEnabled = !IsReadOnly && (IsSingle ? _rows.Count > 0 : n > 0);
    }

    internal bool WalkKey(Key key)
    {
        var at = _list.SelectedIndex;
        if (key is Key.Down or Key.Up)
        {
            if (_rows.Count == 0) return true;
            at = key == Key.Down ? Math.Min(_rows.Count - 1, at + 1) : Math.Max(IsSingle ? 0 : -1, at - 1);
            _list.SelectedIndex = at;
            if (at >= 0) _list.ScrollIntoView(_rows[at]);
            return true;
        }
        if (at < 0 || IsSingle || key != Key.Space || _rows[at] is not FilterPopup.Entry e) return false;
        e.IsChecked = e.IsChecked != true;
        return true;
    }

    /// <summary>Chooses an item of a page filter; null = all.</summary>
    internal void Pick(string? text) => _list.SelectedItem = text is null ? _everything : _rows.OfType<FilterPopup.Entry>().First(e => e.Text == text);

    internal void Accept()
    {
        if (!_ok.IsEnabled) return;
        var field = _field;
        if (IsSingle)
        {
            var item = _list.SelectedItem is FilterPopup.Entry e ? _items.First(i => ReferenceEquals(i.Entry, e)).Item : -1;
            Done(t => t.SelectPage(field, item), "Edit.PivotFilter");
            return;
        }
        // only what is seen counts: found items replace the choice, as in Excel
        var seen = _shown.ToHashSet();
        var chosen = _items.Where(i => i.Entry.IsChecked == true && seen.Contains(i.Entry)).Select(static i => i.Item).ToHashSet();
        if (chosen.Count == 0) return;
        if (chosen.Count == _items.Count) Done(t => t.Fields[field].Items.IndexOf(static i => i.Hidden) < 0 && t.PageFields.IndexOf(p => p.Field == field && p.Item >= 0) < 0 ? t : t.ShowItems(field, chosen), "Edit.PivotFilter");
        else Done(t => t.ShowItems(field, chosen), "Edit.PivotFilter");
    }

    private void Done(Func<PivotTable, PivotTable> change, string action)
    {
        Close();
        Apply(change, action);
    }

    // ───────────── the page ─────────────

    private void Build()
    {
        foreach (var part in new FrameworkElement?[] { _search, _all, _list, _note, _several, _ok, _choice }) (part?.Parent as Panel)?.Children.Remove(part);
        var stack = new StackPanel();
        if (_choice is not null)
        {
            var label = Kit.Label(_l["pivot.filter.field"], "TextDim", 11.5);
            label.Margin = new Thickness(6, 2, 0, 3);
            stack.Children.Add(label);
            _choice.Margin = new Thickness(4, 0, 4, 6);
            stack.Children.Add(_choice);
        }
        if (!_page)
        {
            var dates = _table.Cache.HasOnlyDates(_field);
            var (asc, desc) = dates ? ("old", "new") : _table.Cache.HasOnlyNumbers(_field) ? ("small", "large") : ("az", "za");
            var placed = _table.AxisOf(_field) != PivotAxis.None;
            if (!IsReadOnly)
            {
                var f = _field;
                stack.Children.Add(Row(_l["pivot.filter." + asc], "sort", () => Done(t => t.Sort(f, PivotSortOrder.Ascending), "Edit.PivotSort"), on: Now is { Sort: PivotSortOrder.Ascending, SortValue: < 0 }));
                stack.Children.Add(Row(_l["pivot.filter." + desc], "sort.desc", () => Done(t => t.Sort(f, PivotSortOrder.Descending), "Edit.PivotSort"), on: Now is { Sort: PivotSortOrder.Descending, SortValue: < 0 }));
                stack.Children.Add(Row(_l["pivot.filter.more"], "sort.dialog", () =>
                {
                    Close();
                    MoreSorting(f);
                }));
                stack.Children.Add(Kit.Separator());
            }
            var filtered = _table.IsFiltered(_field);
            var name = _table.NameOf(_field) is { Length: > 24 } full ? full[..24] + "…" : _table.NameOf(_field);
            var clear = Row(_l.Format("pivot.filter.clear", name), "filter.clear", () =>
            {
                var f = _field;
                Done(t => t.ClearFilter(f), "Edit.PivotFilter");
            });
            clear.IsEnabled = filtered && !IsReadOnly;
            stack.Children.Add(clear);
            var labels = Row(_l[dates ? "pivot.filter.date" : "pivot.filter.label"], "filter", () => { }, more: true);
            labels.Click += (_, _) => Kinds(labels, dates ? Dates : Captions);
            var values = Row(_l["pivot.filter.value"], "filter", () => { }, more: true);
            values.Click += (_, _) => Kinds(values, Values);
            (labels.IsEnabled, values.IsEnabled) = (placed && !IsReadOnly, placed && !IsReadOnly && _table.ValueFields.Count > 0);
            stack.Children.Add(labels);
            stack.Children.Add(values);
            stack.Children.Add(Kit.Separator());
        }
        var field = new Grid { Margin = new Thickness(4, 2, 4, 4) };
        field.Children.Add(_search);
        field.Children.Add(new IconView("find", 14) { HorizontalAlignment = HorizontalAlignment.Right, Margin = new Thickness(0, 0, 9, 0) });
        stack.Children.Add(field);
        foreach (var part in new FrameworkElement[] { _all, _list, _note })
        {
            part.Margin = ReferenceEquals(part, _list) ? new Thickness(0, 0, 0, 2) : new Thickness(8, 2, 4, 2);
            stack.Children.Add(part);
        }
        if (_page)
        {
            stack.Children.Add(Kit.Separator());
            _several.Margin = new Thickness(8, 3, 4, 2);
            stack.Children.Add(_several);
        }
        var buttons = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right, Margin = new Thickness(4, 6, 4, 2) };
        _ok.Margin = new Thickness(0, 0, 8, 0);
        buttons.Children.Add(_ok);
        buttons.Children.Add(Kit.Secondary(_l["cancelButton"], Close));
        stack.Children.Add(buttons);
        _holder.Content = stack;
    }

    private static Button Row(string text, string icon, Action click, bool more = false, bool on = false)
    {
        var g = new Grid { Margin = new Thickness(6, 0, 6, 0) };
        g.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(24) });
        g.ColumnDefinitions.Add(new ColumnDefinition());
        g.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        g.Children.Add(new IconView(icon, 16) { HorizontalAlignment = HorizontalAlignment.Left });
        var label = Kit.Label(text);
        Grid.SetColumn(label, 1);
        g.Children.Add(label);
        if (more || on)
        {
            FrameworkElement mark = more ? FormulaBar.Chevron() : new IconView("check", 14);
            if (more) mark.LayoutTransform = new RotateTransform(-90);
            Grid.SetColumn(mark, 2);
            g.Children.Add(mark);
        }
        var b = Kit.Flat(g, null, click, height: 28);
        (b.HorizontalContentAlignment, b.Focusable, b.FocusVisualStyle) = (HorizontalAlignment.Stretch, true, FieldPane.Ring);
        AutomationProperties.SetName(b, text);
        return b;
    }

    // ───────────── kinds of filters ─────────────

    private static readonly PivotFilterKind?[]
        Captions = [PivotFilterKind.CaptionEqual, PivotFilterKind.CaptionNotEqual, null, PivotFilterKind.CaptionBeginsWith, PivotFilterKind.CaptionNotBeginsWith, PivotFilterKind.CaptionEndsWith, PivotFilterKind.CaptionNotEndsWith, null,
            PivotFilterKind.CaptionContains, PivotFilterKind.CaptionNotContains, null, PivotFilterKind.CaptionGreaterThan, PivotFilterKind.CaptionGreaterThanOrEqual, PivotFilterKind.CaptionLessThan, PivotFilterKind.CaptionLessThanOrEqual, null,
            PivotFilterKind.CaptionBetween, PivotFilterKind.CaptionNotBetween],
        Values = [PivotFilterKind.ValueEqual, PivotFilterKind.ValueNotEqual, null, PivotFilterKind.ValueGreaterThan, PivotFilterKind.ValueGreaterThanOrEqual, PivotFilterKind.ValueLessThan, PivotFilterKind.ValueLessThanOrEqual, null,
            PivotFilterKind.ValueBetween, PivotFilterKind.ValueNotBetween, null, PivotFilterKind.Count],
        Dates = [PivotFilterKind.DateEqual, null, PivotFilterKind.DateOlderThan, PivotFilterKind.DateNewerThan, PivotFilterKind.DateBetween, null, PivotFilterKind.Tomorrow, PivotFilterKind.Today, PivotFilterKind.Yesterday, null,
            PivotFilterKind.NextWeek, PivotFilterKind.ThisWeek, PivotFilterKind.LastWeek, null, PivotFilterKind.NextMonth, PivotFilterKind.ThisMonth, PivotFilterKind.LastMonth, null,
            PivotFilterKind.NextQuarter, PivotFilterKind.ThisQuarter, PivotFilterKind.LastQuarter, null, PivotFilterKind.NextYear, PivotFilterKind.ThisYear, PivotFilterKind.LastYear, null, PivotFilterKind.YearToDate];

    /// <summary>Opens the list of comparisons beside its row.</summary>
    private void Kinds(Button at, PivotFilterKind?[] kinds)
    {
        _menu = KindMenu(kinds);
        (_menu.PlacementTarget, _menu.Placement) = (at, PlacementMode.Right);
        _menu.IsOpen = true;
    }

    internal ContextMenu KindMenu(PivotFilterKind?[]? kinds = null)
    {
        kinds ??= _table.Cache.HasOnlyDates(_field) ? Dates : Captions;
        var m = new ContextMenu();
        foreach (var k in kinds)
            if (k is { } kind) m.Items.Add(Item(_l["pivot.op." + kind], kind));
            else m.Items.Add(new Separator());
        if (!ReferenceEquals(kinds, Dates)) return m;
        var periods = new MenuItem { Header = _l["pivot.op.period"] };
        for (var i = 0; i < 4; i++) periods.Items.Add(Item(_l.Format("pivot.op.quarter", i + 1), (PivotFilterKind)((int)PivotFilterKind.Q1 + i)));
        periods.Items.Add(new Separator());
        for (var i = 0; i < 12; i++) periods.Items.Add(Item(_l.Culture.DateTimeFormat.MonthNames[i], (PivotFilterKind)((int)PivotFilterKind.M1 + i)));
        m.Items.Add(periods);
        return m;

        MenuItem Item(string text, PivotFilterKind kind)
        {
            var item = new MenuItem { Header = new TextBlock { Text = text }, IsChecked = _table.Filters.IndexOf(f => f.Field == _field && f.Kind == kind) >= 0 };
            item.Click += (_, _) => Take(kind);
            return item;
        }
    }

    /// <summary>A filter that needs no number is set at once, the others ask.</summary>
    internal void Take(PivotFilterKind kind)
    {
        var field = _field;
        if (kind >= PivotFilterKind.Tomorrow) Done(t => t.AddFilter(new PivotFilter(field, kind)), "Edit.PivotFilter");
        else
        {
            Close();
            Ask(field, kind);
        }
    }

    /// <summary>"(All)" of a page filter.</summary>
    private sealed class Everything
    {
        public string Shown { get; set; } = "";
    }

    private static readonly Lazy<Style> SingleStyle = new(static () =>
    {
        var s = new Style(typeof(ListBoxItem));
        s.Setters.Add(new Setter(UIElement.FocusableProperty, false));
        s.Setters.Add(new Setter(AutomationProperties.NameProperty, new System.Windows.Data.Binding("Shown")));
        s.Setters.Add(new Setter(Control.TemplateProperty, Kit.Template("""
            <ControlTemplate TargetType="ListBoxItem">
                <Border x:Name="B" CornerRadius="5" Padding="9,4,8,4" Background="Transparent"><TextBlock Text="{Binding Shown}" TextTrimming="CharacterEllipsis"/></Border>
                <ControlTemplate.Triggers>
                    <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="B" Property="Background" Value="{DynamicResource Brush.SurfaceHover}"/></Trigger>
                    <Trigger Property="IsSelected" Value="True"><Setter TargetName="B" Property="Background" Value="{DynamicResource Brush.AccentSoft}"/></Trigger>
                </ControlTemplate.Triggers>
            </ControlTemplate>
            """)));
        s.Seal();
        return s;
    });
}
