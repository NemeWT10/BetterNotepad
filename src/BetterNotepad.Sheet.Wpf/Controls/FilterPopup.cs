using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Shapes;
using System.Windows.Threading;
using BetterNotepad.Sheet.Formats;
using BetterNotepad.Sheet.Wpf.Drawing;

namespace BetterNotepad.Sheet.Wpf.Controls;

/// <summary>
/// Behind the arrow of a filtered column: sorting, a searchable list of its values with counts, conditions, colors. The values are
/// collected beside the UI, so a column of 100 000 rows opens at once and fills in a moment later. Dates stand in a tree of years, months
/// and days.
/// </summary>
internal sealed class FilterPopup
{
    /// <summary>More different values than this are only reached by searching.</summary>
    private const int MaxShown = 10_000;

    /// <summary>A value in the list with its check mark; or a year or month with what belongs to it.</summary>
    internal sealed class Entry(string text, string shown, int count, Entry? parent = null, DateTime? date = null) : INotifyPropertyChanged
    {
        private bool? _checked = true;
        private bool _open;
        private int _count = count;

        public string Text { get; } = text;
        public string Shown { get; } = shown;
        /// <summary>Empty for what is not counted (items of a pivot table).</summary>
        public string Count => _count < 0 ? "" : _count.ToString("N0", System.Globalization.CultureInfo.CurrentCulture);
        public Entry? Parent { get; } = parent;
        public DateTime? Date { get; } = date;
        public List<Entry> Children { get; } = [];
        public int Level => Parent is null ? 0 : Parent.Level + 1;
        public bool IsGroup => Children.Count > 0;
        public bool IsBlank => Text.Length == 0 && Date is null;
        public Thickness Indent => new(Level * 16, 0, 0, 0);

        /// <summary>Beside a tree the other values keep room for the arrow, so that all check marks of a level stand in one line.</summary>
        public Visibility Arrow { get; set; } = Visibility.Collapsed;

        /// <summary>Found by the search.</summary>
        public bool IsFound { get; set; } = true;

        public void Add(Entry child, int count)
        {
            Children.Add(child);
            for (var g = this; g is not null; g = g.Parent) g._count += count;
        }

        /// <summary>null = some of a group.</summary>
        public bool? IsChecked
        {
            get => _checked;
            set
            {
                if (_checked == value) return;
                Check(value == true || _checked is null); // a click on "some" means all
                Parent?.Settle();
                Changed?.Invoke();
            }
        }

        public bool IsOpen
        {
            get => _open;
            set
            {
                if (_open == value || !IsGroup) return;
                _open = value;
                Tell(nameof(IsOpen));
                Opened?.Invoke(this);
            }
        }

        private void Check(bool on)
        {
            foreach (var c in Children)
                if (c.IsFound) c.Check(on);
            Set(on);
        }

        /// <summary>A group is checked as its members are.</summary>
        public void Settle()
        {
            bool all = true, none = true;
            foreach (var c in Children)
            {
                if (!c.IsFound) continue;
                all &= c._checked == true;
                none &= c._checked == false;
            }
            Set(all ? true : none ? false : null);
            Parent?.Settle();
        }

        private void Set(bool? on)
        {
            if (_checked == on) return;
            _checked = on;
            Tell(nameof(IsChecked));
        }

        private void Tell(string name) => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(name));

        public event PropertyChangedEventHandler? PropertyChanged;
        public Action? Changed;
        public Action<Entry>? Opened;
    }

    private readonly SheetLabels _l;
    private readonly Workbook _book;
    private readonly Worksheet _sheet;
    private readonly SheetTable? _table;
    private readonly AutoFilter _filter;
    private readonly int _column;
    private readonly Popup _popup;
    private readonly ContentControl _page = new() { Focusable = false };
    private readonly ListBox _list = new() { BorderThickness = default, Background = Brushes.Transparent, Height = 208, Focusable = false };
    private readonly TextBox _search = Kit.Field();
    private readonly CheckBox _all = new() { Focusable = false };
    private readonly TextBlock _note = Kit.Label("", "TextFaint", 11.5);
    private readonly CheckBox _add = new() { Visibility = Visibility.Collapsed, Focusable = false };
    private readonly Button _ok;
    /// <summary>All values, and those the search lets through; without years and months.</summary>
    private List<Entry> _entries = [], _shown = [];
    /// <summary>What stands on the first level: years, then the other values.</summary>
    private List<Entry> _roots = [];
    private ObservableCollection<Entry> _rows = [];
    private bool _quiet;
    private ValueKind _kind = ValueKind.Text;
    private bool _dates;
    private DispatcherTimer? _searchTimer;
    private ContextMenu? _menu;

    public FilterPopup(SheetLabels labels, Workbook book, Worksheet sheet, SheetTable? table, AutoFilter filter, int column, UIElement target, Rect place)
    {
        (_l, _book, _sheet, _table, _filter, _column) = (labels, book, sheet, table, filter, column);
        _ok = Kit.Primary(_l["ok"], Accept);
        _popup = Kit.Popup(_page, target, padding: 6);
        _popup.Placement = PlacementMode.Bottom;
        _popup.PlacementRectangle = place;
        _popup.HorizontalOffset = -10;
        _popup.Child.SetValue(FrameworkElement.MinWidthProperty, 268.0);
        _popup.PreviewKeyDown += (_, e) =>
        {
            if (e.Key == Key.Escape) Close();
            else if (e.Key == Key.Enter && _ok.IsVisible && _ok.IsEnabled) Accept();
            else if (!_search.IsKeyboardFocusWithin || !WalkKey(e.Key)) return;
            e.Handled = true;
        };
        _all.Click += (_, _) => CheckAll(_all.IsChecked == true);
        _all.Content = Kit.Label(_l["filter.all"]);
        _all.Template = CheckTemplate;
        _add.Content = Kit.Label(_l["filter.add"]);
        _add.Template = CheckTemplate;
        _list.SetResourceReference(Control.ForegroundProperty, "Brush.Text");
        _list.ItemContainerStyle = ItemStyle();
        _list.SetValue(VirtualizingPanel.IsVirtualizingProperty, true);
        _list.SetValue(VirtualizingPanel.VirtualizationModeProperty, VirtualizationMode.Recycling);
        _list.SetValue(ScrollViewer.HorizontalScrollBarVisibilityProperty, ScrollBarVisibility.Disabled);
        _search.TextChanged += (_, _) =>
        {
            _list.SelectedIndex = -1;
            _searchTimer ??= new DispatcherTimer(TimeSpan.FromMilliseconds(_entries.Count > 2000 ? 120 : 1), DispatcherPriority.Background, (_, _) =>
            {
                _searchTimer!.Stop();
                Search();
            }, _search.Dispatcher);
            _searchTimer.Stop();
            _searchTimer.Start();
        };
    }

    public bool IsReadOnly { get; init; }

    /// <summary>Takes the new criteria; null = everything passes.</summary>
    public required Action<FilterCriteria?> Apply { get; init; }

    public required Action<bool> Sort { get; init; }

    /// <summary>The values being collected (tests).</summary>
    internal Task Collecting { get; private set; } = Task.CompletedTask;

    internal IReadOnlyList<Entry> Shown => _shown;

    /// <summary>The lines of the list as they stand now.</summary>
    internal IReadOnlyList<Entry> Rows => _rows;

    internal Popup Window => _popup;

    internal void Find(string text)
    {
        _search.Text = text;
        Search();
    }

    internal FrameworkElement Page => (FrameworkElement)_page.Content;

    public void Open()
    {
        Prepare();
        _popup.IsOpen = true;
        _search.Focus();
    }

    /// <summary>Builds the page and starts collecting, without showing it.</summary>
    internal void Prepare()
    {
        ShowMain();
        Collect();
    }

    public void Close()
    {
        _searchTimer?.Stop();
        if (_menu is not null) _menu.IsOpen = false;
        _popup.IsOpen = false;
    }

    // ───────────── values ─────────────

    private void Collect()
    {
        _note.Text = _l["filter.counting"];
        _ok.IsEnabled = false;
        Collecting = Task.Run(() =>
        {
            try
            {
                return _book.Editor.FilterValues(_sheet, _table, _column);
            }
            catch (Exception)
            {
                return []; // the sheet changed under it; the popup closes with any click anyway
            }
        }).ContinueWith(t =>
        {
            var values = t.Result;
            var now = _filter.Columns.IndexOf(c => c.Column == _column) is >= 0 and var i ? _filter.Columns[i].Criteria : null;
            var given = now as ValueFilter;
            var chosen = given is null ? null : ((IEnumerable<string>)given.Values).Select(Plain).ToHashSet(StringComparer.CurrentCultureIgnoreCase);
            _entries = new List<Entry>(values.Count);
            _roots = [];
            Dictionary<int, Entry> years = [], months = [];
            int numbers = 0, dates = 0, texts = 0;
            foreach (var v in values)
            {
                if (v.IsDate) dates += v.Count;
                else if (v.Value.Kind == ValueKind.Number) numbers += v.Count;
                else if (v.Text.Length > 0) texts += v.Count;
                Entry e;
                bool on;
                if (v.IsDate && SheetDates.FromSerial(v.Value.Number, _book.Date1904) is { } day)
                {
                    if (!years.TryGetValue(day.Year, out var year)) years[day.Year] = year = Group(new Entry("", day.Year.ToString(System.Globalization.CultureInfo.InvariantCulture), 0));
                    if (!months.TryGetValue(day.Year * 12 + day.Month, out var month))
                    {
                        month = months[day.Year * 12 + day.Month] = Group(new Entry("", _l.Culture.DateTimeFormat.MonthNames[day.Month - 1], 0, year));
                        year.Add(month, 0);
                    }
                    e = new Entry(v.Text, day.Day.ToString("00", System.Globalization.CultureInfo.InvariantCulture), v.Count, month, day);
                    month.Add(e, v.Count);
                    on = given is null || chosen!.Contains(Plain(v.Text)) || given.Dates.IndexOf(g => Covers(g, day)) >= 0;
                }
                else
                {
                    _roots.Add(e = new Entry(v.Text, v.Text.Length == 0 ? _l["filter.blanks"] : v.Text.ReplaceLineEndings(" "), v.Count));
                    on = given is null || (v.Text.Length == 0 ? given.Blanks : chosen!.Contains(Plain(v.Text)));
                }
                e.IsChecked = on;
                e.Changed = OnChecked;
                _entries.Add(e);
            }
            if (years.Count > 0)
            {
                foreach (var e in _entries) e.Arrow = Visibility.Hidden;
                _roots.InsertRange(0, years.OrderByDescending(y => y.Key).Select(y => y.Value)); // the newest first
                if (years.Count == 1) _roots[0].IsOpen = true;
            }

            Entry Group(Entry g)
            {
                (g.Arrow, g.Changed, g.Opened) = (Visibility.Visible, OnChecked, OnOpened);
                return g;
            }
            _dates = dates > numbers && dates > texts;
            _kind = numbers >= texts && numbers > 0 ? ValueKind.Number : ValueKind.Text;
            ShowMain();
            Search();
        }, TaskScheduler.FromCurrentSynchronizationContext());
    }

    /// <summary>No-break spaces in shown numbers are typed as plain ones.</summary>
    private static string Plain(string s) => s.Replace('\u00A0', ' ').Replace('\u202F', ' ').Trim();

    private static bool Covers(DateGroup g, DateTime d) => g.Year == d.Year && (g.Grouping == "year" || g.Month == d.Month && (g.Grouping == "month" || g.Day == d.Day));

    private bool IsSearching => Plain(_search.Text).Length > 0;

    private void Search()
    {
        var needle = Plain(_search.Text);
        bool Has(string s) => Plain(s).Contains(needle, StringComparison.CurrentCultureIgnoreCase);
        _shown = needle.Length == 0 ? _entries : _entries.FindAll(e => Has(e.Text.Length > 0 ? e.Text : e.Shown) || e.Parent is { } month && (Has(month.Shown) || Has(month.Parent!.Shown)));
        foreach (var e in _entries)
            for (var x = e; x is not null; x = x.Parent) x.IsFound = false;
        foreach (var e in _shown)
            for (var x = e; x is { IsFound: false }; x = x.Parent) x.IsFound = true;
        _quiet = true;
        if (needle.Length > 0)
            foreach (var e in _shown) e.IsChecked = true; // what is found is chosen, as in Excel
        foreach (var year in _roots)
            foreach (var month in year.Children) month.Settle();
        _quiet = false;
        _rows = new ObservableCollection<Entry>(_roots.SelectMany(Lines).Take(MaxShown));
        _list.ItemsSource = _rows;
        _note.Text = _shown.Count == 0 ? _l["filter.none"] : _shown.Count > MaxShown ? _l.Format("filter.more", MaxShown.ToString("N0", _l.Culture)) : "";
        _note.Visibility = _note.Text.Length > 0 ? Visibility.Visible : Visibility.Collapsed;
        ((TextBlock)_all.Content).Text = _l[needle.Length > 0 ? "filter.found" : "filter.all"];
        _add.Visibility = needle.Length > 0 && _filter.Columns.IndexOf(c => c.Column == _column && c.Criteria is ValueFilter) >= 0 ? Visibility.Visible : Visibility.Collapsed;
        OnChecked();
    }

    /// <summary>An entry with everything that is unfolded under it; a search unfolds what it found.</summary>
    private IEnumerable<Entry> Lines(Entry e) => !e.IsFound ? [] : e.IsGroup && (e.IsOpen || IsSearching) ? e.Children.SelectMany(Lines).Prepend(e) : [e];

    private void OnOpened(Entry e)
    {
        var at = _rows.IndexOf(e);
        if (at < 0) return;
        while (at + 1 < _rows.Count && _rows[at + 1].Level > e.Level) _rows.RemoveAt(at + 1);
        if (!e.IsOpen) return;
        foreach (var line in Lines(e).Skip(1)) _rows.Insert(++at, line);
    }

    /// <summary>The list from the search field: up and down, the space bar checks, left and right fold a year or month.</summary>
    internal bool WalkKey(Key key)
    {
        var at = _list.SelectedIndex;
        if (key is Key.Down or Key.Up)
        {
            if (_rows.Count == 0) return true;
            at = key == Key.Down ? Math.Min(_rows.Count - 1, at + 1) : Math.Max(-1, at - 1);
            _list.SelectedIndex = at; // above the first line is the search field again
            if (at >= 0) _list.ScrollIntoView(_rows[at]);
            return true;
        }
        if (at < 0) return false;
        var e = _rows[at];
        switch (key)
        {
            case Key.Space: e.IsChecked = e.IsChecked != true; return true;
            case Key.Right when e.IsGroup && !e.IsOpen && !IsSearching: e.IsOpen = true; return true;
            case Key.Left when e.IsGroup && e.IsOpen && !IsSearching: e.IsOpen = false; return true;
            case Key.Left when e.Parent is { } up && !IsSearching:
                _list.SelectedIndex = _rows.IndexOf(up);
                _list.ScrollIntoView(up);
                return true;
            default: return false;
        }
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
        int n = 0;
        foreach (var e in _shown) n += e.IsChecked == true ? 1 : 0;
        _all.IsChecked = n == 0 ? false : n == _shown.Count ? true : null;
        _ok.IsEnabled = n > 0 && !IsReadOnly;
    }

    internal void Accept()
    {
        var searching = Plain(_search.Text).Length > 0;
        var keep = searching && _add.IsChecked == true && _filter.Columns.IndexOf(c => c.Column == _column) is >= 0 and var i && _filter.Columns[i].Criteria is ValueFilter old ? old : null;
        var chosen = _shown.FindAll(e => e.IsChecked == true);
        if (chosen.Count == 0) return;
        Close();
        if (chosen.Count == _entries.Count)
        {
            Apply(null);
            return;
        }
        var values = chosen.Where(e => !e.IsBlank && e.Date is null).Select(e => e.Text);
        if (keep is not null) values = values.Concat(keep.Values).Distinct(StringComparer.CurrentCultureIgnoreCase);
        var picked = chosen.ToHashSet();
        List<DateGroup> dates = keep is null ? [] : [.. keep.Dates];
        foreach (var year in _roots)
            if (year.IsGroup) Take(year);
        Apply(new ValueFilter(values.ToArray(), chosen.Exists(e => e.IsBlank) || keep?.Blanks == true, dates.Distinct().ToArray()));

        // a whole year or month is written as such: rows added later belong to it
        void Take(Entry e)
        {
            if (All(e))
            {
                var day = First(e);
                dates.Add(e.Level switch { 0 => new DateGroup("year", day.Year), 1 => new DateGroup("month", day.Year, day.Month), _ => new DateGroup("day", day.Year, day.Month, day.Day) });
            }
            else
                foreach (var c in e.Children) Take(c);
        }
        bool All(Entry e) => e.IsGroup ? e.Children.TrueForAll(All) : picked.Contains(e);
        static DateTime First(Entry e) => e.Date ?? First(e.Children[0]);
    }

    // ───────────── pages ─────────────

    private void ShowMain()
    {
        var stack = new StackPanel();
        var (asc, desc) = _dates ? ("sort.old", "sort.new") : _kind == ValueKind.Number ? ("sort.small", "sort.large") : ("sort.az", "sort.za");
        if (!IsReadOnly)
        {
            stack.Children.Add(Row(asc, "sort", () => Done(() => Sort(false))));
            stack.Children.Add(Row(desc, "sort.desc", () => Done(() => Sort(true))));
            stack.Children.Add(Kit.Separator());
        }
        var name = _sheet.Text(_filter.Range.Top, _filter.Range.Left + _column).Text;
        if (name.Length == 0) name = CellRef.ColumnName(_filter.Range.Left + _column);
        if (name.Length > 24) name = name[..24] + "…";
        var active = _filter.Columns.IndexOf(c => c.Column == _column && c.Criteria is not null) >= 0;
        var clear = Row(null, "filter.clear", () => Done(() => Apply(null)), _l.Format("filter.clear", name));
        clear.IsEnabled = active && !IsReadOnly;
        stack.Children.Add(clear);
        var (fills, fonts) = Colors();
        if (fills.Count + fonts.Count > 0) stack.Children.Add(Row("filter.color", "palette", () => ShowColors(fills, fonts), more: true));
        stack.Children.Add(Row(_dates ? "filter.date" : _kind == ValueKind.Number ? "filter.number" : "filter.text", "filter", ShowConditions, more: true));
        stack.Children.Add(Kit.Separator());
        if (_search.Parent is Panel old) old.Children.Clear();
        var field = new Grid { Margin = new Thickness(4, 2, 4, 4) };
        field.Children.Add(_search);
        var hint = Kit.Label(_l["filter.search"], "TextFaint");
        hint.Margin = new Thickness(9, 0, 0, 0);
        hint.IsHitTestVisible = false;
        hint.SetBinding(UIElement.VisibilityProperty, new Binding("Text.Length") { Source = _search, Converter = EmptyIsVisible.Instance });
        field.Children.Add(hint);
        stack.Children.Add(field);
        foreach (var part in new FrameworkElement[] { _all, _list, _note, _add })
        {
            (part.Parent as Panel)?.Children.Remove(part);
            part.Margin = ReferenceEquals(part, _list) ? new Thickness(0, 0, 0, 2) : new Thickness(8, 2, 4, 2);
            stack.Children.Add(part);
        }
        stack.Children.Add(Buttons(_ok));
        _page.Content = stack;
    }

    private void Done(Action act)
    {
        Close();
        act();
    }

    private FrameworkElement Buttons(Button ok)
    {
        (ok.Parent as Panel)?.Children.Remove(ok);
        var row = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right, Margin = new Thickness(4, 6, 4, 2) };
        ok.Margin = new Thickness(0, 0, 8, 0);
        row.Children.Add(ok);
        row.Children.Add(Kit.Secondary(_l["cancelButton"], Close));
        return row;
    }

    private Button Row(string? id, string icon, Action click, string? text = null, bool more = false)
    {
        var g = new Grid { Margin = new Thickness(6, 0, 6, 0) };
        g.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(24) });
        g.ColumnDefinitions.Add(new ColumnDefinition());
        g.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        g.Children.Add(new IconView(icon, 16) { HorizontalAlignment = HorizontalAlignment.Left });
        var label = Kit.Label(text ?? _l[id!]);
        Grid.SetColumn(label, 1);
        g.Children.Add(label);
        if (more)
        {
            var arrow = FormulaBar.Chevron();
            arrow.LayoutTransform = new RotateTransform(-90);
            Grid.SetColumn(arrow, 2);
            g.Children.Add(arrow);
        }
        var b = Kit.Flat(g, null, click, height: 28);
        b.HorizontalContentAlignment = HorizontalAlignment.Stretch;
        System.Windows.Automation.AutomationProperties.SetName(b, label.Text);
        return b;
    }

    /// <summary>Colors the cells of the column have by their own format.</summary>
    private (List<SheetColor> Fills, List<SheetColor> Fonts) Colors()
    {
        List<SheetColor> fills = [], fonts = [];
        var seen = new HashSet<int>();
        var column = _filter.Range.Left + _column;
        var normal = _book.Styles.NormalFont.Color;
        for (var row = _sheet.Store.NextRow(_filter.Range.Top + 1); row >= 0 && row <= _filter.Range.Bottom; row = _sheet.Store.NextRow(row + 1))
        {
            if (!_sheet.Store.TryGet(row, column, out var cell) || !seen.Add(cell.Style)) continue;
            var s = _book.Styles[cell.Style];
            if (s.Fill is { Pattern: FillPattern.Solid, Gradient: null } f && f.Foreground.IsSet && !fills.Contains(f.Foreground)) fills.Add(f.Foreground);
            if (s.Font.Color.IsSet && s.Font.Color != normal && s.Font.Color != SheetColor.Theme(1) && !fonts.Contains(s.Font.Color)) fonts.Add(s.Font.Color);
        }
        return (fills, fonts);
    }

    private FrameworkElement Back(string title)
    {
        var chevron = FormulaBar.Chevron();
        chevron.LayoutTransform = new RotateTransform(90);
        var row = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(2, 0, 2, 4) };
        row.Children.Add(Kit.Flat(chevron, _l["back"], ShowMain, 26));
        var t = Kit.Label(title);
        t.FontWeight = FontWeights.SemiBold;
        t.Margin = new Thickness(4, 0, 0, 0);
        row.Children.Add(t);
        return row;
    }

    private void ShowColors(List<SheetColor> fills, List<SheetColor> fonts)
    {
        var stack = new StackPanel();
        stack.Children.Add(Back(_l["filter.color"]));
        foreach (var (title, colors, font) in new[] { ("filter.color.cell", fills, false), ("filter.color.font", fonts, true) })
        {
            if (colors.Count == 0) continue;
            var head = Kit.Label(_l[title], "TextDim", 11.5);
            head.Margin = new Thickness(8, 4, 0, 2);
            stack.Children.Add(head);
            var wrap = new WrapPanel { MaxWidth = 256, Margin = new Thickness(4, 0, 4, 4) };
            foreach (var c in colors)
            {
                var dot = new Border { Width = 40, Height = 22, CornerRadius = new CornerRadius(5), Margin = new Thickness(3), BorderThickness = new Thickness(1),
                    Background = Ink.Brush(_book.Palette.Resolve(c) ?? Office.Drawing.Rgba.Black), Cursor = Cursors.Hand };
                dot.SetResourceReference(Border.BorderBrushProperty, "Brush.BorderStrong");
                dot.MouseLeftButtonUp += (_, _) => Done(() => Apply(new ColorFilter(c, font)));
                wrap.Children.Add(dot);
            }
            stack.Children.Add(wrap);
        }
        _page.Content = stack;
    }

    // ───────────── conditions ─────────────

    /// <summary>A way to compare, as Excel writes it: an operator and stars around the text.</summary>
    private sealed record Op(string Id, CompareOp Compare, string Before = "", string After = "");

    private static readonly Op None = new("op.none", CompareOp.Equal), Equal = new("op.equal", CompareOp.Equal), NotEqual = new("op.notEqual", CompareOp.NotEqual),
        Greater = new("op.greater", CompareOp.Greater), GreaterEqual = new("op.greaterEqual", CompareOp.GreaterOrEqual),
        Less = new("op.less", CompareOp.Less), LessEqual = new("op.lessEqual", CompareOp.LessOrEqual), After = new("op.after", CompareOp.Greater), Before = new("op.before", CompareOp.Less),
            Begins = new("op.begins", CompareOp.Equal, "", "*"),
        NotBegins = new("op.notBegins", CompareOp.NotEqual, "", "*"), Ends = new("op.ends", CompareOp.Equal, "*"), NotEnds = new("op.notEnds", CompareOp.NotEqual, "*"),
            Contains = new("op.contains", CompareOp.Equal, "*", "*"), NotContains = new("op.notContains", CompareOp.NotEqual, "*", "*");

    private void ShowConditions()
    {
        var text = _kind == ValueKind.Text && !_dates;
        Op[] ops = _dates ? [Equal, NotEqual, After, Before] : text ? [Contains, NotContains, Equal, NotEqual, Begins, NotBegins, Ends, NotEnds]
            : [Equal, NotEqual, Greater, GreaterEqual, Less, LessEqual];
        var stack = new StackPanel();
        stack.Children.Add(Back(_l[_dates ? "filter.date" : text ? "filter.text" : "filter.number"]));
        if (!text)
        {
            (string Id, FilterCriteria Criteria)[] quick = _dates
                ? [("op.today", new DynamicFilter("today")), ("op.yesterday", new DynamicFilter("yesterday")), ("op.thisWeek", new DynamicFilter("thisWeek")),
                    ("op.thisMonth", new DynamicFilter("thisMonth")), ("op.lastMonth", new DynamicFilter("lastMonth")), ("op.thisYear", new DynamicFilter("thisYear"))]
                : [("op.top10", new Top10Filter(10, Percent: false, Bottom: false)), ("op.above", new DynamicFilter("aboveAverage")), ("op.below", new DynamicFilter("belowAverage"))];
            var wrap = new WrapPanel { MaxWidth = 262, Margin = new Thickness(2, 0, 2, 4) };
            foreach (var (id, criteria) in quick)
            {
                var chip = Kit.Secondary(_l[id], () => Done(() => Apply(criteria)));
                chip.MinWidth = 0;
                chip.Height = 25;
                chip.Margin = new Thickness(2);
                chip.IsEnabled = !IsReadOnly;
                wrap.Children.Add(chip);
            }
            stack.Children.Add(wrap);
            stack.Children.Add(Kit.Separator());
        }
        var first = new Condition(this, ops, text ? Contains : _dates ? After : Greater, optional: false);
        var second = new Condition(this, [None, .. ops], None, optional: true);
        // what is set now
        if (_filter.Columns.IndexOf(c => c.Column == _column) is >= 0 and var i && _filter.Columns[i].Criteria is CustomFilter now)
        {
            first.Set(now.Op1, now.Value1);
            if (now.Op2 is { } op2) second.Set(op2, now.Value2 ?? "");
        }
        var and = true;
        var join = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(6, 4, 6, 4) };
        RadioButton Choice(string id, bool value)
        {
            var r = new RadioButton { Content = Kit.Label(_l[id]), IsChecked = value == and, Margin = new Thickness(0, 0, 14, 0), VerticalContentAlignment = VerticalAlignment.Center };
            r.Checked += (_, _) => and = value;
            return r;
        }
        if (_filter.Columns.IndexOf(c => c.Column == _column && c.Criteria is CustomFilter { And: false, Op2: not null }) >= 0) and = false;
        join.Children.Add(Choice("and", true));
        join.Children.Add(Choice("or", false));
        stack.Children.Add(first.Element);
        stack.Children.Add(join);
        stack.Children.Add(second.Element);
        var ok = Kit.Primary(_l["ok"], () =>
        {
            if (first.Value is not { } a) return;
            Done(() => Apply(second.Value is { } b ? new CustomFilter(a.Op, a.Text, and, b.Op, b.Text) : new CustomFilter(a.Op, a.Text)));
        });
        ok.IsEnabled = !IsReadOnly;
        stack.Children.Add(Buttons(ok));
        _page.Content = stack;
        first.Focus();
    }

    /// <summary>One line of the custom filter: how to compare, and with what.</summary>
    private sealed class Condition
    {
        private readonly FilterPopup _owner;
        private readonly Op[] _ops;
        private readonly TextBox _value = Kit.Field();
        private readonly TextBlock _name = Kit.Label("");
        private Op _op;

        public Condition(FilterPopup owner, Op[] ops, Op start, bool optional)
        {
            (_owner, _ops, _op) = (owner, ops, start);
            var g = new Grid { Margin = new Thickness(4, 2, 4, 2) };
            g.RowDefinitions.Add(new RowDefinition());
            g.RowDefinitions.Add(new RowDefinition());
            var content = new Grid { Margin = new Thickness(8, 0, 8, 0) };
            content.Children.Add(_name);
            var arrow = FormulaBar.Chevron();
            arrow.HorizontalAlignment = HorizontalAlignment.Right;
            content.Children.Add(arrow);
            Button? choose = null;
            choose = Kit.Flat(content, null, () =>
            {
                var menu = _owner._menu = new ContextMenu { PlacementTarget = choose, Placement = PlacementMode.Bottom };
                foreach (var o in _ops)
                {
                    var item = new MenuItem { Header = _owner._l[o.Id], IsChecked = o == _op };
                    item.Click += (_, _) => Choose(o);
                    menu.Items.Add(item);
                }
                menu.IsOpen = true;
            }, height: 28);
            choose.HorizontalContentAlignment = HorizontalAlignment.Stretch;
            g.Children.Add(choose);
            _value.Margin = new Thickness(4, 2, 4, 2);
            Grid.SetRow(_value, 1);
            g.Children.Add(_value);
            Element = g;
            _ = optional;
            Choose(start);
        }

        public FrameworkElement Element { get; }

        public void Focus() => _value.Dispatcher.BeginInvoke(_value.Focus);

        private void Choose(Op o)
        {
            _op = o;
            _name.Text = _owner._l[o.Id];
            _value.IsEnabled = o != None;
        }

        public void Set(CompareOp op, string value)
        {
            bool head = value.StartsWith('*') && value.Length > 1, tail = value.EndsWith('*') && value.Length > 1;
            var found = _ops.FirstOrDefault(o => o != None && o.Compare == op && o.Before == (head ? "*" : "") && o.After == (tail ? "*" : ""))
                ?? _ops.FirstOrDefault(o => o != None && o.Compare == op);
            if (found is null) return;
            Choose(found);
            _value.Text = value.Trim('*');
        }

        /// <summary>null when nothing is asked for.</summary>
        public (CompareOp Op, string Text)? Value
        {
            get
            {
                if (_op == None || _value.Text.Trim().Length == 0) return null;
                var t = _value.Text.Trim();
                // numbers and dates as the file keeps them
                if (_op.Before.Length + _op.After.Length == 0 && InputParser.Parse(t, NumberFormats.Get("General"), _owner._book.Culture,
                    _owner._book.Date1904).Value is { Kind: ValueKind.Number } n) t = n.Number.ToString("R", System.Globalization.CultureInfo.InvariantCulture);
                return (_op.Compare, _op.Before + t + _op.After);
            }
        }
    }

    // ───────────── looks ─────────────

    private sealed class EmptyIsVisible : IValueConverter
    {
        public static readonly EmptyIsVisible Instance = new();
        public object Convert(object value, Type targetType, object parameter, System.Globalization.CultureInfo culture) => value is 0 ? Visibility.Visible : Visibility.Collapsed;
        public object ConvertBack(object value, Type targetType, object parameter, System.Globalization.CultureInfo culture) => throw new NotSupportedException();
    }

    internal static readonly ControlTemplate CheckTemplate = Kit.Template("""
        <ControlTemplate TargetType="CheckBox">
            <Grid Background="Transparent">
                <Grid.ColumnDefinitions><ColumnDefinition Width="22"/><ColumnDefinition/></Grid.ColumnDefinitions>
                <Border x:Name="B" Width="15" Height="15" CornerRadius="4" BorderThickness="1" HorizontalAlignment="Left" BorderBrush="{DynamicResource Brush.TextFaint}" Background="Transparent">
                    <Grid>
                        <Path x:Name="C" Data="M3,6.5 L5.6,9.2 L10.4,3.8" Stroke="{DynamicResource Brush.OnAccent}" StrokeThickness="1.6" StrokeStartLineCap="Round" StrokeEndLineCap="Round"
                            StrokeLineJoin="Round" Visibility="Collapsed"/>
                        <Border x:Name="H" Width="7" Height="2" CornerRadius="1" Background="{DynamicResource Brush.OnAccent}" Visibility="Collapsed"/>
                    </Grid>
                </Border>
                <ContentPresenter Grid.Column="1" VerticalAlignment="Center"/>
            </Grid>
            <ControlTemplate.Triggers>
                <Trigger Property="IsChecked" Value="True">
                    <Setter TargetName="B" Property="Background" Value="{DynamicResource Brush.Accent}"/><Setter TargetName="B" Property="BorderBrush" Value="{DynamicResource Brush.Accent}"/>
                    <Setter TargetName="C" Property="Visibility" Value="Visible"/>
                </Trigger>
                <Trigger Property="IsChecked" Value="{x:Null}">
                    <Setter TargetName="B" Property="Background" Value="{DynamicResource Brush.Accent}"/><Setter TargetName="B" Property="BorderBrush" Value="{DynamicResource Brush.Accent}"/>
                    <Setter TargetName="H" Property="Visibility" Value="Visible"/>
                </Trigger>
            </ControlTemplate.Triggers>
        </ControlTemplate>
        """);

    internal static Style ItemStyle()
    {
        var s = new Style(typeof(ListBoxItem));
        s.Setters.Add(new Setter(UIElement.FocusableProperty, false));
        s.Setters.Add(new Setter(Control.TemplateProperty, Kit.Template("""
            <ControlTemplate TargetType="ListBoxItem">
                <Border x:Name="B" CornerRadius="5" Padding="8,3,8,3" Background="Transparent">
                  <DockPanel Margin="{Binding Indent}">
                    <ToggleButton DockPanel.Dock="Left" Width="16" Margin="-4,0,4,0" Focusable="False" IsChecked="{Binding IsOpen}" Visibility="{Binding Arrow}"
                        AutomationProperties.Name="{Binding Shown}">
                        <ToggleButton.Template><ControlTemplate TargetType="ToggleButton">
                            <Border Background="Transparent">
                                <Path x:Name="P" Data="M0,0 L3.5,3.5 L0,7" Stroke="{DynamicResource Brush.TextDim}" StrokeThickness="1.4" StrokeStartLineCap="Round" StrokeEndLineCap="Round"
                                    HorizontalAlignment="Center" VerticalAlignment="Center" RenderTransformOrigin="0.5,0.5"/>
                            </Border>
                            <ControlTemplate.Triggers><Trigger Property="IsChecked" Value="True">
                                <Setter TargetName="P" Property="RenderTransform"><Setter.Value><RotateTransform Angle="90"/></Setter.Value></Setter></Trigger></ControlTemplate.Triggers>
                        </ControlTemplate></ToggleButton.Template>
                    </ToggleButton>
                    <CheckBox x:Name="K" IsChecked="{Binding IsChecked}" Focusable="False" AutomationProperties.Name="{Binding Shown}">
                        <Grid>
                            <Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
                            <TextBlock Text="{Binding Shown}" TextTrimming="CharacterEllipsis"/>
                            <TextBlock Grid.Column="1" Text="{Binding Count}" Margin="8,0,0,0" FontSize="11.5" VerticalAlignment="Center" Foreground="{DynamicResource Brush.TextFaint}"/>
                        </Grid>
                    </CheckBox>
                  </DockPanel>
                </Border>
                <ControlTemplate.Triggers><Trigger Property="IsSelected" Value="True">
                <Setter TargetName="B" Property="Background" Value="{DynamicResource Brush.SurfaceHover}"/></Trigger><Trigger Property="IsMouseOver" Value="True">
                <Setter TargetName="B" Property="Background" Value="{DynamicResource Brush.SurfaceHover}"/></Trigger></ControlTemplate.Triggers>
            </ControlTemplate>
            """)));
        s.Resources.Add(typeof(CheckBox), CheckStyle());
        return s;
    }

    internal static Style CheckStyle()
    {
        var s = new Style(typeof(CheckBox));
        s.Setters.Add(new Setter(Control.TemplateProperty, CheckTemplate));
        s.Setters.Add(new Setter(Control.ForegroundProperty, new DynamicResourceExtension("Brush.PanelText"))); // Windows' own is black in every theme
        return s;
    }
}
