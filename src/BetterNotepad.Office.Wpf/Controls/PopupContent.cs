using System.Globalization;
using System.Windows;
using System.Windows.Automation.Peers;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using BetterNotepad.Office.Wpf.Icons;
using BetterNotepad.Office.Wpf.Ribbon;

namespace BetterNotepad.Office.Wpf.Controls;

/// <summary>A popup made from data: rows, grids of drawings, palettes and lists below each other, all reachable with the arrow keys.</summary>
internal sealed class PopupContent : FrameworkElement, IFocusTarget
{
    private readonly List<FrameworkElement> _parts = [];
    private readonly MenuHost _host;
    private readonly int _level;
    private DispatcherTimer? _delay;

    private PopupContent(MenuHost host, int level)
    {
        _host = host;
        _level = level;
        KeyboardNavigation.SetDirectionalNavigation(this, KeyboardNavigationMode.None);
        Unloaded += (_, _) => _delay?.Stop();
    }

    /// <summary>Menu rows reach almost to the frame, palettes and grids want a little more air.</summary>
    public double EdgeRoom { get; private init; }

    public static PopupContent Make(RibbonPopup popup, MenuHost host, int level)
    {
        var rowsOnly = popup.Parts.All(static p => p is EntriesPart || p is ChoicesPart { Columns: 1 });
        var c = new PopupContent(host, level) { EdgeRoom = rowsOnly ? 4 : 8 };
        if (popup.MaxHeight > 0)
        {
            c.Add(new ScrollBox(new PartColumn(popup.Parts.OfType<CellsPart>().Select(p => (p.Heading is { } h ? host.Labels[h] : null, (FrameworkElement)new CellGrid(p, host)))), popup.MaxHeight));
            return c;
        }
        foreach (var part in popup.Parts)
        {
            if (part.Heading is { } h) c.Add(new HeadingLine(host.Labels[h]));
            switch (part)
            {
                case EntriesPart x: c.AddRows(x.Entries); break;
                case CellsPart x: c.Add(new CellGrid(x, host)); break;
                case ChoicesPart { Columns: 1 } x: c.Add(ChoiceRows.Make(x, host)); break;
                case ChoicesPart x: c.Add(new ScrollBox(new CellGrid(x, host), x.MaxHeight)); break;
                case ColorsPart x: c.Add(new ColorPanel(x, host)); break;
                case FontsPart x: c.Add(new FontList(host, x.Command)); break;
                case SizesPart x: c.Add(SizeRows.Make(host, x.Command)); break;
                case TableSizePart x: c.Add(new TableSizeGrid(host, x.Command)); break;
                case EquationsPart x: c.Add(new ScrollBox(new PartColumn(EquationCells.Of(x, host, Skin.ColorOf(Skin.Of(host.Owner).Text))), 440)); break;
                case MathSymbolsPart x: c.Add(new ScrollBox(new PartColumn(EquationCells.Symbols(x, host)), 420)); break;
                case SymbolsPart x: c.Add(new ScrollBox(Symbols.Grid(host, x.Command), 380)); break;
            }
        }
        return c;
    }

    protected override int VisualChildrenCount => _parts.Count;

    protected override Visual GetVisualChild(int index) => _parts[index];

    private void Add(FrameworkElement el)
    {
        _parts.Add(el);
        AddVisualChild(el);
    }

    private void AddRows(RibbonEntry[] entries)
    {
        // the icon column is there when any row of the part has something in it
        double art = 0;
        bool icons = false, marks = false;
        foreach (var e in entries)
        {
            if (e.Icon is not null) icons = true;
            if (e.Art is { } a) art = Math.Max(art, Glances.RowSize(a).Width);
            if (e.Value is not null) marks = true;
        }
        foreach (var e in entries)
        {
            if (ReferenceEquals(e, RibbonEntry.Line)) Add(new SeparatorLine());
            else Add(new MenuRow(e, _host, this, Math.Max(art, icons ? 16 : 0), marks));
        }
    }

    protected override Size MeasureOverride(Size availableSize)
    {
        double w = 0, h = 0;
        foreach (var p in _parts)
        {
            p.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
            w = Math.Max(w, p.DesiredSize.Width);
            h += p.DesiredSize.Height;
        }
        return new Size(w, h);
    }

    protected override Size ArrangeOverride(Size finalSize)
    {
        double y = 0;
        foreach (var p in _parts)
        {
            p.Arrange(new Rect(0, y, finalSize.Width, p.DesiredSize.Height));
            y += p.DesiredSize.Height;
        }
        return finalSize;
    }

    /// <summary>The checked choice, otherwise the first element.</summary>
    public void TakeFocus()
    {
        foreach (var p in _parts)
            if (p is IFocusTarget t)
            {
                t.TakeFocus();
                return;
            }
        var all = Stops();
        (all.FirstOrDefault(static e => e is MenuRow { IsMarked: true } or ChoiceCell { IsMarked: true }) ?? all.FirstOrDefault())?.Focus();
    }

    private List<FrameworkElement> Stops()
    {
        var list = new List<FrameworkElement>();
        Collect(this);
        return list;

        void Collect(DependencyObject d)
        {
            for (var i = 0; i < VisualTreeHelper.GetChildrenCount(d); i++)
            {
                var c = VisualTreeHelper.GetChild(d, i);
                if (c is FrameworkElement { Focusable: true, IsEnabled: true, IsVisible: true } f) list.Add(f);
                else Collect(c);
            }
        }
    }

    protected override void OnKeyDown(KeyEventArgs e)
    {
        base.OnKeyDown(e);
        if (e.Handled) return;
        if (Spatial.Of(e.Key) is { } dir)
        {
            e.Handled = true;
            if (Spatial.Move(this, Stops(), dir, wrap: dir is FocusNavigationDirection.Up or FocusNavigationDirection.Down)) return;
            if (dir == FocusNavigationDirection.Left && _level > 0) _host.Popups.CloseFrom(_level);
        }
        else if (e.Key is Key.Home or Key.End or Key.Tab)
        {
            e.Handled = true;
            var all = Stops();
            if (all.Count == 0) return;
            if (e.Key == Key.Tab)
            {
                var at = all.FindIndex(static x => x.IsKeyboardFocusWithin);
                all[(at + ((Keyboard.Modifiers & ModifierKeys.Shift) != 0 ? all.Count - 1 : 1)) % all.Count].Focus();
            }
            else (e.Key == Key.Home ? all[0] : all[^1]).Focus();
        }
    }

    /// <summary>Typing a letter goes to the next row that starts with it.</summary>
    protected override void OnTextInput(TextCompositionEventArgs e)
    {
        base.OnTextInput(e);
        if (e.Handled || e.Text.Length != 1 || !char.IsLetterOrDigit(e.Text[0])) return;
        var rows = _parts.OfType<MenuRow>().Where(static r => r.IsEnabled).ToList();
        var at = rows.FindIndex(static r => r.IsKeyboardFocused);
        for (var i = 1; i <= rows.Count; i++)
        {
            var r = rows[(at + i + rows.Count) % rows.Count];
            if (!r.Label.StartsWith(e.Text, true, CultureInfo.CurrentCulture)) continue;
            r.Focus();
            e.Handled = true;
            return;
        }
    }

    /// <summary>The pointer came onto a row: after a moment its submenu opens, or the open one of another row closes.</summary>
    internal void Rest(MenuRow? row)
    {
        _delay?.Stop();
        if (row is null) return;
        _delay = new DispatcherTimer(TimeSpan.FromMilliseconds(180), DispatcherPriority.Input, (_, _) =>
        {
            _delay?.Stop();
            if (!row.IsMouseOver || row.IsOpen) return;
            if (row.Entry.Popup is not null) row.OpenSub(focus: false);
            else if (_host.Popups.Depth > _level + 1) _host.Popups.CloseFrom(_level + 1, giveFocusBack: false);
        }, Dispatcher);
    }

    internal int Level => _level;

    /// <summary>The list a text field steers while the user types.</summary>
    internal VirtualRows? List => _parts.OfType<VirtualRows>().FirstOrDefault();

    protected override AutomationPeer OnCreateAutomationPeer() => new NamedPeer(this, AutomationControlType.Menu, "");
}

/// <summary>A peer that only has a name and a kind.</summary>
internal sealed class NamedPeer(FrameworkElement owner, AutomationControlType type, string name) : FrameworkElementAutomationPeer(owner)
{
    protected override AutomationControlType GetAutomationControlTypeCore() => type;
    protected override string GetNameCore() => name;
    protected override string GetClassNameCore() => Owner.GetType().Name;
}

/// <summary>Small heading of a part of a popup.</summary>
internal sealed class HeadingLine(string text) : FrameworkElement
{
    protected override Size MeasureOverride(Size availableSize) => new(Txt.Width(text, Txt.Small, TextScale.Of(this), semi: true) + 16, 26);

    protected override void OnRender(DrawingContext dc)
    {
        var scale = TextScale.Of(this);
        Txt.Line(dc, Txt.Make(text, Txt.Small, Skin.Of(this).Dim, scale, semi: true, maxWidth: ActualWidth - 8), 6, 14, scale);
    }

    protected override AutomationPeer OnCreateAutomationPeer() => new NamedPeer(this, AutomationControlType.Header, text);
}

/// <summary>Thin line between groups of rows.</summary>
internal sealed class SeparatorLine : FrameworkElement
{
    protected override Size MeasureOverride(Size availableSize) => new(0, 9);

    protected override void OnRender(DrawingContext dc)
    {
        var scale = TextScale.Of(this);
        dc.DrawRectangle(Skin.Of(this).Separator, null, new Rect(8, scale.Snap(4), Math.Max(0, ActualWidth - 16), 1));
    }
}

/// <summary>A row of a menu: mark or icon or drawing, label (with a quieter second line), shortcut, arrow of a submenu.</summary>
internal sealed class MenuRow : PressElement
{
    private const double Side = 10, IconGap = 10;
    private readonly MenuHost _host;
    private readonly PopupContent _menu;
    private readonly double _iconColumn;
    private readonly string? _detail, _keys;
    private readonly bool _checks, _marks;

    public MenuRow(RibbonEntry entry, MenuHost host, PopupContent menu, double iconColumn, bool marks)
    {
        _marks = marks;
        Entry = entry;
        _host = host;
        _menu = menu;
        _iconColumn = iconColumn;
        Label = host.Labels[entry.Id];
        _detail = entry.Art is null ? null : host.Labels.Tip(entry.Id); // sizes of a page, not the explanations of buttons
        _keys = entry.Popup is null ? host.Labels.Keys?.Invoke(entry.Command ?? entry.Id) ?? entry.Keys : null;
        if (entry.Popup is null)
        {
            var state = host.Commands.State(entry.Command ?? entry.Id);
            IsEnabled = state.Enabled;
            IsMarked = entry.Value is null ? state.Checked == true : Equals(state.Value, entry.Value);
            _checks = true;
        }
    }

    public RibbonEntry Entry { get; }

    public bool IsMarked { get; }

    private Size Art => Entry.Art is { } a ? Glances.RowSize(a) : default;

    protected override bool Expands => Entry.Popup is not null;

    protected override (bool Can, bool? On) ToggleState => (_checks && IsMarked, IsMarked);

    protected override AutomationControlType ControlType => AutomationControlType.MenuItem;

    protected override object? BuildTip() => null;

    protected override Size MeasureOverride(Size availableSize)
    {
        var scale = Scale;
        var text = Math.Max(Txt.Width(Label, Txt.Tab, scale), _detail is null ? 0 : Txt.Width(_detail, Txt.Small, scale));
        // room for the mark is always there, so rows do not jump when one gets marked
        var w = Side + MarkRoom + (_iconColumn > 0 ? _iconColumn + IconGap : 0) + text + (_keys is null ? 0 : 26 + Txt.Width(_keys, Txt.Small, scale)) + (Expands ? 24 : 0) + Side + 4;
        return new Size(Math.Max(w, 150), Math.Max(_detail is null ? 32 : 44, Art.Height > 0 ? Art.Height + 10 : 0));
    }

    /// <summary>Rows with an icon show the mark as a tinted ground behind the icon; without one a check mark gets its own column.</summary>
    private double MarkRoom => _iconColumn > 0 ? 0 : _marks || IsMarked ? 22 : 2;

    protected override void OnRender(DrawingContext dc)
    {
        var (skin, scale) = (Skin, Scale);
        double w = ActualWidth, h = ActualHeight, mid = h / 2;
        if (!IsEnabled) dc.PushOpacity(0.38);
        if (IsOver || IsKeyboardFocused || IsOpen) dc.DrawRoundedRectangle(DownPart >= 0 ? skin.Pressed : skin.Hover, null, new Rect(0, 1, w, h - 2), 8, 8);
        var x = Side;
        if (IsMarked && _iconColumn > 0) dc.DrawRoundedRectangle(skin.AccentSoft, null, new Rect(x - 5, mid - Math.Max(13, Art.Height / 2 + 2), _iconColumn + 10, Math.Max(26, Art.Height + 4)), 6, 6);
        else if (IsMarked) IconArt.Draw(dc, "check", new Point(scale.Snap(x - 1), scale.Snap(mid - 8)), 16, skin, scale.Dpi, skin.AccentText);
        x += MarkRoom;
        if (_iconColumn > 0)
        {
            if (Entry.Art is { } art) Glances.Draw(dc, art, new Rect(scale.Snap(x + (_iconColumn - Art.Width) / 2), scale.Snap(mid - Art.Height / 2), Art.Width, Art.Height), skin, scale, Entry.Value);
            else if (Entry.Icon is { } icon) IconArt.Draw(dc, icon, new Point(scale.Snap(x + (_iconColumn - 16) / 2), scale.Snap(mid - 8)), 16, skin, scale.Dpi);
            x += _iconColumn + IconGap;
        }
        Txt.Line(dc, Txt.Make(Label, Txt.Tab, skin.Text, scale), x, _detail is null ? mid : mid - 8, scale);
        if (_detail is not null) Txt.Line(dc, Txt.Make(_detail, Txt.Small, skin.Dim, scale), x, mid + 9, scale);
        if (_keys is not null)
        {
            var keys = Txt.Make(_keys, Txt.Small, skin.Dim, scale);
            Txt.Line(dc, keys, w - Side - 2 - keys.Width, mid, scale);
        }
        if (Expands) DrawChevron(dc, skin, skin.Dim, new Point(w - Side - 4, mid), scale, right: true);
        if (!IsEnabled) dc.Pop();
    }

    protected override void HoverChanged(bool over)
    {
        if (over)
        {
            Focus();
            _menu.Rest(this);
            if (Entry is { Popup: null, Value: not null }) _host.Commands.Preview(Entry.Command ?? Entry.Id, Entry.Value);
        }
        else if (Entry is { Popup: null, Value: not null }) _host.Commands.Preview(Entry.Command ?? Entry.Id, null);
    }

    protected override void OnKeyDown(KeyEventArgs e)
    {
        if (e.Key == Key.Right && Expands)
        {
            e.Handled = true;
            OpenSub(focus: true);
            return;
        }
        base.OnKeyDown(e);
    }

    internal void OpenSub(bool focus)
    {
        if (Entry.Popup is not { } popup) return;
        var level = _menu.Level + 1;
        var content = PopupContent.Make(popup, _host, level);
        _host.Popups.Open(content, this, null, level, beside: true, focus: focus, padding: content.EdgeRoom);
    }

    protected override void Press(int part)
    {
        if (Expands)
        {
            if (!IsOpen) OpenSub(focus: true);
            return;
        }
        _host.Run(Entry.Command ?? Entry.Id, Entry.Value);
    }
}

/// <summary>A grid of drawings with names: shapes, bullets, chart types, styles of the document.</summary>
internal sealed class CellGrid : FrameworkElement
{
    private const double HeadingHeight = 24;
    private readonly List<(FrameworkElement El, bool Heading)> _cells = [];
    private readonly int _columns;
    private readonly double _w, _h;

    public CellGrid(CellsPart part, MenuHost host)
    {
        (_columns, _w, _h) = (part.Columns, part.CellWidth, part.CellHeight);
        foreach (var e in part.Entries)
        {
            var state = host.Commands.State(e.Command ?? e.Id);
            Add(new ChoiceCell(host, e.Command ?? e.Id, e.Value, host.Labels[e.Id], part.Labels, (dc, box, skin, scale) =>
            {
                if (e.Art is { } art) Glances.Draw(dc, art, box, skin, scale, e.Value);
                else if (e.Icon is { } icon)
                {
                    var size = Math.Min(28, Math.Min(box.Width, box.Height) - 8);
                    IconArt.Draw(dc, icon, new Point(scale.Snap(box.X + (box.Width - size) / 2), scale.Snap(box.Y + (box.Height - size) / 2)), size, skin, scale.Dpi);
                }
            }) { IsEnabled = state.Enabled, IsMarked = e.Value is not null && Equals(state.Value, e.Value) }, false);
        }
    }

    public CellGrid(ChoicesPart part, MenuHost host) : this(host, part.Command, host.Commands.Choices(part.Command), part.Columns, part.CellWidth, part.CellHeight, part.Labels)
    {
    }

    public CellGrid(MenuHost host, string command, IReadOnlyList<RibbonChoice> choices, int columns, double width, double height, bool labels = false)
    {
        (_columns, _w, _h) = (columns, width, height);
        var state = host.Commands.State(command);
        string? heading = null;
        foreach (var c in choices)
        {
            if (c.Heading is { } h && h != heading) Add(new HeadingLine(heading = h), true);
            Add(new ChoiceCell(host, command, c.Value, c.Label, labels, (dc, box, skin, scale) => DrawChoice(dc, c, box, skin, scale)) { IsEnabled = state.Enabled, IsMarked = Equals(state.Value, c.Value) }, false);
        }
    }

    internal static void DrawChoice(DrawingContext dc, RibbonChoice c, Rect box, Skin skin, TextScale scale)
    {
        if (c.Look is { } look)
        {
            box.Inflate(-7, -6);
            look.Draw(dc, c.Label, box, skin, scale);
        }
        else if (c.Icon is { } icon) IconArt.Draw(dc, icon, new Point(scale.Snap(box.X + (box.Width - 24) / 2), scale.Snap(box.Y + (box.Height - 24) / 2)), 24, skin, scale.Dpi);
        else Txt.Line(dc, Txt.Make(c.Label, Txt.Label, skin.Text, scale, maxWidth: box.Width - 12, align: TextAlignment.Center), box.X + 6, box.Y + box.Height / 2, scale);
    }

    private void Add(FrameworkElement el, bool heading)
    {
        _cells.Add((el, heading));
        AddVisualChild(el);
    }

    protected override int VisualChildrenCount => _cells.Count;

    protected override Visual GetVisualChild(int index) => _cells[index].El;

    protected override Size MeasureOverride(Size availableSize) => new(_columns * _w, Lay(false));

    protected override Size ArrangeOverride(Size finalSize)
    {
        Lay(true);
        return finalSize;
    }

    private double Lay(bool arrange)
    {
        double y = 0;
        var col = 0;
        foreach (var (el, heading) in _cells)
        {
            if (heading)
            {
                if (col > 0) y += _h;
                col = 0;
                Place(el, new Rect(0, y, _columns * _w, HeadingHeight));
                y += HeadingHeight;
                continue;
            }
            Place(el, new Rect(col * _w, y, _w, _h));
            if (++col < _columns) continue;
            col = 0;
            y += _h;
        }
        return col > 0 ? y + _h : y;

        void Place(FrameworkElement el, Rect r)
        {
            if (arrange) el.Arrange(r);
            else el.Measure(r.Size);
        }
    }
}

/// <summary>One cell of a grid or of the gallery strip.</summary>
internal sealed class ChoiceCell : PressElement
{
    private readonly MenuHost _host;
    private readonly string _command;
    private readonly object? _value;
    private readonly bool _showLabel;
    private readonly Action<DrawingContext, Rect, Skin, TextScale> _draw;

    public ChoiceCell(MenuHost host, string command, object? value, string label, bool showLabel, Action<DrawingContext, Rect, Skin, TextScale> draw)
    {
        (_host, _command, _value, _showLabel, _draw) = (host, command, value, showLabel, draw);
        Label = label;
    }

    public object? Value => _value;

    private bool _marked;

    public bool IsMarked
    {
        get => _marked;
        set
        {
            if (_marked == value) return;
            _marked = value;
            InvalidateVisual();
        }
    }

    /// <summary>In the ribbon hovering must not take the keyboard from the document; in a popup the hovered cell is the current one.</summary>
    public bool InRibbon { get; init; }

    protected override (bool Can, bool? On) ToggleState => (_marked, _marked);

    protected override AutomationControlType ControlType => AutomationControlType.ListItem;

    // a name that is cut under the picture is told in full by the tooltip
    protected override object? BuildTip() => _showLabel && Txt.Width(Label, Txt.Small, Scale) <= ActualWidth - 6 ? null : base.BuildTip();

    protected override Size MeasureOverride(Size availableSize) => new(double.IsInfinity(availableSize.Width) ? 0 : availableSize.Width, double.IsInfinity(availableSize.Height) ? 0 : availableSize.Height);

    protected override void OnRender(DrawingContext dc)
    {
        var (skin, scale) = (Skin, Scale);
        var box = new Rect(1, 1, Math.Max(0, ActualWidth - 2), Math.Max(0, ActualHeight - 2));
        if (box.Width < 4 || box.Height < 4) return;
        if (!IsEnabled) dc.PushOpacity(0.38);
        if (_marked) dc.DrawRoundedRectangle(skin.AccentSoft, null, box, 7, 7);
        if (IsOver || IsKeyboardFocused) dc.DrawRoundedRectangle(DownPart >= 0 ? skin.Pressed : skin.Hover, null, box, 7, 7);
        if (_marked) dc.DrawRoundedRectangle(null, skin.Pen(skin.AccentText, 1), new Rect(box.X + 0.5, box.Y + 0.5, box.Width - 1, box.Height - 1), 6.5, 6.5);
        dc.PushClip(new RectangleGeometry(box, 7, 7));
        _draw(dc, _showLabel ? new Rect(box.X, box.Y + 2, box.Width, box.Height - 20) : box, skin, scale);
        dc.Pop();
        if (_showLabel) Txt.Line(dc, Txt.Make(Label, Txt.Small, skin.Text, scale, maxWidth: box.Width - 4, align: TextAlignment.Center), box.X + 2, box.Bottom - 11, scale);
        if (!IsEnabled) dc.Pop();
    }

    protected override void HoverChanged(bool over)
    {
        if (over && !InRibbon) Focus();
        _host.Commands.Preview(_command, over ? _value : null);
    }

    protected override void Press(int part) => _host.Run(_command, _value);
}
