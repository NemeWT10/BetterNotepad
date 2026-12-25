using System.Windows;
using System.Windows.Automation.Peers;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;

namespace BetterNotepad.Office.Wpf.Ribbon;

/// <summary>The groups of one tab side by side, each as wide as the room allows. Also shows a single group inside a popup.</summary>
internal sealed class BodyView : FrameworkElement, IFocusTarget
{
    private const double Edge = 5, MoreWidth = 30;
    private readonly RibbonView _ribbon;
    private readonly RibbonGroup[] _groups;
    private readonly bool _floating;
    private readonly List<GroupView> _views = [];
    private readonly MoreButton _more;
    private GroupLayout[][]? _steps;
    private TextScale _scale;
    private int _hidden;

    public BodyView(RibbonView ribbon, RibbonGroup[] groups, bool floating)
    {
        (_ribbon, _groups, _floating) = (ribbon, groups, floating);
        _more = new MoreButton(ribbon.Labels["more.groups"], () => ribbon.OpenHiddenGroups(_more!, [.. _groups[^_hidden..]])) { Visibility = Visibility.Collapsed };
        foreach (var g in groups)
        {
            var v = new GroupView(g, ribbon);
            _views.Add(v);
            AddVisualChild(v);
        }
        AddVisualChild(_more);
    }

    /// <summary>All groups as buttons, for the popup with what did not fit.</summary>
    public bool ButtonsOnly { get; init; }

    public IReadOnlyList<GroupView> Groups => _views;

    protected override int VisualChildrenCount => _views.Count + 1;

    protected override Visual GetVisualChild(int index) => index < _views.Count ? _views[index] : _more;

    public IEnumerable<IItemView> Items => _views.SelectMany(static v => v.Items);

    public void Refresh()
    {
        foreach (var i in Items) i.Refresh();
    }

    protected override Size MeasureOverride(Size availableSize)
    {
        var scale = _ribbon.Scale;
        if (_steps is null || scale != _scale)
        {
            _scale = scale;
            _steps = [.. _groups.Select(g => GroupLayout.Steps(g, _ribbon.Labels, scale))];
        }
        var room = availableSize.Width - (_floating ? 0 : 2 * Edge);
        var levels = ButtonsOnly ? [.. _steps.Select(static s => s.Length - 1)]
            : double.IsInfinity(room) ? new int[_steps.Length]
            : AdaptivePlan.Fit(room, [.. _steps.Select(static s => s.Select(static l => l.Width).ToArray())], [.. _groups.Select(static g => g.Rank)]);
        var used = 0.0;
        for (var i = 0; i < _steps.Length; i++) used += _steps[i][levels[i]].Width;

        // narrower than all groups as buttons: the last ones go behind a "more" button
        _hidden = 0;
        if (used > room)
            while (_hidden < _groups.Length - 1 && used > room - MoreWidth)
            {
                _hidden++;
                used -= _steps[^_hidden][levels[^_hidden]].Width;
            }
        _more.Visibility = _hidden > 0 ? Visibility.Visible : Visibility.Collapsed;
        _more.Measure(new Size(MoreWidth, RibbonView.BodyHeight));

        var spare = double.IsInfinity(room) ? 0 : room - used;
        double x = 0;
        for (var i = 0; i < _views.Count; i++)
        {
            var layout = _steps[i][levels[i]];
            var width = layout.Width;
            if (layout.Grows is { } gallery)
            {
                var shown = (int)((layout.Items.First(p => p.Mode == ItemMode.Gallery).Box.Width - GroupLayout.GalleryStrip) / gallery.Width);
                var more = double.IsInfinity(room) ? 1 : Math.Clamp((int)(spare / gallery.Width), 0, gallery.Cells.Max - shown);
                width += more * gallery.Width;
                spare -= more * gallery.Width;
            }
            _views[i].Visibility = i >= _views.Count - _hidden ? Visibility.Collapsed : Visibility.Visible;
            _views[i].Set(layout, width, last: i == _views.Count - 1 - _hidden && _hidden == 0);
            _views[i].Measure(new Size(width, RibbonView.BodyHeight));
            if (i < _views.Count - _hidden) x += width;
        }
        return new Size(_floating ? x : double.IsInfinity(availableSize.Width) ? x : availableSize.Width, RibbonView.BodyHeight);
    }

    protected override Size ArrangeOverride(Size finalSize)
    {
        var x = _floating ? 0 : Edge;
        foreach (var v in _views)
        {
            if (v.Visibility != Visibility.Visible) continue;
            v.Arrange(new Rect(x, 0, v.GroupWidth, finalSize.Height));
            x += v.GroupWidth;
        }
        if (_hidden > 0) _more.Arrange(new Rect(x + 2, RibbonView.BodyTop, MoreWidth - 4, GroupLayout.ContentHeight));
        return finalSize;
    }

    /// <summary>Everything the keyboard can go to, left to right.</summary>
    internal List<FrameworkElement> Stops()
    {
        var list = new List<FrameworkElement>();
        Collect(this);
        return list;

        void Collect(DependencyObject d)
        {
            for (var i = 0; i < VisualTreeHelper.GetChildrenCount(d); i++)
            {
                if (VisualTreeHelper.GetChild(d, i) is not FrameworkElement { IsVisible: true } c) continue;
                if (c is { Focusable: true, IsEnabled: true }) list.Add(c);
                else Collect(c);
            }
        }
    }

    public void TakeFocus() => Stops().FirstOrDefault()?.Focus();

    /// <summary>Moves the focus from an element; Up from the first row goes to the tabs.</summary>
    internal bool Move(FocusNavigationDirection direction) => Spatial.Move(this, Stops(), direction);

    protected override void OnKeyDown(KeyEventArgs e)
    {
        base.OnKeyDown(e);
        // keys pressed in a popup come here too, through the logical tree
        if (e.Handled || !Stops().Any(static s => s.IsKeyboardFocusWithin)) return;
        if (Spatial.Of(e.Key) is { } dir)
        {
            e.Handled = true;
            if (!Move(dir) && dir == FocusNavigationDirection.Up && !_floating) _ribbon.FocusTabs();
        }
        else if (e.Key is Key.Home or Key.End)
        {
            e.Handled = true;
            var all = Stops();
            (e.Key == Key.Home ? all[0] : all[^1]).Focus();
        }
        else if (e.Key == Key.Tab)
        {
            // from group to group
            e.Handled = true;
            var back = (Keyboard.Modifiers & ModifierKeys.Shift) != 0;
            var shown = _views.Where(static v => v.IsVisible).ToList();
            var at = shown.FindIndex(static v => v.IsKeyboardFocusWithin);
            if (shown.Count == 0) return;
            shown[(at + (back ? shown.Count - 1 : 1)) % shown.Count].FocusFirst();
        }
    }

    /// <summary>"»" at the end of a very narrow ribbon.</summary>
    private sealed class MoreButton : PressElement
    {
        private readonly Action _open;

        public MoreButton(string label, Action open)
        {
            Label = label;
            _open = open;
        }

        protected override bool Expands => true;
        protected override bool ActsOnDown(int part) => true;
        protected override void Press(int part) => _open();

        protected override void OnRender(DrawingContext dc)
        {
            dc.DrawRectangle(Brushes.Transparent, null, new Rect(RenderSize));
            if (IsOver || IsOpen) dc.DrawRoundedRectangle(IsOpen ? Skin.Pressed : Skin.Hover, null, new Rect(RenderSize), 6, 6);
            DrawChevron(dc, Skin, Skin.Text, new Point(ActualWidth / 2 - 3, ActualHeight / 2), Scale, right: true);
            DrawChevron(dc, Skin, Skin.Text, new Point(ActualWidth / 2 + 3, ActualHeight / 2), Scale, right: true);
            DrawFocus(dc, new Rect(RenderSize), 6);
        }
    }

    protected override AutomationPeer OnCreateAutomationPeer() => new NamedPeer(this, AutomationControlType.Pane, "");
}

/// <summary>One group: its items in the chosen layout, its name below them, the small button for all options in the corner.</summary>
internal sealed class GroupView : FrameworkElement
{
    private readonly RibbonView _ribbon;
    private readonly RibbonGroup _group;
    private readonly List<(FrameworkElement El, Rect At)> _children = [];
    private GroupLayout? _layout;
    private bool _last;

    public GroupView(RibbonGroup group, RibbonView ribbon) => (_group, _ribbon) = (group, ribbon);

    public RibbonGroup Group => _group;

    public double GroupWidth { get; private set; }

    public GroupLayout? Layout => _layout;

    public IEnumerable<IItemView> Items => _children.Select(static c => c.El).OfType<IItemView>();

    public IEnumerable<(FrameworkElement El, Rect At)> Children => _children;

    protected override int VisualChildrenCount => _children.Count;

    protected override Visual GetVisualChild(int index) => _children[index].El;

    /// <summary>Shows the group in a layout; the items are made anew only when the layout is another one.</summary>
    public void Set(GroupLayout layout, double width, bool last)
    {
        if (ReferenceEquals(layout, _layout) && width == GroupWidth && last == _last) return;
        var other = !ReferenceEquals(layout, _layout);
        (_layout, _last) = (layout, last);
        var grown = width - layout.Width;
        GroupWidth = width;
        InvalidateVisual();
        InvalidateArrange();
        if (!other)
        {
            for (var i = 0; i < layout.Items.Count; i++) _children[i] = (_children[i].El, Place(layout.Items[i]));
            InvalidateMeasure();
            return;
        }
        foreach (var (el, _) in _children)
        {
            RemoveVisualChild(el);
        }
        _children.Clear();
        if (layout.IsButton) Add(new GroupButton(_group, _ribbon), new Rect(3, 0, width - 6, GroupLayout.ContentHeight + GroupLayout.LabelHeight));
        foreach (var p in layout.Items)
            Add(p.Mode switch
            {
                ItemMode.Check => new CheckView(p.Item, _ribbon),
                ItemMode.Field => new FieldView(p.Item, p.LabelWidth, p.Box.Width > p.Item.Width + 1, _ribbon),
                ItemMode.Gallery => new GalleryView(p.Item, _ribbon),
                _ => new ButtonView(p.Item, p.Mode, _ribbon),
            }, Place(p));
        if (_group.Launcher is { } launcher && !layout.IsButton) Add(new LauncherButton(launcher, _group, _ribbon), Rect.Empty);

        // the gallery takes the spare room, what follows it moves on
        Rect Place(Placement p)
        {
            var gallery = layout.Items.FirstOrDefault(static x => x.Mode == ItemMode.Gallery);
            if (gallery.Item is null || p.Box.X < gallery.Box.X) return p.Box;
            return p.Mode == ItemMode.Gallery ? new Rect(p.Box.X, p.Box.Y, p.Box.Width + grown, p.Box.Height) : new Rect(p.Box.X + grown, p.Box.Y, p.Box.Width, p.Box.Height);
        }

        void Add(FrameworkElement el, Rect at)
        {
            _children.Add((el, at));
            AddVisualChild(el);
        }
    }

    internal void FocusFirst()
    {
        foreach (var (el, _) in _children)
            if (el is { Focusable: true, IsEnabled: true })
            {
                el.Focus();
                return;
            }
        MoveFocus(new TraversalRequest(FocusNavigationDirection.First));
    }

    protected override Size MeasureOverride(Size availableSize)
    {
        foreach (var (el, at) in _children) el.Measure(at.IsEmpty ? new Size(18, 18) : at.Size);
        return new Size(GroupWidth, RibbonView.BodyHeight);
    }

    protected override Size ArrangeOverride(Size finalSize)
    {
        foreach (var (el, at) in _children)
            el.Arrange(at.IsEmpty ? new Rect(GroupWidth - 21, RibbonView.BodyTop + GroupLayout.ContentHeight + 1, 18, 17) : new Rect(at.X, at.Y + RibbonView.BodyTop, at.Width, at.Height));
        return finalSize;
    }

    protected override void OnRender(DrawingContext dc)
    {
        if (_layout is null) return;
        var (skin, scale) = (Skin.Of(this), TextScale.Of(this));
        if (!_last) dc.DrawRectangle(skin.Border, null, new Rect(scale.Snap(GroupWidth) - 1 / scale.Dpi, RibbonView.BodyTop + 4, 1 / scale.Dpi, GroupLayout.ContentHeight + 8));
        if (_layout.IsButton) return;
        foreach (var (text, at) in _layout.Captions) Txt.Line(dc, Txt.Make(text, Txt.Label, skin.Dim, scale), at.X, RibbonView.BodyTop + at.Y, scale);
        var label = _ribbon.Labels[_group.Id];
        var width = Txt.Width(label, Txt.Small, scale);
        var room = GroupWidth - (_group.Launcher is null ? 0 : 20);
        Txt.Line(dc, Txt.Make(label, Txt.Small, skin.Dim, scale), (_group.Launcher is not null && (GroupWidth + width) / 2 > room ? room - width : GroupWidth - width) / 2, RibbonView.BodyTop + GroupLayout.ContentHeight + 10, scale);
    }

    protected override AutomationPeer OnCreateAutomationPeer() => new NamedPeer(this, AutomationControlType.Group, _ribbon.Labels[_group.Id]);
}

/// <summary>Small corner button that opens all options of a group.</summary>
internal sealed class LauncherButton : PressElement, IItemView
{
    private readonly RibbonView _ribbon;
    private readonly string _command;

    public LauncherButton(string command, RibbonGroup group, RibbonView ribbon)
    {
        (_command, _ribbon) = (command, ribbon);
        Label = string.Format(System.Globalization.CultureInfo.CurrentCulture, ribbon.Labels["launcher"], ribbon.Labels[group.Id].ToLower(ribbon.Labels.Culture));
        Item = new RibbonItem(command, RibbonKind.Button, "more");
        IsEnabled = ribbon.Commands.State(command).Enabled;
    }

    public RibbonItem Item { get; }

    public void Refresh() => IsEnabled = _ribbon.Commands.State(_command).Enabled;

    protected override void Press(int part) => _ribbon.Host.Run(_command, null);

    protected override void OnRender(DrawingContext dc)
    {
        var (skin, scale) = (Skin, Scale);
        dc.DrawRectangle(Brushes.Transparent, null, new Rect(RenderSize));
        if (!IsEnabled) dc.PushOpacity(0.36);
        if (IsOver) dc.DrawRoundedRectangle(DownPart >= 0 ? skin.Pressed : skin.Hover, null, new Rect(1, 0, 16, 16), 4, 4);
        // a corner with an arrow into it
        var pen = skin.Pen(IsOver ? skin.Text : skin.Dim, 1);
        double x = scale.Snap(5) + 0.5, y = scale.Snap(4) + 0.5;
        dc.DrawLine(pen, new Point(x, y + 4), new Point(x, y));
        dc.DrawLine(pen, new Point(x, y), new Point(x + 4, y));
        dc.DrawLine(pen, new Point(x + 2.5, y + 2.5), new Point(x + 7, y + 7));
        dc.DrawLine(pen, new Point(x + 7, y + 3.5), new Point(x + 7, y + 7));
        dc.DrawLine(pen, new Point(x + 3.5, y + 7), new Point(x + 7, y + 7));
        if (!IsEnabled) dc.Pop();
        DrawFocus(dc, new Rect(1, 0, 16, 16), 4);
    }
}
