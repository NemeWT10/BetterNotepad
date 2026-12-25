using System.Windows;
using System.Windows.Automation.Peers;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Effects;
using System.Windows.Threading;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Controls;

namespace BetterNotepad.Office.Wpf.Ribbon;

/// <summary>
/// The tool bar with tabs of a Word or Excel document. It is given a <see cref="RibbonDefinition"/> (what there is), <see cref="IRibbonCommands"/>
/// (what it does and how it is now) and <see cref="RibbonLabels"/> (texts). Only the shown tab exists; after a change of the selection or the
/// document the view calls <see cref="Refresh"/>, nothing is polled. Put it above the document: collapsed, its tools open over the document.
/// </summary>
public sealed class RibbonView : FrameworkElement, IPopupOwner
{
    public const double TabsHeight = 34;
    internal const double BodyTop = 5, BodyHeight = 93;
    private readonly TabStrip _strip;
    private readonly KeyTipLayer _tipLayer = new();
    private readonly Border _shade = new() { Visibility = Visibility.Collapsed };
    private readonly Router _router;
    private readonly List<Popup> _popups = [];
    private BodyView? _body;
    private RibbonTab _shown;
    private RibbonTab? _before;
    private string[] _contexts = [];
    private bool _collapsed, _overlay, _refreshQueued, _altAlone;
    private WeakReference<IInputElement>? _focusBefore;
    private Window? _window;
    private List<(string Text, FrameworkElement El)>? _tips;
    private string _typed = "";

    public RibbonView(RibbonDefinition definition, IRibbonCommands commands, RibbonLabels? labels = null, RibbonMemory? memory = null)
    {
        Definition = definition;
        _shown = definition.Tabs[0];
        _router = new Router(this, commands);
        Host = new MenuHost(this, _router, labels ?? new RibbonLabels(), memory, (id, value) => Run(id, value));
        UseLayoutRounding = true;
        FocusManager.SetIsFocusScope(this, true); // the document keeps its own focus while the ribbon is used
        KeyboardNavigation.SetTabNavigation(this, KeyboardNavigationMode.None);
        KeyboardNavigation.SetDirectionalNavigation(this, KeyboardNavigationMode.None);
        Panel.SetZIndex(this, 10); // its tools open over the document when it is collapsed
        Skin.Follow(this);
        _strip = new TabStrip(this);
        foreach (var el in new FrameworkElement[] { _shade, _strip, _tipLayer })
        {
            AddVisualChild(el);
        }
        _shade.Effect = new DropShadowEffect { BlurRadius = 22, ShadowDepth = 6, Direction = 270, Opacity = 0.35 };
        _shade.SetResourceReference(Border.BackgroundProperty, "Brush.TabActive");
        _strip.Show(VisibleTabs());
        _strip.PinChanged();
        Loaded += OnLoaded;
        Unloaded += OnUnloaded;
    }

    // ── what the module uses ──

    public RibbonDefinition Definition { get; }

    public IRibbonCommands Commands => _router;

    /// <summary>Popups in the ribbon's style for other places: menus, forms, palettes.</summary>
    public MenuHost Host { get; }

    public RibbonMemory Memory => Host.Memory;

    /// <summary>The document's theme: its colors in the palette, its fonts in the font list.</summary>
    public Theme Theme
    {
        get => Host.Theme;
        set => Host.Theme = value;
    }

    /// <summary>Texts; set again after a change of the language.</summary>
    public RibbonLabels Labels
    {
        get => Host.Labels;
        set
        {
            Host.Labels = value;
            Host.Popups.CloseAll();
            var tabs = VisibleTabs();
            _strip.Show([]);
            _strip.Show(tabs);
            _strip.PinChanged();
            DropBody();
            InvalidateMeasure();
        }
    }

    /// <summary>With two documents side by side only the one that has the user answers to Alt and Ctrl+F1.</summary>
    public Func<bool> IsActive { get; set; } = static () => true;

    /// <summary>The keyboard should go back to the document, and where it was before is not known any more.</summary>
    public event Action? FocusRequested;

    /// <summary>Collapsed to the tab names, or not any more: the module keeps it in the settings.</summary>
    public event Action? CollapsedChanged;

    public bool IsCollapsed
    {
        get => _collapsed;
        set
        {
            if (_collapsed == value) return;
            _collapsed = value;
            _overlay = false;
            Host.Popups.CloseAll();
            HideKeyTips();
            _strip.PinChanged();
            _strip.SelectionChanged();
            if (value) DropBody();
            InvalidateMeasure();
            InvalidateVisual();
            CollapsedChanged?.Invoke();
        }
    }

    /// <summary>Id of the chosen tab.</summary>
    public string SelectedTab
    {
        get => _shown.Id;
        set
        {
            if (VisibleTabs().FirstOrDefault(t => t.Id == value) is { } tab) Select(tab);
        }
    }

    /// <summary>
    /// The states may have changed (selection, document, focus). Cheap to call as often as you like: one pass follows when the current input is
    /// done, asks only for what is on screen and repaints only what differs.
    /// </summary>
    public void Refresh()
    {
        if (_refreshQueued || !IsLoaded) return;
        _refreshQueued = true;
        Dispatcher.BeginInvoke(DispatcherPriority.Loaded, RefreshNow);
    }

    /// <summary>The same at once.</summary>
    public void RefreshNow()
    {
        _refreshQueued = false;
        foreach (var q in _strip.Quick) q.Refresh();
        _body?.Refresh();
        for (var i = 0; i < Host.Popups.Depth; i++)
            if (Host.Popups.ContentAt(i) is BodyView b) b.Refresh();
    }

    /// <summary>What is selected in the document: tabs of these contexts ("table", "picture") are shown after the others.</summary>
    /// <param name="open">Goes to the tab of this context (something was just inserted, a picture was double-clicked).</param>
    public void SetContexts(IEnumerable<string> contexts, string? open = null)
    {
        var next = contexts.ToArray();
        if (!next.SequenceEqual(_contexts))
        {
            _contexts = next;
            var tabs = VisibleTabs();
            _strip.Show(tabs);
            if (!tabs.Contains(_shown)) Select(_before is not null && tabs.Contains(_before) ? _before : tabs[0]);
            else _strip.SelectionChanged();
        }
        if (open is not null && VisibleTabs().FirstOrDefault(t => t.Context == open) is { } tab) Select(tab);
    }

    /// <summary>Opens a small form under the button of a command (or under its group or the tab row when it is not on screen).</summary>
    public void OpenForm(string command, FormSpec form)
    {
        var anchor = AnchorOf(command);
        Host.OpenForm(form, anchor, ReferenceEquals(anchor, _strip) ? new Rect(8, 0, 100, TabsHeight) : null);
    }

    /// <summary>The element that stands for a command now.</summary>
    internal FrameworkElement AnchorOf(string command)
    {
        foreach (var g in _body?.Groups ?? [])
        {
            if (g.Items.FirstOrDefault(i => i.Item.Id == command || i.Item.Popup is { } p && Contains(p, command)) is FrameworkElement el) return el;
            if (g.Layout is { IsButton: true } && (g.Group.Launcher == command || Definition.Items(new RibbonTab("", [g.Group])).Any(i => i.Id == command))) return g.Children.First().El;
        }
        return _strip;
    }

    private static bool Contains(RibbonPopup p, string command) => p.Parts.Any(part => (part switch { EntriesPart x => x.Entries, CellsPart x => x.Entries, _ => [] }).Any(e => (e.Command ?? e.Id) == command || e.Popup is { } sub && Contains(sub, command)));

    /// <summary>Shows the key tips, as Alt does.</summary>
    public void ShowKeyTips()
    {
        if (!IsVisible) return;
        RememberFocus();
        Host.Popups.CloseAll();
        TipsForTabs();
    }

    // ── parts used by the items ──

    internal RibbonTab? ShownTab => _collapsed && !_overlay ? null : _shown;

    internal bool LineMoves { get; private set; }

    internal BodyView? Body => _body;

    internal TabStrip Strip => _strip;

    internal bool IsOverlayOpen => _overlay;

    internal TextScale Scale => TextScale.Of(this);

    /// <summary>What a color button applies: the color picked last, or the usual one.</summary>
    internal object LastValue(string id) => Memory.Last.GetValueOrDefault(id) ?? (id.EndsWith(".highlight", StringComparison.Ordinal) ? "yellow"
        : new RibbonColor(id.EndsWith("font.color", StringComparison.Ordinal) ? new Rgba(0xFFFF0000) : id is "sheet.fill" ? new Rgba(0xFFFFFF00) : Theme.Color("accent1"), id.EndsWith("font.color", StringComparison.Ordinal) || id is "sheet.fill" ? null : "accent1"));

    internal Color? LastColor(string id) => LastValue(id) switch
    {
        string s => Glances.HighlightColor(s),
        RibbonColor { Color: { } c } => Color.FromRgb(c.R, c.G, c.B),
        _ => null,
    };

    /// <summary>Whether anything in a popup can be used now.</summary>
    internal bool AnyEnabled(RibbonPopup popup) => popup.Parts.Any(p => p switch
    {
        EntriesPart x => x.Entries.Any(One), CellsPart x => x.Entries.Any(One),
        ChoicesPart x => State(x.Command), ColorsPart x => State(x.Command), FontsPart x => State(x.Command), SizesPart x => State(x.Command), TableSizePart x => State(x.Command), SymbolsPart x => State(x.Command),
        EquationsPart x => State(x.Command), MathSymbolsPart x => State(x.Command),
        _ => false,
    });

    private bool One(RibbonEntry e) => e.Id.Length > 0 && (e.Popup is { } p ? AnyEnabled(p) : State(e.Command ?? e.Id));

    private bool State(string id) => _router.State(id).Enabled;

    /// <summary>The state for painting: a disabled command without a word about being on is off, not "partly on".</summary>
    internal RibbonState StateOf(string id) => _router.State(id) is { Enabled: true } s ? s : _router.State(id) is { Checked: true } on ? on : new RibbonState(false);

    /// <summary>The label of a value in a field's own list ("percent" → "Percent").</summary>
    internal string ChoiceText(RibbonItem item, string value)
    {
        foreach (var part in item.Popup?.Parts ?? [])
            if (part is EntriesPart rows && rows.Entries.FirstOrDefault(e => Equals(e.Value, value)) is { } entry) return Labels[entry.Id];
        return value;
    }

    internal FieldView? ActiveField { get; set; }

    /// <param name="stay">The user keeps working in the ribbon (arrows of a number field).</param>
    internal void Run(string id, object? value, bool stay = false)
    {
        if (!stay)
        {
            ActiveField?.Settle();
            HideKeyTips();
            CloseOverlay();
            if (IsKeyboardFocusWithin) ReturnFocus();
        }
        _router.Execute(id, value);
        Refresh();
    }

    internal void RememberFocus()
    {
        if (Keyboard.FocusedElement is { } f && !(f is DependencyObject d && IsInside(d))) _focusBefore = new WeakReference<IInputElement>(f);
    }

    internal void ReturnFocus()
    {
        if (_focusBefore?.TryGetTarget(out var f) == true && f is UIElement { IsVisible: true, IsEnabled: true } el && el.Focus()) return;
        Keyboard.ClearFocus();
        FocusRequested?.Invoke();
    }

    private bool IsInside(DependencyObject? d)
    {
        for (; d is not null; d = (d is Visual ? VisualTreeHelper.GetParent(d) : null) ?? LogicalTreeHelper.GetParent(d))
            if (ReferenceEquals(d, this)) return true;
        return false;
    }

    // ── tabs ──

    private List<RibbonTab> VisibleTabs()
    {
        var now = _contexts.SelectMany(c => Definition.Tabs.Where(t => t.Context == c)).ToList();
        return [.. now.Where(static t => t.First), .. Definition.Tabs.Where(static t => t.Context is null), .. now.Where(static t => !t.First)];
    }

    internal void Select(RibbonTab tab)
    {
        if (ReferenceEquals(tab, _shown)) return;
        var tabs = VisibleTabs();
        var way = Math.Sign(tabs.IndexOf(tab) - tabs.IndexOf(_shown));
        if (_shown.Context is null) _before = _shown;
        _shown = tab;
        Host.Popups.CloseAll();
        DropBody();
        LineMoves = true;
        _strip.SelectionChanged();
        InvalidateMeasure();
        if (!IsLoaded || _collapsed && !_overlay) return;
        UpdateLayout();
        LineMoves = false;
        if (_body is not null) OfficeMotion.Glide(_body, way * 14);
    }

    /// <summary>A click on a tab: shows it; collapsed, its tools open over the document or close again.</summary>
    internal void TabPressed(RibbonTab tab, bool keep = false)
    {
        HideKeyTips();
        if (!_collapsed)
        {
            Select(tab);
            return;
        }
        if (_overlay && ReferenceEquals(tab, _shown))
        {
            if (!keep) CloseOverlay();
            return;
        }
        var opening = !_overlay;
        _overlay = true;
        if (ReferenceEquals(tab, _shown)) _strip.SelectionChanged();
        else Select(tab);
        InvalidateMeasure();
        UpdateLayout();
        if (!opening || _body is null) return;
        OfficeMotion.Appear(_body, -8, 1, 200);
        OfficeMotion.Appear(_shade, -8, 1, 200);
    }

    internal void CloseOverlay()
    {
        if (!_overlay) return;
        _overlay = false;
        Host.Popups.CloseAll();
        DropBody();
        _strip.SelectionChanged();
        InvalidateMeasure();
    }

    internal void OpenHiddenTabs(FrameworkElement anchor, RibbonTab[] tabs) =>
        Host.Open(new RibbonPopup(new EntriesPart([.. tabs.Select(static t => new RibbonEntry(t.Id) { Command = Router.TabCommand, Value = t.Id })])), anchor);

    internal void OpenHiddenGroups(FrameworkElement anchor, RibbonGroup[] groups)
    {
        if (Host.Popups.IsOpen) Host.Popups.CloseAll();
        else Host.Popups.Open(new BodyView(this, groups, floating: true) { ButtonsOnly = true }, anchor, closed: Refresh, padding: 6);
    }

    private void DropBody()
    {
        ActiveField = null;
        if (_body is null) return;
        RemoveVisualChild(_body);
        _body = null;
    }

    // ── layout ──

    protected override int VisualChildrenCount => _body is null ? 3 : 4;

    protected override Visual GetVisualChild(int index) => (index, _body) switch { (0, _) => _shade, (1, { } b) => b, (1, null) or (2, { }) => _strip, _ => _tipLayer };

    protected override Size MeasureOverride(Size availableSize)
    {
        var width = double.IsInfinity(availableSize.Width) ? 1200 : availableSize.Width;
        _strip.Measure(new Size(width, TabsHeight));
        _tipLayer.Measure(new Size(width, TabsHeight + BodyHeight));
        var open = !_collapsed || _overlay;
        if (open && _body is null)
        {
            _body = new BodyView(this, _shown.Groups, floating: false);
            AddVisualChild(_body);
        }
        _shade.Visibility = _overlay ? Visibility.Visible : Visibility.Collapsed;
        _shade.Measure(new Size(width, BodyHeight));
        _body?.Measure(new Size(width, BodyHeight));
        return new Size(width, _collapsed ? TabsHeight + 1 : TabsHeight + BodyHeight + 1);
    }

    protected override Size ArrangeOverride(Size finalSize)
    {
        _strip.Arrange(new Rect(0, 0, finalSize.Width, TabsHeight));
        _shade.Arrange(new Rect(0, TabsHeight, finalSize.Width, BodyHeight));
        _body?.Arrange(new Rect(0, TabsHeight, finalSize.Width, BodyHeight));
        _tipLayer.Arrange(new Rect(0, 0, finalSize.Width, TabsHeight + BodyHeight));
        return finalSize;
    }

    protected override Geometry? GetLayoutClip(Size layoutSlotSize) => null; // the collapsed ribbon's tools reach over the document

    protected override void OnRender(DrawingContext dc)
    {
        var skin = Skin.Of(this);
        dc.DrawRectangle(skin.Strip, null, new Rect(RenderSize));
        dc.DrawRectangle(skin.Border, null, new Rect(0, ActualHeight - 1, ActualWidth, 1));
    }

    protected override void OnDpiChanged(DpiScale oldDpi, DpiScale newDpi)
    {
        base.OnDpiChanged(oldDpi, newDpi);
        DropBody();
        InvalidateMeasure();
    }

    // only popups are logical children; the parts of the ribbon are visual children, which is all that inherited values and resources need
    protected override System.Collections.IEnumerator LogicalChildren => _popups.GetEnumerator();

    void IPopupOwner.Adopt(Popup popup)
    {
        _popups.Add(popup);
        AddLogicalChild(popup);
    }

    void IPopupOwner.Release(Popup popup)
    {
        _popups.Remove(popup);
        RemoveLogicalChild(popup);
    }

    // ── window: Alt, Ctrl+F1, clicks elsewhere ──

    private void OnLoaded(object sender, RoutedEventArgs e)
    {
        if (_shade.Effect is DropShadowEffect { IsFrozen: false } s) (s.Color, s.Opacity) = (Skin.Of(this).Shadow, Skin.Of(this).ShadowOpacity);
        if (_window is not null) return;
        _window = Window.GetWindow(this);
        if (_window is null) return;
        _window.PreviewKeyDown += OnWindowKeyDown;
        _window.PreviewKeyUp += OnWindowKeyUp;
        _window.PreviewMouseDown += OnWindowMouseDown;
        _window.PreviewTextInput += OnWindowText;
        _window.Deactivated += OnWindowLeft;
    }

    private void OnUnloaded(object sender, RoutedEventArgs e)
    {
        Host.Popups.CloseAll();
        HideKeyTips();
        CloseOverlay();
        _focusBefore = null;
        if (_window is null) return;
        _window.PreviewKeyDown -= OnWindowKeyDown;
        _window.PreviewKeyUp -= OnWindowKeyUp;
        _window.PreviewMouseDown -= OnWindowMouseDown;
        _window.PreviewTextInput -= OnWindowText;
        _window.Deactivated -= OnWindowLeft;
        _window = null;
    }

    private static bool IsAlt(KeyEventArgs e) => e.Key == Key.System && e.SystemKey is Key.LeftAlt or Key.RightAlt || e.Key is Key.LeftAlt or Key.RightAlt;

    private void OnWindowKeyDown(object sender, KeyEventArgs e)
    {
        if (!IsVisible || !IsActive()) return;
        var key = e.Key == Key.System ? e.SystemKey : e.Key;
        // AltGr is Ctrl + right Alt: it writes letters and never opens the tips
        _altAlone = key == Key.LeftAlt && (Keyboard.Modifiers & ~ModifierKeys.Alt) == 0 && (_altAlone || !e.IsRepeat);
        if (key == Key.F1 && Keyboard.Modifiers == ModifierKeys.Control)
        {
            e.Handled = true;
            IsCollapsed = !IsCollapsed;
        }
        else if (key == Key.F10 && Keyboard.Modifiers == ModifierKeys.None && _tips is null && !Host.Popups.IsOpen)
        {
            e.Handled = true;
            ShowKeyTips();
        }
        else if (_tips is not null) TipKey(e, key);
        else if (key == Key.Escape && !Host.Popups.IsOpen && ActiveField is null && (_overlay || IsKeyboardFocusWithin))
        {
            e.Handled = true;
            CloseOverlay();
            ReturnFocus();
        }
    }

    private void OnWindowKeyUp(object sender, KeyEventArgs e)
    {
        if (!_altAlone || !IsAlt(e) || !IsVisible || !IsActive()) return;
        _altAlone = false;
        e.Handled = true; // the window's own menu must not open as well
        if (_tips is not null || IsKeyboardFocusWithin)
        {
            HideKeyTips();
            CloseOverlay();
            ReturnFocus();
        }
        else ShowKeyTips();
    }

    private void OnWindowMouseDown(object sender, MouseButtonEventArgs e)
    {
        _altAlone = false;
        HideKeyTips();
        if (_overlay && e.OriginalSource is DependencyObject d && !IsInside(d)) CloseOverlay();
    }

    private void OnWindowText(object sender, TextCompositionEventArgs e)
    {
        if (_tips is not null) e.Handled = true; // letters go to the tips, not into the document
    }

    private void OnWindowLeft(object? sender, EventArgs e)
    {
        _altAlone = false;
        HideKeyTips();
        CloseOverlay();
    }

    // ── key tips ──

    internal IReadOnlyList<(string Text, FrameworkElement El)>? ShownTips => _tips;

    private void TipsForTabs()
    {
        var els = _strip.Tabs.Where(static t => t.IsVisible).Cast<FrameworkElement>().ToList();
        Show(els, els.Select(static t => ((TabHeader)t).Label).ToList());
        _strip.Tabs.FirstOrDefault(t => ReferenceEquals(t.Tab, _shown) && t.IsVisible)?.Focus();
    }

    private void TipsForBody()
    {
        if (_body is null) return;
        var els = _body.Stops().Where(static s => s is not ChoiceCell).ToList();
        Show(els, els.Select(s => s is FieldView f ? Labels[f.Item.Id] : ((PressElement)s).Label).ToList());
    }

    private void Show(List<FrameworkElement> els, List<string> labels)
    {
        var texts = KeyTips.Assign(labels);
        _tips = [.. els.Select((e, i) => (texts[i], e)).Where(static t => t.Item1.Length > 0)];
        _typed = "";
        PlaceTips();
    }

    private void PlaceTips() => _tipLayer.Show([.. _tips!.Where(t => t.Text.StartsWith(_typed, StringComparison.Ordinal)).Select(t =>
    {
        var box = t.El.TransformToAncestor(this).TransformBounds(new Rect(t.El.RenderSize));
        // where it covers least: between icon and label of tall buttons, on the icon of rows with text, below the icon of small buttons
        return (t.Text, t.El switch
        {
            TabHeader => new Point(box.X + box.Width / 2, box.Bottom - 2),
            _ when box.Height > 40 => new Point(box.X + box.Width / 2, box.Y + 32),
            FieldView => new Point(box.X + 12, box.Bottom - 2),
            CheckView => new Point(box.X + 11, box.Y + box.Height / 2),
            ButtonView { ShowsText: true } => new Point(box.X + 13, box.Y + box.Height / 2 + 2),
            _ => new Point(box.X + 14, box.Bottom),
        });
    })]);

    private void HideKeyTips()
    {
        if (_tips is null) return;
        _tips = null;
        _typed = "";
        _tipLayer.Show([]);
    }

    private void TipKey(KeyEventArgs e, Key key)
    {
        if (key is Key.LeftAlt or Key.RightAlt or Key.LeftShift or Key.RightShift or Key.LeftCtrl or Key.RightCtrl) return;
        if (key == Key.Escape)
        {
            e.Handled = true;
            if (_typed.Length > 0) { _typed = ""; PlaceTips(); }
            else if (_tips![0].El is not TabHeader) TipsForTabs();
            else
            {
                HideKeyTips();
                CloseOverlay();
                ReturnFocus();
            }
            return;
        }
        var c = key switch { >= Key.A and <= Key.Z => (char)('A' + (key - Key.A)), >= Key.D0 and <= Key.D9 => (char)('0' + (key - Key.D0)), >= Key.NumPad0 and <= Key.NumPad9 => (char)('0' + (key - Key.NumPad0)), _ => '\0' };
        if (c == '\0')
        {
            // arrows and the like: from here on the keyboard moves through the ribbon
            HideKeyTips();
            return;
        }
        e.Handled = true;
        TypeTip(c);
    }

    /// <summary>One more letter of a tip; a letter no tip continues with is ignored.</summary>
    internal void TypeTip(char c)
    {
        var typed = _typed + c;
        var left = _tips!.Where(t => t.Text.StartsWith(typed, StringComparison.Ordinal)).ToList();
        if (left.Count == 0) return;
        _typed = typed;
        if (left.FirstOrDefault(t => t.Text == typed).El is not { } hit)
        {
            PlaceTips();
            return;
        }
        if (hit is TabHeader tab)
        {
            TabPressed(tab.Tab, keep: true);
            UpdateLayout();
            TipsForBody();
            return;
        }
        HideKeyTips();
        if (hit is FieldView field) field.Edit();
        else if (hit is PressElement p)
        {
            p.Focus();
            p.Activate(p is ButtonView { Item.Kind: RibbonKind.Menu } ? 1 : 0);
        }
    }

    // ── moving with the arrows ──

    internal void FocusTabs() => (_strip.Tabs.FirstOrDefault(t => ReferenceEquals(t.Tab, _shown) && t.IsVisible) ?? _strip.Tabs.FirstOrDefault(static t => t.IsVisible))?.Focus();

    internal void FocusBody()
    {
        UpdateLayout();
        _body?.TakeFocus();
    }

    internal void FocusNextTab(TabHeader from, int by)
    {
        var shown = _strip.Tabs.Where(static t => t.IsVisible).ToList();
        var to = shown[(shown.IndexOf(from) + by + shown.Count) % shown.Count];
        if (!_collapsed) Select(to.Tab);
        to.Focus();
    }

    internal void MoveInBody(FrameworkElement from, FocusNavigationDirection direction)
    {
        from.Focus();
        for (DependencyObject? d = from; d is not null; d = VisualTreeHelper.GetParent(d))
            if (d is BodyView b)
            {
                b.Move(direction);
                return;
            }
    }

    protected override AutomationPeer OnCreateAutomationPeer() => new NamedPeer(this, AutomationControlType.ToolBar, Labels["name"]);

    /// <summary>The module's commands plus the ribbon's own.</summary>
    private sealed class Router(RibbonView ribbon, IRibbonCommands module) : IRibbonCommands
    {
        public const string TabCommand = "ribbon.tab";

        public RibbonState State(string id) => id == TabCommand ? RibbonState.Of(ribbon._shown.Id) : module.State(id);

        public void Execute(string id, object? value)
        {
            if (id == TabCommand) ribbon.SelectedTab = (string)value!;
            else module.Execute(id, value);
        }

        public IReadOnlyList<RibbonChoice> Choices(string id) => module.Choices(id);

        public void Preview(string id, object? value)
        {
            if (id != TabCommand) module.Preview(id, value);
        }
    }
}
