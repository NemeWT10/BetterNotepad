using System.Windows;
using System.Windows.Automation.Peers;
using System.Windows.Automation.Provider;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Wpf.View.Panels;

/// <summary>What a list of slides asks the view to do.</summary>
internal interface IStripHost
{
    SlidesViewLabels Labels { get; }
    bool CanEdit { get; }
    void SelectPages(IReadOnlyList<string> parts);
    /// <summary>The place between two slides new ones come to.</summary>
    void PlaceBetween(int index);
    void MovePages(int index, bool copy);
    /// <summary>A double click, or Enter in the sorter.</summary>
    void OpenPage(string part);
    /// <summary>A section with its slides in front of the slide at a place.</summary>
    void MoveSectionTo(string id, int index);
    void PanelMenu(SlideStrip strip, Point at, StripItem? item);
    bool PanelKey(Key key, ModifierKeys mods);
}

/// <summary>
/// Slides as small pictures: the panel at the left (one below the other), the sorter (rows) and the masters. Draws only what is in
/// sight; pictures come from the <see cref="ThumbnailStore"/> when they are ready.
/// </summary>
internal sealed class SlideStrip : FrameworkElement
{
    private static readonly Geometry Star = Frozen("M6 0.8 L7.6 4.2 L11.3 4.7 L8.6 7.2 L9.3 10.9 L6 9.1 L2.7 10.9 L3.4 7.2 L0.7 4.7 L4.4 4.2 Z"), Down = Frozen("M0 0 L8 0 L4 5 Z"), Right = Frozen("M0 0 L5 4 L0 8 Z"),
        Bubble = Frozen("M2 1 H10 A1.6 1.6 0 0 1 11.6 2.6 V6.4 A1.6 1.6 0 0 1 10 8 H6 L3.4 10.6 V8 H2 A1.6 1.6 0 0 1 0.4 6.4 V2.6 A1.6 1.6 0 0 1 2 1 Z");

    private readonly IStripHost _host;
    private readonly ThumbnailStore _pictures;
    private readonly SlimScroll _bar = new();
    private readonly HashSet<string> _collapsed = new(StringComparer.Ordinal);
    private Presentation? _presentation;
    private SlideSelection? _selection;
    private StripLayout? _layout;
    private bool _masters, _pressed, _dragging, _copies;
    private double _pictureWidth;
    private string? _anchor, _hover, _onRelease;
    private SectionItem? _heldSection;
    private Point _pressedAt, _pointer;
    private (int Index, Rect Line)? _drop;

    public SlideStrip(IStripHost host, ThumbnailStore pictures)
    {
        (_host, _pictures) = (host, pictures);
        AddVisualChild(_bar);
        AddLogicalChild(_bar);
        Focusable = true;
        FocusVisualStyle = null;
        ClipToBounds = true;
        UseLayoutRounding = true;
        // a picture is drawn in its own size; only while a new one is made for another width the old one is stretched
        RenderOptions.SetBitmapScalingMode(this, BitmapScalingMode.HighQuality);
        _bar.Scrolled += InvalidateVisual;
        pictures.Ready += OnReady;
    }

    /// <summary>The width of a picture in the sorter; 0 = the panel, where they are as wide as the panel.</summary>
    public double PictureWidth
    {
        get => _pictureWidth;
        set
        {
            if (value > 0) value = Math.Clamp(value, 90, 520);
            if (_pictureWidth == value) return;
            _pictureWidth = value;
            Rebuild();
        }
    }

    internal StripLayout? Layout => _layout;
    internal double Offset => _bar.Offset;
    internal bool IsDragging => _dragging;

    /// <summary>Sections that are closed, by id; saved with the tab.</summary>
    public IReadOnlyCollection<string> Collapsed => _collapsed;

    /// <summary>The list is not needed any more.</summary>
    public void Detach()
    {
        EndDrag();
        _pictures.Ready -= OnReady;
    }

    private void OnReady(string part)
    {
        if (_layout?.Find(part) is { } p && p.Box.Bottom >= _bar.Offset && p.Box.Top <= _bar.Offset + ActualHeight) InvalidateVisual();
    }

    // ───────────── content ─────────────

    public void Show(Presentation presentation, SlideSelection selection, bool masters = false)
    {
        var other = !ReferenceEquals(_presentation, presentation) || _masters != masters;
        var moved = _selection is null || !_selection.Slides.AsSpan().SequenceEqual(selection.Slides.AsSpan());
        (_presentation, _selection, _masters) = (presentation, selection, masters);
        if (other) Rebuild();
        if (moved) Reveal();
        InvalidateVisual();
    }

    public void Collapse(string section, bool closed)
    {
        if (closed ? _collapsed.Add(section) : _collapsed.Remove(section)) Rebuild();
    }

    public void CollapseAll(bool closed)
    {
        _collapsed.Clear();
        if (closed && _presentation is { } p)
            foreach (var s in p.Sections) _collapsed.Add(s.Id);
        Rebuild();
    }

    private double Ratio => _presentation is { SlideSize: var (w, h) } && w > 0 ? (double)h / w : 0.5625;

    private void Rebuild()
    {
        if (_presentation is not { } p) return;
        _layout = StripLayout.Make(_masters ? StripLayout.MastersOf(p) : StripLayout.ItemsOf(p, _collapsed), Math.Max(60, ActualWidth - 6), Ratio, _pictureWidth);
        _bar.Set(_layout.Height, ActualHeight);
        InvalidateVisual();
    }

    private void Reveal()
    {
        if (_selection is not { Slides.Length: > 0 } s || _layout is null) return;
        var front = s.Slides[^1];
        // a slide chosen elsewhere may lie in a closed section
        if (_layout.Find(front) is null && _presentation is { } p && p.IndexOf(front) is >= 0 and var i && p.Sections.FirstOrDefault(x => x.Slides.Contains(p.Slides[i].Id)) is { } closed && _collapsed.Remove(closed.Id)) Rebuild();
        if (_layout.Find(front) is { } at) _bar.Reveal(at.Box.Top, at.Box.Bottom);
    }

    // ───────────── drawing ─────────────

    protected override int VisualChildrenCount => 1;
    protected override Visual GetVisualChild(int index) => _bar;
    protected override HitTestResult HitTestCore(PointHitTestParameters p) => new PointHitTestResult(this, p.HitPoint);

    protected override Size MeasureOverride(Size available)
    {
        _bar.Measure(available);
        return new Size(double.IsInfinity(available.Width) ? 200 : available.Width, double.IsInfinity(available.Height) ? 400 : available.Height);
    }

    protected override Size ArrangeOverride(Size size)
    {
        _bar.Arrange(new Rect(Math.Max(0, size.Width - 10), 0, 10, size.Height));
        return size;
    }

    protected override void OnRenderSizeChanged(SizeChangedInfo info)
    {
        base.OnRenderSizeChanged(info);
        Rebuild();
        Reveal();
    }

    protected override void OnRender(DrawingContext dc)
    {
        var skin = Skin.Of(this);
        dc.DrawRectangle(skin.Desk, null, new Rect(RenderSize));
        if (_presentation is not { } p || _layout is not { } l || _selection is not { } s) return;
        var scale = TextScale.Of(this);
        var top = scale.Snap(_bar.Offset);
        // a little more than is seen, so that scrolling finds its pictures ready
        var shown = l.Between(top - 200, top + ActualHeight + 200).ToList();
        _pictures.Keep(shown.Select(static x => (x.Item as PageItem)?.Page.Part).OfType<string>().ToHashSet(StringComparer.Ordinal));
        dc.PushTransform(new TranslateTransform(0, -top));
        foreach (var x in shown)
            if (x.Item is SectionItem section) DrawSection(dc, x, section, skin, scale);
            else DrawPage(dc, x, (PageItem)x.Item, p, s, skin, scale);
        var line = _dragging ? _drop?.Line : s.InsertAt is { } between && IsKeyboardFocused ? l.LineBefore(between) : null;
        if (line is { } place) DrawDrop(dc, place, skin);
        dc.Pop();
    }

    private static void DrawDrop(DrawingContext dc, Rect line, Skin skin)
    {
        var lies = line.Width > line.Height;
        dc.DrawRoundedRectangle(skin.Accent, null, lies ? new Rect(line.X, line.Y - 0.5, line.Width, 3) : new Rect(line.X - 0.5, line.Y, 3, line.Height), 1.5, 1.5);
        dc.DrawEllipse(skin.Accent, null, lies ? new Point(line.X, line.Y + 1) : new Point(line.X + 1, line.Y), 3.5, 3.5);
    }

    private void DrawSection(DrawingContext dc, StripPlace x, SectionItem item, Skin skin, TextScale scale)
    {
        var over = _hover == "#" + item.Id;
        var box = new Rect(4, x.Box.Y + 1, Math.Max(0, x.Box.Width - 8), x.Box.Height - 2);
        var chosen = item.Count > 0 && _presentation!.Slides.Skip(item.First).Take(item.Count).All(s => _selection!.Slides.Contains(s.Part));
        if (over || chosen) dc.DrawRoundedRectangle(over ? skin.Hover : skin.AccentSoft, null, box, 6, 6);
        var middle = box.Y + box.Height / 2;
        dc.PushTransform(new TranslateTransform(box.X + 7, Math.Round(middle - (item.Collapsed ? 4 : 2.5))));
        dc.DrawGeometry(skin.Dim, null, item.Collapsed ? Right : Down);
        dc.Pop();
        var count = Txt.Make(item.Count.ToString(_host.Labels.Culture), Txt.Small, skin.Faint, scale);
        Txt.Line(dc, Txt.Make(item.Name, Txt.Label, skin.Text, scale, semi: true, maxWidth: Math.Max(20, box.Width - 38 - count.Width)), box.X + 21, middle, scale);
        Txt.Line(dc, count, box.Right - 8 - count.Width, middle, scale);
    }

    private void DrawPage(DrawingContext dc, StripPlace x, PageItem item, Presentation p, SlideSelection s, Skin skin, TextScale scale)
    {
        var part = item.Page.Part;
        bool chosen = s.Slides.Contains(part), front = chosen && s.Slides[^1] == part, rows = _layout!.IsRows;
        var r = new Rect(scale.Snap(x.Picture.X), scale.Snap(x.Picture.Y), scale.Snap(x.Picture.Width), scale.Snap(x.Picture.Height));
        // what is not read yet is read together with its picture, not here
        var slide = item.Page is Slide { IsLoaded: true, Problem: null } known ? known : null;
        var hidden = slide?.Hidden == true;
        // made for exactly these device pixels and laid on them one by one: scaled, the small text would blur
        var picture = _pictures.Get(p, item.Page, item.Number, Math.Max(16, (int)Math.Round(r.Width * scale.Dpi)));
        if (picture is not null && picture.PixelWidth == (int)Math.Round(r.Width * scale.Dpi)) r.Height = picture.PixelHeight / scale.Dpi;
        var faded = _dragging && chosen && !_copies || hidden;
        if (faded) dc.PushOpacity(hidden ? 0.45 : 0.4);
        dc.DrawRectangle(Brushes.White, null, r);
        if (picture is not null) dc.DrawImage(picture, r);
        if (faded) dc.Pop();
        var frame = r;
        if (chosen)
        {
            frame.Inflate(3, 3);
            dc.DrawRoundedRectangle(null, skin.Pen(front ? skin.Accent : skin.AccentLine, front ? 2.5 : 2), frame, 4, 4);
        }
        else
        {
            frame.Inflate(0.5, 0.5);
            dc.DrawRectangle(null, skin.Pen(_hover == part ? skin.Dim : skin.BorderStrong, 1), frame);
        }
        if (item.Page is { IsLoaded: true, Problem: not null }) dc.DrawText(Txt.Make("!", 18, skin.Danger, scale, semi: true), new Point(r.X + r.Width / 2 - 3, r.Y + r.Height / 2 - 12));
        if (item.Number is not { } n) return;
        var text = Txt.Make(n.ToString(_host.Labels.Culture), Txt.Small, chosen ? skin.AccentText : skin.Dim, scale, semi: chosen);
        double tx = rows ? r.X + 2 : StripLayout.NumberWidth - 8 - text.Width, ty = rows ? r.Bottom + 13 : r.Y + 8;
        Txt.Line(dc, text, tx, ty, scale);
        if (slide is null) return;
        if (hidden) dc.DrawLine(skin.Pen(skin.Dim, 1.2), new Point(tx - 3, ty + 6), new Point(tx + text.Width + 3, ty - 6));
        var mark = rows ? new Point(tx + text.Width + 9, ty - 6) : new Point(StripLayout.NumberWidth - 20, r.Y + 19);
        if (slide.Transition is { Element: not null } || slide.Timing.Element is not null && (!slide.Timing.Effects.IsEmpty || !slide.Timing.IsReadable)) Mark(Star);
        if (!slide.Comments.IsEmpty) Mark(Bubble);

        void Mark(Geometry g)
        {
            // a small picture has no room for all of them
            if (!rows && mark.Y + 12 > r.Bottom) return;
            dc.PushTransform(new TranslateTransform(mark.X, mark.Y));
            dc.DrawGeometry(null, skin.Pen(skin.Dim, 1), g);
            dc.Pop();
            if (rows) mark.X += 17;
            else mark.Y += 16;
        }
    }

    // ───────────── mouse ─────────────

    private Point InList(Point p) => new(p.X, p.Y + _bar.Offset);

    protected override void OnMouseLeftButtonDown(MouseButtonEventArgs e)
    {
        e.Handled = true;
        Focus();
        Press(e.GetPosition(this), e.ClickCount, Keyboard.Modifiers);
        CaptureMouse();
    }

    internal void Press(Point at, int clicks, ModifierKeys mods)
    {
        _pressedAt = at;
        _onRelease = null;
        _heldSection = null;
        if (_layout is not { } l || _selection is not { } s) return;
        var hit = l.At(InList(at));
        if (hit is { Item: SectionItem section })
        {
            if (at.X < 26 || clicks == 2) Collapse(section.Id, !section.Collapsed);
            else if (section.Count > 0)
            {
                _host.SelectPages([.. _presentation!.Slides.Skip(section.First).Take(section.Count).Select(static x => x.Part)]);
                _heldSection = section;
                _pressed = _host.CanEdit;
            }
            return;
        }
        if (hit is not { Item: PageItem page } place || !WithNumber(place.Picture).Contains(InList(at)))
        {
            // between two slides: the next one comes there
            if (!_masters && _host.CanEdit && l.DropAt(InList(at)) is { } gap) _host.PlaceBetween(gap.Index);
            return;
        }
        var part = page.Page.Part;
        if (clicks == 2)
        {
            _host.OpenPage(part);
            return;
        }
        if (_masters)
        {
            _host.SelectPages([part]);
            return;
        }
        _pressed = _host.CanEdit;
        if (mods.HasFlag(ModifierKeys.Shift)) _host.SelectPages(Range(_anchor ?? (s.Slides.Length > 0 ? s.Slides[0] : part), part));
        else if (mods.HasFlag(ModifierKeys.Control))
        {
            _anchor = part;
            if (!s.Slides.Contains(part)) _host.SelectPages([.. s.Slides, part]);
            // the last one stays selected; when it is dragged (copied) the click was not meant to take it out
            else if (s.Slides.Length > 1) _onRelease = "-" + part;
        }
        else
        {
            _anchor = part;
            // one of several: they may be dragged together, a mere click chooses this one alone
            if (s.Slides.Length > 1 && s.Slides.Contains(part)) _onRelease = part;
            else _host.SelectPages([part]);
        }
    }

    /// <summary>The number at the side belongs to the picture.</summary>
    private static Rect WithNumber(Rect picture) => new(new Point(Math.Max(0, picture.Left - StripLayout.NumberWidth), picture.Top - 2), new Point(picture.Right + 2, picture.Bottom + 2));

    private List<string> Range(string from, string to)
    {
        var parts = _presentation!.Slides.Select(static x => x.Part).ToList();
        int a = parts.IndexOf(from), b = parts.IndexOf(to);
        if (a < 0 || b < 0) return [to];
        var range = parts.GetRange(Math.Min(a, b), Math.Abs(a - b) + 1);
        // the one in front is the last of the list
        if (b < a) range.Reverse();
        return range;
    }

    protected override void OnMouseMove(MouseEventArgs e) => Pointer(e.GetPosition(this), e.LeftButton == MouseButtonState.Pressed, Keyboard.Modifiers);

    internal void Pointer(Point at, bool down, ModifierKeys mods)
    {
        _pointer = at;
        if (_pressed && down)
        {
            if (!_dragging)
            {
                if (Math.Abs(at.X - _pressedAt.X) < SystemParameters.MinimumHorizontalDragDistance && Math.Abs(at.Y - _pressedAt.Y) < SystemParameters.MinimumVerticalDragDistance) return;
                _dragging = true;
                CompositionTarget.Rendering += OnDragFrame;
            }
            _copies = mods.HasFlag(ModifierKeys.Control) && _heldSection is null;
            Cursor = _copies ? Cursors.Cross : Cursors.Arrow;
            _drop = _layout?.DropAt(InList(at));
            InvalidateVisual();
            return;
        }
        var item = _layout?.At(InList(at))?.Item;
        var now = item switch { SectionItem s => "#" + s.Id, PageItem p => p.Page.Part, _ => null };
        if (now == _hover) return;
        _hover = now;
        ToolTip = item is PageItem { Page: not Slide and var named } && named.Name.Length > 0 ? named.Name : null;
        InvalidateVisual();
    }

    /// <summary>Near the upper and lower edge the list scrolls by itself while something is dragged; nothing runs otherwise.</summary>
    private void OnDragFrame(object? sender, EventArgs e)
    {
        const double edge = 30;
        var by = _pointer.Y < edge ? _pointer.Y - edge : _pointer.Y > ActualHeight - edge ? _pointer.Y - (ActualHeight - edge) : 0;
        if (by == 0) return;
        _bar.ScrollTo(_bar.Offset + Math.Clamp(by * 0.4, -24, 24));
        _drop = _layout?.DropAt(InList(_pointer));
        InvalidateVisual();
    }

    protected override void OnMouseLeftButtonUp(MouseButtonEventArgs e)
    {
        e.Handled = true;
        Release();
        if (IsMouseCaptured) ReleaseMouseCapture();
    }

    internal void Release()
    {
        var (dragged, drop, held, copies, then) = (_dragging, _drop, _heldSection, _copies, _onRelease);
        _onRelease = null;
        EndDrag();
        if (dragged)
        {
            if (drop is not { } d) return;
            if (held is not null) _host.MoveSectionTo(held.Id, d.Index);
            else _host.MovePages(d.Index, copies);
        }
        else if (then is not null && _selection is { } s) _host.SelectPages(then[0] == '-' ? [.. s.Slides.Where(x => x != then[1..])] : [then]);
    }

    private void EndDrag()
    {
        if (_dragging)
        {
            CompositionTarget.Rendering -= OnDragFrame;
            ClearValue(CursorProperty);
            InvalidateVisual();
        }
        _dragging = _pressed = false;
        _drop = null;
        _heldSection = null;
    }

    protected override void OnLostMouseCapture(MouseEventArgs e)
    {
        base.OnLostMouseCapture(e);
        EndDrag();
    }

    protected override void OnMouseLeave(MouseEventArgs e)
    {
        if (_hover is null) return;
        _hover = null;
        InvalidateVisual();
    }

    protected override void OnMouseWheel(MouseWheelEventArgs e)
    {
        e.Handled = true;
        if (Keyboard.Modifiers.HasFlag(ModifierKeys.Control) && _pictureWidth > 0) PictureWidth *= e.Delta > 0 ? 1.12 : 1 / 1.12;
        else _bar.ScrollTo(_bar.Offset - e.Delta / 120.0 * 90);
    }

    protected override void OnMouseRightButtonUp(MouseButtonEventArgs e)
    {
        e.Handled = true;
        Focus();
        Menu(e.GetPosition(this));
    }

    internal void Menu(Point at)
    {
        var item = _layout?.At(InList(at))?.Item;
        if (item is PageItem page && _selection?.Slides.Contains(page.Page.Part) != true)
        {
            _anchor = page.Page.Part;
            _host.SelectPages([page.Page.Part]);
        }
        _host.PanelMenu(this, at, item);
    }

    // ───────────── keyboard ─────────────

    protected override void OnKeyDown(KeyEventArgs e)
    {
        base.OnKeyDown(e);
        if (!e.Handled && HandleKey(e.Key == Key.System ? e.SystemKey : e.Key, Keyboard.Modifiers)) e.Handled = true;
    }

    internal bool HandleKey(Key key, ModifierKeys mods)
    {
        if (key == Key.Escape && _dragging)
        {
            EndDrag();
            if (IsMouseCaptured) ReleaseMouseCapture();
            return true;
        }
        if (_layout is not { } l || _selection is not { } s) return false;
        bool shift = mods.HasFlag(ModifierKeys.Shift), plain = (mods & ~ModifierKeys.Shift) == ModifierKeys.None;
        var now = s.Slides.Length > 0 ? s.Slides[^1] : s.Page;
        if (plain && key is (Key.Up or Key.Down or Key.Left or Key.Right or Key.Home or Key.End or Key.PageUp or Key.PageDown))
        {
            if (Goal(l, key, now) is not { } to || to == now && s.Slides.Length == 1) return true;
            if (shift && !_masters) _host.SelectPages(Range(_anchor ??= now, to));
            else
            {
                _anchor = to;
                _host.SelectPages([to]);
            }
            return true;
        }
        if (plain && key == Key.Enter && l.IsRows && s.Slides.Length > 0)
        {
            _host.OpenPage(now);
            return true;
        }
        if (key == Key.Apps || key == Key.F10 && shift)
        {
            var place = l.Find(now);
            _host.PanelMenu(this, place is { } x ? new Point(x.Picture.Left + 12, x.Picture.Top + 12 - _bar.Offset) : new Point(20, 20), place?.Item);
            return true;
        }
        return _host.PanelKey(key, mods);
    }

    private string? Goal(StripLayout l, Key key, string now)
    {
        switch (key)
        {
            case Key.Up: return l.Next(now, 0, -1);
            case Key.Down: return l.Next(now, 0, 1);
            case Key.Left: return l.Next(now, -1, 0);
            case Key.Right: return l.Next(now, 1, 0);
        }
        var pages = l.Places.Select(static p => (p.Item as PageItem)?.Page.Part).OfType<string>().ToList();
        if (pages.Count == 0) return null;
        if (key is Key.Home or Key.End) return key == Key.Home ? pages[0] : pages[^1];
        // as many as are in sight at once
        var step = Math.Max(1, l.Between(_bar.Offset, _bar.Offset + ActualHeight).Count(p => p.Item is PageItem && p.Box.Top >= _bar.Offset && p.Box.Bottom <= _bar.Offset + ActualHeight));
        return pages[Math.Clamp(pages.IndexOf(now) + (key == Key.PageUp ? -step : step), 0, pages.Count - 1)];
    }

    protected override void OnDpiChanged(DpiScale before, DpiScale now)
    {
        base.OnDpiChanged(before, now);
        Rebuild();
    }

    protected override void OnGotKeyboardFocus(KeyboardFocusChangedEventArgs e) => InvalidateVisual();

    protected override void OnLostKeyboardFocus(KeyboardFocusChangedEventArgs e) => InvalidateVisual();

    private static Geometry Frozen(string path)
    {
        var g = Geometry.Parse(path);
        g.Freeze();
        return g;
    }

    // ───────────── screen readers ─────────────

    protected override AutomationPeer OnCreateAutomationPeer() => new Peer(this);

    /// <summary>A list whose value is the slide in front with its number and title.</summary>
    private sealed class Peer(SlideStrip owner) : FrameworkElementAutomationPeer(owner), IValueProvider
    {
        protected override AutomationControlType GetAutomationControlTypeCore() => AutomationControlType.List;
        protected override string GetClassNameCore() => nameof(SlideStrip);
        protected override string GetNameCore() => owner._host.Labels["panel.name"];
        protected override bool IsKeyboardFocusableCore() => true;
        public override object? GetPattern(PatternInterface p) => p == PatternInterface.Value ? this : base.GetPattern(p);
        public bool IsReadOnly => true;
        public string Value => owner._presentation is { } p && owner._selection is { Slides.Length: > 0 } s && p.IndexOf(s.Slides[^1]) is >= 0 and var i ? owner._host.Labels.Format("panel.slide", p.NumberOf(i), p.Slides[i].TitleText) : "";
        public void SetValue(string value) => throw new InvalidOperationException();
    }
}
