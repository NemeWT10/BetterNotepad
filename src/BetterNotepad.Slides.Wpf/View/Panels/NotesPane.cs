using System.Windows;
using System.Windows.Automation.Peers;
using System.Windows.Automation.Provider;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;
using BetterNotepad.Slides.Wpf.View.Desk;
using BetterNotepad.Slides.Wpf.View.Input;

namespace BetterNotepad.Slides.Wpf.View.Panels;

/// <summary>
/// The notes of the slide in front, written under it. The text is that of the notes page, laid out to the width of the pane; in dark
/// themes its black turns light. Keys and commands are those of the slide: the view handles them for both.
/// </summary>
internal sealed class NotesPane : FrameworkElement
{
    private const double Left = 16, Top = 10, Zoom = 1.08;

    private readonly SlidesView _view;
    private readonly SlimScroll _bar = new();
    private readonly CaretLine _caret = new();
    private readonly DrawingVisual _content = new();
    private readonly InputWindow _input;
    private ITextFlow? _flow;
    private (TextBody Body, double Width)? _laidOut;
    private bool _selecting;
    private TextRange _first;
    private TextUnit _unit;

    public NotesPane(SlidesView view)
    {
        _view = view;
        _input = new InputWindow(this);
        AddVisualChild(_content);
        AddVisualChild(_caret);
        AddVisualChild(_bar);
        AddLogicalChild(_bar);
        Focusable = true;
        FocusVisualStyle = null;
        ClipToBounds = true;
        Cursor = Cursors.IBeam;
        InputMethod.SetIsInputMethodEnabled(this, true);
        _bar.Scrolled += Draw;
    }

    private static double Scale => Zoom * 96 / 72;

    /// <summary>The text with the way to this pane.</summary>
    public TextPlace? Text => _flow is null ? null : new TextPlace(_flow, ToPane);

    private Matrix ToPane => new(Scale, 0, 0, Scale, Left, Top - _bar.Offset);

    protected override int VisualChildrenCount => 3;
    protected override Visual GetVisualChild(int index) => index switch { 0 => _content, 1 => _caret, _ => _bar };
    protected override HitTestResult HitTestCore(PointHitTestParameters p) => new PointHitTestResult(this, p.HitPoint);

    protected override Size MeasureOverride(Size available)
    {
        _bar.Measure(available);
        return new Size(double.IsInfinity(available.Width) ? 300 : available.Width, double.IsInfinity(available.Height) ? 90 : available.Height);
    }

    protected override Size ArrangeOverride(Size size)
    {
        _bar.Arrange(new Rect(Math.Max(0, size.Width - 10), 0, 10, size.Height));
        return size;
    }

    protected override void OnRenderSizeChanged(SizeChangedInfo info)
    {
        base.OnRenderSizeChanged(info);
        Refresh();
    }

    protected override void OnRender(DrawingContext dc) => dc.DrawRectangle(Skin.Of(this).Surface, null, new Rect(RenderSize));

    // ───────────── content ─────────────

    /// <summary>Lays out and draws the notes as they are now.</summary>
    public void Refresh()
    {
        InvalidateVisual();
        var notes = _view.FrontSlide?.Notes;
        var body = notes?.Body;
        if (body?.Text is not { } text || ActualWidth < 40)
        {
            _flow = null;
            _laidOut = null;
        }
        else if (_laidOut is not { } l || !ReferenceEquals(l.Body, text) || l.Width != ActualWidth)
        {
            var look = PageResolver.Of(_view.Editor.Presentation, notes!);
            _flow = _view.LayOut(text, look.StylesOf(body), new BodyLook { Left = 0, Top = 0, Right = 0, Bottom = 0 }, new Size((ActualWidth - Left - 18) / Scale, double.PositiveInfinity), notes!.Part);
            _laidOut = (text, ActualWidth);
        }
        _bar.Set((_flow?.NeededHeight ?? 0) * Scale + 2 * Top, ActualHeight);
        Draw();
    }

    /// <summary>What lies over the text is another one: misspelled words.</summary>
    public void Redraw() => Draw();

    private void Draw()
    {
        var skin = Skin.Of(this);
        using (var dc = _content.RenderOpen())
        {
            if (_flow is null || _laidOut?.Body.IsEmpty == true && !_view.IsInNotes) Txt.Line(dc, Txt.Make(_view.Labels["notes.prompt"], 12.5, skin.Faint, TextScale.Of(this)), Left, Top + 9, TextScale.Of(this));
            if (_flow is not null)
            {
                dc.PushTransform(new MatrixTransform(ToPane));
                if (_view.Editor.Selection.Text is { IsEmpty: false } t && _view.IsInNotes)
                {
                    var c = Skin.ColorOf(IsKeyboardFocused ? skin.Accent : skin.Faint);
                    foreach (var b in _flow.BoxesOf(new TextPoint(t.Start.Paragraph, t.Start.Offset), new TextPoint(t.End.Paragraph, t.End.Offset))) dc.DrawRectangle(Skin.Solid(Color.FromArgb(0x55, c.R, c.G, c.B)), null, b);
                }
                if (skin.IsDark) DarkPaper.DrawInk(_flow, dc, c => Lighter(c, Skin.ColorOf(skin.Text)));
                else _flow.Draw(dc);
                if (_laidOut is { } l) _view.PaintErrorsOfNotes(dc, l.Body, _flow, IsKeyboardFocused);
                dc.Pop();
            }
        }
        UpdateCaret();
    }

    /// <summary>Dark ink takes the color of the theme's text; the brighter a color is, the more of itself it keeps.</summary>
    private static Color Lighter(Color c, Color text)
    {
        var light = Math.Max(c.R, Math.Max(c.G, c.B)) / 255.0;
        return Color.FromArgb(c.A, Mix(c.R, text.R), Mix(c.G, text.G), Mix(c.B, text.B));

        byte Mix(byte own, byte to) => (byte)Math.Round(own * light + to * (1 - light));
    }

    public void UpdateCaret()
    {
        if (!_view.IsInNotes || _flow is null || _view.Editor.Selection.Text is not { } t)
        {
            _caret.Hide();
            return;
        }
        _caret.Show(_flow.CaretAt(_view.CaretPoint(t.Focus)), ToPane, Skin.Of(this).Text, !_view.Options.ReadOnly && IsKeyboardFocused);
        if (IsKeyboardFocused) _input.Place(_caret.Bounds);
    }

    public void FollowCaret()
    {
        if (_flow is null || _view.Editor.Selection.Text is not { } t) return;
        var c = _flow.CaretAt(_view.CaretPoint(t.Focus));
        _bar.Reveal(c.Top * Scale, c.Bottom * Scale + 2 * Top);
        Draw();
    }

    public void Stop() => _caret.Stop();

    // ───────────── input ─────────────

    /// <summary>The text of the notes; made when there is none yet and it is wanted.</summary>
    public TextRef? Target(bool make)
    {
        if (_view.FrontSlide is not { } slide) return null;
        if (slide.Notes is { Body: { } body } notes) return new TextRef(notes.Part, body.Id);
        return make && PresentationEditor.Has(nameof(PresentationEditor.EnsureNotes)) && _view.MayEdit ? _view.Editor.EnsureNotes(slide.Part) : null;
    }

    private bool MayMake => !_view.Options.ReadOnly;

    private TextPosition? At(Point p, TextRef text)
    {
        if (_flow is null) return null;
        var m = ToPane;
        m.Invert();
        var hit = _flow.HitTest(m.Transform(p));
        return new TextPosition(text, hit.Paragraph, hit.Offset);
    }

    protected override void OnMouseLeftButtonDown(MouseButtonEventArgs e)
    {
        e.Handled = true;
        Press(e.GetPosition(this), e.ClickCount, Keyboard.Modifiers.HasFlag(ModifierKeys.Shift));
        Focus();
        CaptureMouse();
    }

    internal void Press(Point at, int clicks, bool extend)
    {
        if (Target(MayMake) is not { } text) return;
        Refresh();
        var place = At(at, text) ?? new TextPosition(text, 0, 0);
        _unit = (clicks % 4) switch { 2 => TextUnit.Word, 3 => TextUnit.Paragraph, _ => TextUnit.Character };
        var goesOn = extend && _view.Editor.Selection.Text is { } t && t.Text == text;
        _first = goesOn ? new TextRange(_view.Editor.Selection.Text!.Value.Anchor) : Around(place);
        _selecting = true;
        _view.Select(goesOn ? new TextRange(_first.Anchor, place) : _first);
    }

    private TextRange Around(TextPosition at) => _view.Editor.TextOf(at.Text) is not { } body ? new TextRange(at) : _unit switch
    {
        TextUnit.Word => TextWalk.WordAt(body, at), TextUnit.Paragraph => new TextRange(at.At(0), at.At(body.Paragraphs[at.Paragraph].Length)), _ => new TextRange(at),
    };

    protected override void OnMouseMove(MouseEventArgs e)
    {
        if (_selecting && e.LeftButton == MouseButtonState.Pressed) Pointer(e.GetPosition(this));
    }

    internal void Pointer(Point p)
    {
        if (At(p, _first.Text) is not { } at) return;
        var now = Around(at);
        _view.Select(_unit == TextUnit.Character ? new TextRange(_first.Anchor, at) : now.Start < _first.Start ? new TextRange(_first.End, now.Start) : new TextRange(_first.Start, now.End > _first.End ? now.End : _first.End));
    }

    protected override void OnMouseLeftButtonUp(MouseButtonEventArgs e) => ReleaseMouseCapture();

    protected override void OnLostMouseCapture(MouseEventArgs e) => _selecting = false;

    protected override void OnMouseWheel(MouseWheelEventArgs e)
    {
        e.Handled = true;
        _bar.ScrollTo(_bar.Offset - e.Delta / 120.0 * 48);
    }

    protected override void OnMouseRightButtonUp(MouseButtonEventArgs e)
    {
        e.Handled = true;
        var at = e.GetPosition(this);
        if (Target(false) is { } text && At(at, text) is { } p && !(_view.Editor.Selection.Text is { IsEmpty: false } t && t.Text == text && p >= t.Start && p <= t.End)) _view.Select(new TextRange(p));
        Focus();
        _view.OpenTextMenu(this, at);
    }

    protected override void OnTextInput(TextCompositionEventArgs e)
    {
        if (e.Text.Length == 0 || e.Text[0] < ' ' || e.Text[0] == '\u007F') return;
        e.Handled = true;
        _view.Type(e.Text);
    }

    protected override void OnKeyDown(KeyEventArgs e)
    {
        base.OnKeyDown(e);
        var key = e.Key == Key.System ? e.SystemKey : e.Key == Key.ImeProcessed ? Key.None : e.Key;
        if (!e.Handled && _view.HandleKey(key, Keyboard.Modifiers)) e.Handled = true;
    }

    protected override void OnGotKeyboardFocus(KeyboardFocusChangedEventArgs e)
    {
        _input.Focused();
        // reached with the keyboard: the caret goes to the end
        if (!_view.IsInNotes && !_selecting && Target(MayMake) is { } text && _view.Editor.TextOf(text) is { } body) _view.Select(new TextRange(TextWalk.End(body, text)));
        Refresh();
    }

    protected override void OnLostKeyboardFocus(KeyboardFocusChangedEventArgs e)
    {
        _input.Unfocused();
        _view.Editor.Seal();
        Draw();
    }

    protected override AutomationPeer OnCreateAutomationPeer() => new Peer(this);

    private sealed class Peer(NotesPane owner) : FrameworkElementAutomationPeer(owner), IValueProvider
    {
        protected override AutomationControlType GetAutomationControlTypeCore() => AutomationControlType.Edit;
        protected override string GetClassNameCore() => nameof(NotesPane);
        protected override string GetNameCore() => owner._view.Labels["notes.name"];
        protected override bool IsKeyboardFocusableCore() => true;
        public override object? GetPattern(PatternInterface p) => p == PatternInterface.Value ? this : base.GetPattern(p);
        public bool IsReadOnly => true;
        public string Value => owner._view.FrontSlide?.Notes?.Text ?? "";
        public void SetValue(string value) => throw new InvalidOperationException();
    }
}
