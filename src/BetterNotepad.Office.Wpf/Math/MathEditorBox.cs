using System.Windows;
using System.Windows.Automation.Peers;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using BetterNotepad.Office.Equations;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Wpf.Equations;

/// <summary>Where cut and copied equations go; replaced in tests, which never touch the real clipboard.</summary>
public interface IMathClipboard
{
    /// <summary>OMML (null when there is none) and text.</summary>
    (string? Omml, string? Text) Read();

    void Write(string omml, string text);
}

/// <summary>
/// Edits an equation in place: a borderless control that lies over the page where the equation is and draws it exactly like the
/// page does. It is as large as the equation; the page moves it and takes over when the caret leaves.
/// </summary>
public sealed class MathEditorBox : FrameworkElement
{
    /// <summary>Clipboard format of our equations: the OMML of an m:oMath or m:oMathPara with its namespaces.</summary>
    public const string ClipboardFormat = "BetterNotepad.Omml";

    public static readonly DependencyProperty AccentProperty = DependencyProperty.Register(nameof(Accent), typeof(Brush), typeof(MathEditorBox), new FrameworkPropertyMetadata(Brushes.SteelBlue, FrameworkPropertyMetadataOptions.AffectsRender));

    public static readonly DependencyProperty ZoomProperty = DependencyProperty.Register(nameof(Zoom), typeof(double), typeof(MathEditorBox), new FrameworkPropertyMetadata(1.0, FrameworkPropertyMetadataOptions.AffectsMeasure | FrameworkPropertyMetadataOptions.AffectsRender));

    public static readonly DependencyProperty InkProperty = DependencyProperty.Register(nameof(Ink), typeof(Color), typeof(MathEditorBox), new FrameworkPropertyMetadata(Colors.Black, (d, _) => ((MathEditorBox)d).Relayout()));

    public static readonly DependencyProperty IsReadOnlyProperty = DependencyProperty.Register(nameof(IsReadOnly), typeof(bool), typeof(MathEditorBox));

    private readonly CaretMark _caret = new();
    private readonly DispatcherTimer _blink;
    private MathFactory _factory = new();
    private MathPiece _piece;
    private double _fontSize = 11, _maxWidth = double.PositiveInfinity, _x = double.NaN;
    private int _beats;
    private bool _quiet;

    public MathEditorBox()
    {
        Editor = new MathEditor(new MathEquation());
        _piece = _factory.CreateForEditing(Editor.Equation, _fontSize, Ink, true, _maxWidth);
        Editor.Changed += OnChanged;
        Editor.CaretMoved += OnCaretMoved;
        AddVisualChild(_caret);
        Focusable = true;
        FocusVisualStyle = null;
        Cursor = Cursors.IBeam;
        KeyboardNavigation.SetTabNavigation(this, KeyboardNavigationMode.None);
        SetResourceReference(AccentProperty, "Brush.Accent");
        _blink = new DispatcherTimer(DispatcherPriority.Input) { Interval = TimeSpan.FromMilliseconds(530) };
        _blink.Tick += (_, _) => Beat();
        Unloaded += (_, _) => _blink.Stop();

        Bind(ApplicationCommands.Undo, () => Editor.Undo(), () => Editor.CanUndo);
        Bind(ApplicationCommands.Redo, () => Editor.Redo(), () => Editor.CanRedo);
        Bind(ApplicationCommands.Copy, Copy, () => Editor.HasSelection, reads: true);
        Bind(ApplicationCommands.Cut, () =>
        {
            Copy();
            Editor.DeleteSelection();
        }, () => Editor.HasSelection);
        Bind(ApplicationCommands.Paste, Paste);
        Bind(ApplicationCommands.Delete, () => Editor.Delete());
        Bind(ApplicationCommands.SelectAll, Editor.SelectAll, reads: true);
        Bind(EditingCommands.ToggleBold, ToggleBold);
        Bind(EditingCommands.ToggleItalic, ToggleItalic);
    }

    private void Bind(RoutedUICommand command, Action run, Func<bool>? can = null, bool reads = false) => CommandBindings.Add(new CommandBinding(command,
        (_, e) =>
        {
            run();
            e.Handled = true;
        },
        (_, e) =>
        {
            e.CanExecute = (reads || !IsReadOnly) && (can?.Invoke() ?? true);
            e.Handled = true;
        }));

    // ───────────── what the page uses ─────────────

    /// <summary>The caret, selection and all operations on the equation, for ribbon buttons.</summary>
    public MathEditor Editor { get; }

    public IMathClipboard Clipboard { get; init; } = new SystemClipboard();

    /// <summary>The equation as it is laid out now, in points; the control is this size times <see cref="Scale"/>.</summary>
    public MathPiece Piece => _piece;

    /// <summary>The zoom of the page (1 = 100 %).</summary>
    public double Zoom
    {
        get => (double)GetValue(ZoomProperty);
        set => SetValue(ZoomProperty, value);
    }

    /// <summary>Points to WPF units.</summary>
    public double Scale => 96.0 / 72 * Zoom;

    /// <summary>The color of text without a color of its own: the one the page gives the factory.</summary>
    public Color Ink
    {
        get => (Color)GetValue(InkProperty);
        set => SetValue(InkProperty, value);
    }

    public bool IsReadOnly
    {
        get => (bool)GetValue(IsReadOnlyProperty);
        set => SetValue(IsReadOnlyProperty, value);
    }

    public Brush Accent
    {
        get => (Brush)GetValue(AccentProperty);
        set => SetValue(AccentProperty, value);
    }

    /// <summary>The equation as it stands, as OMML (m:oMath or m:oMathPara, prefixes m: and w: undeclared).</summary>
    public string Omml => OmmlWriter.Write(Editor.Equation);

    /// <summary>The equation was edited; <see cref="Omml"/> is the new one.</summary>
    public event EventHandler? Changed;

    /// <summary>The equation takes another size: the text around has to move.</summary>
    public event EventHandler? PieceChanged;

    /// <summary>Caret or selection moved: ribbon buttons may look different.</summary>
    public event EventHandler? CaretMoved;

    /// <summary>The user is done (Enter).</summary>
    public event EventHandler? Committed;

    /// <summary>Esc: the page closes the box; whether it goes back to <see cref="Original"/> is up to the page.</summary>
    public event EventHandler? Cancelled;

    /// <summary>An arrow key (or Tab) at the edge of the equation: the caret goes on in the text on that side.</summary>
    public event EventHandler<MathExit>? Exited;

    /// <summary>Backspace or Delete in an empty equation: the page removes it.</summary>
    public event EventHandler? Emptied;

    /// <summary>What was loaded.</summary>
    public MathEquation Original { get; private set; } = new();

    /// <summary>Starts editing an equation with the measures the page lays it out with.</summary>
    public void Load(XElem math, MathFactory factory, double fontSize, Color ink, double maxWidth) => Load(OmmlReader.Read(math), factory, fontSize, ink, maxWidth);

    public void Load(MathEquation equation, MathFactory factory, double fontSize, Color ink, double maxWidth)
    {
        _factory = factory;
        _fontSize = fontSize;
        _maxWidth = maxWidth;
        _quiet = true;
        Ink = ink;
        Original = equation;
        Editor.Load(equation);
        _quiet = false;
        Relayout();
    }

    /// <summary>The page has another width for it now.</summary>
    public void SetMaxWidth(double points)
    {
        if (points.Equals(_maxWidth)) return;
        _maxWidth = points;
        Relayout();
    }

    /// <summary>The caret where the user clicked (points from the top left corner of the equation).</summary>
    public void PlaceCaret(Point p) => Editor.SetCaret(_piece.HitTest(p));

    /// <summary>The caret comes in from the text: at the beginning, at the end, or in the line nearest to an x (points).</summary>
    public void Enter(MathExit from, double x = double.NaN)
    {
        switch (from)
        {
            case MathExit.Left: Editor.MoveToEdge(-1, everything: true); break;
            case MathExit.Right: Editor.MoveToEdge(1, everything: true); break;
            default: Editor.SetCaret(_piece.HitTest(new Point(double.IsNaN(x) ? 0 : x, from == MathExit.Up ? 0 : _piece.Height))); break;
        }
        // an equation that only has slots to fill starts in the first one
        if (from == MathExit.Left && Editor.CurrentRow.PlainText() is "\uFFFC" && Editor.EmptySlots() is { Count: > 0 } slots) Editor.SetCaret(slots[0]);
    }

    // ───────────── editor → view ─────────────

    private void OnChanged()
    {
        if (_quiet) return;
        Relayout();
        Changed?.Invoke(this, EventArgs.Empty);
    }

    private void Relayout()
    {
        if (_quiet) return;
        var before = _piece;
        _piece = _factory.CreateForEditing(Editor.Equation, _fontSize, Ink, Editor.Equation.Display, _maxWidth);
        InvalidateMeasure();
        InvalidateVisual();
        if (before.Width != _piece.Width || before.Height != _piece.Height || before.Baseline != _piece.Baseline) PieceChanged?.Invoke(this, EventArgs.Empty);
        ShowCaret();
    }

    private void OnCaretMoved()
    {
        if (_quiet) return;
        InvalidateVisual();
        ShowCaret();
        CaretMoved?.Invoke(this, EventArgs.Empty);
        if (IsKeyboardFocused) BringIntoView(CaretArea);
    }

    /// <summary>The caret in the units of the control.</summary>
    public Rect CaretArea
    {
        get
        {
            var r = _piece.CaretAt(Editor.Caret);
            return new Rect(r.X * Scale, r.Y * Scale, 1, r.Height * Scale);
        }
    }

    private void ShowCaret()
    {
        _beats = 0;
        // an empty slot is shown as selected instead
        var on = IsKeyboardFocused && !IsReadOnly && (!Editor.CurrentRow.IsEmpty || Editor.Caret.Steps.IsEmpty && _piece.Find(Editor.Caret) is { Row.Placeholder: null });
        _caret.Opacity = on ? 1 : 0;
        _caret.Color = Ink;
        _caret.Area = CaretArea;
        if (on)
        {
            _blink.Stop();
            _blink.Start();
        }
        else _blink.Stop();
    }

    /// <summary>Blinks for a while after the last key, then stays on: nothing runs while nobody types.</summary>
    private void Beat()
    {
        if (++_beats >= 20)
        {
            _blink.Stop();
            _caret.Opacity = 1;
            return;
        }
        _caret.Opacity = _caret.Opacity > 0 ? 0 : 1;
    }

    // ───────────── layout and drawing ─────────────

    protected override int VisualChildrenCount => 1;

    protected override Visual GetVisualChild(int index) => _caret;

    protected override Size MeasureOverride(Size available)
    {
        _caret.Measure(available);
        return new Size(_piece.Width * Scale, _piece.Height * Scale);
    }

    protected override Size ArrangeOverride(Size size)
    {
        _caret.Area = CaretArea;
        _caret.Arrange(new Rect(size));
        return size;
    }

    protected override void OnRender(DrawingContext dc)
    {
        // the whole area takes clicks
        dc.DrawRectangle(Brushes.Transparent, null, new Rect(RenderSize));
        dc.PushTransform(new ScaleTransform(Scale, Scale));
        dc.PushOpacity(IsKeyboardFocused ? 0.3 : 0.15);
        foreach (var r in SelectedAreas()) dc.DrawRectangle(Accent, null, r);
        dc.Pop();
        _piece.Draw(dc);
        dc.Pop();
    }

    private IEnumerable<Rect> SelectedAreas()
    {
        var sel = Editor.Selection;
        if (!sel.IsEmpty)
        {
            for (var l = sel.Row.Line; l <= sel.LastLine; l++)
            {
                var row = sel.WholeLines ? new MathPlace(l, [], 0) : sel.Row;
                foreach (var r in _piece.Areas(row, sel.WholeLines ? 0 : sel.From, sel.WholeLines ? Editor.Equation.Lines[l].Length : sel.To)) yield return r;
            }
        }
        else if (Editor.CurrentRow.IsEmpty && IsKeyboardFocused && _piece.Find(Editor.Caret) is var (box, x, y) && box.Placeholder is { } p) yield return new Rect(x, y - p.Ascent, p.Width, p.Ascent + p.Descent);
    }

    // ───────────── keyboard ─────────────

    protected override void OnGotKeyboardFocus(KeyboardFocusChangedEventArgs e)
    {
        base.OnGotKeyboardFocus(e);
        InvalidateVisual();
        ShowCaret();
    }

    protected override void OnLostKeyboardFocus(KeyboardFocusChangedEventArgs e)
    {
        base.OnLostKeyboardFocus(e);
        InvalidateVisual();
        ShowCaret();
    }

    protected override void OnTextInput(TextCompositionEventArgs e)
    {
        base.OnTextInput(e);
        if (e.Handled || IsReadOnly || string.IsNullOrEmpty(e.Text) || char.IsControl(e.Text[0])) return;
        Editor.Type(e.Text);
        _x = double.NaN;
        e.Handled = true;
    }

    protected override void OnKeyDown(KeyEventArgs e)
    {
        base.OnKeyDown(e);
        if (e.Handled) return;
        var m = Keyboard.Modifiers;
        // AltGr is Ctrl+Alt: it types letters
        if ((m & ModifierKeys.Alt) != 0) return;
        e.Handled = Press(e.Key, (m & ModifierKeys.Control) != 0, (m & ModifierKeys.Shift) != 0);
    }

    /// <summary>A key with its modifiers; false when the box has no use for it.</summary>
    internal bool Press(Key key, bool ctrl, bool shift)
    {
        if (key is not (Key.Up or Key.Down)) _x = double.NaN;
        switch (key)
        {
            case Key.Left: return Editor.Move(-1, shift, ctrl) || shift || Leave(MathExit.Left);
            case Key.Right: return Editor.Move(1, shift, ctrl) || shift || Leave(MathExit.Right);
            case Key.Up: return MoveVertically(-1, shift);
            case Key.Down: return MoveVertically(1, shift);
            case Key.Home: Editor.MoveToEdge(-1, shift, ctrl); return true;
            case Key.End: Editor.MoveToEdge(1, shift, ctrl); return true;
            case Key.Tab when !ctrl: return Editor.MoveToSlot(shift ? -1 : 1) || Leave(shift ? MathExit.Left : MathExit.Right);
            case Key.Escape:
                Cancelled?.Invoke(this, EventArgs.Empty);
                return true;
        }
        if (IsReadOnly) return false;
        switch (key)
        {
            case Key.B when ctrl && !shift: ToggleBold(); return true;
            case Key.I when ctrl && !shift: ToggleItalic(); return true;
            case Key.Back:
            case Key.Delete when !shift:
                if (Editor.Equation.IsEmpty)
                {
                    Emptied?.Invoke(this, EventArgs.Empty);
                    return true;
                }
                if (key == Key.Back) Editor.Backspace(ctrl);
                else Editor.Delete(ctrl);
                return true;
            case Key.Enter when !ctrl:
                // in arrays and matrices Enter makes a line, elsewhere it ends the equation
                if (shift ? Editor.NewLine() : Editor.CurrentStructure is MathArray { MaxDistribution: false } or MathMatrix && Editor.NewLine()) return true;
                if (!shift) Editor.NumberEquation();
                Committed?.Invoke(this, EventArgs.Empty);
                return true;
        }
        return false;
    }

    private bool Leave(MathExit to)
    {
        Exited?.Invoke(this, to);
        return true;
    }

    private bool MoveVertically(int step, bool extend)
    {
        if (double.IsNaN(_x)) _x = _piece.CaretAt(Editor.Caret).X;
        if (VerticalMove.From(_piece, Editor.Caret, step, _x) is { } p) Editor.SetCaret(p, extend);
        else if (!extend) return Leave(step < 0 ? MathExit.Up : MathExit.Down);
        return true;
    }

    /// <summary>The x the caret keeps while it goes up and down, for the page when it leaves that way (points).</summary>
    public double CaretX => double.IsNaN(_x) ? _piece.CaretAt(Editor.Caret).X : _x;

    // ───────────── mouse ─────────────

    protected override void OnMouseLeftButtonDown(MouseButtonEventArgs e)
    {
        base.OnMouseLeftButtonDown(e);
        Focus();
        Click(e.GetPosition(this), e.ClickCount, (Keyboard.Modifiers & ModifierKeys.Shift) != 0);
        if (e.ClickCount == 1) CaptureMouse();
        e.Handled = true;
    }

    internal void Click(Point p, int count, bool extend)
    {
        _x = double.NaN;
        var place = _piece.HitTest(new Point(p.X / Scale, p.Y / Scale));
        if (count == 2) Editor.SelectWord(place);
        else if (count > 2) Editor.SelectAll();
        else Editor.SetCaret(place, extend);
    }

    protected override void OnMouseMove(MouseEventArgs e)
    {
        base.OnMouseMove(e);
        if (!IsMouseCaptured) return;
        var p = e.GetPosition(this);
        Editor.SetCaret(_piece.HitTest(new Point(p.X / Scale, p.Y / Scale)), true);
        e.Handled = true;
    }

    protected override void OnMouseLeftButtonUp(MouseButtonEventArgs e)
    {
        base.OnMouseLeftButtonUp(e);
        if (IsMouseCaptured) ReleaseMouseCapture();
    }

    // ───────────── commands ─────────────

    private void Copy()
    {
        var part = Editor.Copy();
        Clipboard.Write(OmmlWriter.Write(part, true), LinearWriter.Write(part));
    }

    private void Paste()
    {
        var (omml, text) = Clipboard.Read();
        Editor.PasteText(omml ?? text ?? "");
    }

    private void ToggleBold() => Editor.SetStyle(s => s with
    {
        Face = s.Face switch { MathFace.Italic => MathFace.BoldItalic, MathFace.BoldItalic => MathFace.Italic, MathFace.Plain => MathFace.Bold, _ => MathFace.Plain },
    });

    private void ToggleItalic() => Editor.SetStyle(s => s with
    {
        Face = s.Face switch { MathFace.Italic => MathFace.Plain, MathFace.BoldItalic => MathFace.Bold, MathFace.Plain => MathFace.Italic, _ => MathFace.BoldItalic },
    });

    protected override AutomationPeer OnCreateAutomationPeer() => new Peer(this);

    /// <summary>Screen readers get the linear format.</summary>
    private sealed class Peer(MathEditorBox owner) : FrameworkElementAutomationPeer(owner)
    {
        protected override string GetClassNameCore() => nameof(MathEditorBox);

        protected override AutomationControlType GetAutomationControlTypeCore() => AutomationControlType.Edit;

        protected override string GetNameCore() => LinearWriter.Write(((MathEditorBox)Owner).Editor.Equation);
    }

    /// <summary>The caret: a line of its own, so that blinking does not draw the equation again.</summary>
    private sealed class CaretMark : FrameworkElement
    {
        private Rect _area;
        private Color _color;

        public CaretMark() => IsHitTestVisible = false;

        public Rect Area
        {
            set
            {
                if (_area == value) return;
                _area = value;
                InvalidateVisual();
            }
        }

        public Color Color
        {
            set
            {
                if (_color == value) return;
                _color = value;
                InvalidateVisual();
            }
        }

        protected override void OnRender(DrawingContext dc)
        {
            var width = Math.Max(1, SystemParameters.CaretWidth);
            // on whole pixels, or it is a blurred stripe
            dc.DrawRectangle(new SolidColorBrush(_color), null, new Rect(Math.Round(_area.X), Math.Round(_area.Y), width, Math.Max(4, Math.Round(_area.Height))));
        }
    }

    private sealed class SystemClipboard : IMathClipboard
    {
        public (string? Omml, string? Text) Read()
        {
            try
            {
                var d = System.Windows.Clipboard.GetDataObject();
                return (d?.GetData(ClipboardFormat) as string, d?.GetData(DataFormats.UnicodeText) as string);
            }
            catch (System.Runtime.InteropServices.ExternalException)
            {
                return (null, null); // another program holds it
            }
        }

        public void Write(string omml, string text)
        {
            var d = new DataObject();
            d.SetData(ClipboardFormat, omml);
            d.SetData(DataFormats.UnicodeText, text);
            try
            {
                System.Windows.Clipboard.SetDataObject(d, true);
            }
            catch (System.Runtime.InteropServices.ExternalException)
            {
                // another program holds it
            }
        }
    }
}
