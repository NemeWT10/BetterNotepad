using System.Windows;
using System.Windows.Automation;
using System.Windows.Automation.Peers;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Office.Wpf.Viewing;

namespace BetterNotepad.Slides.Wpf.View.Panels;

/// <summary>
/// The rows of a side panel: sections that fold, numbers, colors, choices. Each row knows how to read its value, so one refresh shows the
/// whole state; a field somebody types in is left alone.
/// </summary>
internal abstract class RowsPart(SlidesView view) : SidePart
{
    private readonly StackPanel _rows = new() { Margin = new Thickness(14, 0, 14, 18) };
    private readonly List<Action> _reads = [];
    private readonly Dictionary<string, bool> _open = [];
    private bool _reading;

    protected SlidesView View { get; } = view;

    protected SlidesViewLabels Labels => View.Labels;

    /// <summary>Names the set of rows that fits the selection; another name builds them again.</summary>
    protected abstract string Kind { get; }

    protected abstract void Build();

    private string? _kind;
    private Panel _into = new StackPanel();

    public override void Refresh()
    {
        if (Children.Count == 0) Children.Add(_rows);
        if (_kind != Kind)
        {
            _kind = Kind;
            _rows.Children.Clear();
            _reads.Clear();
            _into = _rows;
            Build();
        }
        _reading = true;
        foreach (var r in _reads) r();
        _reading = false;
    }

    /// <summary>Rows that are only sensible at times.</summary>
    protected void When(FrameworkElement row, Func<bool> shown) => _reads.Insert(0, () => row.Visibility = shown() ? Visibility.Visible : Visibility.Collapsed);

    protected void Reads(Action read) => _reads.Add(read);

    protected FrameworkElement Section(string id, Action rows, bool open = true)
    {
        if (_open.TryGetValue(id, out var known)) open = known;
        var inside = new StackPanel { Margin = new Thickness(0, 2, 0, 10), Visibility = open ? Visibility.Visible : Visibility.Collapsed };
        var head = new SectionHead(Labels["pane." + id], open, on =>
        {
            _open[id] = on;
            inside.Visibility = on ? Visibility.Visible : Visibility.Collapsed;
        });
        var all = new StackPanel();
        all.Children.Add(head);
        all.Children.Add(inside);
        var outer = _into;
        outer.Children.Add(all);
        _into = inside;
        rows();
        _into = outer;
        return all;
    }

    protected FrameworkElement Add(FrameworkElement el, double top = 5)
    {
        el.Margin = new Thickness(0, top, 0, 0);
        _into.Children.Add(el);
        return el;
    }

    /// <summary>A name at the left, something at the right.</summary>
    protected FrameworkElement Row(string label, FrameworkElement el)
    {
        var row = new DockPanel { LastChildFill = false, MinHeight = 32 };
        DockPanel.SetDock(el, Dock.Right);
        row.Children.Add(el);
        var text = Look.Text(Labels["pane." + label], Txt.Label, "Brush.TextDim");
        text.TextTrimming = TextTrimming.CharacterEllipsis;
        text.MaxWidth = 150;
        row.Children.Add(text);
        AutomationProperties.SetName(el, Labels["pane." + label]);
        return Add(row);
    }

    /// <summary>A number with its unit. Enter or leaving the field takes it, the arrow keys go in steps.</summary>
    protected FrameworkElement Number(string label, RibbonUnit unit, double min, double max, double step, Func<double?> get, Action<double> set)
    {
        var box = Fields.Framed(96);
        var typed = false;
        void Show()
        {
            var v = get();
            box.IsEnabled = View.IsEditable;
            box.Text = v is { } x ? Measures.Show(x, unit, View.Menu.Labels) : "";
            box.Tag = null;
            typed = false;
        }
        void Take()
        {
            if (!typed) return;
            if (Measures.Parse(box.Text, unit) is { } v && Measures.FromPoints(v, unit) >= min - 0.001 && Measures.FromPoints(v, unit) <= max + 0.001)
            {
                typed = false;
                set(v);
                Show();
            }
            else box.Tag = "error";
        }
        box.TextChanged += (_, _) => typed |= !_reading && box.IsKeyboardFocused;
        box.GotKeyboardFocus += (_, _) => box.SelectAll();
        box.LostKeyboardFocus += (_, _) =>
        {
            Take();
            if (typed) Show();
        };
        box.PreviewKeyDown += (_, e) =>
        {
            if (e.Key == Key.Enter)
            {
                Take();
                box.SelectAll();
            }
            else if (e.Key is Key.Up or Key.Down && get() is { } now)
            {
                var next = Math.Clamp(Math.Round((Measures.FromPoints(now, unit) + (e.Key == Key.Up ? step : -step)) / step) * step, min, max);
                set(Measures.ToPoints(next, unit));
                Show();
                box.SelectAll();
            }
            else if (e.Key == Key.Escape)
            {
                Show();
                View.FocusDocument();
            }
            else return;
            e.Handled = true;
        };
        Reads(() =>
        {
            if (!box.IsKeyboardFocused || !typed) Show();
        });
        return Row(label, box);
    }

    protected FrameworkElement Check(string label, Func<bool?> get, Action<bool> set)
    {
        var c = new CheckLine(Labels["pane." + label], false, set) { HorizontalAlignment = HorizontalAlignment.Left };
        Reads(() =>
        {
            c.Set(get());
            c.IsEnabled = View.IsEditable;
        });
        return Add(c, 3);
    }

    /// <summary>Opens the same choices the ribbon has for a command.</summary>
    protected FrameworkElement Choice(string label, Func<string> shown, RibbonPopup popup)
    {
        var b = new DropButton(shown) { Width = 132 };
        b.Pressed += () => View.OpenPopup(popup, b);
        Reads(() =>
        {
            b.IsEnabled = View.IsEditable;
            b.InvalidateVisual();
        });
        return Row(label, b);
    }

    /// <summary>A color of the palette; the button shows the one there is.</summary>
    protected FrameworkElement Color(string label, Func<Rgba?> get, Action<RibbonColor> set, string empty = "color.nofill")
    {
        var b = new ColorButton(get);
        b.Pressed += () => View.PickColor(b, set, empty);
        Reads(() =>
        {
            b.IsEnabled = View.IsEditable;
            b.InvalidateVisual();
        });
        return Row(label, b);
    }

    /// <summary>One of several under each other.</summary>
    protected void Radio(IReadOnlyList<string> labels, Func<int> get, Action<int> set)
    {
        for (var i = 0; i < labels.Count; i++)
        {
            var index = i;
            var line = new RadioLine(Labels["pane." + labels[i]], () => get() == index, () => set(index)) { HorizontalAlignment = HorizontalAlignment.Left };
            Reads(() =>
            {
                line.IsEnabled = View.IsEditable;
                line.InvalidateVisual();
            });
            Add(line, 1);
        }
    }

    protected FrameworkElement Button(string label, Action run)
    {
        var b = Look.Button(Labels["pane." + label], run);
        b.HorizontalAlignment = HorizontalAlignment.Stretch;
        Reads(() => b.IsEnabled = View.IsEditable);
        return Add(b, 8);
    }

    protected FrameworkElement Note(string label)
    {
        var t = Look.Text(Labels["pane." + label], Txt.Small, "Brush.TextDim");
        t.TextWrapping = TextWrapping.Wrap;
        return Add(t, 7);
    }

    /// <summary>Text of several lines; taken when the field is left.</summary>
    protected FrameworkElement Lines(string label, Func<string> get, Action<string> set)
    {
        var box = Look.Field("", Labels["pane." + label], lines: true);
        box.MinHeight = 64;
        box.MaxHeight = 160;
        AutomationProperties.SetName(box, Labels["pane." + label]);
        // what is typed belongs to the object it was typed for, also when another one is clicked
        Action<string>? take = null;
        box.TextChanged += (_, _) =>
        {
            if (!_reading) take ??= set;
        };
        void Take()
        {
            var t = take;
            take = null;
            t?.Invoke(box.Text.Trim());
        }
        box.LostKeyboardFocus += (_, _) => Take();
        box.PreviewKeyDown += (_, e) =>
        {
            if (e.Key != Key.Escape) return;
            e.Handled = true;
            Take();
            View.FocusDocument();
        };
        Reads(() =>
        {
            box.IsReadOnly = !View.IsEditable;
            if (take is null && box.Text != get()) box.Text = get();
        });
        return Add(box);
    }

    // ───────────── the small controls ─────────────

    /// <summary>The title of a section with a triangle; a click folds it.</summary>
    private sealed class SectionHead : PressElement
    {
        private readonly Action<bool> _changed;
        private bool _on;

        public SectionHead(string label, bool on, Action<bool> changed)
        {
            Label = label;
            (_on, _changed) = (on, changed);
        }

        protected override (bool Can, bool? On) ToggleState => (true, _on);
        protected override object? BuildTip() => null;
        protected override Size MeasureOverride(Size availableSize) => new(double.IsInfinity(availableSize.Width) ? 200 : availableSize.Width, 32);

        protected override void Press(int part)
        {
            _on = !_on;
            InvalidateVisual();
            _changed(_on);
        }

        protected override void OnRender(DrawingContext dc)
        {
            var box = new Rect(-6, 2, ActualWidth + 12, ActualHeight - 4);
            dc.DrawRoundedRectangle(IsOver ? Skin.Hover : Brushes.Transparent, null, box, 6, 6);
            var pen = Skin.Pen(Skin.Dim, 1.6);
            double x = 3, y = ActualHeight / 2;
            if (_on)
            {
                dc.DrawLine(pen, new Point(x - 3, y - 2), new Point(x + 1, y + 2));
                dc.DrawLine(pen, new Point(x + 1, y + 2), new Point(x + 5, y - 2));
            }
            else
            {
                dc.DrawLine(pen, new Point(x - 1, y - 4), new Point(x + 3, y));
                dc.DrawLine(pen, new Point(x + 3, y), new Point(x - 1, y + 4));
            }
            Txt.Line(dc, Txt.Make(Label, 12.5, Skin.Text, Scale, semi: true), 16, y, Scale);
            DrawFocus(dc, box, 6);
        }
    }

    /// <summary>One of several, only one is on.</summary>
    private sealed class RadioLine : PressElement
    {
        private readonly Func<bool> _on;
        private readonly Action _pick;

        public RadioLine(string label, Func<bool> on, Action pick)
        {
            Label = label;
            (_on, _pick) = (on, pick);
        }

        protected override (bool Can, bool? On) ToggleState => (true, _on());
        protected override AutomationControlType ControlType => AutomationControlType.RadioButton;
        protected override object? BuildTip() => null;
        protected override Size MeasureOverride(Size availableSize) => new(Txt.Width(Label, Txt.Label, Scale) + 30, 25);
        protected override void Press(int part) => _pick();

        protected override void OnRender(DrawingContext dc)
        {
            if (!IsEnabled) dc.PushOpacity(0.38);
            var at = new Point(10, ActualHeight / 2);
            dc.DrawRectangle(Brushes.Transparent, null, new Rect(RenderSize));
            if (_on())
            {
                dc.DrawEllipse(Skin.AccentFill, null, at, 8, 8);
                dc.DrawEllipse(Skin.OnAccent, null, at, 3.2, 3.2);
            }
            else dc.DrawEllipse(IsOver ? Skin.Hover : null, Skin.Pen(IsOver ? Skin.Dim : Skin.Faint, 1), at, 7.5, 7.5);
            Txt.Line(dc, Txt.Make(Label, Txt.Label, Skin.Text, Scale), 26, ActualHeight / 2, Scale);
            DrawFocus(dc, new Rect(RenderSize), 6);
            if (!IsEnabled) dc.Pop();
        }
    }

    /// <summary>A field that opens a list.</summary>
    private class DropButton : PressElement
    {
        private readonly Func<string> _shown;

        public DropButton(Func<string> shown)
        {
            _shown = shown;
            Height = 32;
        }

        public event Action? Pressed;

        protected override object? BuildTip() => null;
        protected override Size MeasureOverride(Size availableSize) => new(96, 32);
        protected override void Press(int part) => Pressed?.Invoke();

        protected override void OnRender(DrawingContext dc)
        {
            if (!IsEnabled) dc.PushOpacity(0.38);
            dc.DrawRoundedRectangle(IsOver ? Skin.SurfaceHover : Skin.Field, Skin.Pen(Skin.BorderStrong, 1), new Rect(0.5, 0.5, ActualWidth - 1, ActualHeight - 1), 8, 8);
            Content(dc);
            var pen = Skin.Pen(Skin.Dim, 1.4);
            double x = ActualWidth - 15, y = ActualHeight / 2;
            dc.DrawLine(pen, new Point(x - 3.5, y - 1.75), new Point(x, y + 1.75));
            dc.DrawLine(pen, new Point(x, y + 1.75), new Point(x + 3.5, y - 1.75));
            DrawFocus(dc, new Rect(RenderSize), 8);
            if (!IsEnabled) dc.Pop();
        }

        protected virtual void Content(DrawingContext dc) => Txt.Line(dc, Txt.Make(_shown(), Txt.Label, Skin.Text, Scale, maxWidth: Math.Max(10, ActualWidth - 34)), 10, ActualHeight / 2, Scale);
    }

    /// <summary>Shows a color and opens the palette.</summary>
    private sealed class ColorButton(Func<Rgba?> get) : DropButton(static () => "")
    {
        protected override void Content(DrawingContext dc)
        {
            var box = new Rect(8.5, 8.5, Math.Max(10, ActualWidth - 36), ActualHeight - 17);
            var line = Skin.Pen(Skin.BorderStrong, 1);
            if (get() is { } c) dc.DrawRoundedRectangle(Skin.Solid(System.Windows.Media.Color.FromArgb(c.A, c.R, c.G, c.B)), line, box, 3, 3);
            else
            {
                dc.DrawRoundedRectangle(null, line, box, 3, 3);
                dc.DrawLine(Skin.Pen(Skin.Danger, 1.4), box.BottomLeft, box.TopRight);
            }
        }
    }
}
