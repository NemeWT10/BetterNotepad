using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Ribbon;

namespace BetterNotepad.Office.Wpf.Controls;

/// <summary>A field of a small form. <see cref="Key"/> is the name its value gets; labels come ready in the user's language.</summary>
public abstract record FormField(string Key, string Label);

public sealed record FormText(string Key, string Label, string Value = "") : FormField(Key, Label);

/// <summary>A number; <paramref name="Value"/> and the result are points for lengths, the range is in the shown unit.</summary>
public sealed record FormNumber(string Key, string Label, double Value, RibbonUnit Unit, double Min, double Max) : FormField(Key, Label);

public sealed record FormCheck(string Key, string Label, bool Value) : FormField(Key, Label);

/// <summary>One of a few; the value is the index.</summary>
public sealed record FormChoice(string Key, string Label, IReadOnlyList<string> Options, int Value) : FormField(Key, Label);

/// <summary>A sentence between the fields.</summary>
public sealed record FormNote(string Text) : FormField("", Text);

/// <summary>A field with a control of its own (a list, a color); <paramref name="Read"/> gives its value when the form is accepted.</summary>
public sealed record FormCustom(string Key, string Label, FrameworkElement Element, Func<object> Read) : FormField(Key, Label)
{
    /// <summary>As wide as the form, without a label beside it.</summary>
    public bool Wide { get; init; }

    /// <summary>Only shows something: the keyboard starts at the next field.</summary>
    public bool Quiet { get; init; }
}

/// <summary>A page of a form with more fields than fit under each other.</summary>
public sealed record FormPage(string Title, IReadOnlyList<FormField> Fields);

/// <summary>A small form: title, fields, buttons. <paramref name="Done"/> gets the values by key (string, double, bool, int).</summary>
public sealed record FormSpec(string Title, IReadOnlyList<FormField> Fields, string Ok, Action<IReadOnlyDictionary<string, object>> Done)
{
    /// <summary>Returns what is wrong (shown in the form, which stays open), null = fine.</summary>
    public Func<IReadOnlyDictionary<string, object>, string?>? Check { get; init; }

    /// <summary>A second action at the left, such as "Remove link".</summary>
    public (string Label, Action Run)? Other { get; init; }

    /// <summary>Pages below the fields, chosen with buttons under the title; all their values arrive together.</summary>
    public IReadOnlyList<FormPage> Pages { get; init; } = [];

    /// <summary>The page to start with.</summary>
    public int Page { get; init; }

    /// <summary>All fields, those of the pages too.</summary>
    public IEnumerable<FormField> AllFields => Fields.Concat(Pages.SelectMany(static p => p.Fields));
}

/// <summary>The form popup: link, header options, column width, new table… Enter accepts, Esc closes, mistakes are shown in the form.</summary>
public sealed class FormPanel : FrameworkElement, IFocusTarget
{
    private const double LabelGap = 12, RowGap = 8, TitleRoom = 32;
    private readonly FormSpec _spec;
    private readonly MenuHost _host;
    private readonly List<(FormField Field, FrameworkElement El, bool Wide, int Page)> _rows = [];
    private readonly Segments? _pages;
    private readonly List<PressElement> _buttons = [];
    private readonly Dictionary<string, object> _values = new(StringComparer.Ordinal);
    private readonly Dictionary<string, string> _errors = new(StringComparer.Ordinal);
    private string? _error;
    private double _labels;
    private int _page = -1;

    public FormPanel(FormSpec spec, MenuHost host)
    {
        (_spec, _host) = (spec, host);
        if (spec.Pages.Count > 0)
        {
            _page = Math.Clamp(spec.Page, 0, spec.Pages.Count - 1);
            _pages = new Segments([.. spec.Pages.Select(static p => p.Title)], _page, ShowPage);
            Add(_pages);
        }
        foreach (var f in spec.Fields) Row(f, -1);
        for (var i = 0; i < spec.Pages.Count; i++)
            foreach (var f in spec.Pages[i].Fields) Row(f, i);
        if (spec.Other is { } other) Button(new TextButton(other.Label, TextButton.Look.Secondary, () =>
        {
            _host.Popups.CloseAll();
            other.Run();
        }));
        Button(new TextButton(host.Labels["cancel"], TextButton.Look.Secondary, host.Popups.CloseAll));
        Button(new TextButton(spec.Ok, TextButton.Look.Primary, Accept));

        void Row(FormField f, int page)
        {
            var el = Make(f);
            if (f is not FormNote) AutomationProperties.SetName(el, f.Label);
            if (page >= 0 && page != _page) el.Visibility = Visibility.Hidden; // measured all the same: the form is as large as its largest page
            _rows.Add((f, el, f is FormCheck or FormNote or FormCustom { Wide: true }, page));
            Add(el);
        }

        void Button(PressElement b)
        {
            _buttons.Add(b);
            Add(b);
        }

        void Add(FrameworkElement el)
        {
            AddVisualChild(el);
        }
    }

    private void ShowPage(int page)
    {
        _page = page;
        foreach (var r in _rows)
            if (r.Page >= 0) r.El.Visibility = r.Page == page ? Visibility.Visible : Visibility.Hidden;
        InvalidateMeasure();
        InvalidateVisual();
    }

    private FrameworkElement Make(FormField field)
    {
        switch (field)
        {
            case FormText t:
                _values[t.Key] = t.Value;
                return Box(t.Key, t.Value, 220, static s => s);
            case FormNumber n:
                _values[n.Key] = n.Value;
                return Box(n.Key, Measures.Show(n.Value, n.Unit, _host.Labels), 110, s =>
                {
                    if (Measures.Parse(s, n.Unit) is { } v && Measures.FromPoints(v, n.Unit) is var shown && shown >= n.Min - 0.001 && shown <= n.Max + 0.001) return v;
                    _errors[n.Key] = string.Format(_host.Labels.Culture, _host.Labels["bad.number"], n.Min.ToString("0.##", _host.Labels.Culture), n.Max.ToString("0.##", _host.Labels.Culture));
                    return null;
                });
            case FormCheck c:
                _values[c.Key] = c.Value;
                return new CheckLine(c.Label, c.Value, v => _values[c.Key] = v);
            case FormChoice c:
                _values[c.Key] = c.Value;
                return new Segments(c.Options, c.Value, v => _values[c.Key] = v);
            case FormCustom c:
                return c.Element;
            default:
                var note = new TextBlock { Text = field.Label, FontFamily = Txt.Ui, FontSize = Txt.Small, TextWrapping = TextWrapping.Wrap, MaxWidth = 320 };
                note.SetResourceReference(TextBlock.ForegroundProperty, "Brush.PanelTextDim");
                return note;
        }
    }

    private TextBox Box(string key, string value, double width, Func<string, object?> read)
    {
        var box = Fields.Framed(width);
        box.Text = value;
        box.TextChanged += (_, _) =>
        {
            _errors.Remove(key);
            Say(null);
            var v = read(box.Text);
            box.Tag = v is null ? "error" : null;
            if (v is not null) _values[key] = v;
        };
        box.GotKeyboardFocus += static (s, _) => ((TextBox)s).SelectAll();
        return box;
    }

    protected override int VisualChildrenCount => _rows.Count + _buttons.Count + (_pages is null ? 0 : 1);

    protected override Visual GetVisualChild(int index)
    {
        if (_pages is not null && index-- == 0) return _pages;
        return index < _rows.Count ? _rows[index].El : _buttons[index - _rows.Count];
    }

    void IFocusTarget.TakeFocus()
    {
        var first = _rows.FirstOrDefault(static r => r.Field is not (FormNote or FormCustom { Quiet: true }) && r.El.Visibility == Visibility.Visible).El ?? _buttons[^1];
        if (first.Focusable) first.Focus();
        else first.MoveFocus(new TraversalRequest(FocusNavigationDirection.First));
    }

    internal void Say(string? error)
    {
        if (_error == error) return;
        _error = error;
        InvalidateMeasure();
        InvalidateVisual();
    }

    /// <summary>What the OK button and Enter do.</summary>
    internal void Accept()
    {
        foreach (var r in _rows)
            if (r.Field is FormCustom c) _values[c.Key] = c.Read();
        var error = _errors.Count > 0 ? _errors.Values.First() : _spec.Check?.Invoke(_values);
        if (error is not null)
        {
            Say(error);
            if (_errors.Count == 0) return;
            var wrong = _rows.First(r => _errors.ContainsKey(r.Field.Key));
            if (wrong.Page >= 0 && wrong.Page != _page) _pages!.Select(wrong.Page);
            UpdateLayout();
            wrong.El.Focus();
            return;
        }
        _host.Popups.CloseAll();
        _spec.Done(_values);
    }

    protected override void OnPreviewKeyDown(KeyEventArgs e)
    {
        base.OnPreviewKeyDown(e);
        // a list that is open takes its choice with Enter, a text of several lines gets a new one
        if (e.Key != Key.Enter || e.OriginalSource is PressElement or ComboBoxItem or ComboBox { IsDropDownOpen: true }
            || e.OriginalSource is TextBox { AcceptsReturn: true } && Keyboard.Modifiers == ModifierKeys.None) return;
        e.Handled = true;
        Accept();
    }

    protected override Size MeasureOverride(Size availableSize)
    {
        var scale = TextScale.Of(this);
        _labels = 0;
        double fields = 0, wide = Txt.Width(_spec.Title, 13, scale, semi: true), h = TitleRoom, buttons = _spec.Other is null ? 0 : 24;
        // all pages have the room of the largest one: nothing jumps while changing between them
        var tops = new double[_spec.Pages.Count];
        if (_pages is not null)
        {
            _pages.Measure(availableSize);
            wide = Math.Max(wide, _pages.DesiredSize.Width);
            h += _pages.DesiredSize.Height + 12;
        }
        foreach (var (f, el, isWide, page) in _rows)
        {
            el.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
            if (isWide) wide = Math.Max(wide, el.DesiredSize.Width);
            else
            {
                _labels = Math.Max(_labels, Txt.Width(f.Label, Txt.Label, scale));
                fields = Math.Max(fields, el.DesiredSize.Width);
            }
            if (page >= 0) tops[page] += el.DesiredSize.Height + RowGap;
            else h += el.DesiredSize.Height + RowGap;
        }
        if (tops.Length > 0) h += tops.Max();
        foreach (var b in _buttons)
        {
            b.Measure(availableSize);
            buttons += b.DesiredSize.Width + 8;
        }
        var w = Math.Max(Math.Max(wide, buttons - 8), _labels + LabelGap + fields);
        if (_error is not null) h += Math.Ceiling(Problem(w, Brushes.Black, scale).Height) + 8;
        return new Size(w, h + 6 + 32);
    }

    /// <summary>What is wrong, in as many lines as it takes.</summary>
    private FormattedText Problem(double width, Brush brush, TextScale scale)
    {
        var t = Txt.Make(_error!, Txt.Label, brush, scale);
        t.MaxTextWidth = Math.Max(1, width);
        return t;
    }

    protected override Size ArrangeOverride(Size finalSize)
    {
        var y = TitleRoom;
        if (_pages is not null)
        {
            _pages.Arrange(new Rect(0, y, finalSize.Width, _pages.DesiredSize.Height));
            y += _pages.DesiredSize.Height + 12;
        }
        foreach (var (f, el, wide, page) in _rows)
        {
            if (page >= 0 && page != _page) continue;
            var x = wide ? 0 : _labels + LabelGap;
            el.Arrange(new Rect(x, y, el is Segments || f is FormCustom { Wide: true } ? finalSize.Width - x : Math.Min(el.DesiredSize.Width, finalSize.Width - x), el.DesiredSize.Height));
            y += el.DesiredSize.Height + RowGap;
        }
        y = finalSize.Height - 32;
        var right = finalSize.Width;
        for (var i = _buttons.Count - 1; i >= 0; i--)
        {
            var b = _buttons[i];
            var left = i == 0 && _spec.Other is not null ? 0 : right - b.DesiredSize.Width;
            b.Arrange(new Rect(left, y, b.DesiredSize.Width, 32));
            right = left - 8;
        }
        return finalSize;
    }

    protected override void OnRender(DrawingContext dc)
    {
        var (skin, scale) = (Skin.Of(this), TextScale.Of(this));
        Txt.Line(dc, Txt.Make(_spec.Title, 13, skin.Text, scale, semi: true), 0, 9, scale);
        var y = TitleRoom + (_pages is null ? 0 : _pages.DesiredSize.Height + 12);
        foreach (var (f, el, wide, page) in _rows)
        {
            if (page >= 0 && page != _page) continue;
            if (!wide) Txt.Line(dc, Txt.Make(f.Label, Txt.Label, skin.Dim, scale), 0, y + el.DesiredSize.Height / 2, scale);
            y += el.DesiredSize.Height + RowGap;
        }
        if (_error is null) return;
        var problem = Problem(ActualWidth, skin.Danger, scale);
        dc.DrawText(problem, new Point(0, scale.Snap(ActualHeight - 32 - 10 - problem.Height)));
    }
}
