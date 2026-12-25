using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;

namespace BetterNotepad.Office.Wpf.Printing;

/// <summary>
/// The panel beside the document while it is printed: the page as it will be, one sentence about the whole, remarks with their buttons,
/// few controls, and "Print" or "Save as PDF". The same for sheets and Word documents; what differs is in the <see cref="PrintModel"/>.
/// </summary>
public sealed class PrintPanel : FrameworkElement, IDisposable
{
    public const double PanelWidth = 372;
    private const double Edge = 18;

    private readonly PrintModel _model;
    private readonly IPrinters _printers;
    private readonly PagePainter _painter = new();
    private readonly PagePreview? _preview;
    private readonly StackPanel _body = new() { Width = PanelWidth - 2 * Edge }, _notes = new();
    private readonly PanelScroll _scroll;
    private readonly TextBlock _summary, _status, _title;
    private readonly SignButton _close, _previous, _next;
    private readonly TextButton _print, _pdf, _cancel;
    private readonly List<(PrintRow? Row, FrameworkElement Element, Action Refresh)> _controls = [];
    private readonly RibbonCommands _commands = new();
    private readonly MenuHost _menus;
    private readonly TextBox _range;
    private readonly TextBlock _rangeHint;
    private IReadOnlyList<PrinterInfo>? _known;
    private CancellationTokenSource? _running;
    private double _progress = -1;
    private IReadOnlyList<PrintNote> _shownNotes = [];

    /// <param name="preview">False when the pages are shown large beside the panel (Word).</param>
    public PrintPanel(PrintModel model, IPrinters printers, bool preview = true)
    {
        (_model, _printers) = (model, printers);
        var l = model.Labels;
        Width = PanelWidth;
        Skin.Follow(this);
        KeyboardNavigation.SetTabNavigation(this, KeyboardNavigationMode.Cycle);
        _menus = new MenuHost(this, _commands, new RibbonLabels());

        _title = Line(l["title"], 15, "Brush.Text");
        _title.FontWeight = FontWeights.SemiBold;
        _summary = Line("", 13, "Brush.Text");
        _summary.FontWeight = FontWeights.SemiBold;
        _summary.TextWrapping = TextWrapping.Wrap;
        _status = Line("", Txt.Small, "Brush.TextDim");
        _status.TextTrimming = TextTrimming.CharacterEllipsis;
        _close = new SignButton(l["close"], "close", () => Closed?.Invoke(), 30);
        _previous = new SignButton(l["page.previous"], "left", () => Turn(-1));
        _next = new SignButton(l["page.next"], "right", () => Turn(1));
        _print = new TextButton(l["do"], TextButton.Look.Primary, () => _ = PrintAsync());
        _pdf = new TextButton(l["pdf"], TextButton.Look.Secondary, () => PdfWanted?.Invoke());
        _cancel = new TextButton(l["cancel"], TextButton.Look.Secondary, () => _running?.Cancel()) { Visibility = Visibility.Collapsed };
        if (preview)
        {
            _preview = new PagePreview(model, _painter) { Page = model.StartPage };
            _preview.PageChanged += () =>
            {
                RefreshPager();
                PageShown?.Invoke(_preview.Page);
            };
        }

        _body.Children.Add(_notes);
        foreach (var row in model.Rows) Add(row);
        Separator();
        Add(new ChoiceRow("printer", l["printer"], PrinterChoices, () => model.Job.Printer.Length > 0 ? model.Job.Printer : _known?.FirstOrDefault()?.Id, v => model.Job = model.Job with { Printer = (string)v, Ticket = null })
        {
            Other = () => _known is { Count: 0 } ? l["printer.none"] : _known?.FirstOrDefault(p => p.IsDefault)?.Name ?? l["printer.usual"],
        });

        // copies and page range share a line
        var pair = new Grid { Margin = new Thickness(0, 0, 0, 12) };
        pair.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(124) });
        pair.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(12) });
        pair.ColumnDefinitions.Add(new ColumnDefinition());
        var copies = new CountField(l["copies"], l["copies.fewer"], l["copies.more"], "", 1, 999, 1, () => model.Job.Copies, v => model.Job = model.Job with { Copies = v });
        _range = Fields.Framed(double.NaN);
        System.Windows.Automation.AutomationProperties.SetName(_range, l["range"]);
        _rangeHint = Line(l["range.all"], Txt.Label, "Brush.TextDim");
        _rangeHint.IsHitTestVisible = false;
        _rangeHint.VerticalAlignment = VerticalAlignment.Center;
        _rangeHint.Margin = new Thickness(10, 0, 0, 0);
        _range.TextChanged += (_, _) => TakeRange();
        _range.GotKeyboardFocus += (_, _) => _rangeHint.Text = l["range.hint"];
        _range.LostKeyboardFocus += (_, _) => _rangeHint.Text = l["range.all"];
        var rangeBox = new Grid();
        rangeBox.Children.Add(_range);
        rangeBox.Children.Add(_rangeHint);
        Put(Labelled(l["copies"], copies), 0);
        if (model.HasPageRange) Put(Labelled(l["range"], rangeBox), 2);
        _body.Children.Add(pair);
        _controls.Add((null, pair, copies.Refresh));
        foreach (var row in model.PrinterRows) Add(row);
        var more = new TextButton(l["printer.more"], TextButton.Look.Link, MoreSettings) { HorizontalAlignment = HorizontalAlignment.Left, Margin = new Thickness(-8, -4, 0, 8), Left = true };
        _body.Children.Add(more);

        _scroll = new PanelScroll(_body);
        foreach (var c in Children()) AddVisualChild(c);
        model.Changed += Refresh;
        Refresh();
        _ = LoadPrinters();

        void Put(FrameworkElement e, int column)
        {
            Grid.SetColumn(e, column);
            pair.Children.Add(e);
        }
    }

    /// <summary>The user is done with printing: back to the document.</summary>
    public event Action? Closed;

    /// <summary>"Save as PDF" was pressed: the app asks for a file and calls <see cref="SavePdfAsync"/>.</summary>
    public event Action? PdfWanted;

    /// <summary>The job was handed to the printer.</summary>
    public event Action? Printed;

    /// <summary>Another page is shown in the preview.</summary>
    public event Action<int>? PageShown;

    public PrintModel Model => _model;

    /// <summary>Printing or saving goes on.</summary>
    public bool IsBusy => _running is not null;

    public int Page
    {
        get => _preview?.Page ?? 0;
        set
        {
            if (_preview is not null) _preview.Page = value;
        }
    }

    internal PagePreview? Preview => _preview;

    internal PagePainter Painter => _painter;

    // ───────────── controls ─────────────

    private static TextBlock Line(string text, double size, string brush)
    {
        var t = new TextBlock { Text = text, FontFamily = Txt.Ui, FontSize = size };
        t.SetResourceReference(TextBlock.ForegroundProperty, brush);
        return t;
    }

    private static StackPanel Labelled(string label, FrameworkElement control)
    {
        var s = new StackPanel();
        var t = Line(label, Txt.Small, "Brush.TextDim");
        t.Margin = new Thickness(1, 0, 0, 5);
        s.Children.Add(t);
        s.Children.Add(control);
        return s;
    }

    private void Separator()
    {
        var line = new Border { Height = 1, Margin = new Thickness(0, 4, 0, 14) };
        line.SetResourceReference(Border.BackgroundProperty, "Brush.PanelSeparator");
        _body.Children.Add(line);
    }

    private void Add(PrintRow row)
    {
        FrameworkElement element;
        Action refresh;
        switch (row)
        {
            case ChoiceRow c:
                var id = "print." + c.Key;
                _commands.Choices(id, () => [.. c.Choices().Select(x => new RibbonChoice(x.Value, x.Name) { Detail = x.Detail })]);
                _commands.Add<object>(id, c.Set, () => RibbonState.Of(c.Value()));
                var drop = new DropField(c.Label, () => c.Choices().FirstOrDefault(x => x.Value.Equals(c.Value()))?.Name ?? c.Other?.Invoke() ?? "", f =>
                {
                    f.IsOpen = true;
                    _menus.Open(new RibbonPopup(new ChoicesPart(id, CellWidth: Math.Max(200, f.ActualWidth - 12))), f, closed: () => f.IsOpen = false);
                });
                (element, refresh) = (Labelled(c.Label, drop), drop.InvalidateVisual);
                break;
            case SegmentsRow s:
                var segments = new Segments(s.Names, s.Selected(), s.Set);
                (element, refresh) = (Labelled(s.Label, segments), () => segments.Show(s.Selected()));
                break;
            case TilesRow t:
                var tiles = new SizeTiles(t);
                (element, refresh) = (Labelled(t.Label, tiles), tiles.Refresh);
                break;
            case NumberRow n:
                var number = new CountField(n.Label, "−", "+", n.Unit, n.Min, n.Max, n.Step, n.Value, n.Set) { HorizontalAlignment = HorizontalAlignment.Left };
                (element, refresh) = (number, number.Refresh);
                break;
            case TextRow t:
                (element, refresh) = Line(t);
                break;
            case CheckRow k:
                var check = new CheckLine(k.Label, k.On(), k.Set) { HorizontalAlignment = HorizontalAlignment.Left };
                (element, refresh) = (check, () => check.Set(k.On()));
                break;
            default: throw new ArgumentException(row.GetType().Name);
        }
        if (row.Beside && _body.Children[^1] is FrameworkElement before)
        {
            // the first one as wide as it needs to be, the second takes the rest
            _body.Children.Remove(before);
            var beforeIt = before.Margin.Top > 0;
            before.Margin = default;
            Grid.SetColumn(element, 2);
            var line = new Grid { Margin = new Thickness(0, 0, 0, row is CheckRow ? 2 : 12), ColumnDefinitions = { new ColumnDefinition { Width = new GridLength(1.25, GridUnitType.Star) }, new ColumnDefinition { Width = new GridLength(10) }, new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) } } };
            if (row is TextRow && beforeIt) line.Margin = line.Margin with { Top = 8 };
            line.Children.Add(before);
            line.Children.Add(element);
            _body.Children.Add(line);
        }
        else
        {
            // a field right below boxes to tick needs some air
            element.Margin = new Thickness(0, row is TextRow && _controls.Count > 0 && _controls[^1].Row is CheckRow ? 8 : 0, 0, row is CheckRow ? 2 : 12);
            _body.Children.Add(element);
        }
        _controls.Add((row, element, refresh));
    }

    /// <summary>A field that is taken while it is typed; the rest of the panel follows.</summary>
    private static (FrameworkElement Element, Action Refresh) Line(TextRow row)
    {
        var box = Fields.Framed(double.NaN);
        System.Windows.Automation.AutomationProperties.SetName(box, row.Label);
        var hint = Line(row.Hint, Txt.Label, "Brush.TextDim");
        hint.IsHitTestVisible = false;
        hint.VerticalAlignment = VerticalAlignment.Center;
        hint.Margin = new Thickness(10, 0, 10, 0);
        hint.TextTrimming = TextTrimming.CharacterEllipsis;
        var filling = false;
        box.TextChanged += (_, _) =>
        {
            hint.Visibility = box.Text.Length == 0 ? Visibility.Visible : Visibility.Collapsed;
            if (!filling) box.Tag = row.Set(box.Text) ? null : "error";
        };
        var both = new Grid();
        both.Children.Add(box);
        both.Children.Add(hint);
        return (Labelled(row.Label, both), () =>
        {
            // what is being typed stays, and so does what could not be understood
            if (box.IsKeyboardFocused || box.Tag as string == "error" || box.Text == row.Value()) return;
            filling = true;
            box.Text = row.Value();
            filling = false;
        });
    }

    /// <summary>Everything as the model has it now. Controls stay what they are: focus and open lists are not lost.</summary>
    private void Refresh()
    {
        foreach (var (row, element, refresh) in _controls)
        {
            element.Visibility = row?.Shown?.Invoke() == false ? Visibility.Collapsed : Visibility.Visible;
            refresh();
        }
        if (!_range.IsKeyboardFocused && !HasBadRange && _model.Job.Pages is var set && (set is null ? "" : PageRanges.Show(set)) is var text && !SamePages(set)) _range.Text = text; // chosen in the printer's dialog
        var notes = _model.Notes;
        if (!notes.SequenceEqual(_shownNotes, ReferenceEqualityComparer.Instance)) ShowNotes(notes);
        _shownNotes = notes;
        _summary.Text = _model.Summary;
        _preview?.Refresh();
        RefreshPager();
        _print.IsEnabled = _model.Pages.Count > 0 && !IsBusy && _known is not { Count: 0 } && !HasBadRange;
        _pdf.IsEnabled = _model.Pages.Count > 0 && !IsBusy && !HasBadRange;
        InvalidateMeasure();
    }

    /// <summary>The two that matter most; more would push the controls out of sight, so they wait behind a line.</summary>
    private void ShowNotes(IReadOnlyList<PrintNote> notes)
    {
        _notes.Children.Clear();
        var shown = _allNotes || notes.Count <= 3 ? notes.Count : 2;
        for (var i = 0; i < shown; i++) _notes.Children.Add(new NoteCard(notes[i]) { Margin = new Thickness(0, 0, 0, 8) });
        if (shown < notes.Count)
            _notes.Children.Add(new TextButton(_model.Labels.Count("notes.more", notes.Count - shown), TextButton.Look.Link, () =>
            {
                _allNotes = true;
                ShowNotes(_shownNotes);
            }) { HorizontalAlignment = HorizontalAlignment.Left, Margin = new Thickness(-8, -4, 0, 4), Left = true });
        if (notes.Count > 0) ((FrameworkElement)_notes.Children[^1]).Margin = ((FrameworkElement)_notes.Children[^1]).Margin with { Bottom = 14 };
    }

    private bool _allNotes;

    private void RefreshPager()
    {
        if (_preview is null) return;
        _previous.IsEnabled = _preview.Page > 0;
        _next.IsEnabled = _preview.Page + 1 < _model.Pages.Count;
        InvalidateVisual();
    }

    private void Turn(int by)
    {
        if (_preview is not null) _preview.Page += by;
    }

    private bool SamePages(IReadOnlyList<int>? pages) => (_range.Text.Trim().Length == 0 ? null : PageRanges.Parse(_range.Text, Math.Max(1, _model.Pages.Count))) is var typed && (typed is null ? pages is null : pages is not null && typed.SequenceEqual(pages));

    private bool HasBadRange => _range.Tag as string == "error";

    private void TakeRange()
    {
        _rangeHint.Visibility = _range.Text.Length == 0 ? Visibility.Visible : Visibility.Collapsed;
        var pages = _range.Text.Trim().Length == 0 ? null : PageRanges.Parse(_range.Text, Math.Max(1, _model.Pages.Count));
        _range.Tag = pages is null && _range.Text.Trim().Length > 0 ? "error" : null;
        _model.Job = _model.Job with { Pages = pages };
        Refresh();
    }

    private IReadOnlyList<PrintChoice> PrinterChoices() => _known is null ? [] : [.. _known.Select(p => new PrintChoice(p.Id, p.Name))];

    private async Task LoadPrinters()
    {
        _known = await _printers.ListAsync();
        Refresh();
    }

    private void MoreSettings()
    {
        if (_printers.MoreSettings(_model.Job, _model.Pages.Count) is not { } job) return;
        _model.Job = _model.HasPageRange ? job : job with { Pages = null };
    }

    // ───────────── printing and saving ─────────────

    public Task PrintAsync()
    {
        _model.Keep();
        return Run(_model.Chosen, "sending", "failed", (pages, progress, ct) => _printers.PrintAsync(pages, _model.Job, progress, ct), () =>
        {
            _status.Text = _model.Labels["sent"];
            Printed?.Invoke();
        });
    }

    public Task SavePdfAsync(string path)
    {
        _model.Keep();
        return Run(_model.PdfPages, "saving", "failed.pdf", (pages, progress, ct) => PdfWriter.WriteAsync(pages, path, _model.Information, progress, ct), () => _status.Text = "");
    }

    private async Task Run(IReadOnlyList<PrintPage> pages, string doing, string failed, Func<IReadOnlyList<PrintPage>, IProgress<int>, CancellationToken, Task> work, Action done)
    {
        if (IsBusy || _model.Pages.Count == 0) return;
        var total = pages.Count;
        var last = 0L;
        var progress = new Progress<int>(n =>
        {
            // often enough to see, not so often that the window works for it
            if (_running is null || Environment.TickCount64 - last < 60 && n < total) return;
            last = Environment.TickCount64;
            _progress = (double)n / total;
            _status.Text = _model.Labels.Format(doing, n, total);
            InvalidateVisual();
        });
        _running = new CancellationTokenSource();
        Busy(true);
        try
        {
            await work(pages, progress, _running.Token);
            Busy(false);
            done();
        }
        catch (OperationCanceledException)
        {
            Busy(false);
            _status.Text = "";
        }
        catch (Exception ex)
        {
            Busy(false);
            _status.Text = _model.Labels.Format(failed, ex.Message);
            throw;
        }

        void Busy(bool on)
        {
            if (!on)
            {
                _running?.Dispose();
                _running = null;
                _progress = -1;
            }
            _cancel.Visibility = on ? Visibility.Visible : Visibility.Collapsed;
            _print.Visibility = _pdf.Visibility = on ? Visibility.Collapsed : Visibility.Visible;
            _body.IsEnabled = !on;
            Refresh();
        }
    }

    /// <summary>Stops printing or saving.</summary>
    public void Cancel() => _running?.Cancel();

    // ───────────── layout ─────────────

    private IEnumerable<FrameworkElement> Children()
    {
        yield return _title;
        yield return _close;
        if (_preview is not null)
        {
            yield return _preview;
            yield return _previous;
            yield return _next;
        }
        yield return _summary;
        yield return _scroll;
        yield return _status;
        yield return _print;
        yield return _pdf;
        yield return _cancel;
    }

    private FrameworkElement[]? _all;

    private FrameworkElement[] All => _all ??= [.. Children()];

    protected override int VisualChildrenCount => _scroll is null ? 0 : All.Length;

    protected override Visual GetVisualChild(int index) => All[index];

    private double PreviewHeight(double height) => _preview is null ? 0 : Math.Clamp(height * 0.38, 150, 380);

    protected override Size MeasureOverride(Size availableSize)
    {
        double inner = PanelWidth - 2 * Edge, height = double.IsInfinity(availableSize.Height) ? 900 : availableSize.Height;
        _title.Measure(new Size(inner - 40, 40));
        _summary.Measure(new Size(inner, 80));
        _status.Measure(new Size(inner, 20));
        foreach (var b in new FrameworkElement[] { _close, _previous, _next }) b.Measure(new Size(40, 40));
        foreach (var b in new FrameworkElement[] { _print, _pdf, _cancel }) b.Measure(new Size(inner, 34));
        _preview?.Measure(new Size(inner, PreviewHeight(height)));
        _scroll.Measure(new Size(PanelWidth - Edge, Math.Max(60, height)));
        return new Size(PanelWidth, height);
    }

    private double _summaryTop, _footerTop, _pagerTop;

    protected override Size ArrangeOverride(Size finalSize)
    {
        double inner = PanelWidth - 2 * Edge, y = 14;
        _title.Arrange(new Rect(Edge, y + 5, inner - 40, _title.DesiredSize.Height));
        _close.Arrange(new Rect(finalSize.Width - Edge - 26, y, 30, 30));
        y += 38;
        if (_preview is not null)
        {
            var h = PreviewHeight(finalSize.Height);
            _preview.Arrange(new Rect(Edge, y, inner, h));
            _pagerTop = y + h + 2;
            _previous.Arrange(new Rect(PanelWidth / 2 - 62, _pagerTop, 28, 28));
            _next.Arrange(new Rect(PanelWidth / 2 + 34, _pagerTop, 28, 28));
            y = _pagerTop + 34;
        }
        _summaryTop = y;
        _summary.Arrange(new Rect(Edge, y, inner, _summary.DesiredSize.Height));
        y += _summary.DesiredSize.Height + 14;
        var status = _status.Text.Length > 0 ? 20 : 0;
        _footerTop = finalSize.Height - 34 - 28 - status;
        _scroll.Arrange(new Rect(Edge, y, PanelWidth - Edge, Math.Max(0, _footerTop - y)));
        _status.Arrange(new Rect(Edge, _footerTop + 10, inner, status));
        var top = _footerTop + 14 + status;
        double pdf = _pdf.DesiredSize.Width;
        _print.Arrange(new Rect(Edge, top, Math.Max(80, inner - pdf - 8), 34));
        _pdf.Arrange(new Rect(PanelWidth - Edge - pdf, top, pdf, 34));
        _cancel.Arrange(new Rect(PanelWidth - Edge - _cancel.DesiredSize.Width, top, _cancel.DesiredSize.Width, 34));
        return finalSize;
    }

    protected override void OnRender(DrawingContext dc)
    {
        var (skin, scale) = (Skin.Of(this), TextScale.Of(this));
        dc.DrawRectangle(skin.Strip, null, new Rect(RenderSize));
        dc.DrawRectangle(skin.Border, null, new Rect(0, 0, 1, ActualHeight));
        if (_preview is not null && _model.Pages.Count > 0)
        {
            var t = Txt.Make(_model.Labels.Format("page.of", _preview.Page + 1, _model.Pages.Count), Txt.Label, skin.Dim, scale);
            Txt.Line(dc, t, (PanelWidth - t.Width) / 2, _pagerTop + 14, scale);
        }
        dc.DrawRectangle(skin.Separator, null, new Rect(Edge, _footerTop, PanelWidth - 2 * Edge, 1));
        if (_progress < 0) return;
        var bar = new Rect(Edge, _footerTop - 1, PanelWidth - 2 * Edge, 3);
        dc.DrawRoundedRectangle(skin.Hover, null, bar, 1.5, 1.5);
        dc.DrawRoundedRectangle(skin.AccentLine, null, bar with { Width = Math.Max(3, bar.Width * _progress) }, 1.5, 1.5);
    }

    protected override void OnKeyDown(KeyEventArgs e)
    {
        base.OnKeyDown(e);
        if (e.Handled) return;
        if (e.Key == Key.Escape)
        {
            Leave();
            e.Handled = true;
        }
        else if (e.Key == Key.Enter && Keyboard.Modifiers == ModifierKeys.None && _print.IsEnabled && !IsBusy && e.OriginalSource is TextBox)
        {
            _print.Focus(); // the field takes its value first; Enter once more prints
            e.Handled = true;
        }
    }

    /// <summary>Esc: stops what is running, else goes back to the document.</summary>
    internal void Leave()
    {
        if (IsBusy) Cancel();
        else Closed?.Invoke();
    }

    public void TakeFocus() => _print.Focus();

    public void Dispose()
    {
        _model.Changed -= Refresh;
        _running?.Cancel();
        _painter.Dispose();
        _menus.Popups.CloseAll();
    }

    /// <summary>The controls when there are more of them than room; a soft edge tells that there is more.</summary>
    private sealed class PanelScroll : FrameworkElement
    {
        private readonly FrameworkElement _child;
        private readonly SlimScroll _bar = new();

        public PanelScroll(FrameworkElement child)
        {
            _child = child;
            ClipToBounds = true;
            AddVisualChild(child);
            AddVisualChild(_bar);
            _bar.Scrolled += InvalidateArrange;
            AddHandler(Keyboard.GotKeyboardFocusEvent, new KeyboardFocusChangedEventHandler((_, e) =>
            {
                if (e.NewFocus is not FrameworkElement el || el.IsMouseOver || !_child.IsAncestorOf(el)) return;
                var box = el.TransformToAncestor(_child).TransformBounds(new Rect(el.RenderSize));
                _bar.Reveal(box.Top - 24, box.Bottom + 8);
            }), true);
        }

        protected override int VisualChildrenCount => 2;
        protected override Visual GetVisualChild(int index) => index == 0 ? _child : _bar;

        protected override Size MeasureOverride(Size availableSize)
        {
            _child.Measure(new Size(availableSize.Width - Edge, double.PositiveInfinity));
            _bar.Measure(new Size(14, availableSize.Height));
            return new Size(availableSize.Width, Math.Min(availableSize.Height, _child.DesiredSize.Height));
        }

        protected override Size ArrangeOverride(Size finalSize)
        {
            _bar.Set(_child.DesiredSize.Height + 8, finalSize.Height);
            _child.Arrange(new Rect(0, -_bar.Offset, _child.DesiredSize.Width, _child.DesiredSize.Height));
            _bar.Arrange(new Rect(finalSize.Width - 14, 0, 14, finalSize.Height));
            return finalSize;
        }

        protected override HitTestResult HitTestCore(PointHitTestParameters hitTestParameters) => new PointHitTestResult(this, hitTestParameters.HitPoint);

        protected override void OnMouseWheel(MouseWheelEventArgs e)
        {
            if (e.Handled) return;
            e.Handled = true;
            _bar.ScrollTo(_bar.Offset - e.Delta * 0.6);
        }
    }
}
