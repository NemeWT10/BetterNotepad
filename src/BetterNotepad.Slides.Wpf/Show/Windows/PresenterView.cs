using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;
using System.Windows.Threading;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Wpf.Show.Windows;

/// <summary>
/// The speaker's window: the slide as the audience sees it, what comes next, the notes, the time. Everything can be done from here; the
/// parts can be made larger and smaller, and stay so.
/// </summary>
internal sealed class PresenterView : Grid
{
    private const double SmallestNotes = 12, LargestNotes = 56;

    private readonly SlideShow _show;
    private readonly PresenterMemory _memory;
    private readonly NextView _next = new();
    private readonly TextBlock _time = new() { FontFamily = Txt.Ui, FontSize = 27, FontWeight = FontWeights.SemiBold }, _clock = new() { FontFamily = Txt.Ui, FontSize = 17 }, _counter = new() { FontFamily = Txt.Ui, FontSize = 14, TextAlignment = TextAlignment.Center, MinWidth = 128 };
    private readonly TextBlock _nextTitle, _notice, _steps, _notes = new() { FontFamily = Txt.Ui, TextWrapping = TextWrapping.Wrap };
    private readonly Border _noticeBox;
    private readonly ScrollViewer _scroll;
    private readonly ShowButton _pause, _black, _zoom, _back;
    private readonly Dictionary<ShowTool, ShowButton> _tools = [];
    private readonly ProgressLine _progress = new();
    private readonly DispatcherTimer _tick = new(DispatcherPriority.Background);
    private readonly ColumnDefinition _slideColumn, _sideColumn;
    private readonly RowDefinition _nextRow, _notesRow;
    private Slide? _noted;
    private bool _awaits;

    public PresenterView(SlideShow show, bool practice)
    {
        _show = show;
        _memory = show.Options.Presenter;
        var l = show.Labels;
        Skin.Follow(this);
        SetResourceReference(BackgroundProperty, "Brush.Bg");
        SetResourceReference(TextElement.ForegroundProperty, "Brush.Text");
        UseLayoutRounding = true;
        Focusable = true;
        FocusVisualStyle = null;
        TextOptions.SetTextFormattingMode(this, TextFormattingMode.Display);
        Overlay = new ShowOverlay(show);
        Board = new Board { HasCurtain = false, Rounding = 3, EndText = l["nextend"] };
        Input = new BoardInput(Board, show, at => Overlay.OpenMain(Board.TranslatePoint(at, this)));

        // ───── the line at the top
        _pause = Round("show.pause", l["timer.pause"], null, ToggleTime, 30);
        var reset = Round("show.reset", l["timer.reset"], null, () =>
        {
            show.Session?.Timer.Reset();
            Tick();
        }, 30);
        _time.SetResourceReference(TextBlock.ForegroundProperty, "Brush.Text");
        _time.ToolTip = l["timer"];
        _clock.SetResourceReference(TextBlock.ForegroundProperty, "Brush.TextDim");
        _clock.ToolTip = l["clock"];
        _clock.VerticalAlignment = _time.VerticalAlignment = _counter.VerticalAlignment = VerticalAlignment.Center;
        var left = Row(_time, Space(12), _pause, Space(6), reset);
        var right = Row(_clock, Space(18));
        if (!practice && show.HasTwoScreens) right.Children.Add(Pair("show.swap", l["swap"], "X", show.Swap));
        right.Children.Add(Pair("close", l["close"], "Esc", show.End));
        right.HorizontalAlignment = HorizontalAlignment.Right;
        var top = new Grid { Margin = new Thickness(22, 10, 18, 8), Children = { left, right } };

        // ───── the slides and the notes
        _notice = Look.Text("", 12.5, "Brush.Text", semi: true);
        _noticeBox = new Border { CornerRadius = new CornerRadius(12), Padding = new Thickness(12, 4, 12, 5), HorizontalAlignment = HorizontalAlignment.Center, VerticalAlignment = VerticalAlignment.Top, Margin = new Thickness(0, 12, 0, 0), Child = _notice, IsHitTestVisible = false, Visibility = Visibility.Collapsed, BorderThickness = new Thickness(1) };
        _noticeBox.SetResourceReference(Border.BackgroundProperty, "Brush.Surface");
        _noticeBox.SetResourceReference(Border.BorderBrushProperty, "Brush.BorderStrong");
        _steps = Look.Text("", 12, "Brush.TextDim");
        _nextTitle = Look.Text(l["nextslide"], 12.5, "Brush.TextDim", semi: true);
        _nextTitle.Margin = new Thickness(0, 0, 0, 6);
        var notesHead = new DockPanel { Margin = new Thickness(0, 0, 0, 4) };
        var sizes = Row(Round("font.shrink", l["notes.smaller"], null, () => SizeNotes(-1), 28), Space(5), Round("font.grow", l["notes.larger"], null, () => SizeNotes(1), 28));
        DockPanel.SetDock(sizes, Dock.Right);
        notesHead.Children.Add(sizes);
        notesHead.Children.Add(Look.Text(l["notes"], 12.5, "Brush.TextDim", semi: true));
        _notes.SetResourceReference(TextBlock.ForegroundProperty, "Brush.Text");
        _notes.FontSize = Math.Clamp(_memory.NotesSize, SmallestNotes, LargestNotes);
        _scroll = new ScrollViewer { Content = _notes, VerticalScrollBarVisibility = ScrollBarVisibility.Auto, Focusable = false, Padding = new Thickness(0, 0, 8, 0) };

        var side = new Grid { Margin = new Thickness(8, 0, 20, 0) };
        _nextRow = new RowDefinition { Height = new GridLength(Share(_memory.NextShare), GridUnitType.Star), MinHeight = 90 };
        _notesRow = new RowDefinition { Height = new GridLength(1 - Share(_memory.NextShare), GridUnitType.Star), MinHeight = 90 };
        foreach (var r in new[] { new RowDefinition { Height = GridLength.Auto }, _nextRow, new RowDefinition { Height = new GridLength(14) }, new RowDefinition { Height = GridLength.Auto }, _notesRow }) side.RowDefinitions.Add(r);
        Put(side, _nextTitle, 0);
        Put(side, _next, 1);
        Put(side, Splitter(false), 2);
        Put(side, notesHead, 3);
        Put(side, _scroll, 4);

        var slide = new Grid { Margin = new Thickness(20, 0, 8, 0), Children = { Board, _noticeBox } };
        var middle = new Grid();
        _slideColumn = new ColumnDefinition { Width = new GridLength(Share(_memory.SlideShare), GridUnitType.Star), MinWidth = 220 };
        _sideColumn = new ColumnDefinition { Width = new GridLength(1 - Share(_memory.SlideShare), GridUnitType.Star), MinWidth = 180 };
        middle.ColumnDefinitions.Add(_slideColumn);
        middle.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(8) });
        middle.ColumnDefinitions.Add(_sideColumn);
        middle.Children.Add(slide);
        var across = Splitter(true);
        SetColumn(across, 1);
        middle.Children.Add(across);
        SetColumn(side, 2);
        middle.Children.Add(side);

        // ───── the line at the bottom
        var tools = Row();
        foreach (var (tool, icon, text, keys) in new[] { (ShowTool.Arrow, "select", "arrow", "Ctrl+A"), (ShowTool.Laser, "show.laser", "laser", "Ctrl+L"), (ShowTool.Pen, "show.pen", "pen", "Ctrl+P"), (ShowTool.Highlighter, "show.marker", "marker", "Ctrl+I"), (ShowTool.Eraser, "eraser", "eraser", "Ctrl+E") })
        {
            var b = _tools[tool] = Round(icon, l[text], keys, () =>
            {
                if (show.Session is not { } s) return;
                // the tool that is on already: its colors
                if (s.Tool == tool && tool is ShowTool.Pen or ShowTool.Highlighter) Overlay.OpenTools(_tools[tool].TranslatePoint(new Point(0, -6), this));
                else s.Tool = tool;
            });
            tools.Children.Add(b);
            tools.Children.Add(Space(7));
        }
        tools.Children.Add(Space(14));
        tools.Children.Add(Round("view.sorter", l["grid"], "G", Overlay.OpenSlides));
        tools.Children.Add(Space(7));
        tools.Children.Add(_zoom = Round("zoom", l["zoom"], "+", show.ToggleZoom));
        tools.Children.Add(Space(7));
        tools.Children.Add(_black = Round("option.black", l["black"], "B", () => show.Session?.Draw(ShowCurtain.Black)));
        tools.Children.Add(Space(7));
        ShowButton more = null!;
        tools.Children.Add(more = Round("more", l["more"], null, () => Overlay.OpenMain(more.TranslatePoint(new Point(0, -6), this))));
        tools.HorizontalAlignment = HorizontalAlignment.Left;
        _back = Round("show.previous", l["previous"], "P", () => show.Session?.Backward(), 44);
        var counting = new StackPanel { VerticalAlignment = VerticalAlignment.Center, MinWidth = 140, Children = { _counter, _steps } };
        _steps.HorizontalAlignment = HorizontalAlignment.Center;
        _counter.SetResourceReference(TextBlock.ForegroundProperty, "Brush.Text");
        var walk = Row(_back, counting, Round("show.next", l["next"], "N", () => show.Session?.Forward(), 44));
        walk.HorizontalAlignment = HorizontalAlignment.Right;
        var bottom = new Grid { Margin = new Thickness(20, 10, 20, 12), Children = { tools, walk } };

        RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        RowDefinitions.Add(new RowDefinition());
        RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        Put(this, top, 0);
        Put(this, middle, 1);
        Put(this, bottom, 2);
        Put(this, _progress, 3);
        SetRowSpan(Note, 4);
        Children.Add(Note);
        SetRowSpan(Overlay, 4);
        Children.Add(Overlay);

        IsPractice = practice;
        _tick.Tick += (_, _) => Tick();
        Loaded += (_, _) =>
        {
            Focus();
            Tick();
        };
        Unloaded += (_, _) => Release();
        Tick(start: false);

        static double Share(double v) => double.IsFinite(v) ? Math.Clamp(v, 0.15, 0.85) : 0.5;

        static void Put(Grid g, UIElement e, int row)
        {
            SetRow(e, row);
            g.Children.Add(e);
        }

        static StackPanel Row(params UIElement[] list)
        {
            var p = new StackPanel { Orientation = Orientation.Horizontal };
            foreach (var e in list) p.Children.Add(e);
            return p;
        }

        static FrameworkElement Space(double w) => new() { Width = w };

        static ShowButton Round(string icon, string label, string? keys, Action run, double size = 38) => new(icon, label, keys, run, size: size);

        static FrameworkElement Pair(string icon, string label, string keys, Action run)
        {
            var text = new StackPanel { Orientation = Orientation.Horizontal, Children = { new Office.Wpf.Icons.IconView { Icon = icon, Width = 17, Height = 17, Margin = new Thickness(0, 0, 7, 0) }, Look.Text(label, 12.5) } };
            var b = Look.Row(text, run);
            b.ToolTip = Tips.Make(label, keys, null);
            b.Margin = new Thickness(4, 0, 0, 0);
            return b;
        }

        GridSplitter Splitter(bool across)
        {
            var s = new GridSplitter { Background = Brushes.Transparent, HorizontalAlignment = HorizontalAlignment.Stretch, VerticalAlignment = VerticalAlignment.Stretch, ResizeDirection = across ? GridResizeDirection.Columns : GridResizeDirection.Rows, ResizeBehavior = GridResizeBehavior.PreviousAndNext, Focusable = false, FocusVisualStyle = null };
            s.DragCompleted += (_, _) => Keep();
            return s;
        }
    }

    public Board Board { get; }

    public BoardInput Input { get; }

    public ShowOverlay Overlay { get; }

    public ShowNote Note { get; } = new();

    public bool IsPractice { get; }

    internal NextView Next => _next;

    internal string NotesText => new TextRange(_notes.ContentStart, _notes.ContentEnd).Text;

    internal string TimeText => _time.Text;

    internal string NoticeText => _noticeBox.Visibility == Visibility.Visible ? _notice.Text : "";

    internal bool Ticks => _tick.IsEnabled;

    private void Keep()
    {
        double a = _slideColumn.ActualWidth, b = _sideColumn.ActualWidth, c = _nextRow.ActualHeight, d = _notesRow.ActualHeight;
        if (a + b > 0) _memory.SlideShare = a / (a + b);
        if (c + d > 0) _memory.NextShare = c / (c + d);
        _memory.Tell();
    }

    // ───────────── time ─────────────

    private void ToggleTime()
    {
        _show.Session?.Timer.Toggle();
        Tick();
    }

    private void Tick() => Tick(start: true);

    private void Tick(bool start)
    {
        _tick.Stop();
        if (_show.Session is not { } s) return;
        var t = s.Timer.Elapsed;
        _time.Text = $"{(int)t.TotalHours}:{t.Minutes:00}:{t.Seconds:00}";
        _time.Opacity = s.Timer.IsRunning ? 1 : 0.5;
        _pause.Icon = s.Timer.IsRunning ? "show.pause" : "show.go";
        _pause.Rename(_show.Labels[s.Timer.IsRunning ? "timer.pause" : "timer.go"]);
        _clock.Text = DateTime.Now.ToString("t", _show.Labels.Culture);
        if (!start || !IsVisible) return;
        // the next change of a digit, so that it wakes up once a second and not more
        _tick.Interval = TimeSpan.FromMilliseconds(s.Timer.IsRunning ? Math.Max(20, 1000 - t.Milliseconds + 3) : 5000);
        _tick.Start();
    }

    /// <summary>Nothing of it wakes up any more.</summary>
    public void Release()
    {
        _tick.Stop();
        Note.Clear();
        Overlay.Close();
    }

    // ───────────── content ─────────────

    /// <summary>Another slide, step or tool.</summary>
    public void Refresh()
    {
        if (_show.Session is not { } s) return;
        var l = _show.Labels;
        var slides = s.Presentation.Slides.Length;
        _counter.Text = l.Format("counter", s.Run.Index + 1, slides);
        _steps.Text = s.Run.Run.Steps > 0 && !s.Run.IsOver ? l.Format("steps", s.Run.Run.Done, s.Run.Run.Steps) : "";
        _steps.Visibility = _steps.Text.Length > 0 ? Visibility.Visible : Visibility.Collapsed;
        _progress.Set(slides > 1 ? (double)s.Run.Index / (slides - 1) : 1);
        foreach (var (tool, b) in _tools)
        {
            b.IsOn = s.Tool == tool;
            b.Dot = tool == ShowTool.Pen ? s.PenColor : tool == ShowTool.Highlighter ? s.MarkerColor : null;
        }
        _black.IsOn = s.Curtain == ShowCurtain.Black;
        _zoom.IsOn = s.Zoom.Scale > 1;
        var notice = s.Curtain == ShowCurtain.Black ? l["audience.black"] : s.Curtain == ShowCurtain.White ? l["audience.white"] : _show.LostScreen ? l["screen.lost"] : s.IsPaused ? l["paused"] : IsPractice ? l["audience.none"] : "";
        _notice.Text = notice;
        _noticeBox.Visibility = notice.Length > 0 ? Visibility.Visible : Visibility.Collapsed;
        if (_noted != s.Run.Slide) ShowNotes(s.Run.Slide);
        // the picture of what comes next may take a moment: the slide itself goes first
        Dispatcher.BeginInvoke(DispatcherPriority.Background, ShowNext);
    }

    /// <summary>The slide that was not ready before is there.</summary>
    public void NextIsReady()
    {
        if (_awaits) ShowNext();
    }

    internal void ShowNext()
    {
        if (_show.Session is not { } s) return;
        _awaits = !_next.Show(s);
        _nextTitle.Text = _show.Labels[_next.IsEnd ? "nextend" : _next.IsStep ? "nextstep" : "nextslide"];
    }

    private void SizeNotes(int by)
    {
        _notes.FontSize = _memory.NotesSize = Math.Clamp(Math.Round(_notes.FontSize * (by > 0 ? 1.15 : 1 / 1.15)), SmallestNotes, LargestNotes);
        _memory.Tell();
    }

    public void ScrollNotes(int lines) => _scroll.ScrollToVerticalOffset(_scroll.VerticalOffset + lines * _notes.FontSize * 1.4);

    /// <summary>The notes with bold, slanted and underlined words and with bullets; fonts and colors are those of the window, so they can be read in the dark.</summary>
    private void ShowNotes(Slide slide)
    {
        _noted = slide;
        _notes.Inlines.Clear();
        _scroll.ScrollToTop();
        if (slide.Notes?.Body?.Text is not { IsEmpty: false } text)
        {
            var none = new Run(_show.Labels["notes.none"]);
            none.SetResourceReference(TextElement.ForegroundProperty, "Brush.TextFaint");
            _notes.Inlines.Add(none);
            return;
        }
        for (var i = 0; i < text.Paragraphs.Length; i++)
        {
            var p = text.Paragraphs[i];
            if (i > 0) _notes.Inlines.Add(new LineBreak());
            var indent = new string('\u2003', p.Level);
            var bullet = p.Props.Values.Bullet switch { CharBullet or PictureBullet => "•\u2002", NumberBullet => (i + 1).ToString(CultureInfo.InvariantCulture) + ".\u2002", _ => "" };
            if (p.Length > 0 && indent.Length + bullet.Length > 0) _notes.Inlines.Add(new Run(indent + bullet));
            var at = 0;
            foreach (var span in p.Spans)
            {
                var words = p.Text[at..span.End];
                if (p.Objects.Length > 0) words = string.Concat(words.Select((c, k) => c == TextParagraph.Object ? (p.ObjectAt(at + k) as FieldObject)?.Shown ?? "" : c.ToString()));
                at = span.End;
                var run = new Run(words);
                var look = span.Props.Values;
                if (look.Bold == true) run.FontWeight = FontWeights.SemiBold;
                if (look.Italic == true) run.FontStyle = FontStyles.Italic;
                if (look.Underline is not (null or "none")) run.TextDecorations = TextDecorations.Underline;
                _notes.Inlines.Add(run);
            }
        }
    }

    /// <summary>How far the talk is, as a thin line at the lower edge.</summary>
    private sealed class ProgressLine : FrameworkElement
    {
        private double _share;

        public ProgressLine() => Height = 3;

        public void Set(double share)
        {
            if (_share == share) return;
            _share = share;
            InvalidateVisual();
        }

        protected override void OnRender(DrawingContext dc)
        {
            var skin = Skin.Of(this);
            dc.DrawRectangle(skin.Border, null, new Rect(RenderSize));
            dc.DrawRectangle(skin.AccentLine, null, new Rect(0, 0, ActualWidth * _share, ActualHeight));
        }
    }
}
