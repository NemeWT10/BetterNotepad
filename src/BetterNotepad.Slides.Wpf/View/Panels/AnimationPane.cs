using System.Globalization;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Timing;

namespace BetterNotepad.Slides.Wpf.View.Panels;

/// <summary>
/// The animations of the slide in the order they play: the number of the click, how it starts, the object, and a bar for when and how
/// long. A click selects the object too; "play from here" shows the rest on the canvas.
/// </summary>
internal sealed class AnimationPane : SidePart
{
    private readonly SlidesView _view;
    private readonly StackPanel _rows = new() { Margin = new Thickness(8, 0, 8, 10) };
    private readonly Button _play;
    private readonly DockPanel _tools = new() { Margin = new Thickness(14, 0, 10, 8), LastChildFill = false };
    private readonly List<(ToolButton Button, string Command)> _changes = [];
    private readonly List<EffectRow> _items = [];
    private Slide? _slide;
    private bool _built;

    public AnimationPane(SlidesView view)
    {
        _view = view;
        RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        RowDefinitions.Add(new RowDefinition());
        _play = Look.Button(view.Labels["anim.play"], () => view.Play(false, true, Math.Max(0, view.ChosenEffect)));
        _play.HorizontalAlignment = HorizontalAlignment.Left;
        _tools.Children.Add(_play);
        foreach (var (icon, text, command) in new[] { ("eraser", "anim.remove", "slides.anim.remove"), ("order.later", "anim.later", "slides.anim.later"), ("order.earlier", "anim.earlier", "slides.anim.earlier") })
        {
            var b = Look.Tool(icon, view.Labels[text], () => view.RunCommand(command), 28);
            DockPanel.SetDock(b, Dock.Right);
            _tools.Children.Add(b);
            _changes.Add((b, command));
        }
        Children.Add(_tools);
        var scroll = new ScrollViewer { Content = _rows, VerticalScrollBarVisibility = ScrollBarVisibility.Auto, Focusable = false };
        SetRow(scroll, 1);
        Children.Add(scroll);
    }

    public override string Title => _view.Labels["anim.title"];

    public override bool ScrollsItself => true;

    internal IReadOnlyList<string> Names => [.. _items.Select(static i => AutomationProperties.GetName(i))];

    public override void Refresh()
    {
        if (!_built || !ReferenceEquals(_slide, _view.FrontSlide))
        {
            (_built, _slide) = (true, _view.FrontSlide);
            Rebuild();
        }
        _play.IsEnabled = _view.CanPlay && _items.Count > 0;
        _play.Content = _view.Labels[_view.ChosenEffect > 0 ? "anim.playFrom" : "anim.play"];
        foreach (var (b, command) in _changes) b.IsEnabled = _view.Commands.State(command).Enabled;
        foreach (var i in _items) i.IsChosen = i.Index == _view.ChosenEffect;
    }

    private void Rebuild()
    {
        _rows.Children.Clear();
        _items.Clear();
        var timing = _slide?.Timing ?? SlideTiming.None;
        if (!timing.IsReadable) Note("anim.unreadable");
        else if (timing.Effects.IsEmpty) Note("anim.none");
        var clicks = SlidesView.ClicksOf(timing);
        // the scale of the bars: the longest step fills them
        var longest = Math.Max(1, timing.Steps.SelectMany(static s => s.Effects).Select(static e => e.At + Length(e.Effect)).DefaultIfEmpty(1).Max());
        var n = 0;
        foreach (var step in timing.Steps)
            foreach (var (e, at) in step.Effects)
            {
                var row = new EffectRow(_view, e, n, n == 0 || clicks[n] != clicks[n - 1] ? clicks[n] : null, at / longest, Length(e) / longest, NameOf(e));
                _items.Add(row);
                _rows.Children.Add(row);
                n++;
            }

        void Note(string text)
        {
            var t = Look.Text(_view.Labels[text], Txt.Label, "Brush.TextDim");
            t.TextWrapping = TextWrapping.Wrap;
            t.Margin = new Thickness(6, 4, 6, 6);
            _rows.Children.Add(t);
        }
    }

    private static double Length(AnimationEffect e) => double.IsFinite(e.Length) ? e.Length : e.Duration;

    /// <summary>The words in the object (a slide often has a dozen "Rectangle: Rounded Corners"), else its name; for one paragraph its text.</summary>
    private string NameOf(AnimationEffect e)
    {
        if (_slide?.Find(e.Target.Shape) is not { } s) return _view.Labels["anim.gone"];
        if (e.Target.IsText && s is AutoShape { Text: { } text } && e.Target.FirstParagraph < text.Paragraphs.Length && text.Paragraphs[e.Target.FirstParagraph].Text.Trim() is { Length: > 0 } words) return words;
        return s is AutoShape { Text: { IsEmpty: false } own } && own.Paragraphs.Select(static p => p.Text.Trim()).FirstOrDefault(static t => t.Length > 0) is { } first ? first : s.Name;
    }

    /// <summary>One effect: number, colored star by its kind, name, bar.</summary>
    private sealed class EffectRow : FrameworkElement
    {
        private const double RowHeight = 40;

        private readonly SlidesView _view;
        private readonly AnimationEffect _effect;
        private readonly int? _click;
        private readonly double _from, _length;
        private readonly string _name, _what;
        private bool _chosen;

        public EffectRow(SlidesView view, AnimationEffect effect, int index, int? click, double from, double length, string name)
        {
            (_view, _effect, Index, _click, _from, _length, _name) = (view, effect, index, click, from, length, name);
            _what = view.NameOf(effect);
            Height = RowHeight;
            Cursor = Cursors.Hand;
            AutomationProperties.SetName(this, $"{_what}: {name}");
            var start = view.Labels[effect.Start switch { EffectStart.WithPrevious => "anim.with", EffectStart.AfterPrevious => "anim.after", _ => "anim.click" }];
            ToolTip = $"{_what} — {name}\n{start}, {(effect.Duration / 1000).ToString("0.##", view.Labels.Culture)} s" + (effect.Delay > 0 ? "\n" + view.Labels.Format("anim.delay", (effect.Delay / 1000).ToString("0.##", view.Labels.Culture)) : "");
            MouseEnter += (_, _) => InvalidateVisual();
            MouseLeave += (_, _) => InvalidateVisual();
        }

        public int Index { get; }

        public bool IsChosen
        {
            set
            {
                if (_chosen == value) return;
                _chosen = value;
                InvalidateVisual();
                if (value) BringIntoView();
            }
        }

        protected override void OnMouseLeftButtonDown(MouseButtonEventArgs e)
        {
            e.Handled = true;
            _view.ChooseEffect(Index);
            if (e.ClickCount == 2) _view.Play(false, true, Index, 1);
        }

        /// <summary>The colors PowerPoint's users know: coming green, staying yellow, going red, moving blue.</summary>
        private static Brush InkOf(EffectClass kind, Skin skin) => kind switch { EffectClass.Entrance => skin.Success, EffectClass.Exit => skin.Danger, EffectClass.Emphasis => skin.Warning, _ => skin.Info };

        protected override void OnRender(DrawingContext dc)
        {
            var (skin, scale) = (Skin.Of(this), TextScale.Of(this));
            var box = new Rect(0, 1, ActualWidth, RowHeight - 2);
            dc.DrawRoundedRectangle(_chosen ? skin.AccentSoft : IsMouseOver ? skin.Hover : Brushes.Transparent, null, box, 7, 7);
            var ink = InkOf(_effect.Class, skin);
            if (_click is { } c) Txt.Line(dc, Txt.Make(c.ToString(CultureInfo.InvariantCulture), 11.5, skin.Text, scale, semi: true), 8, 13, scale);
            dc.DrawEllipse(ink, null, new Point(32, 13), 4.5, 4.5);
            var room = Math.Max(20, ActualWidth - 52);
            var name = Txt.Make(_name, Txt.Label, skin.Text, scale, maxWidth: room * 0.62);
            Txt.Line(dc, name, 44, 13, scale);
            var left = 44 + name.Width + 8;
            if (ActualWidth - 8 - left > 24)
            {
                var what = Txt.Make(_what, Txt.Small, skin.Dim, scale, maxWidth: ActualWidth - 8 - left);
                Txt.Line(dc, what, ActualWidth - 8 - what.Width, 13, scale);
            }
            var wide = ActualWidth - 52;
            dc.DrawRoundedRectangle(skin.Separator, null, new Rect(44, 27, Math.Max(1, wide), 4), 2, 2);
            var x = 44 + wide * _from;
            dc.DrawRoundedRectangle(ink, null, new Rect(Math.Min(x, 44 + wide - 4), 27, Math.Max(4, wide * _length), 4), 2, 2);
        }
    }
}
