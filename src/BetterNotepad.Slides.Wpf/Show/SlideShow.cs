using System.Globalization;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Package;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.Show.Engine;
using BetterNotepad.Slides.Wpf.Show.Windows;

namespace BetterNotepad.Slides.Wpf.Show;

/// <summary>
/// A slide show: the audience's screen, the speaker's window beside it, keys, and what happens when screens come and go. The app makes
/// the windows (<see cref="IShowHost"/>); this fills them and closes them. One object is one show.
/// </summary>
public sealed class SlideShow
{
    private readonly IShowHost _host;
    private readonly Presentation _presentation;
    private readonly int _from;
    private Window? _audienceWindow, _presenterWindow;
    private AudienceView? _audience;
    private PresenterView? _presenter;
    private ShowPlan? _plan;
    private IDisposable? _awake;
    private string _number = "";
    private bool _practice, _wantsPresenter, _arranging, _started, _ended;
    private int _index, _link = -1;

    /// <param name="from">Place of the slide to begin with; 0 = the first one that is not hidden.</param>
    public SlideShow(IShowHost host, Presentation presentation, ISlideRenderer renderer, int from, ShowOptions options)
    {
        (_host, _presentation, Renderer, _from, Options) = (host, presentation, renderer, from, options);
        _index = from;
    }

    internal ISlideRenderer Renderer { get; }

    internal ShowOptions Options { get; }

    internal ShowLabels Labels => Options.Labels;

    internal OfficePackage Package => Options.Package;

    internal ShowSession? Session { get; private set; }

    internal AudienceView? Audience => _audience;

    internal PresenterView? Presenter => _presenter;

    internal ShowPlan? Plan => _plan;

    /// <summary>It is on the screen.</summary>
    public bool Runs => Session is { IsEnded: false } && !_ended;

    /// <summary>The slide shown now, or at the end the one shown last.</summary>
    public int Index => Session?.Run.Index ?? _index;

    /// <summary>The show is over and everything of it is gone. Comes once, also when a window was closed from outside.</summary>
    public event Action? Ended;

    // ───────────── start and end ─────────────

    /// <summary>Asks which screen the audience sees when that is not known, and begins.</summary>
    /// <param name="presenter">With or without presenter view whatever the settings say; true with a single screen = practice in an ordinary window.</param>
    /// <returns>False = the speaker gave up, or it is not possible here.</returns>
    public async Task<bool> StartAsync(bool? presenter = null)
    {
        if (_started || _presentation.Slides.IsEmpty) return false;
        _started = true;
        if (await _host.PlanAsync(presenter: presenter) is not { } plan || _ended) return false;
        _plan = plan;
        _practice = presenter == true && plan.Presenter is null;
        _wantsPresenter = plan.Presenter is not null;
        var (w, h) = _presentation.SlideSize;
        var screen = plan.Audience.Pixels;
        var sharpness = Math.Clamp(Math.Min(screen.Width / Math.Max(1, w / 12700.0), screen.Height / Math.Max(1, h / 12700.0)), 0.5, 8);
        Session = new ShowSession(_presentation, Renderer, Options, _from, sharpness);
        Session.Ended += End;
        Session.Changed += Refresh;
        Session.NextReady += OnNextReady;
        if (Session.Media is { } media) media.Failed += name => Say(Labels.Format("media.failed", name));
        _awake = _host.KeepAwake();
        _host.ScreensChanged += OnScreens;
        try
        {
            _arranging = true;
            if (_practice) OpenPresenter(null);
            else
            {
                if (plan.Presenter is { } own) OpenPresenter(own);
                OpenAudience(_presentation.Show.Mode == "browse" ? null : plan.Audience);
            }
        }
        finally
        {
            _arranging = false;
        }
        if (_audienceWindow is null && _presenterWindow is null)
        {
            End();
            return false;
        }
        Refresh();
        return true;
    }

    /// <summary>Ends the show: windows, films, timers, files, everything goes.</summary>
    public void End()
    {
        if (_ended) return;
        _ended = true;
        _index = Session?.Run.Index ?? _from;
        _host.ScreensChanged -= OnScreens;
        CloseAudience();
        ClosePresenter();
        if (Session is { } s)
        {
            s.Changed -= Refresh;
            s.NextReady -= OnNextReady;
            s.Ended -= End;
            s.Dispose();
        }
        Session = null;
        _awake?.Dispose();
        _awake = null;
        if (_plan is not null) Ended?.Invoke();
    }

    // ───────────── windows ─────────────

    internal IReadOnlyList<ShowScreen> Screens => _host.Screens;

    internal bool HasTwoScreens => Screens.Count > 1;

    internal bool HasTwoWindows => _audienceWindow is not null && _presenterWindow is not null;

    internal bool HasPresenter => _presenterWindow is not null;

    internal bool CanHavePresenter => HasTwoScreens && !_practice;

    /// <summary>The audience's screen was taken away during the show.</summary>
    internal bool LostScreen { get; private set; }

    private void OpenAudience(ShowScreen? screen)
    {
        var view = new AudienceView(this);
        if (Open(screen is null ? ShowWindowRole.Window : ShowWindowRole.Audience, view, screen, "title") is not { } w) return;
        (_audience, _audienceWindow) = (view, w);
        Session!.Join(view.Board);
        view.Refresh();
    }

    private void OpenPresenter(ShowScreen? screen)
    {
        var view = new PresenterView(this, _practice);
        if (Open(ShowWindowRole.Presenter, view, screen, _practice ? "title.practice" : "title.presenter") is not { } w) return;
        (_presenter, _presenterWindow) = (view, w);
        Session!.Join(view.Board);
        view.Refresh();
    }

    private Window? Open(ShowWindowRole role, FrameworkElement view, ShowScreen? screen, string title)
    {
        if (_host.Open(role, view, screen, Labels[title]) is not { } w) return null;
        w.PreviewKeyDown += OnKey;
        w.Closed += OnClosed;
        return w;
    }

    private void OnClosed(object? sender, EventArgs e)
    {
        // one window closed by the speaker (Alt+F4) ends the show
        if (_arranging || _ended) return;
        if (ReferenceEquals(sender, _audienceWindow)) _audienceWindow = null;
        else if (ReferenceEquals(sender, _presenterWindow)) _presenterWindow = null;
        End();
    }

    private void CloseWindow(ref Window? window)
    {
        if (window is not { } w) return;
        window = null;
        w.PreviewKeyDown -= OnKey;
        w.Closed -= OnClosed;
        w.Content = null;
        w.Close();
    }

    private void CloseAudience()
    {
        if (_audience is { } v)
        {
            Session?.Leave(v.Board);
            v.Release();
        }
        _audience = null;
        CloseWindow(ref _audienceWindow);
    }

    private void ClosePresenter()
    {
        if (_presenter is { } v)
        {
            Session?.Leave(v.Board);
            v.Release();
        }
        _presenter = null;
        CloseWindow(ref _presenterWindow);
    }

    /// <summary>The audience's and the speaker's screen change places; that is the choice from now on.</summary>
    internal void Swap()
    {
        if (_plan is not { Presenter: not null } plan || !HasTwoWindows) return;
        _plan = plan.Swapped;
        _host.Remember(_plan);
        Arrange();
        Refresh();
    }

    /// <summary>The audience looks at another screen from now on; the speaker's window makes room when it is there.</summary>
    internal void ShowOn(ShowScreen screen)
    {
        if (_plan is not { } plan || screen.Id == plan.Audience.Id) return;
        _plan = new ShowPlan(screen, plan.Presenter?.Id == screen.Id ? plan.Audience : plan.Presenter);
        _host.Remember(_plan);
        Arrange();
        Refresh();
    }

    /// <summary>Opens or closes the speaker's window while the show goes on.</summary>
    internal void TogglePresenter()
    {
        if (_plan is not { } plan || _practice) return;
        _wantsPresenter = !HasPresenter;
        if (_wantsPresenter && plan.Presenter is null && Other(_host.Screens, plan.Audience) is { } own) _plan = plan with { Presenter = own };
        Arrange();
        Refresh();
    }

    private static ShowScreen? Other(IReadOnlyList<ShowScreen> screens, ShowScreen than) => screens.Where(s => s.Id != than.Id).OrderByDescending(static s => s.HasApp).ThenByDescending(static s => s.IsPrimary).FirstOrDefault();

    /// <summary>A screen was plugged in or taken away. The talk goes on whatever happens: what the speaker needs stays on the screen that is left.</summary>
    private void OnScreens()
    {
        if (_ended || _practice || _plan is null || _presentation.Show.Mode == "browse") return;
        Arrange();
        Refresh();
    }

    /// <summary>Puts the windows where the plan wants them, as far as the screens are there.</summary>
    private void Arrange()
    {
        if (_plan is not { } plan || _arranging) return;
        _arranging = true;
        try
        {
            var screens = _host.Screens;
            if (screens.Count == 0) return;
            var audience = screens.FirstOrDefault(s => s.Id == plan.Audience.Id);
            var own = _wantsPresenter ? screens.FirstOrDefault(s => s.Id == plan.Presenter?.Id && s.Id != audience?.Id) ?? (audience is not null ? Other(screens, audience) : screens.FirstOrDefault()) : null;
            // the projector is gone: with a presenter view the speaker keeps that, without one the slides move to the screen that is left
            LostScreen = audience is null && own is not null;
            if (audience is null && own is null) audience = screens[0];
            if (own is null) ClosePresenter();
            else if (_presenterWindow is { } p) _host.Place(p, own);
            else OpenPresenter(own);
            if (audience is null) CloseAudience();
            else if (_audienceWindow is { } a) _host.Place(a, audience);
            else OpenAudience(audience);
        }
        finally
        {
            _arranging = false;
        }
        if (_audienceWindow is null && _presenterWindow is null) End();
    }

    private void Refresh()
    {
        if (Session is not { } s) return;
        _index = s.Run.Index;
        _link = -1;
        _audience?.Refresh();
        _presenter?.Refresh();
        if (_audience is { } a && _presenter is null)
        {
            if (s.IsPaused) a.Note.Say(Labels["paused"], stays: true);
            else if (a.Note.Text == Labels["paused"]) a.Note.Clear();
        }
    }

    private void OnNextReady() => _presenter?.NextIsReady();

    /// <summary>A word to the speaker: in the presenter view when there is one, so that the audience does not see it.</summary>
    private void Say(string text)
    {
        if (_presenter is { } p) p.Note.Say(text);
        else _audience?.Note.Say(text);
    }

    // ───────────── what can be done ─────────────

    internal void ToggleZoom()
    {
        if (Session is not { } s) return;
        if (s.Zoom.Scale > 1) s.SetZoom(1, default);
        else s.ZoomBy(2, new Point(0.5, 0.5));
    }

    /// <summary>Goes where a link leads.</summary>
    /// <param name="shape">The shape that was clicked.</param>
    internal void Follow(ShowLink link, int shape)
    {
        if (Session is not { } s) return;
        switch (link.Kind)
        {
            case LinkKind.Next: s.Do(static (r, now) => r.NextSlide(now)); break;
            case LinkKind.Previous: s.Do(static (r, now) => r.PreviousSlide(now)); break;
            case LinkKind.First: s.Do(static (r, now) => r.GoToFirst(now)); break;
            case LinkKind.Last: s.Do(static (r, now) => r.GoToLast(now)); break;
            case LinkKind.LastViewed when s.Run.LastViewed is { } last: s.GoTo(last); break;
            case LinkKind.End: End(); break;
            case LinkKind.Slide when _presentation.IndexOf(link.Target!) is >= 0 and var i: s.GoTo(i); break;
            case LinkKind.Address: Options.OpenLink(link.Target!); break;
            case LinkKind.Media: s.Media?.Toggle(shape); break;
            case LinkKind.Trigger: s.Trigger(shape); break;
        }
    }

    // ───────────── keys ─────────────

    private void OnKey(object sender, KeyEventArgs e)
    {
        var key = e.Key == Key.System ? e.SystemKey : e.Key;
        // Alt+F4 and the like belong to Windows
        if (key == Key.F4 && Keyboard.Modifiers.HasFlag(ModifierKeys.Alt)) return;
        e.Handled = Press(key, Keyboard.Modifiers, ReferenceEquals(sender, _presenterWindow));
    }

    /// <summary>A key of the show. False = it means nothing here.</summary>
    /// <param name="atSpeaker">It was pressed in the presenter view: what it opens opens there.</param>
    public bool Press(Key key, ModifierKeys mods = ModifierKeys.None, bool atSpeaker = false)
    {
        if (Session is not { } s) return false;
        var overlay = atSpeaker || _audience is null ? _presenter?.Overlay : _audience.Overlay;
        if (mods == ModifierKeys.None && overlay?.Press(key) == true) return true;
        if (mods.HasFlag(ModifierKeys.Control)) return WithControl(s, key, mods);
        if (mods.HasFlag(ModifierKeys.Alt)) return WithAlt(s, key);
        if (DigitOf(key) is { } digit)
        {
            if (_number.Length < 5) _number += digit;
            Say(Labels.Format("goto", _number));
            return true;
        }
        var number = _number;
        _number = "";
        if (number.Length > 0) Quiet();
        switch (key)
        {
            case Key.Enter when number.Length > 0:
            {
                // the number the slides show, which need not begin with 1
                var n = int.Parse(number, CultureInfo.InvariantCulture);
                var i = n - _presentation.FirstNumber;
                if (i < 0 || i >= _presentation.Slides.Length) i = n - 1;
                if (i >= 0 && i < _presentation.Slides.Length) s.GoTo(i);
                else Say(Labels.Format("goto.none", number));
                return true;
            }
            case Key.Escape when number.Length > 0: return true;
            case Key.Enter when _link >= 0: FollowKeyboardLink(s); return true;
            case Key.N or Key.Enter or Key.PageDown or Key.Right or Key.Down or Key.Space: s.Forward(); return true;
            case Key.P or Key.PageUp or Key.Left or Key.Up or Key.Back: s.Backward(); return true;
            case Key.Home: s.Do(static (r, now) => r.GoToFirst(now)); return true;
            case Key.End: s.Do(static (r, now) => r.GoToLast(now)); return true;
            case Key.H: s.Do(static (r, now) => r.NextHidden(now)); return true;
            case Key.B or Key.OemPeriod or Key.Decimal: s.Draw(ShowCurtain.Black); return true;
            case Key.W or Key.OemComma: s.Draw(ShowCurtain.White); return true;
            case Key.S: s.TogglePause(); return true;
            case Key.E: s.EraseInk(); return true;
            case Key.X when HasTwoWindows: Swap(); return true;
            case Key.G: overlay?.OpenSlides(); return true;
            case Key.OemMinus or Key.Subtract:
                // smaller and smaller, and smaller than the slide are all slides
                if (s.Zoom.Scale > 1) s.ZoomBy(1 / 1.5, new Point(0.5, 0.5));
                else overlay?.OpenSlides();
                return true;
            case Key.OemPlus or Key.Add: s.ZoomBy(1.5, new Point(0.5, 0.5)); return true;
            case Key.Tab: NextLink(s, mods.HasFlag(ModifierKeys.Shift) ? -1 : 1); return true;
            case Key.F1: overlay?.OpenKeys(); return true;
            case Key.Escape:
                // first back from what one is in the middle of, then out
                if (s.Zoom.Scale > 1) s.SetZoom(1, default);
                else if (s.Tool != ShowTool.Arrow) s.Tool = ShowTool.Arrow;
                else End();
                return true;
            default: return false;
        }
    }

    private static char? DigitOf(Key key) => key is >= Key.D0 and <= Key.D9 ? (char)('0' + (key - Key.D0)) : key is >= Key.NumPad0 and <= Key.NumPad9 ? (char)('0' + (key - Key.NumPad0)) : null;

    private void Quiet()
    {
        _audience?.Note.Clear();
        _presenter?.Note.Clear();
    }

    private bool WithControl(ShowSession s, Key key, ModifierKeys mods)
    {
        if (mods.HasFlag(ModifierKeys.Alt)) return false; // AltGr writes letters
        switch (key)
        {
            case Key.P: s.Tool = Toggled(ShowTool.Pen); break;
            case Key.L: s.Tool = Toggled(ShowTool.Laser); break;
            case Key.I: s.Tool = Toggled(ShowTool.Highlighter); break;
            case Key.E: s.Tool = Toggled(ShowTool.Eraser); break;
            case Key.A: s.Tool = ShowTool.Arrow; break;
            case Key.M: s.Ink.Toggle(); break;
            case Key.Space: PlayNearest(s); break;
            case Key.Up: _presenter?.ScrollNotes(-1); break;
            case Key.Down: _presenter?.ScrollNotes(1); break;
            case Key.PageUp: _presenter?.ScrollNotes(-8); break;
            case Key.PageDown: _presenter?.ScrollNotes(8); break;
            case Key.OemPlus or Key.Add: s.ZoomBy(1.5, new Point(0.5, 0.5)); break;
            case Key.OemMinus or Key.Subtract: s.ZoomBy(1 / 1.5, new Point(0.5, 0.5)); break;
            case Key.D0 or Key.NumPad0: s.SetZoom(1, default); break;
            default: return false;
        }
        return true;

        ShowTool Toggled(ShowTool tool) => s.Tool == tool ? ShowTool.Arrow : tool;
    }

    private bool WithAlt(ShowSession s, Key key)
    {
        if (s.Media is not { } media) return false;
        switch (key)
        {
            case Key.P: PlayNearest(s); break;
            case Key.Q: media.StopAll(); break;
            case Key.U:
                media.Mute();
                if (media.IsMuted) Say(Labels["muted"]);
                else SayVolume();
                break;
            case Key.Up or Key.Down:
                media.SetVolume(media.Volume + (key == Key.Up ? 0.1 : -0.1));
                SayVolume();
                break;
            default: return false;
        }
        return true;

        void SayVolume() => Say(Labels.Format("volume", Math.Round(media.Volume * 100)));
    }

    private static void PlayNearest(ShowSession s)
    {
        if (s.Media is { Nearest: { } shape } media) media.Toggle(shape);
    }

    // ───────────── links by keyboard ─────────────

    private List<(int Shape, ShowLink Link, Rect Box)> LinksOf(ShowSession s)
    {
        var found = new List<(int, ShowLink, Rect)>();
        if ((_audience?.Board ?? _presenter?.Board)?.Stage is not { } stage) return found;
        foreach (var piece in stage.Slide.Scene.Shapes)
        {
            if (stage.Actor(piece.Shape.Id) is { IsVisible: false }) continue;
            var link = s.Run.Run.HasTrigger(piece.Shape.Id) ? new ShowLink(LinkKind.Trigger) : ShowLink.Of(Package, s.Run.Slide.Part, piece.Shape.Click);
            if (link.Kind == LinkKind.None && piece.Shape is PictureShape { Media: not null }) link = new ShowLink(LinkKind.Media);
            if (link.Kind != LinkKind.None) found.Add((piece.Shape.Id, link, Rect.Transform(new Rect(0, 0, piece.Width, piece.Height), piece.ToPage)));
            if (piece.Shape is not AutoShape { Text: { } text } || piece.Text is not { } flow) continue;
            // words with a link, one stretch after the other
            for (var p = 0; p < text.Paragraphs.Length; p++)
            {
                var at = 0;
                foreach (var span in text.Paragraphs[p].Spans)
                {
                    if (ShowLink.Of(Package, s.Run.Slide.Part, span.Props.Values.Click) is { Kind: not LinkKind.None } own)
                    {
                        var box = flow.BoxesOf(new TextPoint(p, at), new TextPoint(p, span.End)).Aggregate(Rect.Empty, Rect.Union);
                        if (!box.IsEmpty) found.Add((piece.Shape.Id, own, Rect.Transform(box, piece.TextToShape * piece.ToPage)));
                    }
                    at = span.End;
                }
            }
        }
        return found;
    }

    private void NextLink(ShowSession s, int by)
    {
        var links = LinksOf(s);
        if (links.Count == 0) return;
        _link = _link < 0 ? by > 0 ? 0 : links.Count - 1 : (_link + by + links.Count) % links.Count;
        _audience?.ShowLink(links[_link].Box);
    }

    private void FollowKeyboardLink(ShowSession s)
    {
        var links = LinksOf(s);
        var i = _link;
        _link = -1;
        _audience?.ShowLink(null);
        if (i < links.Count) Follow(links[i].Link, links[i].Shape);
    }
}
