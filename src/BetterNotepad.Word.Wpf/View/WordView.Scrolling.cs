using System.Globalization;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Windows;
using System.Windows.Controls.Primitives;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.View.Pages;

namespace BetterNotepad.Word.Wpf.View;

/// <summary>How the zoom follows the window.</summary>
public enum WordZoomMode { Free, PageWidth, WholePage }

// Scrolling, zoom, and the place in the document that is saved with the tab.
public sealed partial class WordView
{
    public const double MinZoom = 0.25, MaxZoom = 5;
    private static readonly double[] ZoomSteps = [0.25, 0.33, 0.5, 0.67, 0.75, 0.9, 1, 1.1, 1.25, 1.5, 1.75, 2, 2.5, 3, 4, 5];

    private WordZoomMode _zoomMode;
    private bool _manyPages, _follow, _gliding;
    private double _glideTo;
    private TimeSpan _glideAt;

    // ───────────── zoom ─────────────

    /// <summary>1 = 100 %.</summary>
    public double Zoom
    {
        get => _surface.Zoom;
        set => SetZoom(value, WordZoomMode.Free, null);
    }

    public WordZoomMode ZoomMode
    {
        get => _zoomMode;
        set
        {
            _zoomMode = value;
            if (value != WordZoomMode.Free) SetZoom(Fitting(value), value, null);
        }
    }

    /// <summary>As many pages side by side as fit; small zooms do it by themselves.</summary>
    public bool ManyPages
    {
        get => _manyPages;
        set
        {
            if (_manyPages == value) return;
            _manyPages = value;
            SetZoom(_surface.Zoom, _zoomMode, null, force: true);
        }
    }

    private bool IsSideBySide => CommentRoom == 0 && (_manyPages || _surface.Zoom <= 0.55);

    /// <summary>One step in (+1) or out (−1).</summary>
    public void ZoomStep(int direction)
    {
        var z = _surface.Zoom;
        Zoom = direction > 0 ? ZoomSteps.FirstOrDefault(s => s > z * 1.02, MaxZoom) : ZoomSteps.LastOrDefault(s => s < z * 0.98, MinZoom);
    }

    private double Fitting(WordZoomMode mode)
    {
        if (_host.Pages.Count == 0 || _surface.ActualWidth <= 0) return _surface.Zoom;
        var page = _host.Pages[Math.Clamp(CurrentPage, 0, _host.Pages.Count - 1)];
        double width = (_surface.ActualWidth - 2 * PageStack.Edge - CommentRoom) / (page.Width * 96 / 72), height = (_surface.ActualHeight - 2 * PageStack.Gap) / (page.Height * 96 / 72);
        return Math.Clamp(mode == WordZoomMode.PageWidth ? width : Math.Min(width, height), MinZoom, MaxZoom);
    }

    /// <param name="around">The place of the surface that stays where it is; null = the middle.</param>
    private void SetZoom(double zoom, WordZoomMode mode, Point? around, bool force = false)
    {
        zoom = Math.Clamp(Math.Round(zoom, 3), MinZoom, MaxZoom);
        _zoomMode = mode;
        if (zoom == _surface.Zoom && !force) return;
        StopGlide();
        var at = around ?? new Point(_surface.ActualWidth / 2, Math.Min(_surface.ActualHeight / 2, 260));
        var (page, p) = _surface.ToPage(at);
        _surface.Set(_host.Pages, zoom, CommentRoom, _surface.SideBySide);
        // side by side depends on the zoom itself
        if (IsSideBySide != _surface.SideBySide) _surface.Set(_host.Pages, zoom, CommentRoom, IsSideBySide);
        if (page >= 0)
        {
            var now = _surface.ToSurface(page, p);
            _surface.MoveTo(_surface.OffsetX + now.X - at.X, _surface.OffsetY + now.Y - at.Y);
        }
        UpdateScrollBars();
        UpdateCaret();
        UpdateObjectParts();
        RaiseStatus();
        RaiseState();
    }

    private void OnResized()
    {
        var fit = _zoomMode == WordZoomMode.Free ? _surface.Zoom : Fitting(_zoomMode);
        _surface.Set(_host.Pages, fit, CommentRoom, IsSideBySide);
        if (_restarting) RestorePlace(_host.IsComplete);
        UpdateScrollBars();
        UpdateCaret();
        UpdateObjectParts();
        RaiseStatus();
    }

    // ───────────── scrolling ─────────────

    private void UpdateScrollBars()
    {
        Set(_vertical, _surface.MaxY, _surface.ActualHeight, _surface.OffsetY);
        Set(_horizontal, _surface.MaxX, _surface.ActualWidth, _surface.OffsetX);
        _horizontal.Visibility = _surface.MaxX > 0.5 ? Visibility.Visible : Visibility.Collapsed;

        static void Set(ScrollBar bar, double max, double view, double value)
        {
            bar.Maximum = max;
            bar.ViewportSize = view;
            bar.LargeChange = Math.Max(1, view * 0.9);
            bar.SmallChange = 48;
            bar.Value = value;
        }
    }

    private void OnScrollBar(ScrollEventArgs e)
    {
        if (e.ScrollEventType is ScrollEventType.SmallDecrement or ScrollEventType.SmallIncrement or ScrollEventType.LargeDecrement or ScrollEventType.LargeIncrement)
        {
            GlideTo(e.NewValue);
            return;
        }
        StopGlide();
        _surface.MoveTo(_surface.OffsetX, e.NewValue);
        if (e.ScrollEventType == ScrollEventType.ThumbTrack) ShowPageTip();
        else if (e.ScrollEventType == ScrollEventType.EndScroll) HidePageTip();
    }

    /// <summary>One notch of the wheel: a glide of a few frames; the small steps of a touch pad are followed directly.</summary>
    private void Wheel(int delta)
    {
        var lines = SystemParameters.WheelScrollLines;
        var by = -delta / 120.0 * (lines < 0 ? _surface.ActualHeight * 0.9 : lines * 36);
        if (Math.Abs(delta) < 60)
        {
            StopGlide();
            _surface.MoveTo(_surface.OffsetX, _surface.OffsetY + by);
        }
        else GlideTo((_gliding ? _glideTo : _surface.OffsetY) + by);
    }

    private void GlideTo(double y)
    {
        _glideTo = Math.Clamp(y, 0, _surface.MaxY);
        if (!OfficeMotion.Enabled() || !IsVisible)
        {
            StopGlide();
            _surface.MoveTo(_surface.OffsetX, _glideTo);
            return;
        }
        if (_gliding) return;
        _gliding = true;
        _glideAt = TimeSpan.Zero;
        CompositionTarget.Rendering += OnGlide;
    }

    private void OnGlide(object? sender, EventArgs e)
    {
        var now = ((RenderingEventArgs)e).RenderingTime;
        var ms = _glideAt == TimeSpan.Zero ? 16 : (now - _glideAt).TotalMilliseconds;
        if (ms <= 0) return;
        _glideAt = now;
        var left = _glideTo - _surface.OffsetY;
        var step = left * (1 - Math.Exp(-Math.Min(ms, 64) / 55));
        if (Math.Abs(left) < 1 || Math.Abs(step) < 0.5)
        {
            StopGlide();
            _surface.MoveTo(_surface.OffsetX, _glideTo);
        }
        else _surface.MoveTo(_surface.OffsetX, _surface.OffsetY + step);
    }

    private void StopGlide()
    {
        if (!_gliding) return;
        _gliding = false;
        CompositionTarget.Rendering -= OnGlide;
    }

    private void OnMoved()
    {
        if (_vertical.Value != _surface.OffsetY) _vertical.Value = _surface.OffsetY;
        if (_horizontal.Value != _surface.OffsetX) _horizontal.Value = _surface.OffsetX;
        PlaceCaret();
        PlaceParts();
        RaiseStatus();
    }

    /// <summary>Brings a rectangle of a page into sight; far jumps put it into the upper third.</summary>
    private void Reveal(int page, Rect points, bool glide = false)
    {
        if (page < 0 || page >= _surface.Stack.Count || _surface.ActualHeight <= 0) return;
        var r = _surface.ToSurface(page, points);
        const double room = 28;
        double y = _surface.OffsetY, x = _surface.OffsetX, high = _surface.ActualHeight, wide = _surface.ActualWidth;
        if (r.Top < room || r.Bottom > high - room)
        {
            if (r.Bottom < -high * 0.5 || r.Top > high * 1.5) y += r.Top - high * 0.3;
            else if (r.Top < room || r.Height > high - 2 * room) y += r.Top - room;
            else y += r.Bottom - (high - room);
        }
        if (_surface.MaxX > 0)
        {
            if (r.Left < room) x += r.Left - room * 2;
            else if (r.Right > wide - room) x += Math.Min(r.Right - (wide - room * 2), r.Left - room);
        }
        if (glide && Math.Abs(y - _surface.OffsetY) < high * 1.5 && x == _surface.OffsetX) GlideTo(y);
        else
        {
            StopGlide();
            _surface.MoveTo(x, y);
        }
    }

    /// <summary>The caret comes into sight as soon as its page is laid out.</summary>
    private void FollowCaret()
    {
        _follow = true;
        Follow();
    }

    private void Follow()
    {
        if (Layout is not { } l || l.Document != Document || CaretPlace is not { } c) return;
        _follow = false;
        Reveal(c.Page, c.OnPage);
    }

    /// <summary>Scrolls to a place of the document without moving the caret.</summary>
    public void ScrollTo(DocPosition at)
    {
        if (Layout?.CaretAt(at, false, _page) is { } c) Reveal(c.Page, c.OnPage, glide: true);
    }

    /// <summary>Scrolls to the top of a page (0-based).</summary>
    /// <param name="part">How far down the page, 0 = its top.</param>
    public void ScrollToPage(int page, double part = 0)
    {
        if (page < 0 || page >= _surface.Stack.Count) return;
        var at = _surface.Stack[page];
        GlideOrJump(at.Top - PageStack.Gap + at.Height * part);
    }

    private void GlideOrJump(double y)
    {
        if (Math.Abs(y - _surface.OffsetY) < _surface.ActualHeight * 1.5) GlideTo(y);
        else
        {
            StopGlide();
            _surface.MoveTo(_surface.OffsetX, y);
        }
    }

    /// <summary>The page the user looks at: the caret's while the caret itself is in sight, else the one in the middle. 0-based.</summary>
    private int CurrentPage
    {
        get
        {
            var (first, last) = _surface.Visible;
            if (last < first) return 0;
            if (_page >= first && _page <= last && CaretPlace is { } c && c.Page == _page && _surface.ToSurface(c.Page, c.OnPage) is var r && r.Bottom > 0 && r.Top < _surface.ActualHeight) return _page;
            return Math.Max(0, _surface.Stack.Closest(new Point(_surface.OffsetX + _surface.ActualWidth / 2, _surface.OffsetY + _surface.ActualHeight / 2)));
        }
    }

    // ───────────── the place that is saved ─────────────

    /// <summary>Scroll place, selection and zoom as saved with the tab.</summary>
    private sealed record Place
    {
        [JsonPropertyName("p")] public int Page { get; init; }
        /// <summary>Points from the page's top.</summary>
        [JsonPropertyName("y")] public double Y { get; init; }
        [JsonPropertyName("z")] public double Zoom { get; init; } = 1;
        [JsonPropertyName("m")] public WordZoomMode Mode { get; init; }
        [JsonPropertyName("n")] public bool Many { get; init; }
        [JsonPropertyName("a")] public string? Anchor { get; init; }
        [JsonPropertyName("c")] public string? Caret { get; init; }
    }

    private Place? _place;

    private Place CapturePlace()
    {
        if (_place is { } waiting) return waiting;
        var (page, at) = _surface.ToPage(new Point(_surface.ActualWidth / 2, 0));
        var s = Editor.Selection;
        return new Place { Page = Math.Max(0, page), Y = Math.Round(at.Y, 1), Zoom = _surface.Zoom, Mode = _zoomMode, Many = _manyPages, Anchor = s.IsEmpty ? null : Write(s.Anchor), Caret = Write(s.Focus) };

        string? Write(DocPosition at) => Document.Outside(at) is var p && p.Story.Kind == StoryKind.Body ? p.Path + ":" + p.Offset.ToString(CultureInfo.InvariantCulture) : null;
    }

    /// <summary>Selection, scroll place and zoom as a short text for the app's session.</summary>
    public string CaptureState() => JsonSerializer.Serialize(CapturePlace());

    /// <summary>Goes back to a captured state; what no longer fits is ignored.</summary>
    public void RestoreState(string state)
    {
        try
        {
            if (JsonSerializer.Deserialize<Place>(state) is not { } p) return;
            _place = p;
            _restarting = true;
            _zoomMode = p.Mode;
            _manyPages = p.Many;
            if (Read(p.Caret) is { } caret) Editor.Select(new DocRange(Read(p.Anchor) ?? caret, caret));
            _surface.Set(_host.Pages, double.IsFinite(p.Zoom) ? Math.Clamp(p.Zoom, MinZoom, MaxZoom) : 1, CommentRoom, IsSideBySide);
            RestorePlace(_host.IsComplete);
        }
        catch (JsonException)
        {
            // written by another version: the document opens at its start
        }

        static DocPosition? Read(string? s)
        {
            if (s is null || s.LastIndexOf(':') is not (> 0 and var colon) || !int.TryParse(s.AsSpan(colon + 1), NumberStyles.None, CultureInfo.InvariantCulture, out var offset)) return null;
            var parts = s[..colon].Split('.');
            var path = new int[parts.Length];
            for (var i = 0; i < path.Length; i++)
                if (!int.TryParse(parts[i], NumberStyles.None, CultureInfo.InvariantCulture, out path[i])) return null;
            return path.Length % 3 == 1 ? new DocPosition(StoryId.Body, BlockPath.Of(path), offset) : null;
        }
    }

    /// <summary>Goes to the saved place once its page is there.</summary>
    private void RestorePlace(bool complete)
    {
        if (_place is not { } p || _surface.ActualHeight <= 0 || (_surface.Stack.Count <= p.Page && !complete)) return;
        _place = null;
        if (p.Mode != WordZoomMode.Free) _surface.Set(_host.Pages, Fitting(p.Mode), CommentRoom, IsSideBySide);
        if (_surface.Stack.Count == 0) return;
        _surface.MoveTo(_surface.OffsetX, _surface.Stack[Math.Min(p.Page, _surface.Stack.Count - 1)].Top + p.Y * _surface.Scale);
    }
}
