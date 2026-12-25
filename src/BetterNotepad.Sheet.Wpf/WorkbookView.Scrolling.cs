using System.Diagnostics;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Sheet.Wpf.Geometry;

namespace BetterNotepad.Sheet.Wpf;

using Track = BetterNotepad.Sheet.Wpf.Geometry.Track; // WPF has a control of this name

/// <summary>Scrolling: wheel and touchpad by pixels, bars whose thumb stands for the used area, bringing cells into view.</summary>
public sealed partial class WorkbookView
{
    /// <summary>A strip on its way to a position.</summary>
    private sealed class Glide(Track track, double from, long to)
    {
        public Track Track { get; } = track;
        public double At { get; set; } = from;
        public long To { get; set; } = to;
    }

    private readonly List<Glide> _glides = [];
    private long _glideTime;

    /// <summary>The cells with content and formats, found again only after a change.</summary>
    private CellRange? UsedArea
    {
        get
        {
            if (_usedKnown) return _used;
            _usedKnown = Sheet is not { State: LoadState.Loading or LoadState.NotLoaded };
            return _used = Sheet is null || Sheet.State == LoadState.NotLoaded ? null : Sheet.FormattedRange;
        }
    }

    private void OnViewChanged()
    {
        PlaceEditor();
        PlaceChips();
        CloseHover();
        UpdateBars();
    }

    private void UpdateBars()
    {
        if (_syncing || _state is null) return;
        _syncing = true;
        var l = _surface.Layout;
        _vbar.Visibility = _hbar.Visibility = _state.Content.IsChart ? Visibility.Hidden : Visibility.Visible;
        var used = UsedArea;
        Set(_vbar, l.MainRows, used is { } u ? l.Rows.Offset(u.Bottom + 1) : 0, l.Rows.Size(0));
        Set(_hbar, l.MainColumns, used is { } v ? l.Columns.Offset(v.Right + 1) : 0, l.Columns.Size(0));
        // a freely split window scrolls its upper part on its own
        var split = l.RowTracks.Length == 2 && !l.RowTracks[0].Fixed;
        _vbarTop.Visibility = split ? Visibility.Visible : Visibility.Collapsed;
        if (split)
        {
            _vbarTop.Height = Math.Max(0, (l.RowTracks[1].Start - PaneLayout.SplitBar) / _surface.PixelsPerDip);
            Set(_vbarTop, l.RowTracks[0], used is { } w ? l.Rows.Offset(w.Bottom + 1) : 0, l.Rows.Size(0));
        }
        _syncing = false;
        return;

        static void Set(ScrollBar bar, Track t, long end, int step)
        {
            // the thumb stands for the used area; beyond it the range grows with the view, as far as the sheet goes
            var content = Math.Max(end + 2L * step, t.Scroll + t.Length) - t.MinScroll;
            bar.Maximum = Math.Max(0, Math.Min(content - t.Length, t.MaxScroll - t.MinScroll));
            bar.ViewportSize = Math.Max(1, t.Length);
            bar.LargeChange = Math.Max(1, t.Length - step);
            bar.SmallChange = Math.Max(1, step);
            bar.Value = t.Scroll - t.MinScroll;
            bar.IsEnabled = true;
        }
    }

    private void OnBar(bool vertical, bool main, ScrollEventArgs e)
    {
        if (_syncing || _state is null) return;
        StopScrolling();
        var l = _surface.Layout;
        var t = vertical ? main ? l.MainRows : l.RowTracks[0] : l.MainColumns;
        var to = t.MinScroll + (long)Math.Round(e.NewValue);
        var bar = vertical ? main ? _vbar : _vbarTop : _hbar;
        // the arrows go on behind the end of the used area
        if (e.ScrollEventType == ScrollEventType.SmallIncrement && e.NewValue >= bar.Maximum) to = Math.Max(to, t.Scroll) + (long)bar.SmallChange;
        if (e.ScrollEventType == ScrollEventType.LargeIncrement && e.NewValue >= bar.Maximum) to = Math.Max(to, t.Scroll) + (long)(bar.LargeChange / 2);
        if (t.ScrollTo(to)) _surface.ScrollMoved();
    }

    private void OnWheel(object sender, MouseWheelEventArgs e)
    {
        if (_state is null || _state.Content.IsChart) return;
        e.Handled = true;
        var mods = Keyboard.Modifiers;
        if (mods.HasFlag(ModifierKeys.Control))
        {
            var steps = e.Delta / 120.0;
            SetZoom(Math.Clamp(Math.Round((Zoom + steps * 0.1) * 20) / 20, 0.1, 4), e.GetPosition(_surface));
            return;
        }
        var p = _surface.ToPixels(e.GetPosition(_surface));
        if (WheelSlicer(p, e.Delta)) return;
        var sideways = mods.HasFlag(ModifierKeys.Shift);
        var l = _surface.Layout;
        var t = sideways ? l.ColumnTrackAt(p.X) : l.RowTrackAt(p.Y);
        if (t.Fixed) t = sideways ? l.MainColumns : l.MainRows;
        ScrollBy(t, e.Delta, sideways);
    }

    /// <summary>One notch of the wheel = 120. Smaller steps come from touchpads: they are followed at once, to the pixel.</summary>
    internal void ScrollBy(Track t, int delta, bool sideways)
    {
        var lines = SystemParameters.WheelScrollLines;
        var notch = lines < 0 ? t.Length * 0.9 : Math.Min(t.Length * 0.9, lines * (sideways ? 40 : 20) * _surface.Scale);
        var by = -delta / 120.0 * notch;
        var whole = Math.Abs(delta) >= 120 && delta % 120 == 0;
        var glide = _glides.Find(g => ReferenceEquals(g.Track, t));
        var to = (long)Math.Round((glide?.To ?? t.Scroll) + by);
        if (whole)
        {
            // a mouse wheel stops at the beginning of a row
            var i = t.Axis.IndexAt(to + t.Axis.Size(t.Axis.IndexAt(to)) / 2);
            if (t.Axis.Size(i) < t.Length / 4) to = t.Axis.Offset(i);
        }
        to = Math.Clamp(to, t.MinScroll, t.MaxScroll);
        if (!whole || !_options.Animated() || !IsLoaded)
        {
            if (glide is not null) _glides.Remove(glide);
            if (t.ScrollTo(to)) _surface.ScrollMoved();
            return;
        }
        if (glide is not null)
        {
            glide.To = to;
            return;
        }
        if (to == t.Scroll) return;
        if (_glides.Count == 0)
        {
            _glideTime = Stopwatch.GetTimestamp();
            CompositionTarget.Rendering += OnGlide;
        }
        _glides.Add(new Glide(t, t.Scroll, to));
    }

    private void OnGlide(object? sender, EventArgs e)
    {
        var now = Stopwatch.GetTimestamp();
        var dt = Math.Min(50, Stopwatch.GetElapsedTime(_glideTime, now).TotalMilliseconds);
        _glideTime = now;
        var moved = false;
        for (var i = _glides.Count - 1; i >= 0; i--)
        {
            var g = _glides[i];
            g.At += (g.To - g.At) * (1 - Math.Exp(-dt / 38));
            var there = Math.Abs(g.To - g.At) < 0.7;
            moved |= g.Track.ScrollTo(there ? g.To : (long)Math.Round(g.At));
            if (there) _glides.RemoveAt(i);
        }
        if (moved) _surface.ScrollMoved();
        if (_glides.Count == 0) CompositionTarget.Rendering -= OnGlide;
    }

    /// <summary>Ends a running glide where it is.</summary>
    private void StopScrolling()
    {
        if (_glides.Count == 0) return;
        _glides.Clear();
        CompositionTarget.Rendering -= OnGlide;
    }

    /// <summary>Scrolls as little as needed to see a cell.</summary>
    public void Reveal(CellRef cell)
    {
        if (_state is null || _state.Content.IsChart) return;
        StopScrolling();
        var l = _surface.Layout;
        if (l.Height <= 0) return;
        var row = l.RowTrackOf(cell.Row);
        var column = l.ColumnTrackOf(cell.Column);
        var moved = row.ScrollTo(row.Reveal(cell.Row));
        moved |= column.ScrollTo(column.Reveal(cell.Column));
        if (moved) _surface.ScrollMoved();
    }

    /// <summary>Scrolls as little as needed to see a range (its beginning, when it is larger than the view).</summary>
    public void ShowRange(CellRange range)
    {
        Reveal(new CellRef(range.Bottom, range.Right));
        Reveal(range.TopLeft);
    }

    /// <summary>Puts a cell to the top left corner.</summary>
    public void ScrollTo(CellRef cell)
    {
        if (_state is null) return;
        StopScrolling();
        var l = _surface.Layout;
        var moved = l.MainRows.ScrollTo(l.Rows.Offset(cell.Row));
        moved |= l.MainColumns.ScrollTo(l.Columns.Offset(cell.Column));
        if (moved) _surface.ScrollMoved();
    }

    /// <summary>The first row and column in the scrolling part (kept with the session).</summary>
    public CellRef TopLeft => _state is null ? default : new CellRef(_surface.Layout.MainRows.FirstVisible, _surface.Layout.MainColumns.FirstVisible);

    /// <summary>Selects cells, on another sheet too, and brings them into view (go to, find, links).</summary>
    public void GoTo(Worksheet sheet, CellRange range)
    {
        ShowSheet(sheet);
        if (_state is null) return;
        Selection!.Select(range);
        Reveal(new CellRef(Math.Min(range.Bottom, range.Top + _surface.Layout.MainRows.LastWhole - _surface.Layout.MainRows.FirstVisible), range.Left));
        Reveal(range.TopLeft);
    }
}
