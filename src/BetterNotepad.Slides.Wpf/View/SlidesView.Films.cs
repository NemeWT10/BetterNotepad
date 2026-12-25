using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.Show.Media;

namespace BetterNotepad.Slides.Wpf.View;

// Films and sounds play on the slide while editing, with the player of the show. They stop with another selection, another slide or any change of this one; their files go then.
public sealed partial class SlidesView
{
    private ShowMedia? _media;
    private int _mediaShape;
    private FilmSheet? _filmSheet;
    private Border? _mediaBar;
    private ToolButton? _mediaButton;

    /// <summary>What plays or stands still on the canvas (tests).</summary>
    internal ShowMedia? Media => _media;

    internal bool HasMediaBar => _mediaBar is not null;

    private bool CanPlayMedia => _services.MediaFolder is not null && _mode == SlidesViewMode.Normal && PictureHere is { Media: not null } && FrontSlide is not null;

    private void ConnectFilms(RibbonCommands c) => c.Toggle("slides.media.play", ToggleMedia, () => _media?.IsPlaying(_mediaShape) == true, () => CanPlayMedia);

    private void ToggleMedia()
    {
        if (!CanPlayMedia || FrontSlide is not { } slide || PictureHere is not { } p) return;
        StopPlaying();
        if (_media is null)
        {
            _media = new ShowMedia(Editor.Package, _services.MediaFolder!, _services.Folder(), _services.SilentMedia);
            _media.Changed += OnMediaChanged;
            _media.Failed += name =>
            {
                _services.Notify(Labels.Format("media.failed", name), true);
                StopMedia();
            };
            // only the one that was asked for is written
            _media.Enter(slide, ahead: false);
            _filmSheet = new FilmSheet(this) { IsHitTestVisible = false };
            _overlay.Children.Insert(0, _filmSheet);
        }
        _mediaShape = p.Id;
        _media.Toggle(p.Id);
        OnMediaChanged();
    }

    private void OnMediaChanged()
    {
        PlaceFilms();
        UpdateMediaBar();
        RaiseState();
    }

    /// <summary>Ends what plays; the files it needed are deleted as soon as Windows lets go of them.</summary>
    private void StopMedia()
    {
        if (_media is not { } m) return;
        _media = null;
        m.Changed -= OnMediaChanged;
        m.Dispose();
        _overlay.Children.Remove(_filmSheet);
        _filmSheet = null;
        UpdateMediaBar();
        RaiseState();
    }

    /// <summary>Another object is selected: what played is over.</summary>
    private void FollowMedia()
    {
        if (_media is not null && (OnlyShape is not { } s || s.Id != _mediaShape)) StopMedia();
        UpdateMediaBar();
    }

    private void PlaceFilms()
    {
        if (_filmSheet is null) return;
        (_filmSheet.Width, _filmSheet.Height) = (_surface.ActualWidth, _surface.ActualHeight);
        _filmSheet.InvalidateVisual();
    }

    // ───────────── the button at a selected film ─────────────

    /// <summary>A round button under a selected film or sound: plays, stops for a moment.</summary>
    private void UpdateMediaBar()
    {
        var on = CanPlayMedia && _drag is null && !IsPlaying && !_options.Compact && _crop is null;
        if (!on)
        {
            if (_mediaBar is null) return;
            _overlay.Children.Remove(_mediaBar);
            (_mediaBar, _mediaButton) = (null, null);
            return;
        }
        var runs = _media?.IsPlaying(_mediaShape) == true;
        if (_mediaBar is null || _mediaButton?.Icon != (runs ? "show.pause" : "play"))
        {
            if (_mediaBar is not null) _overlay.Children.Remove(_mediaBar);
            _mediaButton = Look.Tool(runs ? "show.pause" : "play", Labels[runs ? "media.pause" : "media.play"], ToggleMedia, 30, "Alt+P");
            _mediaBar = Look.Panel(_mediaButton, 3, 18);
            _overlay.Children.Add(_mediaBar);
        }
        var r = _surface.Geometry.ToView(SelectionBounds);
        if (r.IsEmpty) return;
        _mediaBar.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
        PlaceCard(_mediaBar, r.X + (r.Width - _mediaBar.DesiredSize.Width) / 2, r.Bottom + 12);
    }

    /// <summary>Paints the running films over their pictures. The player brings its own frames: this is painted again only when the slide moves.</summary>
    private sealed class FilmSheet(SlidesView view) : FrameworkElement
    {
        protected override void OnRender(DrawingContext dc)
        {
            if (view._media is not { } media || view._scene is not { } scene) return;
            var g = view._surface.Geometry;
            var origin = g.ToView(new Point(0, 0));
            foreach (var film in media.Films)
            {
                if (scene.Find(film.Shape) is not { } piece) continue;
                dc.PushTransform(new MatrixTransform(piece.ToPage * new Matrix(g.Scale, 0, 0, g.Scale, origin.X, origin.Y)));
                dc.PushClip(piece.Outline);
                dc.DrawVideo(film.Player, new Rect(0, 0, piece.Width, piece.Height));
                dc.Pop();
                dc.Pop();
            }
        }
    }
}
