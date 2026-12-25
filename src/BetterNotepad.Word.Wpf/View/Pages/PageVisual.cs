using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Word.Wpf.Layout;
using BetterNotepad.Word.Wpf.Rendering;

namespace BetterNotepad.Word.Wpf.View.Pages;

/// <summary>One page on the desk: its shadow and paper, the recorded content, and over it selection, squiggles and marks.</summary>
internal sealed class PageVisual : ContainerVisual
{
    private const int ShadowRings = 9;

    private readonly DrawingVisual _paper = new(), _content = new(), _over = new();
    private readonly ContainerVisual _ink = new();
    private readonly ScaleTransform _scale = new(1, 1);
    private readonly List<ILoadingPiece> _loading = [];
    private Size _size;
    private PaperLook? _look;
    private object? _picture;
    private bool _stale;

    public PageVisual()
    {
        _ink.Transform = _scale;
        _ink.Children.Add(_content);
        _ink.Children.Add(_over);
        Children.Add(_paper);
        Children.Add(_ink);
    }

    public PageLayout? Page { get; private set; }

    /// <summary>A picture on the page was decoded: the page draws itself again.</summary>
    public event Action<PageVisual>? Loaded;

    /// <summary>Shows a page at a place of the surface. True when the content was drawn anew.</summary>
    public bool Show(PageLayout page, Rect at, double scale, PaperLook look)
    {
        if (at.Size != _size || look != _look) DrawPaper(at.Size, look);
        Offset = new Vector(at.X, at.Y);
        if (_scale.ScaleX != scale) _scale.ScaleX = _scale.ScaleY = scale;
        var fresh = _stale || look != _look || !ReferenceEquals(_picture, page.Picture);
        Page = page;
        _look = look;
        if (!fresh) return false;
        _stale = false;
        _picture = page.Picture;
        Forget();
        // drawing starts the decoding, and a small picture can be ready before the page is done: listen first
        Listen();
        using (var dc = _content.RenderOpen())
        {
            dc.PushClip(Frozen(new RectangleGeometry(page.Bounds)));
            PageRenderer.Draw(page, dc, look.Options);
        }
        Listen(); // one that was in memory a moment ago may have to be decoded again
        return true;

        void Listen()
        {
            foreach (var l in page.Loading)
                if (l.IsLoading && !_loading.Contains(l))
                {
                    l.Ready += OnReady;
                    _loading.Add(l);
                }
        }
    }

    /// <summary>A picture on the page is still missing.</summary>
    public bool IsLoading => _loading.Exists(static l => l.IsLoading) || _stale;

    private void OnReady()
    {
        if (!CheckAccess())
        {
            Dispatcher.BeginInvoke(OnReady);
            return;
        }
        if (_stale || Page is null) return;
        _stale = true;
        // several pictures of a page often arrive together
        Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Render, () => Loaded?.Invoke(this));
    }

    /// <summary>What lies over the content (selection, squiggles, marks), drawn in points of the page.</summary>
    public void DrawOver(Action<DrawingContext, PageLayout> draw)
    {
        using var dc = _over.RenderOpen();
        if (Page is { } p) draw(dc, p);
    }

    private void Forget()
    {
        foreach (var l in _loading) l.Ready -= OnReady;
        _loading.Clear();
    }

    /// <summary>The page left the screen.</summary>
    public void Clear()
    {
        Forget();
        Page = null;
        _picture = null;
        using (_content.RenderOpen())
        {
        }
        using (_over.RenderOpen())
        {
        }
    }

    private void DrawPaper(Size size, PaperLook look)
    {
        _size = size;
        using var dc = _paper.RenderOpen();
        // soft shadow from thin rings: no effect that would keep a bitmap of the page
        for (var i = ShadowRings; i > 0; i--)
        {
            var t = 1 - (i - 0.5) / ShadowRings;
            var b = new SolidColorBrush(look.Shadow) { Opacity = look.ShadowStrength * t * t * 0.28 };
            b.Freeze();
            dc.DrawRoundedRectangle(b, null, new Rect(-i * 1.1, 2.5 - i * 0.7, size.Width + i * 2.2, size.Height + i * 1.7), 2 + i, 2 + i);
        }
        dc.DrawRectangle(look.Edge, null, new Rect(-1, -1, size.Width + 2, size.Height + 2));
        dc.DrawRectangle(look.Paper, null, new Rect(size));
    }

    private static T Frozen<T>(T f) where T : Freezable
    {
        f.Freeze();
        return f;
    }
}
