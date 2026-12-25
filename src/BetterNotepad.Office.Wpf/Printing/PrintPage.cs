using System.Windows;
using System.Windows.Media;

namespace BetterNotepad.Office.Wpf.Printing;

using Drawing = System.Windows.Media.Drawing;

/// <summary>A clickable area of a page: a web address, or a place in the same document when <see cref="Url"/> is null.</summary>
/// <param name="Area">Points, from the page's top left corner.</param>
/// <param name="TargetPage">Zero-based page to go to.</param>
/// <param name="TargetTop">Points from the top of that page.</param>
public sealed record PageLink(Rect Area, string? Url, int TargetPage = -1, double TargetTop = 0);

/// <summary>A heading for the document outline: level 1 is outermost, <see cref="Top"/> is in points from the page's top.</summary>
public sealed record PageBookmark(int Level, string Title, double Top);

/// <summary>
/// One page ready for paper or PDF: its size in points and what is drawn on it. <see cref="Draw"/> is called when the page is
/// written and may be called again, on a background thread: it must only use frozen or freshly made WPF objects.
/// </summary>
public sealed class PrintPage(double width, double height, Action<DrawingContext> draw)
{
    public double Width { get; } = width;

    public double Height { get; } = height;

    /// <summary>Paints the page with its top left corner at (0, 0), in points.</summary>
    public Action<DrawingContext> Draw { get; } = draw;

    public IReadOnlyList<PageLink> Links
    {
        get => field ??= FindLinks?.Invoke() ?? [];
        init;
    }

    /// <summary>For pages whose links take work to find: asked once, and only when the page goes into a PDF.</summary>
    public Func<IReadOnlyList<PageLink>>? FindLinks { private get; init; }

    public IReadOnlyList<PageBookmark> Bookmarks { get; init; } = [];

    /// <summary>The page number as the document shows it ("iv", "A-1"); null = its position.</summary>
    public string? Label { get; init; }

    public static PrintPage FromDrawing(double width, double height, Drawing drawing) => new(width, height, dc => dc.DrawDrawing(drawing));

    /// <summary>The page's content recorded as a drawing.</summary>
    internal DrawingGroup Record()
    {
        var group = new DrawingGroup();
        using (var dc = group.Open()) Draw(dc);
        return group;
    }
}

/// <summary>Document information of an exported PDF. Nothing that is not given here is written (no dates, no user name).</summary>
public sealed class PdfExportOptions
{
    public string? Title { get; init; }
    public string? Author { get; init; }
    /// <summary>"pl-PL", "en-US".</summary>
    public string? Language { get; init; }
    /// <summary>Pictures larger than this many pixels per inch on the page are made smaller.</summary>
    public double PictureDpi { get; init; } = 220;
    /// <summary>Resolution of the few things that cannot stay vectors (opacity masks).</summary>
    public double RasterDpi { get; init; } = 200;
    /// <summary>Photos whose file is no JPEG are packed as one when that is much smaller; drawings and screenshots stay exact.</summary>
    public bool PhotosAsJpeg { get; init; }
    /// <summary>1 … 100, for photos that are made smaller and so have to be packed again.</summary>
    public int PhotoQuality { get; init; } = 88;
}
