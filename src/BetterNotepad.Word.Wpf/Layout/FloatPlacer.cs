using System.Windows;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Wpf.Layout;

/// <summary>Computes where drawings, frames and tables outside of the flow stand, relative to the area being filled.</summary>
internal static class FloatPlacer
{
    /// <param name="top">Top of the anchor paragraph (or line) in the area.</param>
    /// <param name="onPaper">Push it up when it would hang over the lower edge of the paper (before Word 2013).</param>
    public static (Rect Bounds, Point Origin) Place(DrawingPlace p, IPiece piece, FillArea a, double top, bool onPaper)
    {
        double w = piece.Width, h = piece.Height;
        var (hFrom, hSize) = Horizontal(p.HFrom, a);
        var (vFrom, vSize) = Vertical(p.VFrom, a, top);
        var even = a.Page?.Even ?? false;
        var x = p.HAlign switch
        {
            "left" => hFrom, "right" => hFrom + hSize - w, "center" => hFrom + (hSize - w) / 2,
            "inside" => even ? hFrom + hSize - w : hFrom, "outside" => even ? hFrom : hFrom + hSize - w,
            _ => hFrom + (p.XPart is { } part ? part * hSize : p.X),
        };
        var y = p.VAlign switch
        {
            "top" or "inside" => vFrom, "bottom" or "outside" => vFrom + vSize - h, "center" => vFrom + (vSize - h) / 2,
            _ => vFrom + (p.YPart is { } part ? part * vSize : p.Y),
        };
        if (onPaper && a.Page is { } page && p.VAlign is null && p.VFrom is "paragraph" or "line" && h <= page.Height) y = Math.Max(-a.Origin.Y, Math.Min(y, page.Height - a.Origin.Y - h));
        return (new Rect(x, y, w, h), new Point(hFrom, vFrom));
    }

    private static (double From, double Size) Horizontal(string from, FillArea a)
    {
        if (a.Page is not { } g) return (0, a.Width);
        var o = a.Origin.X;
        return from switch
        {
            "page" => (-o, g.Width), "margin" => (g.Left - o, g.MarginWidth), "leftMargin" => (-o, g.Left), "rightMargin" => (g.Width - g.Right - o, g.Right),
            "insideMargin" => g.Even ? (g.Width - g.Right - o, g.Right) : (-o, g.Left), "outsideMargin" => g.Even ? (-o, g.Left) : (g.Width - g.Right - o, g.Right),
            _ => (0, a.Width),
        };
    }

    private static (double From, double Size) Vertical(string from, FillArea a, double top)
    {
        if (a.Page is not { } g) return (top, 0);
        var o = a.Origin.Y;
        return from switch
        {
            "page" => (-o, g.Height), "margin" => (g.Top - o, g.MarginHeight), "topMargin" => (-o, g.Top), "bottomMargin" => (g.Height - g.Bottom - o, g.Bottom),
            "insideMargin" => (-o, g.Top), "outsideMargin" => (g.Height - g.Bottom - o, g.Bottom), _ => (top, 0),
        };
    }

    public static Rect PlaceFrame(FrameProps f, double width, double height, FillArea a, double y)
    {
        // a drop cap belongs to its column whatever its anchor says
        var (hFrom, hSize) = Horizontal(f.DropCap is not null ? "column" : f.HAnchor switch { "page" => "page", "margin" => "margin", _ => "column" }, a);
        var (vFrom, vSize) = Vertical(f.VAnchor switch { "page" => "page", "margin" => "margin", _ => "paragraph" }, a, y);
        var x = f.XAlign switch
        {
            "center" => hFrom + (hSize - width) / 2, "right" or "outside" => hFrom + hSize - width, "left" or "inside" => hFrom,
            _ => f.DropCap == "margin" ? hFrom - width - f.HSpace / 20.0 : hFrom + (f.X ?? 0) / 20.0,
        };
        var top = f.YAlign switch { "center" => vFrom + (vSize - height) / 2, "bottom" or "outside" => vFrom + vSize - height, "top" or "inside" => vFrom, _ => vFrom + (f.Y ?? 0) / 20.0 };
        return new Rect(x, top, width, height);
    }

    public static Rect PlaceTable(TablePosition p, double width, double height, FillArea a, double y)
    {
        var (hFrom, hSize) = Horizontal(p.HAnchor switch { "page" => "page", "text" => "column", _ => "margin" }, a);
        var (vFrom, vSize) = Vertical(p.VAnchor switch { "page" => "page", "margin" => "margin", _ => "paragraph" }, a, y);
        var x = p.XAlign switch { "center" => hFrom + (hSize - width) / 2, "right" or "outside" => hFrom + hSize - width, "left" or "inside" => hFrom, _ => hFrom + p.X / 20.0 };
        var top = p.YAlign switch { "center" => vFrom + (vSize - height) / 2, "bottom" or "outside" => vFrom + vSize - height, "top" or "inside" => vFrom, _ => vFrom + p.Y / 20.0 };
        if (a.Page is { } page && p.VAnchor == "text" && height <= page.Height) top = Math.Min(top, page.Height - a.Origin.Y - height);
        return new Rect(x, top, width, height);
    }
}
