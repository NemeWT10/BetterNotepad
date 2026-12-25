using System.Windows;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Wpf.Layout;

/// <summary>The frame around a page (w:pgBorders).</summary>
internal static class PageBorders
{
    public static void Add(PageBuilder page, SectionProps s, PageFrame f, bool firstOfSection, double bodyTop, double bodyBottom)
    {
        if (s.PageBorders is not { } b || s.PageBordersOn == "firstPage" && !firstOfSection || s.PageBordersOn == "notFirstPage" && firstOfSection) return;
        var fromPage = s.PageBordersFrom == "page";
        double l = fromPage ? Space(b.Left) : f.Left - Space(b.Left) - Thick(b.Left), r = fromPage ? f.Width - Space(b.Right) : f.Width - f.Right + Space(b.Right) + Thick(b.Right);
        double t = fromPage ? Space(b.Top) : bodyTop - Space(b.Top) - Thick(b.Top), u = fromPage ? f.Height - Space(b.Bottom) : bodyBottom + Space(b.Bottom) + Thick(b.Bottom);
        if (b.Top is { Visible: true } top) Line(top, new Rect(l, t, r - l, Thick(top)));
        if (b.Bottom is { Visible: true } bottom) Line(bottom, new Rect(l, u - Thick(bottom), r - l, Thick(bottom)));
        if (b.Left is { Visible: true } left) Line(left, new Rect(l, t, Thick(left), u - t));
        if (b.Right is { Visible: true } right) Line(right, new Rect(r - Thick(right), t, Thick(right), u - t));

        void Line(WBorder w, Rect area) => page.Decorations.Add(new Decoration(area, w.Color.Rgb ?? Rgba.Black, w.Style, true));
    }

    private static double Space(WBorder? b) => b?.Space ?? 0;

    private static double Thick(WBorder? b) => BorderMath.Thickness(b);
}
