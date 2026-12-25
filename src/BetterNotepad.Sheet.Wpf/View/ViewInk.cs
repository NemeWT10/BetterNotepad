using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Sheet.Wpf.Drawing;

namespace BetterNotepad.Sheet.Wpf.View;

/// <summary>The theme's colors for everything around the cells (headings, selection, outlines of formula references), read once per theme.</summary>
internal sealed class ViewInk
{
    private readonly Dictionary<(Brush, double), Pen> _pens = [];

    private ViewInk(Func<string, Brush, Brush> r, bool lightPaper)
    {
        Head = r("Brush.BgAlt", Brushes.WhiteSmoke);
        Line = r("Brush.Border", Brushes.LightGray);
        LineStrong = r("Brush.BorderStrong", Brushes.Gray);
        Text = r("Brush.Text", Brushes.Black);
        Dim = r("Brush.TextDim", Brushes.DimGray);
        Faint = r("Brush.TextFaint", Brushes.Gray);
        Accent = r("Brush.Accent", Brushes.SeaGreen);
        AccentText = r("Brush.AccentText", Accent);
        AccentSoft = r("Brush.AccentSoft", Brushes.Honeydew);
        OnAccent = r("Brush.OnAccent", Brushes.White);
        Hover = r("Brush.SurfaceHover", Brushes.Gainsboro);
        Surface = r("Brush.Surface", Brushes.White);
        Danger = r("Brush.Danger", Brushes.Red);
        Mark = lightPaper ? r("Brush.AccentOnPaper", Accent) : Accent;
        var mark = Of(Mark);
        Fill = Ink.Brush(Rgba.From(0x24, mark.R, mark.G, mark.B));
        PaperDark = Of(r("Brush.Editor.Bg", Brushes.White));
        PaperText = Of(r("Brush.Editor.Text", Brushes.Black));
    }

    public Brush Head { get; }
    public Brush Line { get; }
    public Brush LineStrong { get; }
    public Brush Text { get; }
    public Brush Dim { get; }
    public Brush Faint { get; }
    /// <summary>For the headings; over the cells it is <see cref="Mark"/>.</summary>
    public Brush Accent { get; }

    /// <summary>Selection, frames and handles over the cells: on white paper the accent that shows there (a white one would vanish).</summary>
    public Brush Mark { get; }

    public Brush AccentText { get; }
    public Brush AccentSoft { get; }
    public Brush OnAccent { get; }
    public Brush Hover { get; }
    public Brush Surface { get; }
    public Brush Danger { get; }

    /// <summary>Over selected cells: they shine through.</summary>
    public Brush Fill { get; }

    public Rgba PaperDark { get; }
    public Rgba PaperText { get; }

    /// <summary>Colors of the references in a formula, in the order they appear.</summary>
    public static readonly Rgba[] References = [new(0xFF2F74D0), new(0xFFC2433B), new(0xFF7A4CC2), new(0xFF2B8A4B), new(0xFFC2318F), new(0xFFC77412), new(0xFF16889B)];

    public static ViewInk Load(FrameworkElement el, bool lightPaper) => new((key, fallback) => el.TryFindResource(key) as Brush ?? fallback, lightPaper);

    public Pen Pen(Brush b, double width)
    {
        if (_pens.TryGetValue((b, width), out var p)) return p;
        p = new Pen(b, width);
        p.Freeze();
        return _pens[(b, width)] = p;
    }

    private static Rgba Of(Brush b) => b switch
    {
        SolidColorBrush s => Ink.ToRgba(s.Color),
        GradientBrush { GradientStops.Count: > 0 } g => Ink.ToRgba(g.GradientStops[0].Color),
        _ => new Rgba(0xFF808080),
    };
}
