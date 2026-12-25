using System.Windows.Media;
using BetterNotepad.Office.Drawing;

namespace BetterNotepad.Sheet.Wpf.Drawing;

/// <summary>
/// The colors cells are drawn with. A sheet is white paper in every theme; a dark sheet keeps the hue of each color and turns its
/// lightness around, so a file made for white paper stays readable.
/// </summary>
internal sealed class SheetInk
{
    public static readonly SheetInk Light = new(false, Rgba.White, Rgba.Black, new Rgba(0xFFE1E1E1));

    private readonly Dictionary<uint, Rgba> _turned = [];

    public SheetInk(bool dark, Rgba paper, Rgba text, Rgba grid)
    {
        IsDark = dark;
        Paper = paper;
        Text = text;
        Grid = grid;
    }

    public bool IsDark { get; }

    public Rgba Paper { get; }

    /// <summary>Automatic text and line color.</summary>
    public Rgba Text { get; }

    public Rgba Grid { get; }

    public Brush PaperBrush => Ink.Brush(Paper);

    /// <summary>A color of the file as it is shown on this paper.</summary>
    public Rgba Map(Rgba c)
    {
        if (!IsDark) return c;
        if (_turned.TryGetValue(c.Value, out var t)) return t;
        var (h, s, l) = ColorMath.ToHsl(c);
        var paper = ColorMath.ToHsl(Paper).L;
        // white → paper, black → nearly white, middle tones move a little
        t = ColorMath.FromHsl(h, s * (0.55 + 0.45 * Math.Abs(l - 0.5) * 2 < 0.8 ? 0.9 : 1), paper + (1 - l) * (0.94 - paper), c.A / 255.0);
        return _turned[c.Value] = t;
    }
}
