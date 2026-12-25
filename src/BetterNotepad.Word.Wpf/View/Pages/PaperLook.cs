using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Word.Wpf.Rendering;

namespace BetterNotepad.Word.Wpf.View.Pages;

/// <summary>The colors of the paper: white, or dark in the tones of the theme (on the screen only).</summary>
internal sealed class PaperLook
{
    private PaperLook(bool dark, Color paper, Color edge, Color shadow, double strength, PageRenderOptions options)
    {
        IsDark = dark;
        PaperColor = paper;
        Paper = Skin.Solid(paper);
        Edge = Skin.Solid(edge);
        Shadow = shadow;
        ShadowStrength = strength;
        Options = options;
        Veil = Skin.Solid(Color.FromArgb(0x96, paper.R, paper.G, paper.B));
    }

    public bool IsDark { get; }
    public Color PaperColor { get; }
    public Brush Paper { get; }
    public Brush Edge { get; }
    public Color Shadow { get; }
    public double ShadowStrength { get; }
    public PageRenderOptions Options { get; }
    /// <summary>Laid over the part of the page that is not being edited.</summary>
    public Brush Veil { get; }

    public static PaperLook Of(Skin skin, bool dark, Color? ground)
    {
        dark &= skin.IsDark;
        if (!dark) return new PaperLook(false, ground ?? Colors.White, skin.IsDark ? Color.FromArgb(0x40, 0, 0, 0) : Color.FromArgb(0x24, 0, 0, 0), skin.IsDark ? Colors.Black : skin.Shadow, skin.IsDark ? 0.34 : 0.10, PageRenderOptions.Default);
        var paper = Mix(Skin.ColorOf(skin.Surface), Skin.ColorOf(skin.Text), 0.025);
        return new PaperLook(true, paper, Skin.ColorOf(skin.BorderStrong), Colors.Black, 0.30, new PageRenderOptions { Recolor = new Flip(paper).Change, Paper = paper });
    }

    private static Color Mix(Color a, Color b, double t) => Color.FromRgb((byte)(a.R + (b.R - a.R) * t), (byte)(a.G + (b.G - a.G) * t), (byte)(a.B + (b.B - a.B) * t));

    /// <summary>Turns lightness around and keeps the hue: black text becomes light, a pale table fill a deep one, white the paper itself.</summary>
    private sealed class Flip(Color paper)
    {
        private readonly double _low = Lightness(paper);

        public Color Change(Color c)
        {
            double r = c.R / 255.0, g = c.G / 255.0, b = c.B / 255.0, max = Math.Max(r, Math.Max(g, b)), min = Math.Min(r, Math.Min(g, b)), l = (max + min) / 2, d = max - min;
            // white, and the grays next to it, take the tint of the paper
            if (d < 0.02)
            {
                var t = Math.Pow(1 - l, 0.8) * 0.92;
                return Color.FromArgb(c.A, Up(paper.R, t), Up(paper.G, t), Up(paper.B, t));
            }
            double s = d / (1 - Math.Abs(2 * l - 1)), h = max == r ? (g - b) / d % 6 : max == g ? (b - r) / d + 2 : (r - g) / d + 4;
            var to = _low + (0.92 - _low) * Math.Pow(1 - l, 0.75);
            // strong colors on a dark ground glow: a little less of them
            // (and pale fills must stay quiet grounds for text)
            s *= l > 0.7 ? 0.5 : 0.82;
            double chroma = (1 - Math.Abs(2 * to - 1)) * s, x = chroma * (1 - Math.Abs(((h % 2) + 2) % 2 - 1)), m = to - chroma / 2;
            if (h < 0) h += 6;
            var (rr, gg, bb) = (int)h switch { 0 => (chroma, x, 0.0), 1 => (x, chroma, 0.0), 2 => (0.0, chroma, x), 3 => (0.0, x, chroma), 4 => (x, 0.0, chroma), _ => (chroma, 0.0, x) };
            return Color.FromArgb(c.A, B(rr + m), B(gg + m), B(bb + m));

            static byte Up(byte from, double t) => (byte)Math.Clamp(from + (255 - from) * t, 0, 255);

            static byte B(double v) => (byte)Math.Clamp(Math.Round(v * 255), 0, 255);
        }

        private static double Lightness(Color c) => (Math.Max(c.R, Math.Max(c.G, c.B)) + Math.Min(c.R, Math.Min(c.G, c.B))) / 510.0;
    }
}
