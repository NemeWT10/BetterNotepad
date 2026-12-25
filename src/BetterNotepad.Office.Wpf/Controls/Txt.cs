using System.Globalization;
using System.Windows;
using System.Windows.Media;

namespace BetterNotepad.Office.Wpf.Controls;

/// <summary>What text looks and measures like in a window: its scale and glyph positioning mode.</summary>
public readonly record struct TextScale(double Dpi, TextFormattingMode Mode)
{
    public static TextScale Of(Visual v) => new(VisualTreeHelper.GetDpi(v).PixelsPerDip, TextOptions.GetTextFormattingMode(v));

    /// <summary>The nearest position on a device pixel.</summary>
    public double Snap(double v) => Math.Round(v * Dpi, MidpointRounding.AwayFromZero) / Dpi;
}

/// <summary>Text of the self-drawn controls: one font, few sizes, measured widths kept because every layout pass asks for the same labels.</summary>
public static class Txt
{
    /// <summary>Sizes used across the ribbon and its popups.</summary>
    public const double Label = 12, Small = 11, Tab = 12.5;

    public static readonly FontFamily Ui = new("Segoe UI Variable Text, Segoe UI");
    private static readonly Typeface Regular = new(Ui, FontStyles.Normal, FontWeights.Normal, FontStretches.Normal), Semi = new(Ui, FontStyles.Normal, FontWeights.SemiBold, FontStretches.Normal);
    private static readonly Dictionary<(string Text, double Size, bool Semi, TextScale Scale), double> Widths = [];

    public static FormattedText Make(string text, double size, Brush brush, TextScale scale, bool semi = false, double maxWidth = 0, TextAlignment align = TextAlignment.Left) =>
        Make(text, semi ? Semi : Regular, size, brush, scale, maxWidth, align);

    public static FormattedText Make(string text, Typeface face, double size, Brush brush, TextScale scale, double maxWidth = 0, TextAlignment align = TextAlignment.Left)
    {
        var t = new FormattedText(text, CultureInfo.CurrentUICulture, FlowDirection.LeftToRight, face, size, brush, null, scale.Mode, scale.Dpi <= 0 ? 1 : scale.Dpi);
        if (maxWidth > 0)
        {
            t.MaxTextWidth = Math.Max(1, maxWidth);
            t.MaxLineCount = 1;
            t.Trimming = TextTrimming.CharacterEllipsis;
        }
        t.TextAlignment = align;
        return t;
    }

    /// <summary>The advance width of one line, rounded up to whole units (a label never gets trimmed by a fraction).</summary>
    public static double Width(string text, double size, TextScale scale, bool semi = false)
    {
        if (text.Length == 0) return 0;
        lock (Widths) // the warm-up measures on a thread of its own
        {
            if (Widths.TryGetValue((text, size, semi, scale), out var w)) return w;
            if (Widths.Count > 4000) Widths.Clear();
            return Widths[(text, size, semi, scale)] = Math.Ceiling(Make(text, size, Brushes.Black, scale, semi).WidthIncludingTrailingWhitespace);
        }
    }

    /// <summary>A label in at most two lines, broken where the wider line is shortest; a short one ("Z lewej") stays whole.</summary>
    public static (string First, string? Second) TwoLines(string text, double size, TextScale scale)
    {
        if (Width(text, size, scale) <= 54) return (text, null);
        var best = (First: text, Second: (string?)null);
        var width = double.MaxValue;
        for (var i = text.IndexOf(' '); i > 0; i = text.IndexOf(' ', i + 1))
        {
            string a = text[..i], b = text[(i + 1)..];
            var w = Math.Max(Width(a, size, scale), Width(b, size, scale));
            if (w >= width) continue;
            width = w;
            best = (a, b);
        }
        return best;
    }

    /// <summary>Draws one line with its text box centered on <paramref name="centerY"/>, on whole pixels.</summary>
    public static void Line(DrawingContext dc, FormattedText t, double x, double centerY, TextScale scale) => dc.DrawText(t, new Point(scale.Snap(x), scale.Snap(centerY - t.Height / 2)));
}
