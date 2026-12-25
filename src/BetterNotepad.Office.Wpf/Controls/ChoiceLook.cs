using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;

namespace BetterNotepad.Office.Wpf.Controls;

/// <summary>How a choice of a gallery paints itself into its cell.</summary>
public abstract record ChoiceLook
{
    /// <param name="label">The choice's name.</param>
    /// <param name="box">The room inside the cell's border.</param>
    public abstract void Draw(DrawingContext dc, string label, Rect box, Skin skin, TextScale scale);

    /// <summary>In a list: the room at the start of the row for the picture, the name follows; 0 = only the name.</summary>
    public virtual double RowWidth => 0;

    protected static Color Rgb(Rgba c) => Color.FromRgb(c.R, c.G, c.B);
}

/// <summary>The name written the way the style writes (paragraph styles, cell styles).</summary>
public sealed record TextLook(string? Font = null, double Size = 11, bool Bold = false, bool Italic = false, bool Underline = false, Rgba? Color = null, Rgba? Fill = null, Rgba? Border = null) : ChoiceLook
{
    public bool Caps { get; init; }

    public bool Center { get; init; }

    public override void Draw(DrawingContext dc, string label, Rect box, Skin skin, TextScale scale)
    {
        if (Fill is { } fill || Border is not null)
        {
            var pen = Border is { } line ? new Pen(Skin.Solid(Rgb(line)), 1) : null;
            pen?.Freeze();
            dc.DrawRoundedRectangle(Fill is { } f ? Skin.Solid(Rgb(f)) : null, pen, new Rect(box.X + 0.5, box.Y + 0.5, box.Width - 1, box.Height - 1), 3, 3);
            box.Inflate(-4, 0);
        }
        // without a fill of its own the text lies on the ribbon: its color is moved until it can be read there
        var ground = Fill is { } g ? Rgb(g) : Skin.ColorOf(skin.Strip);
        var ink = Color is { } c ? Skin.Solid(Fill is null ? Readable(Rgb(c), ground) : Rgb(c)) : Fill is { } b ? Skin.Solid(b.Luma > 0.55 ? Colors.Black : Colors.White) : skin.Text;
        var face = new Typeface(new FontFamily((Font is null ? "" : Font + ", ") + "Segoe UI Variable Text, Segoe UI"), Italic ? FontStyles.Italic : FontStyles.Normal, Bold ? FontWeights.Bold : FontWeights.Normal, FontStretches.Normal);
        var text = Caps ? label.ToUpper(System.Globalization.CultureInfo.CurrentUICulture) : label;
        var size = Math.Clamp(Size * 96 / 72, 11, Math.Min(26, box.Height * 0.62));
        var t = Txt.Make(text, face, size, ink, scale);
        // a long name in a big style gets smaller before it gets cut
        while (t.WidthIncludingTrailingWhitespace > box.Width && size > 11) t.SetFontSize(size = Math.Max(11, size - 1));
        t.MaxTextWidth = Math.Max(1, box.Width);
        t.MaxLineCount = 1;
        t.Trimming = TextTrimming.CharacterEllipsis;
        if (Underline) t.SetTextDecorations(TextDecorations.Underline);
        if (Center) t.TextAlignment = TextAlignment.Center;
        Txt.Line(dc, t, box.X, box.Y + box.Height / 2, scale);
    }

    /// <summary>
    /// The color, lighter or darker as needed to be read on the ground: 4.5 : 1 on a light one, 7 : 1 on a dark one, where colored
    /// letters look duller. It keeps its hue: on a dark ground it first shines as bright as it can and only then turns towards white.
    /// </summary>
    internal static Color Readable(Color c, Color ground)
    {
        if (Luminance(ground) >= 0.2) return Towards(c, Colors.Black, 4.5);
        if (Contrast(c, ground) >= 7) return c;
        var (h, s, v) = ColorMixer.ToHsv(Rgba.From(255, c.R, c.G, c.B));
        for (; v < 1; v = Math.Min(1, v + 0.05))
            if (At(v) is var bright && Contrast(bright, ground) >= 7) return bright;
        return Towards(At(1), Colors.White, 7);

        Color At(double value) => Rgb(ColorMixer.FromHsv(h, s, value));

        Color Towards(Color from, Color to, double enough)
        {
            var r = from;
            for (var t = 0.0; t < 1 && Contrast(r, ground) < enough; t += 0.06) r = Mix(from, to, t);
            return r;
        }
    }

    internal static Color Mix(Color a, Color b, double t) => System.Windows.Media.Color.FromRgb((byte)(a.R + (b.R - a.R) * t), (byte)(a.G + (b.G - a.G) * t), (byte)(a.B + (b.B - a.B) * t));

    internal static double Contrast(Color a, Color b)
    {
        double x = Luminance(a), y = Luminance(b);
        return (Math.Max(x, y) + 0.05) / (Math.Min(x, y) + 0.05);
    }

    private static double Luminance(Color c)
    {
        return 0.2126 * L(c.R) + 0.7152 * L(c.G) + 0.0722 * L(c.B);

        static double L(byte v)
        {
            var s = v / 255.0;
            return s <= 0.03928 ? s / 12.92 : Math.Pow((s + 0.055) / 1.055, 2.4);
        }
    }
}

/// <summary>A small table in the colors of a table style; null = no fill / no line.</summary>
public sealed record TableLook(Rgba? Header, Rgba? Band, Rgba? Ground, Rgba? Line, Rgba Ink) : ChoiceLook
{
    /// <summary>Text color of the header row; null = <see cref="Ink"/>.</summary>
    public Rgba? HeaderInk { get; init; }

    public bool Grid { get; init; }

    public override void Draw(DrawingContext dc, string label, Rect box, Skin skin, TextScale scale)
    {
        const int rows = 5, columns = 5;
        double x = scale.Snap(box.X), y = scale.Snap(box.Y), px = 1 / scale.Dpi;
        double cw = Math.Floor(box.Width * scale.Dpi / columns) / scale.Dpi, ch = Math.Floor(box.Height * scale.Dpi / rows) / scale.Dpi, w = cw * columns, h = ch * rows;
        // table styles are meant for white paper: the preview is a piece of it
        dc.DrawRectangle(Ground is { } g ? Skin.Solid(Rgb(g)) : Brushes.White, null, new Rect(x, y, w, h));
        for (var r = 0; r < rows; r++)
        {
            if ((r == 0 ? Header : r % 2 == 1 ? Band : null) is { } fill) dc.DrawRectangle(Skin.Solid(Rgb(fill)), null, new Rect(x, y + r * ch, w, ch));
            var ink = Skin.Solid(Rgb(r == 0 ? HeaderInk ?? Ink : Ink));
            for (var c = 0; c < columns; c++) dc.DrawRectangle(ink, null, new Rect(scale.Snap(x + c * cw + cw * 0.25), scale.Snap(y + r * ch + ch / 2), scale.Snap(cw * 0.5), px));
        }
        if (Line is not { } line) return;
        var b = Skin.Solid(Rgb(line));
        for (var r = 0; r <= rows; r++)
            if (Grid || r is 0 or 1 or rows) dc.DrawRectangle(b, null, new Rect(x, r == rows ? y + h - px : y + r * ch, w, px));
        if (!Grid) return;
        for (var c = 0; c <= columns; c++) dc.DrawRectangle(b, null, new Rect(c == columns ? x + w - px : x + c * cw, y, px, h));
    }
}

/// <summary>Something laid out elsewhere (an equation, a picture) as a preview: shrunk to the cell when it is bigger, in the middle.</summary>
public sealed record PieceLook(IPiece Piece) : ChoiceLook
{
    public override void Draw(DrawingContext dc, string label, Rect box, Skin skin, TextScale scale)
    {
        const double px = 96.0 / 72;
        double w = Piece.Width * px, h = Piece.Height * px;
        if (w <= 0 || h <= 0) return;
        var k = Math.Min(1, Math.Min(box.Width / w, box.Height / h));
        dc.PushTransform(new MatrixTransform(k * px, 0, 0, k * px, scale.Snap(box.X + (box.Width - w * k) / 2), scale.Snap(box.Y + (box.Height - h * k) / 2)));
        Piece.Draw(dc);
        dc.Pop();
    }
}
