using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Drawing;

namespace BetterNotepad.Office.Wpf.Charts;

/// <summary>A few words in a chart: broken into lines, measured, drawn upright or turned.</summary>
internal sealed class ChartLabel
{
    private readonly List<TextLine> _lines = [];
    private readonly RichText? _rich;

    public double Width { get; }
    public double Height { get; }

    /// <summary>The number of lines; a word wider than the room stays whole.</summary>
    public int Lines => Math.Max(_lines.Count, 1);

    /// <summary>A label broken at blanks into lines no wider than <paramref name="maxWidth"/>.</summary>
    public ChartLabel(string text, TextLook look, double maxWidth = double.PositiveInfinity)
    {
        var face = look.Face;
        var brush = Paint.Solid(look.Color);
        foreach (var line in text.Split('\n'))
        {
            if (double.IsPositiveInfinity(maxWidth) || TextLine.Measure(line, face, look.Size) <= maxWidth)
            {
                Add(line);
                continue;
            }
            var current = "";
            foreach (var word in line.Split(' '))
            {
                var next = current.Length == 0 ? word : current + " " + word;
                if (current.Length > 0 && TextLine.Measure(next, face, look.Size) > maxWidth)
                {
                    Add(current);
                    current = word;
                }
                else current = next;
            }
            Add(current);
        }
        Width = _lines.Max(l => l.Width);
        Height = _lines.Sum(l => l.LineHeight);

        void Add(string s) => _lines.Add(TextLine.Of(s, face, look.Size, brush));
    }

    /// <summary>Formatted text (typed titles and labels).</summary>
    public ChartLabel(RichText rich)
    {
        _rich = rich;
        Width = rich.NaturalWidth;
        Height = rich.Height;
    }

    /// <summary>Draws the box of the label with its top left corner at (x, y); <paramref name="align"/> places the lines inside: 0 left, 0.5 middle, 1 right.</summary>
    public void Draw(DrawingContext dc, double x, double y, double align = 0.5)
    {
        if (_rich is not null)
        {
            // the rich text was centered in a room as wide as it was given
            dc.PushTransform(new TranslateTransform(x - (_rich.Width - Width) / 2, y).Frozen());
            _rich.Draw(dc);
            dc.Pop();
            return;
        }
        foreach (var l in _lines)
        {
            l.Draw(dc, x + (Width - l.Width) * align, y + (l.LineHeight - l.Ascent - l.Descent) / 2 + l.Ascent);
            y += l.LineHeight;
        }
    }

    /// <summary>Draws turned by <paramref name="degrees"/> (clockwise), the middle of the label at (cx, cy).</summary>
    public void DrawTurned(DrawingContext dc, double cx, double cy, double degrees)
    {
        if (degrees == 0)
        {
            Draw(dc, cx - Width / 2, cy - Height / 2);
            return;
        }
        var m = Matrix.Identity;
        m.Translate(-Width / 2, -Height / 2);
        m.Rotate(degrees);
        m.Translate(cx, cy);
        dc.PushTransform(new MatrixTransform(m).Frozen());
        Draw(dc, 0, 0);
        dc.Pop();
    }

    /// <summary>The upright box a turned label takes.</summary>
    public Size Turned(double degrees)
    {
        double a = degrees * Math.PI / 180, c = Math.Abs(Math.Cos(a)), s = Math.Abs(Math.Sin(a));
        return new Size(Width * c + Height * s, Width * s + Height * c);
    }
}
