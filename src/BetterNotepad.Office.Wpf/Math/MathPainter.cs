using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Fonts;

namespace BetterNotepad.Office.Wpf.Equations;

/// <summary>Collects what a laid out equation consists of — glyph runs, bars, lines — so that drawing it again costs next to nothing.</summary>
internal sealed class MathPainter
{
    private readonly List<Action<DrawingContext>> _done = [];
    private readonly Dictionary<Color, Brush> _brushes = [];
    private readonly List<ushort> _glyphs = [];
    private readonly List<double> _x = [];
    private readonly List<int> _codes = [];
    private FontFace? _face;
    private double _size, _y;
    private Color _color;
    private double _fade = 1;

    public bool ShowsPlaceholders { get; init; } = true;

    /// <summary>Phantoms are drawn pale (while editing) instead of not at all.</summary>
    public bool ShowsHidden { get; init; }

    /// <param name="code">The character it shows, for text taken from the drawing (printing to PDF); 0 = unknown.</param>
    public void Glyph(FontFace face, ushort glyph, double size, Color color, double x, double y, int code = 0)
    {
        color = Fade(color);
        if (_glyphs.Count > 0 && (!ReferenceEquals(face, _face) || size != _size || color != _color || Math.Abs(y - _y) > 1e-6 || x < _x[^1])) Flush();
        if (_glyphs.Count == 0)
        {
            _face = face;
            _size = size;
            _color = color;
            _y = y;
        }
        _glyphs.Add(glyph);
        _x.Add(x);
        _codes.Add(code);
    }

    private void Flush()
    {
        if (_glyphs.Count == 0) return;
        var advances = new double[_glyphs.Count];
        for (var i = 0; i < advances.Length - 1; i++) advances[i] = _x[i + 1] - _x[i];
        advances[^1] = _face!.Advance(_glyphs[^1]) * _size;
        // equations are drawn at any zoom: ideal layout, no snapping to pixels
        var letters = new List<char>(_codes.Count);
        var clusters = new List<ushort>(_codes.Count);
        for (var i = 0; i < _codes.Count; i++)
            foreach (var c in _codes[i] > 0 ? char.ConvertFromUtf32(_codes[i]) : "\uFFFD")
            {
                letters.Add(c);
                clusters.Add((ushort)i);
            }
        var run = new GlyphRun(_face.Glyphs, 0, false, _size, 1, _glyphs.ToArray(), new Point(_x[0], _y), advances, null, letters.ToArray(), null, clusters.ToArray(), null, null);
        var brush = Brush(_color);
        _done.Add(dc => dc.DrawGlyphRun(brush, run));
        _glyphs.Clear();
        _x.Clear();
        _codes.Clear();
    }

    public void Rule(Rect r, Color color)
    {
        Flush();
        var brush = Brush(Fade(color));
        _done.Add(dc => dc.DrawRectangle(brush, null, r));
    }

    public void Stroke(Point from, Point to, double thickness, Color color)
    {
        Flush();
        var pen = new Pen(Brush(Fade(color)), thickness);
        pen.Freeze();
        _done.Add(dc => dc.DrawLine(pen, from, to));
    }

    public void Frame(Rect r, Color color)
    {
        Flush();
        var pen = new Pen(Brush(Fade(color)), 0.5) { DashStyle = new DashStyle([2, 2], 0) };
        pen.Freeze();
        _done.Add(dc => dc.DrawRectangle(null, pen, r));
    }

    public void Faded(Action paint)
    {
        var before = _fade;
        _fade *= 0.35;
        paint();
        _fade = before;
    }

    public Action<DrawingContext>[] Finish()
    {
        Flush();
        return [.. _done];
    }

    private Color Fade(Color c) => _fade == 1 ? c : Color.FromArgb((byte)(c.A * _fade), c.R, c.G, c.B);

    private Brush Brush(Color c)
    {
        if (_brushes.TryGetValue(c, out var b)) return b;
        b = new SolidColorBrush(c);
        b.Freeze();
        return _brushes[c] = b;
    }

    /// <summary>Word's highlighter names, or RRGGBB of a shading.</summary>
    public static Color? Highlight(string name) => name switch
    {
        "yellow" => Colors.Yellow, "green" => Colors.Lime, "cyan" => Colors.Cyan, "magenta" => Colors.Magenta, "blue" => Colors.Blue, "red" => Colors.Red, "darkBlue" => Colors.Navy,
        "darkCyan" => Colors.Teal, "darkGreen" => Colors.Green, "darkMagenta" => Colors.Purple, "darkRed" => Colors.Maroon, "darkYellow" => Colors.Olive, "darkGray" => Colors.Gray,
        "lightGray" => Colors.Silver, "black" => Colors.Black, "white" => Colors.White, _ => Hex(name),
    };

    public static Color? Hex(string? s) => s is { Length: 6 } && uint.TryParse(s, System.Globalization.NumberStyles.AllowHexSpecifier, null, out var v)
        ? Color.FromRgb((byte)(v >> 16), (byte)(v >> 8), (byte)v) : null;
}
