using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Drawing;

namespace BetterNotepad.Slides.Wpf.Show;

/// <summary>What the pointer does during the show.</summary>
public enum ShowTool { Arrow, Laser, Pen, Highlighter, Eraser }

/// <summary>A line the speaker draws on a slide, in points of the slide.</summary>
internal sealed class InkStroke(bool marker, Color color, double width)
{
    private readonly List<Point> _points = [];

    /// <summary>A broad, see-through one.</summary>
    public bool IsMarker => marker;
    public Color Color => color;
    public double Width => width;
    public IReadOnlyList<Point> Points => _points;

    public bool Add(Point p)
    {
        if (_points.Count > 0 && (p - _points[^1]).LengthSquared < 0.3) return false;
        _points.Add(p);
        return true;
    }

    /// <summary>Smooth: the corners between the measured places are rounded off.</summary>
    public void Draw(DrawingContext dc)
    {
        if (_points.Count == 0) return;
        var brush = new SolidColorBrush(marker ? Color.FromArgb(0x70, color.R, color.G, color.B) : color).Frozen();
        if (_points.Count == 1)
        {
            dc.DrawEllipse(brush, null, _points[0], width / 2, width / 2);
            return;
        }
        var g = new StreamGeometry();
        using (var c = g.Open())
        {
            c.BeginFigure(_points[0], false, false);
            for (var i = 1; i + 1 < _points.Count; i++) c.QuadraticBezierTo(_points[i], new Point((_points[i].X + _points[i + 1].X) / 2, (_points[i].Y + _points[i + 1].Y) / 2), true, true);
            c.LineTo(_points[^1], true, true);
        }
        dc.DrawGeometry(null, new Pen(brush, width) { StartLineCap = marker ? PenLineCap.Flat : PenLineCap.Round, EndLineCap = marker ? PenLineCap.Flat : PenLineCap.Round, LineJoin = PenLineJoin.Round }.Frozen(), g.Frozen());
    }

    public bool IsNear(Point p, double distance)
    {
        distance += width / 2;
        if (_points.Count == 1) return (p - _points[0]).Length <= distance;
        for (var i = 1; i < _points.Count; i++)
        {
            Vector way = _points[i] - _points[i - 1], to = p - _points[i - 1];
            var t = way.LengthSquared > 0 ? Math.Clamp(to * way / way.LengthSquared, 0, 1) : 0;
            if ((to - way * t).Length <= distance) return true;
        }
        return false;
    }
}

/// <summary>What was drawn on the slides during this show. It lives as long as the show and is never saved.</summary>
internal sealed class ShowInk
{
    private readonly Dictionary<string, List<InkStroke>> _slides = new(StringComparer.Ordinal);

    public bool IsShown { get; private set; } = true;

    /// <summary>A stroke grew (null = strokes came or went).</summary>
    public event Action<InkStroke?>? Changed;

    public IReadOnlyList<InkStroke> On(string slide) => _slides.TryGetValue(slide, out var list) ? list : [];

    public bool Any => _slides.Values.Any(static l => l.Count > 0);

    public InkStroke Begin(string slide, bool marker, Color color, double width, Point at)
    {
        if (!_slides.TryGetValue(slide, out var list)) _slides[slide] = list = [];
        var s = new InkStroke(marker, color, width);
        s.Add(at);
        list.Add(s);
        IsShown = true;
        Changed?.Invoke(null);
        return s;
    }

    public void Continue(InkStroke s, Point to)
    {
        if (s.Add(to)) Changed?.Invoke(s);
    }

    public bool Erase(string slide, Point at, double distance)
    {
        if (!_slides.TryGetValue(slide, out var list) || list.RemoveAll(s => s.IsNear(at, distance)) == 0) return false;
        Changed?.Invoke(null);
        return true;
    }

    public void Clear(string slide)
    {
        if (_slides.Remove(slide)) Changed?.Invoke(null);
    }

    public void Toggle()
    {
        IsShown = !IsShown;
        Changed?.Invoke(null);
    }
}
