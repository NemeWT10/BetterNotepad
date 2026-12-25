using System.Globalization;
using System.Windows;
using System.Windows.Media;

namespace BetterNotepad.Slides.Wpf.Show.Engine;

/// <summary>A motion path ("M 0 0 L 0.25 -0.1 C … Z E"): the way in shares of the slide from where the shape stands, walked at an even speed.</summary>
internal sealed class MotionPath
{
    private const int StepsOfCurve = 32;

    private readonly Point[] _points;
    private readonly double[] _lengths;

    private MotionPath(List<Point> points)
    {
        _points = [.. points];
        _lengths = new double[_points.Length];
        // PowerPoint measures along the slide as it is seen; with the usual proportions this is close enough and needs no size
        for (var i = 1; i < _points.Length; i++) _lengths[i] = _lengths[i - 1] + new Vector((_points[i].X - _points[i - 1].X) * 16, (_points[i].Y - _points[i - 1].Y) * 9).Length;
    }

    public Point At(double share)
    {
        if (_points.Length == 0) return default;
        var way = Math.Clamp(share, 0, 1) * _lengths[^1];
        if (way >= _lengths[^1]) return _points[^1];
        var i = Array.BinarySearch(_lengths, way);
        if (i >= 0) return _points[i];
        i = ~i;
        var t = (way - _lengths[i - 1]) / (_lengths[i] - _lengths[i - 1]);
        return new Point(_points[i - 1].X + (_points[i].X - _points[i - 1].X) * t, _points[i - 1].Y + (_points[i].Y - _points[i - 1].Y) * t);
    }

    /// <summary>For drawing it (in shares of the slide).</summary>
    public IReadOnlyList<Point> Points => _points;

    public static MotionPath? Parse(string text)
    {
        var words = text.Replace(',', ' ').Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
        var points = new List<Point>();
        Point at = default, first = default;
        var op = 'M';
        var i = 0;
        while (i < words.Length)
        {
            var w = words[i];
            if (char.IsLetter(w[0]))
            {
                op = w[0];
                // "M0" is written without a space now and then
                if (w.Length > 1) words[i] = w[1..];
                else i++;
                if (char.ToUpperInvariant(op) == 'Z')
                {
                    points.Add(at = first);
                    continue;
                }
                if (char.ToUpperInvariant(op) == 'E') break;
                continue;
            }
            var relative = char.IsLower(op);
            var origin = relative ? at : default;
            switch (char.ToUpperInvariant(op))
            {
                case 'M' when Take(out var p):
                    at = first = p;
                    points.Add(at);
                    op = relative ? 'l' : 'L';
                    break;
                case 'L' when Take(out var p):
                    points.Add(at = p);
                    break;
                case 'C' when Take(out var a) && Take(out var b) && Take(out var c):
                    for (var k = 1; k <= StepsOfCurve; k++)
                    {
                        double t = (double)k / StepsOfCurve, u = 1 - t;
                        points.Add(new Point(u * u * u * at.X + 3 * u * u * t * a.X + 3 * u * t * t * b.X + t * t * t * c.X, u * u * u * at.Y + 3 * u * u * t * a.Y + 3 * u * t * t * b.Y + t * t * t * c.Y));
                    }
                    at = c;
                    break;
                default: return points.Count > 1 ? new MotionPath(points) : null;
            }

            bool Take(out Point p)
            {
                p = default;
                if (i + 1 >= words.Length || !Number(words[i], out var x) || !Number(words[i + 1], out var y)) return false;
                i += 2;
                p = new Point(origin.X + x, origin.Y + y);
                return true;
            }
        }
        return points.Count > 0 ? new MotionPath(points) : null;

        static bool Number(string s, out double v) => double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out v) && double.IsFinite(v);
    }
}
