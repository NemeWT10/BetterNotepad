using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Drawing;

namespace BetterNotepad.Slides.Wpf.Rendering;

/// <summary>
/// How much of each point of an area is covered, 0 … 1: what soft shadows, glows, soft edges and bevels are made from. Drawn and blurred
/// here, without a graphics card or a window, so any thread can do it.
/// </summary>
internal sealed class AlphaMap
{
    private const int LargestSide = 2200;
    private const double MostPixels = 2_400_000;
    private const int Rows = 4; // samples of a pixel from top to bottom; across, the cover is exact

    private readonly float[] _a;

    private AlphaMap(Rect area, double scale, int width, int height, float[]? a = null) => (Area, Scale, Width, Height, _a) = (area, scale, width, height, a ?? new float[width * height]);

    /// <summary>The place it covers, in points.</summary>
    public Rect Area { get; }

    /// <summary>Pixels per point.</summary>
    public double Scale { get; }
    public int Width { get; }
    public int Height { get; }

    public float[] Values => _a;

    /// <param name="scale">Wanted pixels per point; large areas get fewer.</param>
    public static AlphaMap Of(Rect area, double scale)
    {
        double w = Math.Max(area.Width, 0.1), h = Math.Max(area.Height, 0.1);
        scale = Math.Min(Math.Min(scale, LargestSide / Math.Max(w, h)), Math.Sqrt(MostPixels / (w * h)));
        int pw = Math.Max((int)Math.Ceiling(w * scale), 1), ph = Math.Max((int)Math.Ceiling(h * scale), 1);
        return new AlphaMap(new Rect(area.X, area.Y, pw / scale, ph / scale), scale, pw, ph);
    }

    /// <summary>An empty map of the same area.</summary>
    public static AlphaMap Like(AlphaMap other) => new(other.Area, other.Scale, other.Width, other.Height);

    // ───────────── drawing ─────────────

    /// <summary>Adds a filled shape; what is covered already stays covered.</summary>
    /// <param name="to">From the shape's measures to the map's.</param>
    public void Add(Geometry geometry, Matrix to, double opacity = 1)
    {
        if (opacity <= 0 || geometry.IsEmpty()) return;
        var tolerance = 0.12 / (Scale * Math.Max(Math.Sqrt(Math.Abs(to.Determinant)), 1e-6));
        var path = geometry.GetFlattenedPathGeometry(tolerance, ToleranceType.Absolute);
        to.Append(new Matrix(Scale, 0, 0, Scale, -Area.X * Scale, -Area.Y * Scale));
        if (path.Transform is { } own && !own.Value.IsIdentity) to = own.Value * to;

        var edges = new List<Edge>();
        foreach (var f in path.Figures)
        {
            if (!f.IsFilled) continue;
            var start = to.Transform(f.StartPoint);
            var at = start;
            foreach (var s in f.Segments)
                switch (s)
                {
                    case LineSegment l: Edge(l.Point); break;
                    case PolyLineSegment p:
                        foreach (var q in p.Points) Edge(q);
                        break;
                }
            Line(at, start);

            void Edge(Point p)
            {
                var next = to.Transform(p);
                Line(at, next);
                at = next;
            }
        }
        Fill(edges, path.FillRule == FillRule.EvenOdd, (float)Math.Min(opacity, 1));

        void Line(Point a, Point b)
        {
            if (a.Y == b.Y || !double.IsFinite(a.X + a.Y + b.X + b.Y)) return;
            edges.Add(a.Y < b.Y ? new Edge(a.X, a.Y, b.X, b.Y, 1) : new Edge(b.X, b.Y, a.X, a.Y, -1));
        }
    }

    private readonly record struct Edge(double X1, double Y1, double X2, double Y2, int Way);

    private void Fill(List<Edge> edges, bool evenOdd, float opacity)
    {
        if (edges.Count == 0) return;
        edges.Sort(static (a, b) => a.Y1.CompareTo(b.Y1));
        var active = new List<Edge>();
        var crossings = new List<(double X, int Way)>();
        var row = new float[Width + 1];
        var next = 0;
        int first = Math.Clamp((int)Math.Floor(edges[0].Y1), 0, Height), last = Math.Clamp((int)Math.Ceiling(edges.Max(static e => e.Y2)), 0, Height);
        for (var y = first; y < last; y++)
        {
            var any = false;
            for (var k = 0; k < Rows; k++)
            {
                var at = y + (k + 0.5) / Rows;
                while (next < edges.Count && edges[next].Y1 <= at) active.Add(edges[next++]);
                active.RemoveAll(e => e.Y2 <= at);
                if (active.Count == 0) continue;
                crossings.Clear();
                foreach (var e in active) crossings.Add((e.X1 + (at - e.Y1) * (e.X2 - e.X1) / (e.Y2 - e.Y1), e.Way));
                crossings.Sort(static (a, b) => a.X.CompareTo(b.X));
                var wind = 0;
                for (var i = 0; i + 1 < crossings.Count; i++)
                {
                    wind += evenOdd ? 1 : crossings[i].Way;
                    if (evenOdd ? (wind & 1) == 0 : wind == 0) continue;
                    any |= Span(row, crossings[i].X, crossings[i + 1].X);
                }
            }
            if (!any) continue;
            for (int x = 0, o = y * Width; x < Width; x++, o++)
            {
                var c = Math.Min(row[x], 1) * opacity;
                if (c > _a[o]) _a[o] = c;
            }
            Array.Clear(row);
        }
    }

    private bool Span(float[] row, double from, double to)
    {
        from = Math.Max(from, 0);
        to = Math.Min(to, Width);
        if (to <= from) return false;
        const float one = 1f / Rows;
        int a = (int)from, b = (int)to;
        if (a == b) row[a] += (float)(to - from) * one;
        else
        {
            row[a] += (float)(a + 1 - from) * one;
            for (var x = a + 1; x < b; x++) row[x] += one;
            if (b < Width) row[b] += (float)(to - b) * one;
        }
        return true;
    }

    /// <summary>Adds the opaque parts of a picture.</summary>
    /// <param name="place">Where the whole picture goes, in the shape's measures.</param>
    /// <param name="within">Only what this map covers too.</param>
    public void Add(BitmapSource image, Rect place, Matrix to, AlphaMap within)
    {
        if (!to.HasInverse || place.Width <= 0 || place.Height <= 0) return;
        var src = image.Format == PixelFormats.Pbgra32 || image.Format == PixelFormats.Bgra32 ? image : new FormatConvertedBitmap(image, PixelFormats.Bgra32, null, 0);
        int w = src.PixelWidth, h = src.PixelHeight;
        var d = new byte[w * h * 4];
        src.CopyPixels(d, w * 4, 0);
        to.Invert();
        for (var y = 0; y < Height; y++)
            for (var x = 0; x < Width; x++)
            {
                var o = y * Width + x;
                if (within._a[o] <= 0) continue;
                var p = to.Transform(new Point(Area.X + (x + 0.5) / Scale, Area.Y + (y + 0.5) / Scale));
                double u = (p.X - place.X) / place.Width * w, v = (p.Y - place.Y) / place.Height * h;
                if (u < 0 || v < 0 || u >= w || v >= h) continue;
                _a[o] = Math.Max(_a[o], within._a[o] * d[((int)v * w + (int)u) * 4 + 3] / 255f);
            }
    }

    /// <summary>Whether a kind of bitmap can have see-through places at all.</summary>
    public static bool HasAlpha(BitmapSource image) =>
        image.Format == PixelFormats.Bgra32 || image.Format == PixelFormats.Pbgra32 || image.Format == PixelFormats.Rgba64 || image.Format == PixelFormats.Prgba64 || image.Palette?.Colors.Any(static c => c.A < 255) == true;

    // ───────────── changing ─────────────

    /// <summary>Softened like a normal distribution with this deviation in points: three box blurs come very close to it.</summary>
    public AlphaMap Blurred(double deviation)
    {
        var s = deviation * Scale;
        if (s < 0.2) return this;
        // widths of the boxes whose variances add up to the wanted one
        var ideal = Math.Sqrt(12 * s * s / 3 + 1);
        var low = (int)Math.Floor(ideal);
        if (low % 2 == 0) low--;
        var lows = (int)Math.Round((12 * s * s - 3 * low * low - 12 * low - 9) / (-4.0 * low - 4));
        float[] a = [.. _a], b = new float[a.Length];
        for (var i = 0; i < 3; i++)
        {
            var r = ((i < lows ? low : low + 2) - 1) / 2;
            if (r <= 0) continue;
            Across(a, b, r);
            Down(b, a, r);
        }
        return new AlphaMap(Area, Scale, Width, Height, a);
    }

    private void Across(float[] from, float[] to, int r)
    {
        var part = 1f / (2 * r + 1);
        for (var y = 0; y < Height; y++)
        {
            var o = y * Width;
            float sum = 0;
            for (var x = 0; x < Math.Min(r, Width); x++) sum += from[o + x];
            for (var x = 0; x < Width; x++)
            {
                if (x + r < Width) sum += from[o + x + r];
                if (x - r - 1 >= 0) sum -= from[o + x - r - 1];
                to[o + x] = Math.Max(sum * part, 0);
            }
        }
    }

    private void Down(float[] from, float[] to, int r)
    {
        var part = 1f / (2 * r + 1);
        var sum = new float[Width];
        for (var y = 0; y < Math.Min(r, Height); y++)
            for (var x = 0; x < Width; x++) sum[x] += from[y * Width + x];
        for (var y = 0; y < Height; y++)
        {
            int o = y * Width, below = (y + r) * Width, above = (y - r - 1) * Width;
            for (var x = 0; x < Width; x++)
            {
                if (y + r < Height) sum[x] += from[below + x];
                if (y - r - 1 >= 0) sum[x] -= from[above + x];
                to[o + x] = Math.Max(sum[x] * part, 0);
            }
        }
    }

    /// <summary>Every value changed for itself.</summary>
    public AlphaMap Select(Func<float, float> change)
    {
        var a = new float[_a.Length];
        for (var i = 0; i < a.Length; i++) a[i] = change(_a[i]);
        return new AlphaMap(Area, Scale, Width, Height, a);
    }

    /// <summary>Two maps of the same area put together point by point.</summary>
    public AlphaMap With(AlphaMap other, Func<float, float, float> combine)
    {
        var a = new float[_a.Length];
        for (var i = 0; i < a.Length; i++) a[i] = combine(_a[i], other._a[i]);
        return new AlphaMap(Area, Scale, Width, Height, a);
    }

    /// <summary>The same picture at another place.</summary>
    public AlphaMap Moved(Vector by) => new(Rect.Offset(Area, by), Scale, Width, Height, _a);

    /// <summary>How far each point is from what is covered, in points; negative inside, there from what is not covered.</summary>
    public float[] Distances()
    {
        float[] outside = Away(false), inside = Away(true);
        for (var i = 0; i < outside.Length; i++)
        {
            var c = _a[i];
            // on the edge itself the cover tells the place more finely than whole pixels
            outside[i] = (float)((c is > 0.001f and < 0.999f ? 0.5f - c : outside[i] > 0 ? outside[i] - 0.5f : 0.5f - inside[i]) / Scale);
        }
        return outside;
    }

    /// <summary>Distances to the nearest pixel that is covered at least half (or not), after Felzenszwalb and Huttenlocher.</summary>
    private float[] Away(bool fromEmpty)
    {
        const float far = 1e12f;
        var d = new float[_a.Length];
        for (var i = 0; i < d.Length; i++) d[i] = _a[i] >= 0.5f != fromEmpty ? 0 : far;
        var n = Math.Max(Width, Height);
        float[] line = new float[n], result = new float[n], bounds = new float[n + 1];
        var peaks = new int[n];
        for (var x = 0; x < Width; x++)
        {
            for (var y = 0; y < Height; y++) line[y] = d[y * Width + x];
            One(Height);
            for (var y = 0; y < Height; y++) d[y * Width + x] = result[y];
        }
        for (var y = 0; y < Height; y++)
        {
            Array.Copy(d, y * Width, line, 0, Width);
            One(Width);
            for (var x = 0; x < Width; x++) d[y * Width + x] = MathF.Sqrt(result[x]);
        }
        return d;

        void One(int count)
        {
            var k = 0;
            peaks[0] = 0;
            bounds[0] = float.NegativeInfinity;
            bounds[1] = float.PositiveInfinity;
            for (var q = 1; q < count; q++)
            {
                float s;
                while (true)
                {
                    var p = peaks[k];
                    s = (line[q] + (float)q * q - (line[p] + (float)p * p)) / (2f * (q - p));
                    if (s > bounds[k] || k == 0) break;
                    k--;
                }
                if (s <= bounds[k]) s = bounds[k];
                peaks[++k] = q;
                bounds[k] = s;
                bounds[k + 1] = float.PositiveInfinity;
            }
            k = 0;
            for (var q = 0; q < count; q++)
            {
                while (bounds[k + 1] < q) k++;
                var p = peaks[k];
                result[q] = (float)(q - p) * (q - p) + line[p];
            }
        }
    }

    // ───────────── result ─────────────

    /// <summary>A picture in one color, as opaque as the map says.</summary>
    public BitmapSource ToImage(Rgba color)
    {
        var pixels = new byte[_a.Length * 4];
        for (int i = 0, o = 0; i < _a.Length; i++, o += 4)
        {
            var a = Math.Clamp(_a[i], 0, 1) * color.A;
            pixels[o] = (byte)(color.B * a / 255 + 0.5f);
            pixels[o + 1] = (byte)(color.G * a / 255 + 0.5f);
            pixels[o + 2] = (byte)(color.R * a / 255 + 0.5f);
            pixels[o + 3] = (byte)(a + 0.5f);
        }
        return BitmapSource.Create(Width, Height, 96, 96, PixelFormats.Pbgra32, null, pixels, Width * 4).Frozen();
    }

    /// <summary>A picture whose color is given for each point (premultiplied by nobody: straight color and cover).</summary>
    public BitmapSource ToImage(Func<int, (float Red, float Green, float Blue, float Cover)> paint)
    {
        var pixels = new byte[_a.Length * 4];
        for (int i = 0, o = 0; i < _a.Length; i++, o += 4)
        {
            var (red, green, blue, cover) = paint(i);
            var a = Math.Clamp(cover, 0, 1);
            pixels[o] = (byte)(Math.Clamp(blue, 0, 1) * a * 255 + 0.5f);
            pixels[o + 1] = (byte)(Math.Clamp(green, 0, 1) * a * 255 + 0.5f);
            pixels[o + 2] = (byte)(Math.Clamp(red, 0, 1) * a * 255 + 0.5f);
            pixels[o + 3] = (byte)(a * 255 + 0.5f);
        }
        return BitmapSource.Create(Width, Height, 96, 96, PixelFormats.Pbgra32, null, pixels, Width * 4).Frozen();
    }
}
