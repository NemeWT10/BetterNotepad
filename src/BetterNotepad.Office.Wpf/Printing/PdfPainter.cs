using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace BetterNotepad.Office.Wpf.Printing;

using Drawing = System.Windows.Media.Drawing;

/// <summary>
/// Turns a WPF drawing into PDF operators. Coordinates stay WPF's (y down, points); the page flips them once.
/// <c>ctm</c> (drawing space → page) is followed for what is rasterized; <c>alpha</c> is the opacity inherited from groups.
/// </summary>
internal sealed partial class PdfPainter(PdfFile file, PdfText text, PdfImages images, double rasterDpi)
{
    private readonly Dictionary<int, int> _alphaStates = [];

    /// <summary>What the clips around the drawing being written leave visible of the page (a box around it), null = all.</summary>
    private Rect? _visible;

    public void Draw(PdfStreamBuilder to, Drawing? drawing, Matrix ctm, double alpha = 1, bool smooth = true)
    {
        switch (drawing)
        {
            case GeometryDrawing g: Shape(to, g, ctm, alpha); break;
            case GlyphRunDrawing g: Glyphs(to, g, ctm, alpha); break;
            case ImageDrawing i: Picture(to, i, ctm, alpha, smooth); break;
            case DrawingGroup g: Group(to, g, ctm, alpha, smooth); break;
        }
    }

    private void Group(PdfStreamBuilder to, DrawingGroup group, Matrix ctm, double alpha, bool smooth)
    {
        var opacity = Math.Clamp(group.Opacity, 0, 1);
        if (opacity <= 0 || group.Children.Count == 0) return;
        if (group.OpacityMask is not null)
        {
            Raster(to, group, ctm, alpha);
            HiddenText(to, group, ctm);
            return;
        }
        var mode = RenderOptions.GetBitmapScalingMode(group);
        if (mode != BitmapScalingMode.Unspecified) smooth = mode != BitmapScalingMode.NearestNeighbor;
        var transform = group.Transform?.Value ?? Matrix.Identity;
        if (!transform.HasInverse) return;
        var clip = group.ClipGeometry;
        if (clip is not null && clip.Bounds.IsEmpty) return;

        var save = !transform.IsIdentity || clip is not null;
        if (save)
        {
            to.Save();
            to.Concat(transform);
            if (clip is not null) Clip(to, clip);
        }
        ctm = transform * ctm;
        var before = _visible;
        if (clip is not null)
        {
            var area = Rect.Transform(clip.Bounds, ctm);
            if (before is { } outer) area.Intersect(outer);
            _visible = area; // may be empty: then only text is left out, which nobody could see but would still be found
        }

        if (opacity < 1 && !SinglePaint(group))
        {
            // overlapping content must be composed before it is faded
            var bounds = Rect.Empty;
            foreach (var child in group.Children) bounds.Union(child.Bounds);
            if (!bounds.IsEmpty)
            {
                bounds.Inflate(2, 2);
                var form = new PdfStreamBuilder();
                foreach (var child in group.Children) Draw(form, child, ctm, 1, smooth);
                var id = Form(form, bounds, "/Group<</S/Transparency>>");
                to.Save();
                Alpha(to, alpha * opacity);
                to.Do(id);
                to.Restore();
            }
        }
        else
            foreach (var child in group.Children) Draw(to, child, ctm, alpha * opacity, smooth);

        _visible = before;
        if (save) to.Restore();
    }

    /// <summary>The visible part of the page in the coordinates of a drawing; null = no limit is known.</summary>
    private Rect? VisibleIn(Matrix ctm)
    {
        if (_visible is not { } v) return null;
        if (v.IsEmpty) return v;
        if (!ctm.HasInverse) return null;
        ctm.Invert();
        return Rect.Transform(v, ctm);
    }

    /// <summary>Whether fading the group is the same as fading what it paints.</summary>
    private static bool SinglePaint(DrawingGroup group) => group.Children is [var only] && only switch
    {
        GlyphRunDrawing or ImageDrawing => true,
        GeometryDrawing g => g.Brush is null || g.Pen?.Brush is null,
        DrawingGroup inner => SinglePaint(inner),
        _ => false,
    };

    private int Form(PdfStreamBuilder content, Rect bounds, string extra)
    {
        var id = file.Reserve();
        file.Stream(id, $"/Type/XObject/Subtype/Form/BBox[{PdfFile.N(bounds.Left)} {PdfFile.N(bounds.Top)} {PdfFile.N(bounds.Right)} {PdfFile.N(bounds.Bottom)}]" +
            $"/Resources{content.Resources()}{extra}", content.Bytes());
        return id;
    }

    /// <summary>Sets a constant opacity; the caller has saved the state.</summary>
    private void Alpha(PdfStreamBuilder to, double alpha)
    {
        var key = (int)Math.Round(Math.Clamp(alpha, 0, 1) * 1000);
        if (key >= 1000) return;
        if (!_alphaStates.TryGetValue(key, out var id))
            _alphaStates[key] = id = file.Object($"<</Type/ExtGState/ca {PdfFile.N(key / 1000.0)}/CA {PdfFile.N(key / 1000.0)}>>");
        to.State(id);
    }

    private static void Clip(PdfStreamBuilder to, Geometry geometry)
    {
        var (path, evenOdd) = Resolve(geometry);
        PdfPaths.Write(to, path, stroke: false);
        to.Op(evenOdd ? "W* n" : "W n");
    }

    private static (Geometry Path, bool EvenOdd) Resolve(Geometry geometry)
    {
        if (geometry is RectangleGeometry { RadiusX: 0, RadiusY: 0 } r && (r.Transform is null || r.Transform.Value.IsIdentity)) return (r, false);
        var path = geometry as PathGeometry ?? PathGeometry.CreateFromGeometry(geometry);
        return (path, path.FillRule == FillRule.EvenOdd);
    }

    // ───────────── shapes ─────────────

    private void Shape(PdfStreamBuilder to, GeometryDrawing drawing, Matrix ctm, double alpha)
    {
        var geometry = drawing.Geometry;
        if (geometry is null || geometry.Bounds.IsEmpty) return;
        if (drawing.Brush is { } brush) Fill(to, geometry, brush, ctm, alpha);
        if (drawing.Pen is { Brush: not null } pen && pen.Thickness > 0) Stroke(to, geometry, pen, ctm, alpha);
    }

    private void Fill(PdfStreamBuilder to, Geometry geometry, Brush brush, Matrix ctm, double alpha)
    {
        var (path, evenOdd) = Resolve(geometry);
        if (brush is SolidColorBrush solid)
        {
            var a = alpha * solid.Opacity * solid.Color.A / 255;
            if (a <= 0) return;
            if (a < 0.9995) to.Save();
            Alpha(to, a);
            to.Op($"{Rgb(solid.Color)} rg");
            if (PdfPaths.Write(to, path, stroke: false)) to.Op(evenOdd ? "f*" : "f");
            else to.Op("n");
            if (a < 0.9995) to.Restore();
            return;
        }
        to.Save();
        if (PdfPaths.Write(to, path, stroke: false))
        {
            to.Op(evenOdd ? "W* n" : "W n");
            Paint(to, brush, geometry.Bounds, ctm, alpha);
        }
        to.Restore();
    }

    private void Stroke(PdfStreamBuilder to, Geometry geometry, Pen pen, Matrix ctm, double alpha)
    {
        var dashes = pen.DashStyle?.Dashes;
        var dashed = dashes is { Count: > 0 } && dashes.Sum() > 0;
        var cap = pen.StartLineCap;
        // PDF has one cap for both ends and every dash
        var native = pen.Brush is SolidColorBrush && cap == pen.EndLineCap && cap != PenLineCap.Triangle &&
            (!dashed || pen.DashCap == cap || cap == PenLineCap.Flat && pen.DashCap == PenLineCap.Square);
        if (!native)
        {
            var outline = geometry.GetWidenedPathGeometry(pen, 0.005, ToleranceType.Absolute);
            if (!outline.Bounds.IsEmpty) Fill(to, outline, pen.Brush, ctm, alpha);
            return;
        }
        var solid = (SolidColorBrush)pen.Brush;
        var a = alpha * solid.Opacity * solid.Color.A / 255;
        if (a <= 0) return;
        var width = pen.Thickness;
        to.Save();
        Alpha(to, a);
        to.Op($"{Rgb(solid.Color)} RG {PdfFile.N(width)} w {Cap(cap)} J {pen.LineJoin switch { PenLineJoin.Round => 1, PenLineJoin.Bevel => 2, _ => 0 }} j {PdfFile.N(Math.Max(1, pen.MiterLimit))} M");
        if (dashed)
        {
            // WPF measures dashes in thicknesses; an odd list is repeated to make pairs
            var list = dashes!.Count % 2 == 0 ? dashes.ToList() : [.. dashes, .. dashes];
            var phase = pen.DashStyle!.Offset * width;
            var lengthen = 0.0;
            if (cap == PenLineCap.Flat && pen.DashCap == PenLineCap.Square)
            {
                // square caps on the dashes only: each dash is a thickness longer and starts half of one earlier
                lengthen = width;
                phase += width / 2;
            }
            var lengths = list.Select((d, i) => d * width + (i % 2 == 0 ? lengthen : -lengthen)).ToList();
            if (lengths.Where((_, i) => i % 2 != 0).All(gap => gap > 1e-6))
            {
                var total = lengths.Sum();
                phase %= total;
                if (phase < 0) phase += total;
                to.Op($"[{string.Join(' ', lengths.Select(l => PdfFile.N(Math.Max(0.001, l)) /* a zero-length dash is drawn longer by some readers */))}] {PdfFile.N(phase)} d");
            }
        }
        if (PdfPaths.Write(to, Resolve(geometry).Path, stroke: true)) to.Op("S");
        else to.Op("n");
        to.Restore();
    }

    private static int Cap(PenLineCap cap) => cap switch { PenLineCap.Round => 1, PenLineCap.Square => 2, _ => 0 };

    private static string Rgb(Color c) => $"{PdfFile.N(c.R / 255.0)} {PdfFile.N(c.G / 255.0)} {PdfFile.N(c.B / 255.0)}";

    // ───────────── text ─────────────

    private void Glyphs(PdfStreamBuilder to, GlyphRunDrawing drawing, Matrix ctm, double alpha)
    {
        var run = drawing.GlyphRun;
        var brush = drawing.ForegroundBrush;
        if (run is null || brush is null || run.GlyphIndices.Count == 0) return;
        var visible = VisibleIn(ctm);
        if (visible is { } v && (v.IsEmpty || !drawing.Bounds.IsEmpty && !v.IntersectsWith(drawing.Bounds))) return;
        if (ReferenceEquals(brush, PrintScope.Unseen))
        {
            text.Write(to, run, TextMode.Invisible, visible);
            return;
        }
        var solid = brush as SolidColorBrush;
        var a = solid is null ? alpha : alpha * solid.Opacity * solid.Color.A / 255;
        if (a <= 0) return;
        var bold = (run.GlyphTypeface.StyleSimulations & StyleSimulations.BoldSimulation) != 0;

        // paths: a font that may not be embedded, sideways text, and faded simulated bold (fill and stroke would add up)
        if (!text.Font(run.GlyphTypeface).Embeddable || run.IsSideways || bold && a < 0.9995)
        {
            var outline = run.BuildGeometry();
            if (outline is not null && !outline.Bounds.IsEmpty) Fill(to, outline, brush, ctm, alpha);
            text.Write(to, run, TextMode.Invisible, visible);
            return;
        }

        var mode = bold ? TextMode.FillAndStroke : TextMode.Fill;
        var thicken = bold ? $" {PdfFile.N(run.FontRenderingEmSize * PdfText.BoldGrowth)} w 0 J 0 j 4 M [] 0 d" : "";
        if (solid is not null)
        {
            var save = bold || a < 0.9995;
            if (save) to.Save();
            Alpha(to, a);
            to.Op(bold ? $"{Rgb(solid.Color)} rg {Rgb(solid.Color)} RG{thicken}" : $"{Rgb(solid.Color)} rg");
            text.Write(to, run, mode, visible);
            if (save) to.Restore();
            return;
        }
        var bounds = drawing.Bounds;
        if (bounds.IsEmpty) return;
        to.Save();
        text.Write(to, run, TextMode.Clip);
        Paint(to, brush, bounds, ctm, alpha);
        to.Restore();
    }

    /// <summary>The text of a part that was rasterized, so that it can still be found and copied.</summary>
    private void HiddenText(PdfStreamBuilder to, Drawing drawing, Matrix ctm)
    {
        switch (drawing)
        {
            case GlyphRunDrawing { GlyphRun: { } run }:
                text.Write(to, run, TextMode.Invisible);
                break;
            case DrawingGroup g:
                var transform = g.Transform?.Value ?? Matrix.Identity;
                if (!transform.HasInverse) break;
                to.Save();
                to.Concat(transform);
                foreach (var child in g.Children) HiddenText(to, child, transform * ctm);
                to.Restore();
                break;
        }
    }

    // ───────────── pictures ─────────────

    private void Picture(PdfStreamBuilder to, ImageDrawing drawing, Matrix ctm, double alpha, bool smooth)
    {
        var rect = drawing.Rect;
        if (rect.IsEmpty || rect.Width <= 0 || rect.Height <= 0 || alpha <= 0) return;
        switch (drawing.ImageSource)
        {
            case BitmapSource bitmap when bitmap.PixelWidth > 0 && bitmap.PixelHeight > 0:
                Image(to, images.Add(bitmap, smooth), rect, alpha);
                break;
            case DrawingImage { Drawing: { } inner } when !inner.Bounds.IsEmpty && inner.Bounds.Width > 0 && inner.Bounds.Height > 0:
                var b = inner.Bounds;
                var m = new Matrix(rect.Width / b.Width, 0, 0, rect.Height / b.Height, rect.X - b.X * rect.Width / b.Width, rect.Y - b.Y * rect.Height / b.Height);
                var group = new DrawingGroup { Transform = new MatrixTransform(m), Opacity = 1 };
                group.Children.Add(inner);
                Group(to, group, ctm, alpha, smooth);
                break;
        }
    }

    private void Image(PdfStreamBuilder to, int id, Rect rect, double alpha)
    {
        to.Save();
        Alpha(to, alpha);
        to.Concat(new Matrix(rect.Width, 0, 0, -rect.Height, rect.X, rect.Bottom));
        to.Do(id);
        to.Restore();
    }

    private void Raster(PdfStreamBuilder to, Drawing drawing, Matrix ctm, double alpha)
    {
        var bounds = drawing.Bounds;
        if (bounds.IsEmpty || !(bounds.Width > 0) || !(bounds.Height > 0)) return;
        var scale = rasterDpi / 72 * Math.Sqrt(Math.Abs(ctm.Determinant));
        scale = Math.Min(scale, Math.Min(4096 / bounds.Width, 4096 / bounds.Height));
        if (!(scale > 0) || !double.IsFinite(scale)) return;
        int width = Math.Max(1, (int)Math.Ceiling(bounds.Width * scale)), height = Math.Max(1, (int)Math.Ceiling(bounds.Height * scale));
        var visual = new DrawingVisual();
        using (var dc = visual.RenderOpen())
        {
            dc.PushTransform(new MatrixTransform(scale, 0, 0, scale, -bounds.X * scale, -bounds.Y * scale));
            dc.DrawDrawing(drawing);
            dc.Pop();
        }
        var bitmap = new RenderTargetBitmap(width, height, 96, 96, PixelFormats.Pbgra32);
        bitmap.Render(visual);
        bitmap.Freeze();
        Image(to, images.Add(bitmap, true), new Rect(bounds.X, bounds.Y, width / scale, height / scale), alpha);
    }
}
