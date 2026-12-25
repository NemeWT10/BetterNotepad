using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Slides.Wpf.View.Input;

namespace BetterNotepad.Slides.Wpf.View.Objects;

/// <summary>
/// Cropping in place: the whole picture shows dimmed around the part that stays. The black corners change the part, dragging inside
/// moves the picture behind it. Everything is in the picture's own directions, so it works for a turned one too.
/// </summary>
internal sealed class CropFrame
{
    private const double Least = 6;

    private readonly SlidesView _view;
    private readonly ImageSource _picture;
    private readonly ShapeFrame _frame;

    /// <param name="frame">The picture on the slide as it is.</param>
    /// <param name="crop">What is cut off now, as parts of the whole picture.</param>
    public CropFrame(SlidesView view, int shape, ShapeFrame frame, (double Left, double Top, double Right, double Bottom) crop, ImageSource picture)
    {
        (_view, Shape, _frame, _picture) = (view, shape, frame, picture);
        double w = frame.Width / Math.Max(0.01, 1 - crop.Left - crop.Right), h = frame.Height / Math.Max(0.01, 1 - crop.Top - crop.Bottom);
        Cut = new Rect(0, 0, frame.Width, frame.Height);
        Whole = new Rect(-w * crop.Left, -h * crop.Top, w, h);
        (_cut, _whole) = (Cut, Whole);
    }

    private readonly Rect _cut, _whole;

    public int Shape { get; }

    /// <summary>The part that stays and the whole picture, points from the corner of the frame as it was.</summary>
    public Rect Cut { get; set; }
    public Rect Whole { get; set; }

    private Matrix ToView
    {
        get
        {
            var g = _view.Surface.Geometry;
            return _frame.ToPage * new Matrix(g.Scale, 0, 0, g.Scale, g.Origin.X, g.Origin.Y);
        }
    }

    private Point ToOwn(Point surface)
    {
        var m = ToView;
        m.Invert();
        return m.Transform(surface);
    }

    public bool HasChanged => Cut != _cut || Whole != _whole;

    /// <summary>What is cut off now, and the frame that shows the rest.</summary>
    public (double Left, double Top, double Right, double Bottom, ShapeFrame Frame) Result
    {
        get
        {
            var c = _frame.ToPage.Transform(new Point(Cut.X + Cut.Width / 2, Cut.Y + Cut.Height / 2));
            return (Part(Cut.Left - Whole.Left, Whole.Width), Part(Cut.Top - Whole.Top, Whole.Height), Part(Whole.Right - Cut.Right, Whole.Width), Part(Whole.Bottom - Cut.Bottom, Whole.Height),
                _frame with { X = c.X - Cut.Width / 2, Y = c.Y - Cut.Height / 2, Width = Cut.Width, Height = Cut.Height });

            static double Part(double a, double all) => Math.Round(a / all, 5);
        }
    }

    public void Paint(DrawingContext dc, Skin skin)
    {
        var k = 1 / _view.Surface.Geometry.Scale;
        dc.PushTransform(new MatrixTransform(ToView));
        dc.PushOpacity(0.38);
        dc.DrawImage(_picture, Whole);
        dc.Pop();
        dc.PushClip(new RectangleGeometry(Cut));
        dc.DrawRectangle(Brushes.White, null, Cut);
        dc.DrawImage(_picture, Whole);
        dc.Pop();
        // thirds help to place what matters
        var thin = new Pen(Skin.Solid(Color.FromArgb(0x70, 255, 255, 255)), k);
        for (var i = 1; i < 3; i++)
        {
            dc.DrawLine(thin, new Point(Cut.X + Cut.Width * i / 3, Cut.Y), new Point(Cut.X + Cut.Width * i / 3, Cut.Bottom));
            dc.DrawLine(thin, new Point(Cut.X, Cut.Y + Cut.Height * i / 3), new Point(Cut.Right, Cut.Y + Cut.Height * i / 3));
        }
        dc.DrawRectangle(null, new Pen(Brushes.White, 3.5 * k), Cut);
        dc.DrawRectangle(null, new Pen(skin.Accent, 1.5 * k), Cut);
        Pen white = new(Brushes.White, 6 * k), black = new(Brushes.Black, 3.5 * k);
        foreach (var pen in new[] { white, black })
            foreach (var h in Handles.Sizing)
            {
                var at = Handles.PlaceOf(h, Cut);
                var (x, y) = Handles.Side(h);
                var arm = 13 * k;
                if (x != 0 && y != 0)
                {
                    dc.DrawLine(pen, at, new Point(at.X - x * arm, at.Y));
                    dc.DrawLine(pen, at, new Point(at.X, at.Y - y * arm));
                }
                else if (y != 0 && Cut.Width > 60 * k) dc.DrawLine(pen, new Point(at.X - arm / 2, at.Y), new Point(at.X + arm / 2, at.Y));
                else if (x != 0 && Cut.Height > 60 * k) dc.DrawLine(pen, new Point(at.X, at.Y - arm / 2), new Point(at.X, at.Y + arm / 2));
            }
        dc.Pop();
    }

    private Handle HandleAt(Point surface)
    {
        var k = _view.Surface.Geometry.Scale;
        var p = ToOwn(surface);
        return Handles.At(new Point(p.X * k, p.Y * k), new Rect(Cut.X * k, Cut.Y * k, Cut.Width * k, Cut.Height * k), 0, false);
    }

    public Cursor CursorAt(Point p)
    {
        var h = HandleAt(p);
        return h != Handle.None ? Handles.CursorOf(h, _frame.Angle) : Whole.Contains(ToOwn(p)) ? Cursors.SizeAll : Cursors.Arrow;
    }

    /// <summary>What a press starts; null = outside: the crop is done.</summary>
    public SlideDrag? Press(Point p)
    {
        var h = HandleAt(p);
        return h != Handle.None || Whole.Contains(ToOwn(p)) ? new Drag(_view, p, this, h) : null;
    }

    private sealed class Drag(SlidesView view, Point start, CropFrame crop, Handle handle) : SlideDrag(view, start)
    {
        private readonly Rect _cut = crop.Cut, _whole = crop.Whole;

        protected override bool ScrollsAtEdge => false;

        protected override void Move(Point at, ModifierKeys mods)
        {
            var by = crop.ToOwn(at) - crop.ToOwn(From);
            if (handle == Handle.None)
            {
                // the picture moves behind its frame and never leaves it
                var moved = _whole;
                moved.Offset(Math.Clamp(by.X, Math.Min(0, _cut.Right - _whole.Right), Math.Max(0, _cut.Left - _whole.Left)), Math.Clamp(by.Y, Math.Min(0, _cut.Bottom - _whole.Bottom), Math.Max(0, _cut.Top - _whole.Top)));
                crop.Whole = moved;
            }
            else
            {
                var (sx, sy) = Handles.Side(handle);
                double l = _cut.Left, t = _cut.Top, r = _cut.Right, b = _cut.Bottom;
                if (sx < 0) l = Math.Clamp(l + by.X, Math.Min(_whole.Left, l), r - Least);
                if (sx > 0) r = Math.Clamp(r + by.X, l + Least, Math.Max(_whole.Right, r));
                if (sy < 0) t = Math.Clamp(t + by.Y, Math.Min(_whole.Top, t), b - Least);
                if (sy > 0) b = Math.Clamp(b + by.Y, t + Least, Math.Max(_whole.Bottom, b));
                if (mods.HasFlag(ModifierKeys.Shift) && sx != 0 && sy != 0 && _cut.Height > 0)
                {
                    // the proportions of the frame stay
                    var f = Math.Min((r - l) / _cut.Width, (b - t) / _cut.Height);
                    if (sx < 0) l = r - _cut.Width * f;
                    else r = l + _cut.Width * f;
                    if (sy < 0) t = b - _cut.Height * f;
                    else b = t + _cut.Height * f;
                }
                crop.Cut = new Rect(new Point(l, t), new Point(r, b));
                View.Tip = (View.SizeText(crop.Cut.Width, crop.Cut.Height), new Point(at.X, at.Y + 34));
            }
            View.Surface.RedrawTop();
        }

        public override void Finish(Point at, ModifierKeys mods)
        {
        }

        public override void Cancel() => (crop.Cut, crop.Whole) = (_cut, _whole);
    }
}
