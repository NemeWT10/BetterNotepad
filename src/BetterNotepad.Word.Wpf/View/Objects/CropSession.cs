using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Wpf.View.Input;

namespace BetterNotepad.Word.Wpf.View.Objects;

/// <summary>Cropping in place: the whole picture shows dimmed around the part that stays. Only the frame changes, the file keeps the whole picture.</summary>
internal sealed class CropSession
{
    private const double Least = 10;

    private readonly WordView _view;
    private readonly ObjectPlace _place;
    private readonly DrawingLayout _was;
    private readonly BitmapSource _picture;

    public CropSession(WordView view, ObjectPlace place, DrawingLayout was, BitmapSource picture)
    {
        (_view, _place, _was, _picture) = (view, place, was, picture);
        var c = was.Crop;
        double w = place.Bounds.Width / Math.Max(0.01, 1 - c.Left - c.Right), h = place.Bounds.Height / Math.Max(0.01, 1 - c.Top - c.Bottom);
        Whole = new Rect(place.Bounds.X - w * c.Left, place.Bounds.Y - h * c.Top, w, h);
        Cut = place.Bounds;
    }

    /// <summary>The uncropped picture and the part that stays, in points of the page.</summary>
    public Rect Whole { get; }
    public Rect Cut { get; private set; }

    public DocPosition At => _place.At;

    private Rect OnSurface(Rect r) => _view.Surface.ToSurface(_place.Page, r);

    public void Paint(DrawingContext dc, Skin skin)
    {
        if (_place.Page >= _view.Surface.Stack.Count) return;
        Rect whole = OnSurface(Whole), cut = OnSurface(Cut);
        dc.DrawRectangle(_view.Surface.Paper.Paper, null, whole);
        dc.PushOpacity(0.38);
        dc.DrawImage(_picture, whole);
        dc.Pop();
        dc.PushClip(new RectangleGeometry(cut));
        dc.DrawImage(_picture, whole);
        dc.Pop();
        // thirds help to place what matters
        var thin = skin.Pen(Skin.Solid(Color.FromArgb(0x70, 255, 255, 255)), 1);
        for (var i = 1; i < 3; i++)
        {
            dc.DrawLine(thin, new Point(cut.X + cut.Width * i / 3, cut.Y), new Point(cut.X + cut.Width * i / 3, cut.Bottom));
            dc.DrawLine(thin, new Point(cut.X, cut.Y + cut.Height * i / 3), new Point(cut.Right, cut.Y + cut.Height * i / 3));
        }
        var paper = _view.Surface.Paper.Paper;
        dc.DrawRectangle(null, Handles.Edge(skin, paper, 1.5), cut);
        dc.DrawRectangle(null, skin.Pen(skin.Accent, 1.5), cut);
        foreach (var thick in new[] { Handles.Edge(skin, paper, 4), skin.Pen(skin.Accent, 4) })
            foreach (var h in Handles.Sizing)
            {
                var at = Handles.PlaceOf(h, cut);
                var (x, y) = Handles.Side(h);
                const double arm = 13;
                if (x != 0 && y != 0)
                {
                    dc.DrawLine(thick, at, new Point(at.X - x * arm, at.Y));
                    dc.DrawLine(thick, at, new Point(at.X, at.Y - y * arm));
                }
                else if (y != 0 && cut.Width > 60) dc.DrawLine(thick, new Point(at.X - arm / 2, at.Y), new Point(at.X + arm / 2, at.Y));
                else if (x != 0 && cut.Height > 60) dc.DrawLine(thick, new Point(at.X, at.Y - arm / 2), new Point(at.X, at.Y + arm / 2));
            }
    }

    public Cursor? CursorAt(Point p)
    {
        var h = Handles.At(p, OnSurface(Cut), 0, false);
        return h != Handle.None ? Handles.CursorOf(h, 0) : OnSurface(Cut).Contains(p) ? Cursors.SizeAll : Cursors.Arrow;
    }

    /// <summary>What a press starts; null = outside: the crop is done.</summary>
    public Drag? Press(Point p)
    {
        var h = Handles.At(p, OnSurface(Cut), 0, false);
        return h != Handle.None || OnSurface(Cut).Contains(p) ? new CropDrag(_view, p, this, h) : null;
    }

    /// <summary>The drawing with the new frame, null when nothing changed.</summary>
    public DrawingLayout? Result()
    {
        if (Close(Cut, _place.Bounds)) return null;
        var crop = (Part(Cut.Left - Whole.Left, Whole.Width), Part(Cut.Top - Whole.Top, Whole.Height), Part(Whole.Right - Cut.Right, Whole.Width), Part(Whole.Bottom - Cut.Bottom, Whole.Height));
        var l = _was with { Crop = crop, Width = Cut.Width, Height = Cut.Height };
        if (l.Wrap != WrapKind.Inline)
        {
            if (l.XAlign is null) l = l with { X = l.X + Cut.X - _place.Bounds.X };
            if (l.YAlign is null) l = l with { Y = l.Y + Cut.Y - _place.Bounds.Y };
        }
        return l;

        static double Part(double a, double all) => Math.Clamp(Math.Round(a / all, 5), 0, 0.99);

        static bool Close(Rect a, Rect b) => Math.Abs(a.X - b.X) < 0.05 && Math.Abs(a.Y - b.Y) < 0.05 && Math.Abs(a.Width - b.Width) < 0.05 && Math.Abs(a.Height - b.Height) < 0.05;
    }

    private sealed class CropDrag(WordView view, Point start, CropSession crop, Handle handle) : Drag(view, start)
    {
        private readonly Rect _was = crop.Cut;

        protected override bool ScrollsAtEdge => false;

        protected override void Move(Point at, ModifierKeys mods)
        {
            double k = View.Surface.Scale, dx = (at.X - From.X) / k, dy = (at.Y - From.Y) / k;
            var w = crop.Whole;
            if (handle == Handle.None)
            {
                crop.Cut = new Rect(Math.Clamp(_was.X + dx, w.X, w.Right - _was.Width), Math.Clamp(_was.Y + dy, w.Y, w.Bottom - _was.Height), _was.Width, _was.Height);
                View.Surface.RedrawTop();
                return;
            }
            var (sx, sy) = Handles.Side(handle);
            double l = _was.Left, t = _was.Top, r = _was.Right, b = _was.Bottom;
            if (sx < 0) l = Math.Clamp(l + dx, w.Left, r - Least);
            if (sx > 0) r = Math.Clamp(r + dx, l + Least, w.Right);
            if (sy < 0) t = Math.Clamp(t + dy, w.Top, b - Least);
            if (sy > 0) b = Math.Clamp(b + dy, t + Least, w.Bottom);
            crop.Cut = new Rect(new Point(l, t), new Point(r, b));
            View.Tip = (View.SizeText(crop.Cut.Width, crop.Cut.Height), new Point(at.X, at.Y + 34));
            View.Surface.RedrawTop();
        }

        public override void Finish(Point at) => View.Tip = null;

        public override void Cancel()
        {
            crop.Cut = _was;
            View.Tip = null;
        }
    }
}
