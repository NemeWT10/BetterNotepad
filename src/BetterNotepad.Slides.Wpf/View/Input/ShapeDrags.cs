using System.Diagnostics;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.View.Objects;

namespace BetterNotepad.Slides.Wpf.View.Input;

/// <summary>
/// Shows what a drag does while it goes on: exactly, by trying the operation out, as long as that takes only part of a frame; on heavy
/// slides what is recorded already is only moved or stretched until the button is let go.
/// </summary>
internal sealed class LiveShow(SlidesView view)
{
    private const double Most = 11;

    private bool _slow;
    private int _measured;

    /// <param name="operations">The exact way.</param>
    /// <param name="roughly">The quick one: how each shape is carried along.</param>
    public void Show(Action<PresentationEditor> operations, IReadOnlyDictionary<int, Matrix> roughly)
    {
        if (!_slow)
        {
            var t = Stopwatch.GetTimestamp();
            view.Try(operations);
            // the first time also reads and measures what later comes from the cache
            if (Stopwatch.GetElapsedTime(t).TotalMilliseconds <= Most * (_measured++ == 0 ? 4 : 1)) return;
            _slow = true;
            view.EndTrying();
        }
        foreach (var (id, m) in roughly) view.Surface.Carry(id, m);
    }
}

/// <summary>Moving shapes: Shift keeps one direction, Ctrl makes a copy, Alt switches sticking off.</summary>
internal sealed class MoveDrag(SlidesView view, Point start) : SlideDrag(view, start)
{
    private readonly LiveShow _live = new(view);
    private Dictionary<int, ShapeFrame>? _was;
    private SmartGuides? _guides;
    private Vector _by;
    private bool _copies, _exact, _allowed;

    /// <summary>What a mere click does.</summary>
    public Action? Clicked { get; init; }

    protected override void Move(Point at, ModifierKeys mods)
    {
        if (_was is null)
        {
            _was = View.MovableFrames();
            _allowed = _was.Count > 0 && View.MayEdit;
            // members of groups and connectors that stick to something have no visual of their own that could simply be moved
            _exact = View.NeedsExactMoves(_was.Keys);
        }
        if (!_allowed) return;
        var by = ToPage(at) - PageFrom;
        bool across = true, down = true;
        if (mods.HasFlag(ModifierKeys.Shift))
        {
            across = Math.Abs(by.X) >= Math.Abs(by.Y);
            down = !across;
            by = across ? new Vector(by.X, 0) : new Vector(0, by.Y);
        }
        View.Snapped = Snap.None;
        if (!mods.HasFlag(ModifierKeys.Alt))
        {
            _guides ??= View.GuidesWithout(_was.Keys);
            var box = ShapeFrame.Around(_was.Values);
            box.Offset(by);
            View.Snapped = _guides.Move(box, Reach, across, down);
            by += View.Snapped.By;
        }
        _by = by;
        _copies = mods.HasFlag(ModifierKeys.Control);
        View.Surface.Cursor = _copies ? Cursors.Cross : Cursors.SizeAll;
        long dx = ShapeFrame.Emu(by.X), dy = ShapeFrame.Emu(by.Y);
        var carried = _was.Keys.ToDictionary(static id => id, _ => new Matrix(1, 0, 0, 1, by.X, by.Y));
        if (_copies)
        {
            View.Surface.PutDown();
            View.Try(e => e.DuplicateShapes(dx, dy));
        }
        else if (_exact) _live.Show(e => e.MoveShapes(dx, dy), carried);
        else
        {
            View.EndTrying();
            foreach (var (id, m) in carried) View.Surface.Carry(id, m);
        }
        View.Carried = View.IsTrying && !_copies ? default : by;
        View.Surface.RedrawTop();
    }

    public override void Finish(Point at, ModifierKeys mods)
    {
        View.Carried = default;
        if (!HasMoved) Clicked?.Invoke();
        else if (_allowed && (_by is not { X: 0, Y: 0 } || _copies))
        {
            long dx = ShapeFrame.Emu(_by.X), dy = ShapeFrame.Emu(_by.Y);
            if (_copies) View.Edit(() => View.Editor.DuplicateShapes(dx, dy));
            else View.Edit(() => View.Editor.MoveShapes(dx, dy));
        }
    }

    public override void Cancel() => View.Carried = default;
}

/// <summary>
/// Sizing with a handle: Shift keeps the proportions (pictures keep them by themselves, there Shift frees them), Ctrl keeps the middle
/// in place, Alt switches sticking off. Of several shapes each grows in its own place.
/// </summary>
internal sealed class SizeDrag(SlidesView view, Point start, int shape, Handle handle) : SlideDrag(view, start)
{
    private readonly LiveShow _live = new(view);
    private readonly Dictionary<int, ShapeFrame> _was = view.MovableFrames();
    private Dictionary<int, ShapeBox>? _now;
    private SmartGuides? _guides;

    protected override void Move(Point at, ModifierKeys mods)
    {
        if (!_was.TryGetValue(shape, out var from)) return;
        var (sx, sy) = Handles.Side(handle);
        bool shift = mods.HasFlag(ModifierKeys.Shift), centered = mods.HasFlag(ModifierKeys.Control);
        var keep = View.KeepsProportions(shape) ? sx != 0 && sy != 0 && !shift : shift;
        var by = ToPage(at) - PageFrom;
        var f = from.Resized(sx, sy, by, keep, centered);
        View.Snapped = Snap.None;
        if (!mods.HasFlag(ModifierKeys.Alt) && from.Angle == 0)
        {
            _guides ??= View.GuidesWithout(_was.Keys);
            // (a shape turned over on the way has its moving side at the other end)
            int mx = f.FlipH != from.FlipH ? -sx : sx, my = f.FlipV != from.FlipV ? -sy : sy;
            var snap = _guides.Resize(f.Box, mx, my, Reach);
            if (snap.By is not { X: 0, Y: 0 }) f = from.Resized(sx, sy, by + snap.By, keep, centered);
            // with fixed proportions only one direction can stick: what is shown is what really lies on a line then
            View.Snapped = keep ? _guides.Resize(f.Box, mx, my, 0.01) : snap;
        }
        double fx = from.Width > 0 ? f.Width / from.Width : 1, fy = from.Height > 0 ? f.Height / from.Height : 1;
        if (f.FlipH != from.FlipH) fx = -fx;
        if (f.FlipV != from.FlipV) fy = -fy;
        var now = new Dictionary<int, ShapeBox>();
        var roughly = new Dictionary<int, Matrix>();
        foreach (var (id, w) in _was)
        {
            var n = id == shape ? f : w.WithSize(w.Width * fx, w.Height * fy, sx, sy, centered);
            now[id] = n.ToBox();
            roughly[id] = Stretch(w, n);
        }
        _now = now;
        View.Tip = (View.SizeText(f.Width, f.Height), new Point(at.X, at.Y + 34));
        _live.Show(e => e.SetBoxes(now), roughly);
        View.Surface.RedrawTop();
    }

    private static Matrix Stretch(ShapeFrame from, ShapeFrame to)
    {
        var m = from.ToPage;
        if (!m.HasInverse) return Matrix.Identity;
        m.Invert();
        m.Scale(from.Width > 0 ? to.Width / from.Width : 1, from.Height > 0 ? to.Height / from.Height : 1);
        return m * to.ToPage;
    }

    public override void Finish(Point at, ModifierKeys mods)
    {
        if (_now is { } boxes) View.Edit(() => View.Editor.SetBoxes(boxes));
    }
}

/// <summary>Turning with the round handle: catches at multiples of 45°, with Shift goes in steps of 15°, with Alt freely.</summary>
internal sealed class TurnDrag(SlidesView view, Point start, int shape) : SlideDrag(view, start)
{
    private readonly Dictionary<int, ShapeFrame> _was = view.MovableFrames();
    private Dictionary<int, ShapeBox>? _now;

    protected override bool ScrollsAtEdge => false;

    protected override void Move(Point at, ModifierKeys mods)
    {
        if (!_was.TryGetValue(shape, out var from)) return;
        var angle = from.TurnedTo(ToPage(at), mods.HasFlag(ModifierKeys.Shift), mods.HasFlag(ModifierKeys.Alt));
        var by = angle - from.Angle;
        _now = [];
        View.Turned = [];
        foreach (var (id, w) in _was)
        {
            var n = w with { Angle = (w.Angle + by + 720) % 360 };
            _now[id] = n.ToBox();
            View.Turned[id] = n;
            var m = Matrix.Identity;
            m.RotateAt(by, w.Center.X, w.Center.Y);
            View.Surface.Carry(id, m);
        }
        View.Tip = ($"{angle:0}°", new Point(at.X, at.Y - 30));
        View.Surface.RedrawTop();
    }

    public override void Finish(Point at, ModifierKeys mods)
    {
        View.Turned = null;
        if (_now is { } boxes) View.Edit(() => View.Editor.SetBoxes(boxes, SlideEditKind.Rotate));
    }

    public override void Cancel() => View.Turned = null;
}

/// <summary>A yellow handle.</summary>
internal sealed class AdjustDrag(SlidesView view, Point start, int shape, int handle) : SlideDrag(view, start)
{
    private readonly ShapeFrame? _frame = view.FrameOf(shape);
    private readonly (string Preset, IReadOnlyDictionary<string, double> Adjusts)? _look = view.AdjustsOf(shape);
    private IReadOnlyDictionary<string, double>? _now;

    protected override void Move(Point at, ModifierKeys mods)
    {
        if (_frame is not { } f || _look is not { } look || !f.ToPage.HasInverse) return;
        var m = f.ToPage;
        m.Invert();
        var p = m.Transform(ToPage(at));
        var values = _now = ShapeHandles.Move(look.Preset, handle, p.X, p.Y, f.Width, f.Height, look.Adjusts);
        View.Try(e => e.SetAdjusts(shape, values));
        View.Surface.RedrawTop();
    }

    public override void Finish(Point at, ModifierKeys mods)
    {
        if (_now is { Count: > 0 } values) View.Edit(() => View.Editor.SetAdjusts(shape, values));
    }
}
