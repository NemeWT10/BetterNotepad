using System.Windows;
using System.Windows.Input;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.View.Objects;

namespace BetterNotepad.Slides.Wpf.View.Input;

/// <summary>One end of a line or connector; near another shape its connection points show, and the end sticks to them.</summary>
internal sealed class LineEndDrag(SlidesView view, Point start, int connector, bool end) : SlideDrag(view, start)
{
    private readonly ShapeFrame? _frame = view.FrameOf(connector);
    private SmartGuides? _guides;
    private (Glue? Glue, (long X, long Y) At)? _now;

    protected override void Move(Point at, ModifierKeys mods)
    {
        if (_frame is not { } f) return;
        var p = ToPage(at);
        var other = f.ToPage.Transform(end ? new Point(0, 0) : new Point(f.Width, f.Height));
        bool free = mods.HasFlag(ModifierKeys.Alt);
        var glue = free ? null : View.SiteNear(p, connector);
        View.Snapped = Snap.None;
        if (glue is { } g) p = g.At;
        else if (mods.HasFlag(ModifierKeys.Shift)) p = Straightened(other, p);
        else if (!free)
        {
            _guides ??= View.GuidesWithout([connector]);
            View.Snapped = _guides.Point(p, Reach);
            p += View.Snapped.By;
        }
        var now = (glue?.Glue, (ShapeFrame.Emu(p.X), ShapeFrame.Emu(p.Y)));
        _now = now;
        View.Try(e => e.SetConnection(connector, end, now.Glue, now.Item2));
        View.Surface.RedrawTop();
    }

    /// <summary>Across, upright or in steps of 15°.</summary>
    public static Point Straightened(Point from, Point to)
    {
        var v = to - from;
        if (v.Length < 0.01) return to;
        var a = Math.Round(Math.Atan2(v.Y, v.X) * 12 / Math.PI) * Math.PI / 12;
        var length = v.X * Math.Cos(a) + v.Y * Math.Sin(a);
        return from + new Vector(Math.Cos(a) * length, Math.Sin(a) * length);
    }

    public override void Finish(Point at, ModifierKeys mods)
    {
        View.HideSites();
        if (_now is { } n) View.Edit(() => View.Editor.SetConnection(connector, end, n.Glue, n.At));
    }

    public override void Cancel() => View.HideSites();
}

/// <summary>What the pointer draws: a shape of the gallery, a line, a text box or a placeholder of a layout.</summary>
/// <param name="Placeholder">"obj", "body", "pic"… on a layout; null = an ordinary shape.</param>
internal sealed record DrawTool(SlideShapeKind Kind, string? Placeholder = null)
{
    public bool IsLine => Kind.Connector;
}

/// <summary>Drawing something new: a click gives the usual size, Shift squares, circles and straight lines, Ctrl draws from the middle.</summary>
internal sealed class DrawDrag(SlidesView view, Point start, DrawTool tool, bool free) : SlideDrag(view, start)
{
    private readonly SmartGuides _guides = view.GuidesWithout([]);
    private Point _from, _to;
    private Glue? _start, _end;

    public override void Start()
    {
        _from = _to = PageFrom;
        // Alt frees the first corner as it does the other one
        if (free) return;
        if (tool.IsLine && View.SiteNear(PageFrom, 0) is { } g) (_start, _from) = (g.Glue, g.At);
        else _from += _guides.Point(PageFrom, Reach).By;
    }

    protected override void Move(Point at, ModifierKeys mods)
    {
        var p = ToPage(at);
        View.Snapped = Snap.None;
        _end = null;
        bool shift = mods.HasFlag(ModifierKeys.Shift), loose = mods.HasFlag(ModifierKeys.Alt);
        if (tool.IsLine && !loose && View.SiteNear(p, 0) is { } g) (_end, p) = (g.Glue, g.At);
        else if (tool.IsLine && shift) p = LineEndDrag.Straightened(_from, p);
        else if (shift)
        {
            var side = Math.Max(Math.Abs(p.X - _from.X), Math.Abs(p.Y - _from.Y));
            p = new Point(_from.X + Math.CopySign(side, p.X - _from.X), _from.Y + Math.CopySign(side, p.Y - _from.Y));
        }
        else if (!loose)
        {
            View.Snapped = _guides.Point(p, Reach);
            p += View.Snapped.By;
        }
        _to = p;
        var box = Box(mods);
        View.Drawn = (tool, box, _from, _to);
        View.Tip = (tool.IsLine ? View.LengthText((_to - _from).Length) : View.SizeText(box.Width, box.Height), new Point(at.X, at.Y + 34));
        View.Surface.RedrawTop();
    }

    private Rect Box(ModifierKeys mods)
    {
        if (!mods.HasFlag(ModifierKeys.Control)) return new Rect(_from, _to);
        var half = _to - _from;
        return new Rect(_from - half, _from + half);
    }

    public override void Finish(Point at, ModifierKeys mods)
    {
        View.HideSites();
        View.Drawn = null;
        View.InsertDrawn(tool, _from, HasMoved ? _to : null, Box(mods), _start, _end);
    }

    public override void Cancel()
    {
        View.HideSites();
        View.Drawn = null;
    }
}
