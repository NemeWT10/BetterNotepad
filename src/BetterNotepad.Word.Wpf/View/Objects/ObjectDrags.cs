using System.Windows;
using System.Windows.Input;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.Layout;
using BetterNotepad.Word.Wpf.View.Input;

namespace BetterNotepad.Word.Wpf.View.Objects;

/// <summary>Sizing with a handle: pictures keep their proportions (Shift frees them), shapes are free (Shift keeps them). Text flows along live.</summary>
internal sealed class SizeDrag(WordView view, Point start, ObjectPlace place, DrawingLayout was, Handle handle) : Drag(view, start)
{
    private const double Least = 8;

    private readonly double _angle = place.Turn + was.Rotation;
    private readonly bool _picture = ObjectKinds.Of(place.Object) == ObjectKind.Picture;
    private readonly Rect _column = view.ColumnAt(place);
    private Snapper? _snap;
    private DrawingLayout? _now;

    protected override bool ScrollsAtEdge => false;

    protected override void Move(Point at, ModifierKeys mods)
    {
        var scale = View.Surface.Scale;
        // in the direction of the turned frame
        var by = new Vector((at.X - From.X) / scale, (at.Y - From.Y) / scale);
        if (_angle != 0)
        {
            var turn = new System.Windows.Media.RotateTransform(-_angle);
            by = (Vector)turn.Transform((Point)by);
        }
        var (sx, sy) = Handles.Side(handle);
        double w = Math.Max(Least, was.Width + sx * by.X), h = Math.Max(Least, was.Height + sy * by.Y), ratio = was.Width / Math.Max(0.1, was.Height);
        var keep = _picture != mods.HasFlag(ModifierKeys.Shift);
        if (keep)
        {
            // the direction the pointer went farther in decides
            if (sy == 0 || sx != 0 && Math.Abs(w / was.Width - 1) >= Math.Abs(h / was.Height - 1)) h = w / ratio;
            else w = h * ratio;
        }
        View.Guides.Clear();
        View.GuidePage = place.Page;
        if (!mods.HasFlag(ModifierKeys.Alt) && _angle == 0 && View.Shown is { } l && place.Page < l.Pages.Count)
        {
            _snap ??= new Snapper(l.Pages[place.Page], _column, r => r == place.Bounds);
            var reach = 6 / scale;
            if ((sx != 0 || keep) && _snap.Width(place.Bounds.X, w, place.Bounds.Y, h, reach) is { } sw)
            {
                w = sw.Width;
                if (keep) h = w / ratio;
                View.Guides.AddRange(sw.Guides);
            }
            else if ((sy != 0 || keep) && _snap.Height(place.Bounds.X, w, place.Bounds.Y, h, reach) is { } sh)
            {
                h = sh.Height;
                if (keep) w = h * ratio;
                View.Guides.AddRange(sh.Guides);
            }
        }
        // whole tenths of a millimeter
        w = Math.Round(w * 2) / 2;
        h = Math.Round(h * 2) / 2;
        _now = was with { Width = w, Height = h };
        // the opposite edge stays where it is
        if (was.Wrap != WrapKind.Inline)
        {
            if (sx < 0 && was.XAlign is null) _now = _now with { X = was.X + was.Width - w };
            if (sy < 0 && was.YAlign is null) _now = _now with { Y = was.Y + was.Height - h };
        }
        View.Tip = (View.SizeText(w, h), new Point(at.X, at.Y + 34));
        View.Preview(e =>
        {
            e.SetDrawing(place.At, _now);
            return place.At;
        });
        View.Surface.RedrawTop();
    }

    public override void Finish(Point at)
    {
        Clear();
        View.EndPreview(show: _now is null);
        if (_now is { } layout) View.ChangeObject(layout);
    }

    public override void Cancel()
    {
        Clear();
        View.EndPreview();
    }

    private void Clear()
    {
        View.Tip = null;
        View.Guides.Clear();
    }
}

/// <summary>Turning with the round handle: sticks to multiples of 45°, with Shift to steps of 15°.</summary>
internal sealed class TurnDrag(WordView view, Point start, ObjectPlace place, DrawingLayout was) : Drag(view, start)
{
    private double? _now;

    protected override bool ScrollsAtEdge => false;

    protected override void Move(Point at, ModifierKeys mods)
    {
        var frame = View.Surface.ToSurface(place.Page, place.Bounds);
        var center = new Point(frame.X + frame.Width / 2, frame.Y + frame.Height / 2);
        var a = (Math.Atan2(at.Y - center.Y, at.X - center.X) * 180 / Math.PI + 90 - place.Turn + 720) % 360;
        var step = mods.HasFlag(ModifierKeys.Shift) ? 15 : 45;
        var near = Math.Round(a / step) * step;
        a = mods.HasFlag(ModifierKeys.Shift) || Math.Abs(a - near) < 4 ? near % 360 : Math.Round(a);
        _now = a;
        View.Tip = ($"{a:0}°", new Point(at.X, at.Y - 30));
        View.Turning(place.Turn + a);
        View.Preview(e =>
        {
            e.SetDrawing(place.At, was with { Rotation = a });
            return place.At;
        });
    }

    public override void Finish(Point at)
    {
        View.Tip = null;
        View.Turning(null);
        View.EndPreview(show: _now is null);
        if (_now is { } a) View.ChangeObject(was with { Rotation = a });
    }

    public override void Cancel()
    {
        View.Tip = null;
        View.Turning(null);
        View.EndPreview();
    }
}

/// <summary>
/// Moving an object. One that stands in the text goes from line to line behind an insertion mark; one beside the text goes anywhere,
/// sticks to guide lines, and the text flows around it at every moment.
/// </summary>
internal sealed class MoveDrag(WordView view, Point start, ObjectPlace place, DrawingLayout was) : Drag(view, start)
{
    // everything is measured on the pages as they were: the preview must not feed back into itself
    private readonly DocumentLayout? _base = view.Shown;
    private readonly Vector _grip = Grip(view, start, place);
    private (DocPosition At, DrawingLayout Layout)? _to;
    /// <summary>For a picture on a line of its own: the paragraphs that go with it (its caption), and in front of which one they land.</summary>
    private readonly int _block = was.Wrap == WrapKind.Inline ? view.BlockOf(place.At) : 0;
    private DocPosition? _between;

    /// <summary>What a press without movement means; null = nothing more than the selection.</summary>
    public Action? Clicked { get; init; }

    private static Vector Grip(WordView view, Point start, ObjectPlace place)
    {
        var (_, p) = view.Surface.ToPage(start, place.Page);
        return p - place.Bounds.TopLeft;
    }

    protected override void Move(Point at, ModifierKeys mods)
    {
        if (_base is not { } l) return;
        View.Surface.Cursor = Cursors.SizeAll;
        var (page, p) = View.Surface.ToPage(at);
        if (page < 0 || page >= l.Pages.Count) return;
        if (was.Wrap == WrapKind.Inline) MoveInText(l, page, p);
        else MoveFreely(l, page, p, mods);
    }

    private void MoveInText(DocumentLayout l, int page, Point p)
    {
        var hit = place.At.Story.Kind == StoryKind.TextBox ? l.HitBox(page, p, place.At.Story) ?? new HitResult { Kind = HitKind.None }
            : l.HitTest(page, p, place.At.Story.Kind is StoryKind.Header or StoryKind.Footer ? HitScope.HeaderFooter : HitScope.Body, new BoxHits(0, Ignored: true));
        if (hit.Kind == HitKind.None || hit.Position.Story != place.At.Story) return;
        var to = hit.Position;
        if (_block > 0)
        {
            MoveBlock(l, page, p, to);
            return;
        }
        if (hit is { Kind: HitKind.Object, Object: { } o } && p.X > o.Bounds.X + o.Bounds.Width / 2) to = to.At(o.Offset + 1);
        // right before and behind itself is where it already is
        if (to.Path == place.At.Path && (to.Offset == place.At.Offset || to.Offset == place.At.Offset + 1))
        {
            _to = null;
            View.EndPreview();
            return;
        }
        if (_to is { } had && had.At == to) return;
        _to = (to, was);
        View.Preview(e => e.MoveDrawing(place.At, to));
    }

    /// <summary>On a line of its own it goes from gap to gap between paragraphs: text is never torn apart.</summary>
    private void MoveBlock(DocumentLayout l, int page, Point p, DocPosition over)
    {
        var d = l.Document;
        // above or below the paragraph under the pointer
        var to = WordView.IsUpperHalf(l, page, over, p) ? over.At(0) : View.Behind(d, over);
        int first = place.At.Path.Last, at = to.Path.Last;
        var same = to.Path.Container == place.At.Path.Container && at >= first && at <= first + _block && !(at == first + _block - 1 && to.Offset > 0);
        if (same)
        {
            _between = null;
            View.EndPreview();
            return;
        }
        if (_between == to) return;
        _between = to;
        View.Preview(e => View.MoveBlock(e, place.At, _block, to));
    }

    private void MoveFreely(DocumentLayout l, int page, Point p, ModifierKeys mods)
    {
        var target = l.Pages[page];
        var r = new Rect(p - _grip, place.Bounds.Size);
        // the paper is the limit
        r.X = Math.Clamp(r.X, Math.Min(0, target.Width - r.Width), Math.Max(0, target.Width - r.Width));
        r.Y = Math.Clamp(r.Y, Math.Min(0, target.Height - r.Height), Math.Max(0, target.Height - r.Height));
        View.Guides.Clear();
        View.GuidePage = page;
        var column = ColumnFor(target, r);
        if (!mods.HasFlag(ModifierKeys.Alt)) r = new Snapper(target, column, x => page == place.Page && x == place.Bounds).Move(r, 6 / View.Surface.Scale, View.Guides);

        var free = was.Wrap is WrapKind.InFront or WrapKind.Behind;
        DocPosition anchor;
        DrawingLayout layout;
        if (free || place.At.Story.Kind != StoryKind.Body)
        {
            anchor = place.At.Story.Kind != StoryKind.Body || page == place.Page ? place.At : WordView.AnchorOn(target) ?? place.At;
            layout = was with { XFrom = "page", XAlign = null, X = r.X, YFrom = "page", YAlign = null, Y = r.Y };
        }
        else
        {
            // it goes with the paragraph beside it, and stays at the edge it was put to
            if (Beside(target, r) is not { } box) return;
            anchor = box.At(0);
            double left = Math.Abs(r.Left - column.Left), right = Math.Abs(r.Right - column.Right), top = box.Lines.Count > 0 ? box.Lines[0].Top : box.Bounds.Top;
            layout = was with
            {
                XFrom = "column", XAlign = left < 0.6 ? "left" : right < 0.6 ? "right" : null, X = left < 0.6 || right < 0.6 ? 0 : r.X - column.Left, YFrom = "paragraph", YAlign = null, Y = r.Y - top,
            };
        }
        _to = (anchor, layout);
        Show(anchor, layout);
        // what a paragraph offset is measured from is the layout's business: look where the picture came to stand and correct it once
        if (!free && layout.YFrom == "paragraph" && View.PreviewPlace is { } got && got.Page == page && Math.Abs(got.Bounds.Y - r.Y) is > 0.5 and < 60)
        {
            layout = layout with { Y = layout.Y + r.Y - got.Bounds.Y };
            _to = (anchor, layout);
            Show(anchor, layout);
        }
        View.Surface.RedrawTop();
    }

    private void Show(DocPosition anchor, DrawingLayout layout) => View.Preview(e => Apply(e, anchor, layout));

    private DocPosition Apply(DocumentEditor e, DocPosition anchor, DrawingLayout layout)
    {
        if (anchor.Story == place.At.Story && anchor.Path != place.At.Path) return e.MoveDrawing(place.At, anchor, layout);
        e.SetDrawing(place.At, layout);
        return place.At;
    }

    internal static Rect ColumnFor(PageLayout page, Rect r)
    {
        var middle = r.X + r.Width / 2;
        foreach (var c in page.Columns)
            if (middle >= c.Left && middle <= c.Right && r.Y <= c.Bottom && r.Bottom >= c.Top) return c;
        return page.Columns.Count > 0 ? page.Columns.MinBy(c => Math.Abs(c.X + c.Width / 2 - middle)) : page.Body;
    }

    /// <summary>The paragraph level with the top of the object.</summary>
    private static ParagraphBox? Beside(PageLayout page, Rect r)
    {
        ParagraphBox? best = null;
        foreach (var p in page.Paragraphs)
        {
            if (p.Repeated || p.Cell is not null || p.Story.Kind != StoryKind.Body || !p.HasStart) continue;
            if (best is null || p.Bounds.Top <= r.Top + 2 && p.Bounds.Top > best.Bounds.Top) best = p;
        }
        return best;
    }

    public override void Finish(Point at)
    {
        View.Guides.Clear();
        if (!HasMoved) Clicked?.Invoke();
        View.EndPreview(show: _to is null && _between is null);
        if (_between is { } between)
        {
            View.Commit(EditKind.Image, e =>
            {
                var now = View.MoveBlock(e, place.At, _block, between);
                e.Select(new DocRange(now, now.At(now.Offset + 1)));
            });
            return;
        }
        if (_to is not { } to) return;
        View.Commit(EditKind.Image, e =>
        {
            var now = was.Wrap == WrapKind.Inline ? e.MoveDrawing(place.At, to.At) : Apply(e, to.At, to.Layout);
            e.Select(new DocRange(now, now.At(now.Offset + 1)));
        });
    }

    public override void Cancel()
    {
        View.Guides.Clear();
        View.EndPreview();
    }
}
