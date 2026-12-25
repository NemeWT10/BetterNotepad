using System.IO;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media.Imaging;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Sheet.Wpf.View;

namespace BetterNotepad.Sheet.Wpf;

/// <summary>The selected picture, shape or chart: place, size, turning, mirroring, looks, order, cropping, another picture file.</summary>
public sealed partial class WorkbookView
{
    private Rect _cropFrom;

    /// <summary>What the selected object says about itself; null = none is selected.</summary>
    public ObjectState? SelectedObjectState => _surface.SelectedObject is { } d ? SheetSurface.StateOf(d) : null;

    /// <summary>Fill and outline of the selected object as they are drawn, for the marks in the ribbon's palettes. null for charts and without one.</summary>
    public ShapeLook? SelectedObjectLook
    {
        get
        {
            if (_surface.SelectedObject is not { Kind: DrawingKind.Picture or DrawingKind.Shape or DrawingKind.Connector, Element: { } e } || _book is null) return null;
            return ShapeLook.Resolve(e.Child("xdr:spPr"), e.Child("xdr:style"), _book.Theme);
        }
    }

    // ───────────── protection ─────────────

    /// <summary>The sheet is protected, objects included.</summary>
    private bool ObjectsAreFixed => Sheet?.Protection is { Enabled: true, Objects: false };

    /// <summary>A protected sheet keeps its locked objects as they are: says so and is true then. Without an object: whether a new one may be put onto the sheet.</summary>
    private bool Refuses(SheetDrawing? d = null)
    {
        if (!ObjectsAreFixed || d is { Locked: false }) return false;
        Say("error.protected");
        return true;
    }

    private bool Change(Func<ObjectEditor, ObjectEditor> change, DrawingAnchor? anchor = null)
    {
        FlushText();
        if (_surface.SelectedObject is not { } d || Refuses(d)) return false;
        var done = Try(() => _surface.SelectedObject = Editor.ChangeObject(Sheet!, d, change, anchor), cells: false);
        SelectionChanged?.Invoke();
        return done;
    }

    // ───────────── looks ─────────────

    public void SetObjectFill(ObjectColor color)
    {
        if (_surface.SelectedObject is { Kind: DrawingKind.Chart }) ChangeChart(c => c.SetArea(fill: color));
        else Change(e => e.SetFill(color));
    }

    /// <summary>The outline of the selected object; what is null stays. Width in points, dash by its DrawingML name.</summary>
    public void SetObjectLine(ObjectColor? color = null, double? width = null, string? dash = null)
    {
        if (_surface.SelectedObject is { Kind: DrawingKind.Chart }) ChangeChart(c => c.SetArea(null, color, width, dash));
        else Change(e => e.SetLine(color, width, dash));
    }

    // ───────────── place ─────────────

    /// <summary>Moves, sizes and turns. Made wider or narrower, a box that follows its text takes the height its lines have then.</summary>
    private void MoveObject(SheetDrawing item, ObjectFrame to)
    {
        if (Refuses(item)) return;
        if (item.Kind != DrawingKind.Shape || Math.Abs(to.Box.Width - _surface.FrameOf(item).Box.Width) < 1 || _surface.PieceNow(item) is not IGrowingPiece { FitHeight: not null, FitWidth: null })
        {
            PlaceObject(item, to);
            return;
        }
        using var _ = Editor.Group("Edit.MoveDrawing");
        PlaceObject(item, to);
        FollowText();
    }

    /// <summary>A plain move leaves the object's XML alone.</summary>
    private void PlaceObject(SheetDrawing item, ObjectFrame to)
    {
        var place = to.Place;
        // nothing stands left of the first column or above the first row
        if (place.X < 0 || place.Y < 0) place = new Rect(Math.Max(0, place.X), Math.Max(0, place.Y), place.Width, place.Height);
        var anchor = _surface.AnchorAt(item.Anchor, place);
        var state = SheetSurface.StateOf(item);
        if (to.Angle == state.Rotation && (to.Angle == 0 || to.Box.Size == _surface.FrameOf(item).Box.Size))
        {
            if (anchor != item.Anchor) Try(() => Editor.SetAnchor(Sheet!, item, anchor), cells: false);
            return;
        }
        long Emu(double px) => (long)Math.Round(px / _surface.Scale * Units.EmuPerPixel);
        Try(() => _surface.SelectedObject = Editor.ChangeObject(Sheet!, item, e => e.SetRotation(to.Angle).SetSize(Emu(to.Box.Width), Emu(to.Box.Height)), anchor, "Edit.MoveDrawing"), cells: false);
    }

    /// <summary>Turns the selected object by some degrees around its middle.</summary>
    public void RotateObject(double by)
    {
        FlushText();
        if (_surface.SelectedObject is not { } d || !_surface.CanTurn(d)) return;
        var f = _surface.FrameOf(d);
        MoveObject(d, f with { Angle = ((f.Angle + by) % 360 + 360) % 360 });
        SelectionChanged?.Invoke();
    }

    public void FlipObject(bool vertical)
    {
        if (_surface.SelectedObject is { } d && _surface.CanTurn(d)) Change(e => e.Flip(vertical));
    }

    /// <summary>Whether the selected object keeps its proportions; pictures do unless their file says otherwise.</summary>
    public bool IsObjectLocked => _surface.SelectedObject is { } d && SheetSurface.StateOf(d).Locked;

    public void ToggleObjectLock()
    {
        var on = !IsObjectLocked;
        Change(e => e.SetLock(on));
    }

    /// <summary>Size of the selected drawing in centimeters, as it is without being turned.</summary>
    public Size? ObjectSize
    {
        get
        {
            if (_surface.SelectedObject is not { } d) return null;
            var r = _surface.FrameOf(d).Box;
            double Cm(double px) => Math.Round(px / _surface.Scale / 96 * 2.54, 2);
            return new Size(Cm(r.Width), Cm(r.Height));
        }
    }

    /// <summary>Sets one side; the other follows when the proportions are locked.</summary>
    public void ResizeObject(double? widthCm, double? heightCm)
    {
        FlushText();
        if (_surface.SelectedObject is not { } d) return;
        var f = _surface.FrameOf(d);
        var r = f.Box;
        double Px(double cm) => cm / 2.54 * 96 * _surface.Scale;
        double w = widthCm is { } x ? Px(x) : r.Width, h = heightCm is { } y ? Px(y) : r.Height;
        if (IsObjectLocked && r is { Width: > 0, Height: > 0 })
        {
            if (heightCm is null) h = r.Height * w / r.Width;
            else if (widthCm is null) w = r.Width * h / r.Height;
        }
        MoveObject(d, f.With(new Rect(r.X, r.Y, w, h)));
    }

    /// <summary>Lines the selected drawing up with the used area: "left", "center", "right", "top", "middle", "bottom".</summary>
    public void AlignObject(string how)
    {
        FlushText();
        if (_surface.SelectedObject is not { } d) return;
        var f = _surface.FrameOf(d);
        var r = f.Place;
        var used = UsedArea ?? new CellRange(0, 0, 20, 8);
        double w = _surface.Layout.Columns.Offset(used.Right + 1), h = _surface.Layout.Rows.Offset(used.Bottom + 1);
        var by = how switch
        {
            "left" => new Vector(-r.X, 0), "center" => new Vector(Math.Max(0, (w - r.Width) / 2) - r.X, 0), "right" => new Vector(Math.Max(0, w - r.Width) - r.X, 0),
            "top" => new Vector(0, -r.Y), "middle" => new Vector(0, Math.Max(0, (h - r.Height) / 2) - r.Y), _ => new Vector(0, Math.Max(0, h - r.Height) - r.Y),
        };
        MoveObject(d, f with { Box = Rect.Offset(f.Box, by) });
    }

    /// <summary>To the front or the back of all others, or only past the next one it overlaps.</summary>
    public void OrderObject(bool front, bool all = true)
    {
        FlushText();
        if (_surface.SelectedObject is not { } d || Refuses(d)) return;
        if (all) Try(() => Editor.ReorderDrawing(Sheet!, d, front), cells: false);
        else Try(() => Editor.StepDrawing(Sheet!, d, front, (a, b) => _surface.PlaceOf(a.Anchor).IntersectsWith(_surface.PlaceOf(b.Anchor))), cells: false);
    }

    // ───────────── with the mouse ─────────────

    /// <summary>
    /// Where the dragged object goes. Locked proportions hold at the corners, Shift turns that around; with Shift a move goes along one
    /// axis and turning in steps of 15 degrees.
    /// </summary>
    private ObjectFrame ObjectPlace(Point p)
    {
        var start = _objectFrame;
        var shift = _modifiers().HasFlag(ModifierKeys.Shift);
        var d = p - _dragFrom;
        if (_grip == ObjectGrip.Rotate)
        {
            var at = _surface.OnSheet(p) - start.Center;
            var angle = Math.Atan2(at.X, -at.Y) * 180 / Math.PI * (_surface.Mirrored ? -1 : 1) + (_surface.HandleHangs(_surface.Seen(start)) ? 180 : 0);
            angle = (angle % 360 + 360) % 360;
            var straight = Math.Round(angle / 90) * 90;
            angle = shift ? Math.Round(angle / 15) * 15 : Math.Abs(angle - straight) < 3 ? straight : Math.Round(angle);
            return start with { Angle = angle % 360 };
        }
        if (_grip == ObjectGrip.Body)
        {
            if (shift) d = Math.Abs(d.X) > Math.Abs(d.Y) ? new Vector(d.X, 0) : new Vector(0, d.Y);
            var place = start.Place;
            return start with { Box = Rect.Offset(start.Box, Math.Max(-place.X, d.X), Math.Max(-place.Y, d.Y)) };
        }
        var seen = _surface.Seen(start);
        d = seen.Inside(seen.Center + d) - seen.Center;
        var r = start.Box;
        var (sx, sy) = SideOf(_grip);
        var min = 8 * _surface.PixelsPerDip;
        double w = Math.Max(min, r.Width + sx * d.X), h = Math.Max(min, r.Height + sy * d.Y);
        if (sx != 0 && sy != 0 && IsObjectLocked != shift && r is { Width: > 0, Height: > 0 })
        {
            var k = Math.Max(w / r.Width, h / r.Height);
            (w, h) = (r.Width * k, r.Height * k);
        }
        var box = new Rect(sx < 0 ? r.Right - w : r.X, sy < 0 ? r.Bottom - h : r.Y, w, h);
        return seen.With(box) with { Angle = start.Angle };
    }

    /// <summary>−1, 0 or 1: which sides a handle pulls.</summary>
    private static (int X, int Y) SideOf(ObjectGrip g) => g switch
    {
        ObjectGrip.TopLeft => (-1, -1), ObjectGrip.Top => (0, -1), ObjectGrip.TopRight => (1, -1), ObjectGrip.Right => (1, 0), ObjectGrip.BottomRight => (1, 1), ObjectGrip.Bottom => (0, 1),
        ObjectGrip.BottomLeft => (-1, 1), ObjectGrip.Left => (-1, 0), _ => (0, 0),
    };

    /// <summary>The double arrow follows a turned frame in steps of 45 degrees.</summary>
    private static Cursor CursorOf(ObjectGrip g, double angle)
    {
        var (x, y) = SideOf(g);
        var a = ((Math.Atan2(y, x) * 180 / Math.PI + angle + 22.5) % 180 + 180) % 180;
        return a < 45 ? Cursors.SizeWE : a < 90 ? Cursors.SizeNWSE : a < 135 ? Cursors.SizeNS : Cursors.SizeNESW;
    }

    // ───────────── cropping ─────────────

    public bool IsCropping => _surface.Crop is not null;

    /// <summary>Crops the selected picture in place; the same command again (or Enter, or a click beside it) is done, Esc gives up.</summary>
    public void CropObject()
    {
        if (IsCropping)
        {
            EndCrop(apply: true);
            return;
        }
        if (_surface.SelectedObject is not { Kind: DrawingKind.Picture } d) return;
        if (_readOnly)
        {
            Say("error.readOnly");
            return;
        }
        if (Refuses(d)) return;
        var frame = _surface.FrameOf(d);
        var (left, top, right, bottom) = Shown(SheetSurface.StateOf(d));
        double w = frame.Box.Width / Math.Max(0.01, 1 - left - right), h = frame.Box.Height / Math.Max(0.01, 1 - top - bottom);
        var crop = new CropState(d, frame, new Rect(frame.Box.X - w * left, frame.Box.Y - h * top, w, h));
        if (_surface.DrawingFactory is { } factory && _book!.WholePicture(d) is { } whole)
        {
            double Points(double px) => px / _surface.Scale * 72 / 96;
            crop.Picture = factory.Create(whole, new Size(Points(w), Points(h)), new DrawingScope(_book.Package, d.Part ?? "", _book.Theme));
            if (crop.Picture is ILoadingPiece { IsLoading: true } loading) loading.Ready += () => _surface.InvalidateOver();
        }
        _surface.Crop = crop;
        SelectionChanged?.Invoke();
    }

    /// <summary>What is cut off as it is seen: a mirrored picture is cut on the other side of the file's.</summary>
    private static (double Left, double Top, double Right, double Bottom) Shown(ObjectState s)
    {
        var (l, t, r, b) = s.Crop;
        if (s.FlipH) (l, r) = (r, l);
        if (s.FlipV) (t, b) = (b, t);
        return (l, t, r, b);
    }

    private Rect CropTo(CropState crop, Point p)
    {
        const double least = 10;
        var seen = _surface.Seen(crop.Frame);
        var d = seen.Inside(seen.Center + (p - _dragFrom)) - seen.Center;
        Rect was = _cropFrom, w = crop.Whole;
        if (_grip == ObjectGrip.Body)
            return new Rect(Math.Clamp(was.X + d.X, w.X, Math.Max(w.X, w.Right - was.Width)), Math.Clamp(was.Y + d.Y, w.Y, Math.Max(w.Y, w.Bottom - was.Height)), was.Width, was.Height);
        var (sx, sy) = SideOf(_grip);
        double l = was.Left, t = was.Top, r = was.Right, b = was.Bottom;
        if (sx < 0) l = Math.Clamp(l + d.X, w.Left, r - least);
        if (sx > 0) r = Math.Clamp(r + d.X, l + least, Math.Max(l + least, w.Right));
        if (sy < 0) t = Math.Clamp(t + d.Y, w.Top, b - least);
        if (sy > 0) b = Math.Clamp(b + d.Y, t + least, Math.Max(t + least, w.Bottom));
        return new Rect(new Point(l, t), new Point(r, b));
    }

    private void EndCrop(bool apply)
    {
        if (_surface.Crop is not { } c) return;
        _surface.Crop = null;
        if (apply && c.Cut != c.Frame.Box)
        {
            double Part(double cut, double all) => Math.Clamp(Math.Round(cut / Math.Max(1, all), 5), 0, 0.99);
            double left = Part(c.Cut.Left - c.Whole.Left, c.Whole.Width), right = Part(c.Whole.Right - c.Cut.Right, c.Whole.Width);
            double top = Part(c.Cut.Top - c.Whole.Top, c.Whole.Height), bottom = Part(c.Whole.Bottom - c.Cut.Bottom, c.Whole.Height);
            var state = SheetSurface.StateOf(c.Item);
            if (state.FlipH) (left, right) = (right, left);
            if (state.FlipV) (top, bottom) = (bottom, top);
            var to = _surface.Seen(c.Frame).With(c.Cut) with { Angle = c.Frame.Angle };
            long Emu(double px) => (long)Math.Round(px / _surface.Scale * Units.EmuPerPixel);
            Change(e => e.SetCrop(left, top, right, bottom).SetSize(Emu(to.Box.Width), Emu(to.Box.Height)), _surface.AnchorAt(c.Item.Anchor, to.Place));
        }
        SelectionChanged?.Invoke();
    }

    // ───────────── another picture, the original one ─────────────

    /// <summary>Another picture file in the frame of the selected one: same middle, as large as the frame allows without being distorted.</summary>
    /// <param name="extension">"png", "jpeg", "svg"…</param>
    public void ReplacePicture(byte[] data, string extension)
    {
        if (_surface.SelectedObject is not { Kind: DrawingKind.Picture } d || Refuses(d)) return;
        var f = _surface.FrameOf(d);
        DrawingAnchor? anchor = null;
        var to = f;
        if (PixelsOf(data) is { } size && f.Box is { Width: > 0, Height: > 0 })
        {
            var k = Math.Min(f.Box.Width / size.Width, f.Box.Height / size.Height);
            double w = size.Width * k, h = size.Height * k;
            if (Math.Abs(w - f.Box.Width) > 1 || Math.Abs(h - f.Box.Height) > 1)
            {
                to = f with { Box = new Rect(f.Center.X - w / 2, f.Center.Y - h / 2, w, h) };
                anchor = _surface.AnchorAt(d.Anchor, to.Place);
            }
        }
        long Emu(double px) => (long)Math.Round(px / _surface.Scale * Units.EmuPerPixel);
        Try(() =>
        {
            using var _ = Editor.Group("Edit.ReplacePicture");
            var made = Editor.ReplacePicture(Sheet!, d, data, extension, anchor);
            _surface.SelectedObject = anchor is null ? made : Editor.ChangeObject(Sheet!, made, e => e.SetSize(Emu(to.Box.Width), Emu(to.Box.Height)));
        }, cells: false);
        SelectionChanged?.Invoke();
    }

    /// <summary>The picture as it is in its file: whole, upright, in its own size, without outline and effects.</summary>
    public void ResetPicture()
    {
        if (_surface.SelectedObject is not { Kind: DrawingKind.Picture } d || _book is null) return;
        var f = _surface.FrameOf(d);
        var (left, top, right, bottom) = SheetSurface.StateOf(d).Crop;
        // a drawing without pixels has no size of its own: the uncropped one it had here counts
        var size = d.Target is { } part && _book.Package.Exists(part) && PixelsOf(_book.Package.ReadBytes(part)) is { } own ? new Size(own.Width * _surface.Scale, own.Height * _surface.Scale)
            : new Size(f.Box.Width / Math.Max(0.01, 1 - left - right), f.Box.Height / Math.Max(0.01, 1 - top - bottom));
        var place = new Rect(f.Place.TopLeft, size);
        long Emu(double px) => (long)Math.Round(px / _surface.Scale * Units.EmuPerPixel);
        Change(e => e.ResetPicture().SetSize(Emu(size.Width), Emu(size.Height)), _surface.AnchorAt(d.Anchor, place));
    }

    /// <summary>The size of a picture file in pixels at 96 dpi; null for vector drawings and what cannot be read.</summary>
    internal static Size? PixelsOf(byte[] data)
    {
        try
        {
            using var ms = new MemoryStream(data);
            var f = BitmapFrame.Create(ms, BitmapCreateOptions.DelayCreation | BitmapCreateOptions.IgnoreColorProfile, BitmapCacheOption.None);
            return f is { PixelWidth: > 0, PixelHeight: > 0 } ? new Size(f.PixelWidth * 96 / Sane(f.DpiX), f.PixelHeight * 96 / Sane(f.DpiY)) : null;
        }
        catch (Exception ex) when (ex is NotSupportedException or FileFormatException or IOException or ArgumentException or OverflowException
            or InvalidOperationException or System.Runtime.InteropServices.COMException)
        {
            return null;
        }

        // PNG counts in dots per meter: 95.99 means 96
        static double Sane(double dpi) => double.IsFinite(dpi) && dpi is > 10 and < 5000 ? Math.Abs(dpi - Math.Round(dpi)) < 0.05 ? Math.Round(dpi) : dpi : 96;
    }
}
