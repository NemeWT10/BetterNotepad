using System.Collections.Immutable;
using System.Globalization;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Writing;

namespace BetterNotepad.Slides.Editing;

/// <summary>Where shapes are: from the measures of a group to those around it and back, and the changes of a:xfrm.</summary>
internal static class Placement
{
    /// <summary>A box of a member in the measures the group itself stands in.</summary>
    public static ShapeBox ToParent(ShapeBox b, ShapeBox group, ShapeBox child)
    {
        double sx = child.Width > 0 ? group.Width / (double)child.Width : 1, sy = child.Height > 0 ? group.Height / (double)child.Height : 1;
        double cx = group.X + (b.CenterX - child.X) * sx, cy = group.Y + (b.CenterY - child.Y) * sy;
        var (w, h) = b.IsSideways ? (b.Width * sy, b.Height * sx) : (b.Width * sx, b.Height * sy);
        var (rotation, flipH, flipV) = (b.Rotation, b.FlipH, b.FlipV);
        if (group.FlipH) (cx, rotation, flipH) = (2 * group.CenterX - cx, -rotation, !flipH);
        if (group.FlipV) (cy, rotation, flipV) = (2 * group.CenterY - cy, -rotation, !flipV);
        (cx, cy) = Turn(cx, cy, group.CenterX, group.CenterY, group.Rotation);
        return Around(cx, cy, w, h, rotation + group.Rotation, flipH, flipV);
    }

    /// <summary>The way back.</summary>
    public static ShapeBox FromParent(ShapeBox b, ShapeBox group, ShapeBox child)
    {
        double sx = child.Width > 0 ? group.Width / (double)child.Width : 1, sy = child.Height > 0 ? group.Height / (double)child.Height : 1;
        var (cx, cy) = Turn(b.CenterX, b.CenterY, group.CenterX, group.CenterY, -group.Rotation);
        var (rotation, flipH, flipV) = (b.Rotation - group.Rotation, b.FlipH, b.FlipV);
        if (group.FlipV) (cy, rotation, flipV) = (2 * group.CenterY - cy, -rotation, !flipV);
        if (group.FlipH) (cx, rotation, flipH) = (2 * group.CenterX - cx, -rotation, !flipH);
        if (sx == 0) sx = 1;
        if (sy == 0) sy = 1;
        var (w, h) = Office.Drawing.ObjectState.IsQuarter(rotation) ? (b.Width / sy, b.Height / sx) : (b.Width / sx, b.Height / sy);
        return Around(child.X + (cx - group.X) / sx, child.Y + (cy - group.Y) / sy, w, h, rotation, flipH, flipV);
    }

    public static (double X, double Y) Turn(double x, double y, double cx, double cy, double degrees)
    {
        if (degrees == 0) return (x, y);
        double a = degrees * Math.PI / 180, sin = Math.Sin(a), cos = Math.Cos(a), dx = x - cx, dy = y - cy;
        return (cx + dx * cos - dy * sin, cy + dx * sin + dy * cos);
    }

    public static ShapeBox Around(double cx, double cy, double w, double h, double rotation = 0, bool flipH = false, bool flipV = false)
    {
        rotation = Math.Round((rotation % 360 + 360) % 360, 4);
        if (rotation >= 360) rotation = 0;
        long width = Round(w), height = Round(h);
        return new ShapeBox(Round(cx - width / 2.0), Round(cy - height / 2.0), width, height, rotation, flipH, flipV);
    }

    private static long Round(double v) => (long)Math.Round(v, MidpointRounding.AwayFromZero);

    public static ShapeBox ToPage(ShapeBox box, IReadOnlyList<GroupShape> groups)
    {
        for (var i = groups.Count - 1; i >= 0; i--) box = ToParent(box, groups[i].OwnBox ?? default, groups[i].ChildBox);
        return box;
    }

    public static ShapeBox FromPage(ShapeBox box, IReadOnlyList<GroupShape> groups)
    {
        foreach (var g in groups) box = FromParent(box, g.OwnBox ?? default, g.ChildBox);
        return box;
    }

    public static ShapeBox Union(IEnumerable<ShapeBox> boxes)
    {
        long left = long.MaxValue, top = long.MaxValue, right = long.MinValue, bottom = long.MinValue;
        foreach (var b in boxes)
        {
            var o = b.Bounds;
            (left, top, right, bottom) = (Math.Min(left, o.X), Math.Min(top, o.Y), Math.Max(right, o.Right), Math.Max(bottom, o.Bottom));
        }
        return left == long.MaxValue ? default : new ShapeBox(left, top, right - left, bottom - top);
    }

    // ───────────── changing ─────────────

    /// <summary>The shape at another place, in the measures it stands in. A table's columns and rows share its new size.</summary>
    public static Shape WithBox(Shape shape, ShapeBox box)
    {
        if (shape is TableShape t && shape.OwnBox is { } was && (box.Width != was.Width || box.Height != was.Height)) shape = t.With(Scaled(t.Table, box.Width / (double)Math.Max(was.Width, 1), box.Height / (double)Math.Max(was.Height, 1)));
        return shape.Change((e, s) =>
        {
            var frame = s.Name == "p:graphicFrame";
            var name = frame ? "p:xfrm" : "a:xfrm";
            var holder = frame ? s : s.Child("p:spPr") ?? s.Child("p:grpSpPr");
            if (holder is null) return;
            if (holder.Child(name) is not { } x)
            {
                e.Add(holder, PageXml.Transform(box, name), frame ? ["p:nvGraphicFramePr", "p:xfrm", "a:graphic"] : Orders.ShapeProperties);
                return;
            }
            var rot = (int)Math.Round(box.Rotation * 60000) % 21600000;
            e.SetAttribute(x, "rot", rot == 0 ? null : rot.ToString(CultureInfo.InvariantCulture));
            e.SetAttribute(x, "flipH", box.FlipH ? "1" : null);
            e.SetAttribute(x, "flipV", box.FlipV ? "1" : null);
            string[] order = ["a:off", "a:ext", "a:chOff", "a:chExt"];
            e.Set(x, "a:off", string.Create(CultureInfo.InvariantCulture, $"<a:off x=\"{box.X}\" y=\"{box.Y}\"/>"), order);
            e.Set(x, "a:ext", string.Create(CultureInfo.InvariantCulture, $"<a:ext cx=\"{box.Width}\" cy=\"{box.Height}\"/>"), order);
        }, true);
    }

    private static Table Scaled(Table t, double x, double y) =>
        t.With([.. t.Columns.Select(c => c.With(Math.Max(Round(c.Width * x), 1)))], [.. t.Rows.Select(r => r.With(Math.Max(Round(r.Height * y), 1)))]);

    /// <summary>The group with its frame drawn around its members again; none of them moves on the page.</summary>
    public static GroupShape Refit(GroupShape g)
    {
        if (g.Children.IsEmpty || g.OwnBox is not { } box) return g;
        var child = g.ChildBox;
        var inner = Union(g.Children.Select(static c => c.OwnBox).OfType<ShapeBox>());
        if (inner.Width == 0 && inner.Height == 0 || inner == child) return g;
        var outer = ToParent(inner, box, child) with { Rotation = box.Rotation, FlipH = box.FlipH, FlipV = box.FlipV };
        return (GroupShape)WithBox(g, outer).Change((e, s) =>
        {
            if (s.Path("p:grpSpPr", "a:xfrm") is not { } x) return;
            string[] order = ["a:off", "a:ext", "a:chOff", "a:chExt"];
            e.Set(x, "a:chOff", string.Create(CultureInfo.InvariantCulture, $"<a:chOff x=\"{inner.X}\" y=\"{inner.Y}\"/>"), order);
            e.Set(x, "a:chExt", string.Create(CultureInfo.InvariantCulture, $"<a:chExt cx=\"{inner.Width}\" cy=\"{inner.Height}\"/>"), order);
        });
    }

    /// <summary>All groups around some shapes, refitted from the inside out.</summary>
    public static SlidePage RefitGroups(SlidePage page, IEnumerable<int> members)
    {
        foreach (var id in members)
            foreach (var g in page.GroupsAround(id).Reverse()) page = page.WithShape(g.Id, static s => Refit((GroupShape)s));
        return page;
    }
}
