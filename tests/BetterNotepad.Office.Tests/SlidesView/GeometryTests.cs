using System.Windows;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.View.Desk;
using BetterNotepad.Slides.Wpf.View.Objects;

namespace BetterNotepad.Office.Tests.SlidesViews;

/// <summary>The mathematics of the canvas: zoom and scrolling, handles, smart guides.</summary>
public sealed class GeometryTests
{
    private static readonly Size Wide = new(960, 540);

    // ───────────── canvas ─────────────

    [Fact]
    public void The_whole_slide_fits_and_stands_in_the_middle()
    {
        var g = new CanvasGeometry { View = new Size(1000, 700), Page = Wide };
        g = g with { Zoom = g.Fit };
        Assert.Equal((0, 0), (g.MaxX, g.MaxY));
        Assert.Equal(CanvasGeometry.Margin, g.PageRect.Left, 0);
        Assert.Equal(g.PageRect.Top, 700 - g.PageRect.Bottom, 3);
        var p = g.ToPage(g.ToView(new Point(123, 45)));
        Assert.Equal((123, 45), (Math.Round(p.X, 6), Math.Round(p.Y, 6)));
    }

    [Theory, InlineData(0.5), InlineData(1.7), InlineData(4), InlineData(9)]
    public void Zooming_keeps_the_point_under_the_pointer(double zoom)
    {
        var g = new CanvasGeometry { View = new Size(800, 600), Page = Wide, Zoom = 2 }.Scrolled(300, 200);
        var at = new Point(500, 260);
        var before = g.ToPage(at);
        var now = g.Zoomed(zoom, at);
        Assert.InRange(now.Zoom, CanvasGeometry.MinZoom, CanvasGeometry.MaxZoom);
        if (zoom < 1) return; // all of it is in sight then
        Assert.Equal(before.X, now.ToPage(at).X, 1);
        Assert.Equal(before.Y, now.ToPage(at).Y, 1);
    }

    [Fact]
    public void What_sticks_out_of_the_slide_can_be_reached()
    {
        var g = new CanvasGeometry { View = new Size(1400, 900), Page = Wide, Zoom = 1 };
        Assert.Equal(0, g.MaxX);
        g = g with { Content = new Rect(-400, 0, 300, 100) };
        Assert.True(g.MaxX > 0);
        Assert.True(g.Scrolled(0, 0).ToView(new Point(-400, 0)).X >= 0);
        Assert.True(g.Scrolled(1e9, 0).ToView(new Point(960, 0)).X <= 1400);
    }

    [Fact]
    public void Steps_of_the_zoom_and_showing_a_place()
    {
        var g = new CanvasGeometry { View = new Size(800, 600), Page = Wide, Zoom = 1 };
        Assert.Equal((1.1, 0.9), (g.Step(1), g.Step(-1)));
        g = g with { Zoom = 4 };
        Assert.Equal(CanvasGeometry.MaxZoom, g.Step(1));
        var place = new Rect(900, 500, 30, 20);
        var r = g.Revealing(place).ToView(place);
        Assert.True(new Rect(0, 0, 800, 600).Contains(r), r.ToString());
        // what is in sight already does not move
        Assert.Equal(g.Revealing(place), g.Revealing(place).Revealing(place));
    }

    // ───────────── handles ─────────────

    [Fact]
    public void A_side_moves_and_the_opposite_one_stays()
    {
        var f = new ShapeFrame(100, 100, 200, 100);
        Assert.Equal(new Rect(100, 100, 230, 100), f.Resized(1, 0, new Vector(30, 99), false, false).Box);
        Assert.Equal(new Rect(130, 120, 170, 80), f.Resized(-1, -1, new Vector(30, 20), false, false).Box);
        Assert.Equal(new Rect(70, 100, 260, 100), f.Resized(1, 0, new Vector(30, 0), false, true).Box);
        Assert.Equal(new Rect(100, 100, 300, 150), f.Resized(1, 1, new Vector(100, 10), true, false).Box);
    }

    [Theory, InlineData(30), InlineData(90), InlineData(217)]
    public void A_turned_shape_grows_in_its_own_direction(double angle)
    {
        var f = new ShapeFrame(100, 100, 200, 100, angle);
        var corner = f.ToPage.Transform(new Point(0, 0));
        var a = angle * Math.PI / 180;
        var now = f.Resized(1, 1, new Vector(40 * Math.Cos(a), 40 * Math.Sin(a)), false, false);
        Assert.Equal((240, 100), (Math.Round(now.Width, 6), Math.Round(now.Height, 6)));
        var stays = now.ToPage.Transform(new Point(0, 0));
        Assert.Equal(corner.X, stays.X, 6);
        Assert.Equal(corner.Y, stays.Y, 6);
    }

    [Fact]
    public void Pulled_over_the_other_side_it_turns_over()
    {
        var now = new ShapeFrame(100, 100, 200, 100).Resized(1, 0, new Vector(-250, 0), false, false);
        Assert.Equal(new Rect(50, 100, 50, 100), now.Box);
        Assert.True(now.FlipH);
        Assert.False(now.FlipV);
    }

    [Fact]
    public void Turning_catches_and_steps()
    {
        var f = new ShapeFrame(0, 0, 100, 100);
        Assert.Equal(0, f.TurnedTo(new Point(51, -80), false, false));
        Assert.Equal(90, f.TurnedTo(new Point(200, 53), false, false));
        Assert.Equal(15, f.TurnedTo(new Point(50 + Math.Sin(0.2) * 90, 50 - Math.Cos(0.2) * 90), true, false));
        Assert.Equal(2, f.TurnedTo(new Point(50 + Math.Sin(0.035) * 90, 50 - Math.Cos(0.035) * 90), false, true));
    }

    [Fact]
    public void Several_shapes_grow_together()
    {
        Rect from = new(0, 0, 200, 100), to = new(0, 0, 400, 100);
        Assert.Equal(new Rect(200, 0, 200, 50), new ShapeFrame(100, 0, 100, 50).Within(from, to, false, false).Box);
        // one that lies on its side gets higher where the others get wider
        var side = new ShapeFrame(0, 25, 100, 50, 90).Within(from, to, false, false);
        Assert.Equal((100, 100), (side.Width, side.Height));
        Assert.True(new ShapeFrame(100, 0, 100, 50).Within(from, from, true, false) is { X: 0, FlipH: true });
    }

    [Fact]
    public void Boxes_survive_the_way_to_points_and_back()
    {
        var b = new ShapeBox(1234567, 7654321, 3333333, 1111111, 33.5, true);
        Assert.Equal(b, ShapeFrame.Of(b).ToBox());
        Assert.Equal(new Rect(25, -25, 50, 150), new ShapeFrame(-25, 25, 150, 50, 90).Bounds is var r ? new Rect(Math.Round(r.X, 6), Math.Round(r.Y, 6), Math.Round(r.Width, 6), Math.Round(r.Height, 6)) : default);
    }

    // ───────────── smart guides ─────────────

    [Fact]
    public void Edges_and_middles_line_up()
    {
        var s = new SmartGuides(Wide, [new Rect(100, 50, 200, 80)]);
        var snap = s.Move(new Rect(103, 300, 120, 60), 6);
        Assert.Equal(-3, snap.By.X, 6);
        Assert.Contains(snap.Lines, l => l is { Vertical: true, At: 100, From: 50, To: 360 });
        // the middle of the slide
        snap = s.Move(new Rect(477 - 60, 400, 120, 60), 6);
        Assert.Equal(3, snap.By.X, 6);
        Assert.Contains(snap.Lines, l => l is { Vertical: true, At: 480 });
        // too far away
        Assert.Equal(default, s.Move(new Rect(560, 370, 37, 41), 6).By);
        Assert.Empty(s.Move(new Rect(560, 370, 37, 41), 6).Lines);
    }

    [Fact]
    public void Equal_distances_between_and_beside_neighbors()
    {
        var s = new SmartGuides(Wide, [new Rect(100, 100, 100, 100), new Rect(500, 130, 100, 100)]);
        var between = s.Move(new Rect(304, 112, 100, 60), 6);
        Assert.Equal(-4, between.By.X, 6);
        Assert.Equal([new GapMark(true, 200, 300, 142), new GapMark(true, 400, 500, 142)], between.Gaps);
        // the third in a row takes the distance of the first two
        s = new SmartGuides(Wide, [new Rect(100, 100, 100, 100), new Rect(230, 100, 100, 100)]);
        var third = s.Move(new Rect(363, 113, 80, 60), 6);
        Assert.Equal(-3, third.By.X, 6);
        Assert.Equal(2, third.Gaps.Count);
    }

    [Fact]
    public void Equal_sizes_while_resizing()
    {
        var s = new SmartGuides(Wide, [new Rect(100, 100, 150, 100)]);
        var snap = s.Resize(new Rect(600, 317, 147, 61), 1, 0, 6);
        Assert.Equal(3, snap.By.X, 6);
        Assert.Equal(2, snap.Gaps.Count);
        Assert.Equal(-3, s.Resize(new Rect(603, 317, 147, 61), -1, 0, 6).By.X, 6);
    }

    [Fact]
    public void Own_guides_and_the_grid()
    {
        var s = new SmartGuides(Wide, []) { Guides = [(true, 333)], Grid = 10, Smart = false };
        Assert.Equal(2, s.Move(new Rect(331, 47, 50, 50), 6).By.X, 6);
        Assert.Equal(3, s.Move(new Rect(331, 47, 50, 50), 6).By.Y, 6);
        Assert.Equal(new Vector(0, 0), new SmartGuides(Wide, []) { Smart = false }.Move(new Rect(331, 47, 50, 50), 6).By);
        // a direction that is held does not move
        Assert.Equal(0, s.Move(new Rect(331, 47, 50, 50), 6, across: false).By.X);
    }
}
