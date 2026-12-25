using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Wpf;

namespace BetterNotepad.Office.Tests.Grid;

/// <summary>An overlay such as the print view: it draws over the sheet, gets mouse and keys first, and nothing below it is edited.</summary>
public sealed class OverlayTests
{
    /// <summary>Dims everything outside of an area whose right edge can be dragged.</summary>
    private sealed class Dimmer : SheetOverlay
    {
        public CellRange Area = ViewHarness.R("B2:D6");
        public readonly List<string> Seen = [];
        public readonly List<OverlayPane> Panes = [];
        public Key? Wants;
        private bool _pulls;

        public override void DrawCells(DrawingContext dc, OverlayPane pane)
        {
            Panes.Add(pane);
            var dim = new CombinedGeometry(GeometryCombineMode.Exclude, new RectangleGeometry(pane.Bounds), new RectangleGeometry(pane.Area(Area)));
            dc.DrawGeometry(new SolidColorBrush(Color.FromArgb(0x70, 0x20, 0x24, 0x30)), null, dim);
            dc.DrawRectangle(null, new Pen(Brushes.RoyalBlue, 2 * pane.PixelsPerDip), pane.Area(Area));
        }

        public override void DrawHeadings(DrawingContext dc, OverlayPane pane) =>
            dc.DrawRectangle(new SolidColorBrush(Color.FromArgb(0x60, 0x41, 0x69, 0xE1)), null, new Rect(new Point(pane.X(Area.Left), 0),
                new Point(pane.X(Area.Right + 1), pane.ColumnHeading.Bottom)));

        public override bool Down(OverlayPoint at, MouseButton button, ModifierKeys keys)
        {
            Seen.Add($"down {at.Place} {at.Row},{at.Column}");
            return _pulls = at.Column == Area.Right;
        }

        public override void Move(OverlayPoint at)
        {
            Seen.Add($"move {at.Place} {at.Row},{at.Column}");
            if (!_pulls) return;
            Area = Area with { Right = Math.Max(Area.Left, at.Column) };
            Redraw();
        }

        public override void Up(OverlayPoint at)
        {
            Seen.Add("up");
            _pulls = false;
        }

        public override bool Key(Key key, ModifierKeys keys) => key == Wants;
    }

    private static void With(Action<ViewHarness, Dimmer> test) => GridHarness.OnUi(() =>
    {
        using var h = new ViewHarness();
        h.Fill("B2", ["Miasto", "Ile", "Cena"], ["Gdańsk", 5, 1.5], ["Kraków", 7, 2.5], ["Poznań", 3, 9.5]).Select("C3:D4");
        test(h, new Dimmer());
    });

    private static Point At(ViewHarness h, string range)
    {
        h.View.UpdateLayout();
        var r = h.View.Surface.CellRect(ViewHarness.R(range));
        return new Point(r.X + r.Width / 2, r.Y + r.Height / 2);
    }

    [Fact]
    public void ItDrawsOverTheCellsAndTheirHeadings() => With((h, o) =>
    {
        h.View.Overlay = o;
        var picture = GridHarness.Draw(h.View, 900, 420);
        GridHarness.Save(picture, "view-overlay");
        var pane = Assert.Single(o.Panes.TakeLast(1));
        Assert.Equal((0, 0), (pane.FirstRow, pane.FirstColumn));
        Assert.Equal(h.View.Surface.CellRect(ViewHarness.R("C3")).TopLeft, new Point(pane.X(2), pane.Y(2)));
        Assert.Equal(h.View.Surface.CellRect(ViewHarness.R("B2:D6")), pane.Area(o.Area));
        // whole columns do not become rectangles of millions of pixels
        Assert.True(pane.Area(ViewHarness.R("B:B")).Height < 2000);
        // no selection frame below it, and it comes back afterwards
        uint Frame()
        {
            var r = h.View.Surface.CellRect(ViewHarness.R("C3:D4"));
            return GridHarness.Pixel(GridHarness.Draw(h.View.Surface, 900, 360), (int)(r.X + GridHarness.Px(30)), (int)r.Y - 1);
        }
        var with = Frame();
        h.View.Overlay = null;
        Assert.NotEqual(with, Frame());
        Assert.Equal("C3:D4", h.Selected);
    });

    [Fact]
    public void ItGetsTheMouseAndNothingIsSelected() => With((h, o) =>
    {
        h.View.Overlay = o;
        h.View.DragMouse(At(h, "D3"), At(h, "F3"));
        Assert.Equal(["down Cells 2,3", "move Cells 2,5", "up"], o.Seen);
        Assert.Equal("B2:F6", o.Area.ToString());
        Assert.Equal("C3:D4", h.Selected);
        o.Seen.Clear();
        h.View.Click(At(h, "A1"));
        h.View.Click(At(h, "B2"), clicks: 2);
        Assert.Equal(["down Cells 0,0", "down Cells 1,1"], o.Seen); // refused: no move, no up
        Assert.False(h.View.IsEditing);
        h.View.Click(new Point(3, 60));
        h.View.Click(new Point(120, 5));
        Assert.Equal(["RowHeading", "ColumnHeading"], o.Seen.TakeLast(2).Select(s => s.Split(' ')[1]));
    });

    [Fact]
    public void KeysScrollAndDoNotEdit() => With((h, o) =>
    {
        h.View.Overlay = o;
        var rows = h.View.Surface.Layout.MainRows;
        h.Key(Key.Down).Key(Key.Down);
        Assert.Equal((2, "C3:D4"), (rows.FirstVisible, h.Selected));
        h.Key(Key.Home, ctrl: true);
        Assert.Equal(0, rows.FirstVisible);
        h.Key(Key.Delete).Key(Key.F2).Key(Key.B, ctrl: true);
        Assert.Equal(("5", false, false), (h.Text("C3"), h.View.IsEditing, h.Sheet.Style(2, 2).Font.Bold));
        Assert.False(h.View.HandleKey(Key.P, false, true, false)); // the app may have it
        o.Wants = Key.Down;
        h.Key(Key.Down);
        Assert.Equal(0, rows.FirstVisible);

        var r = SheetCommands.Connect(h.View) as BetterNotepad.Office.Wpf.Ribbon.IRibbonCommands;
        Assert.False(r!.State("sheet.bold").Enabled);
        Assert.True(r.State("sheet.orientation.set").Enabled);

        var shown = 0;
        h.View.SheetShown += () => shown++;
        h.Book.Editor.AddSheet(1);
        h.Key(Key.PageUp, ctrl: true).Key(Key.PageDown, ctrl: true);
        Assert.True(shown >= 2);
        Assert.Same(o, h.View.Overlay);
        h.View.Overlay = null;
        Assert.True(r.State("sheet.bold").Enabled);
    });

    [Fact]
    public void ARangeIsBroughtIntoViewAndZoomed() => With((h, _) =>
    {
        h.View.ShowRange(ViewHarness.R("H40:M60"));
        var l = h.View.Surface.Layout;
        Assert.True(l.MainRows.FirstVisible <= 39 && l.MainRows.LastWhole >= 59);
        h.View.ZoomTo(ViewHarness.R("A1:Z100"));
        h.View.UpdateLayout();
        Assert.True(h.View.Zoom < 0.5 && l.MainRows.FirstVisible == 0);
    });
}
