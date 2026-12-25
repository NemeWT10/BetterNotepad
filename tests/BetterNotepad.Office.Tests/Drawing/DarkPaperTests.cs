using System.Globalization;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Office.Wpf.Drawing;

namespace BetterNotepad.Office.Tests.Drawing;

/// <summary>What of a drawing changes on a dark page: only ink that stands right on the paper and could not be seen there.</summary>
public class DarkPaperTests
{
    private static readonly Color Paper = Color.FromRgb(0x1C, 0x1E, 0x26), Light = Color.FromRgb(0xE8, 0xE8, 0xE8), Blue = Color.FromRgb(0x15, 0x60, 0x82);
    private static readonly Rect Box = new(10, 10, 80, 40);

    private sealed class Made(Action<DrawingContext> draw) : IPiece
    {
        public double Width => 100;
        public double Height => 60;
        public double Baseline => 60;

        public void Draw(DrawingContext dc) => draw(dc);
    }

    private static void Letters(DrawingContext dc, Color c, Rect inside) => dc.DrawText(
        new FormattedText("Ab", CultureInfo.InvariantCulture, FlowDirection.LeftToRight, new Typeface("Segoe UI"), 14, new SolidColorBrush(c), 1),
        new Point(inside.X + inside.Width / 2 - 9, inside.Y + inside.Height / 2 - 9));

    private static Pen Line(Color c) => new(new SolidColorBrush(c), 2);

    private static BitmapSource Picture() => BitmapSource.Create(1, 1, 96, 96, PixelFormats.Bgr32, null, new byte[4], 4);

    /// <summary>The colors in the order they are drawn: letters "t", lines "l", fills "f", pictures "p".</summary>
    private static string Drawn(Action<DrawingContext> draw, Action<IPiece, DrawingContext>? how = null)
    {
        var g = new DrawingGroup();
        using (var dc = g.Open()) (how ?? ((p, c) => DarkPaper.Draw(p, c, Paper, static _ => Light)))(new Made(draw), dc);
        var list = new List<string>();
        Walk(g);
        return string.Join(' ', list);

        void Walk(DrawingGroup group)
        {
            foreach (var d in group.Children)
                switch (d)
                {
                    case DrawingGroup inner: Walk(inner); break;
                    case GlyphRunDrawing t: list.Add("t:" + Name(t.ForegroundBrush)); break;
                    case ImageDrawing: list.Add("p"); break;
                    case GeometryDrawing x:
                        if (x.Brush is { } b) list.Add("f:" + Name(b));
                        if (x.Pen is { } p) list.Add("l:" + Name(p.Brush));
                        break;
                }
        }

        static string Name(Brush b) => b is not SolidColorBrush { Color: var c } ? "?"
            : c == Light ? "light" : c == Colors.Black ? "black" : c == Colors.White ? "white" : c == Blue ? "blue" : c.ToString(CultureInfo.InvariantCulture);
    }

    [Fact]
    public void A_box_without_a_fill_turns_light() => Assert.Equal("l:light t:light", Drawn(static dc =>
    {
        dc.DrawRectangle(null, Line(Colors.Black), Box);
        Letters(dc, Colors.Black, Box);
    }));

    [Fact]
    public void A_box_with_a_fill_stays() => Assert.Equal("f:white l:black t:black", Drawn(static dc =>
    {
        dc.DrawRectangle(Brushes.White, null, Box);
        dc.DrawRectangle(null, Line(Colors.Black), Box);
        Letters(dc, Colors.Black, Box);
    }));

    [Fact]
    public void A_black_fill_changes_only_when_nothing_stands_on_it()
    {
        Assert.Equal("f:light", Drawn(static dc => dc.DrawRectangle(Brushes.Black, null, Box)));
        Assert.Equal("f:black t:white", Drawn(static dc =>
        {
            dc.DrawRectangle(Brushes.Black, null, Box);
            Letters(dc, Colors.White, Box);
        }));
    }

    [Fact]
    public void What_can_be_seen_stays_and_turned_parts_are_found_at_their_place() => Assert.Equal("l:blue f:blue t:white t:light", Drawn(static dc =>
    {
        dc.DrawLine(Line(Blue), new Point(0, 0), new Point(100, 5));
        dc.PushTransform(new RotateTransform(90, 50, 30));
        dc.DrawRectangle(new SolidColorBrush(Blue), null, new Rect(40, 10, 20, 40));
        dc.Pop();
        Letters(dc, Colors.White, new Rect(30, 20, 40, 20));
        Letters(dc, Colors.Black, new Rect(0, 60, 40, 20));
    }));

    [Fact]
    public void Pictures_and_their_frames_stay() => Assert.Equal("p l:black", Drawn(static dc =>
    {
        dc.DrawImage(Picture(), Box);
        dc.DrawRectangle(null, Line(Colors.Black), Box);
    }));

    [Fact]
    public void A_shadow_does_not_begin_to_shine() => Assert.Equal("f:#50000000", Drawn(static dc => dc.DrawRectangle(new SolidColorBrush(Color.FromArgb(0x50, 0, 0, 0)), null, Box)));

    [Fact]
    public void An_equation_turns_as_a_whole() => Assert.Equal("t:light f:light", Drawn(static dc =>
    {
        Letters(dc, Colors.Black, Box);
        dc.DrawRectangle(Brushes.Black, null, new Rect(10, 30, 80, 1));
    }, static (p, dc) => DarkPaper.DrawInk(p, dc, static _ => Light)));

    [Fact]
    public void The_ground_of_a_piece_is_its_fill_not_its_box()
    {
        var round = new Made(static dc => dc.DrawEllipse(Brushes.White, null, new Point(50, 30), 40, 20));
        Assert.True(DarkPaper.IsGround(round, new Point(50, 30)));
        Assert.False(DarkPaper.IsGround(round, new Point(12, 12)));
        Assert.False(DarkPaper.IsGround(new Made(static dc => dc.DrawRectangle(null, Line(Colors.Black), Box)), new Point(50, 30)));
    }

    [Theory]
    [InlineData(0x78, 0xD0, 0x68)]
    [InlineData(0xFF, 0xFF, 0x80)]
    public void A_bar_becomes_dark_enough_for_light_numbers(byte r, byte g, byte b)
    {
        var c = DarkPaper.Quiet(Color.FromRgb(r, g, b), Light, Paper);
        Assert.True(Wpf.Controls.TextLook.Contrast(c, Light) >= 4.5);
        Assert.True(c.G > Paper.G + 20, c.ToString(CultureInfo.InvariantCulture));
        Assert.Equal(Blue, DarkPaper.Quiet(Blue, Light, Paper));
    }
}
