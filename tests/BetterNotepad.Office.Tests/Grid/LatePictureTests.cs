using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Office.Xml;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Wpf.View;

namespace BetterNotepad.Office.Tests.Grid;

/// <summary>Drawings and their pictures are made in the background; whenever they arrive, the sheet has to show them.</summary>
public sealed class LatePictureTests
{
    /// <summary>A drawing that is made when the gate opens. Its picture is in memory, unless it has just been thrown away.</summary>
    private sealed class Slow : ILoadingPiece, IDrawingFactory
    {
        public readonly ManualResetEventSlim Gate = new(true);
        public bool ThrownAway;

        public double Width => 60;
        public double Height => 30;
        public double Baseline => 30;
        public bool IsLoading { get; private set; }

        public event Action? Ready;

        public IPiece Create(XElem element, Size sizeInPoints, DrawingScope scope)
        {
            Gate.Wait(20000);
            return this;
        }

        public void Draw(DrawingContext dc)
        {
            if (ThrownAway) (ThrownAway, IsLoading) = (false, true); // decoded again from here on
            if (!IsLoading) dc.DrawRectangle(Brushes.Red, null, new Rect(0, 0, 60, 30));
        }

        public void Arrive()
        {
            IsLoading = false;
            Ready?.Invoke();
        }
    }

    private static void With(Action<Slow, SheetSurface, Worksheet> test) => GridHarness.OnUi(() =>
    {
        using var book = Workbook.New(SheetCulture.English);
        var sheet = book.Sheets[0];
        new WorkbookEditor(book).AddPicture(sheet, [1], "png", new AnchorPoint(1, 0, 1, 0), 80 * (long)Units.EmuPerPixel, 40 * (long)Units.EmuPerPixel);
        var slow = new Slow();
        test(slow, new SheetSurface { DrawingFactory = slow }, sheet);
    });

    private static void Show(SheetSurface s, Worksheet sheet)
    {
        s.Content = new SheetContent(sheet, 1);
        s.Selection = new(s.Content, s.Content.Rows, s.Content.Columns);
        GridHarness.Draw(s, 400, 300);
    }

    /// <summary>Draws only what the sheet itself asked to have drawn again.</summary>
    private static bool Shows(SheetSurface s)
    {
        for (var until = Environment.TickCount64 + 60000; Environment.TickCount64 < until; Thread.Sleep(5))
        {
            GridHarness.Pump();
            if (GridHarness.Pixel(GridHarness.Draw(s, 400, 300), (int)(s.Layout.HeadingWidth + GridHarness.Px(64 + 40)), (int)(s.Layout.HeadingHeight + GridHarness.Px(20 + 20))) == 0xFFFF0000) return true;
        }
        return false;
    }

    [Fact]
    public void A_picture_thrown_away_while_it_is_drawn_comes_back() => With((slow, s, sheet) =>
    {
        slow.ThrownAway = true;
        Show(s, sheet);
        for (var i = 0; i < 1000 && !slow.IsLoading; i++)
        {
            Thread.Sleep(5);
            GridHarness.Pump();
            GridHarness.Draw(s, 400, 300);
        }
        Assert.True(slow.IsLoading);
        slow.Arrive();
        Assert.True(Shows(s));
    });

    [Fact]
    public void A_sheet_left_and_shown_again_while_its_drawing_is_made_shows_it() => With((slow, s, sheet) =>
    {
        slow.Gate.Reset();
        Show(s, sheet);
        Show(s, sheet);
        slow.Gate.Set();
        Assert.True(Shows(s));
    });
}
