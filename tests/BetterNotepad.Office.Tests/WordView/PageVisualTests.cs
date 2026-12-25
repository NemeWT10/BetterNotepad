using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Tests.Grid;
using BetterNotepad.Office.Tests.Layout;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Office.Xml;
using BetterNotepad.Word.Reading;
using BetterNotepad.Word.Wpf.Layout;
using BetterNotepad.Word.Wpf.View.Pages;

namespace BetterNotepad.Office.Tests.WordViews;

/// <summary>A page on the screen and its pictures, which are decoded in the background.</summary>
public class PageVisualTests
{
    /// <summary>A picture that is ready at once: while the page around it is still being drawn, or only afterwards.</summary>
    private sealed class Quick(bool whileDrawing) : ILoadingPiece, IDrawingFactory
    {
        private bool _has;

        public double Width => 60;
        public double Height => 40;
        public double Baseline => 40;
        public bool IsLoading => !_has;
        public int Shown { get; private set; }

        public event Action? Ready;

        public IPiece Create(XElem element, Size sizeInPoints, DrawingScope scope) => this;

        public void Draw(DrawingContext dc)
        {
            if (_has) Shown++;
            else if (whileDrawing) Arrive();
        }

        public void Arrive()
        {
            _has = true;
            Ready?.Invoke();
        }
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void A_picture_is_shown_whenever_it_arrives(bool whileDrawing) => GridHarness.OnUi(() =>
    {
        var picture = new Quick(whileDrawing);
        using var package = Pages.Pack(Pages.Raw(Pages.Anchor(60, 40, 0, 0)) + Pages.P("text"));
        var page = new LayoutEngine(package, picture).Layout(WordReader.Read(package)).Pages[0];
        var look = PaperLook.Of(Skin.Of(new Border()), false, null);
        var visual = new PageVisual();
        var at = new Rect(0, 0, 600, 800);
        visual.Loaded += v => v.Show(page, at, 1, look);
        visual.Show(page, at, 1, look);
        Assert.Equal(0, picture.Shown);
        if (!whileDrawing) picture.Arrive();
        GridHarness.Pump();
        Assert.Equal((1, false), (picture.Shown, visual.IsLoading));
    });
}
