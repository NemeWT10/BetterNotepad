using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Office.Wpf.Equations;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Word.Wpf.Layout;

/// <summary>Stands for a drawing nobody can draw: a gray box of the right size.</summary>
internal sealed class BoxPiece(double width, double height) : IPiece
{
    private static readonly Brush Fill = Frozen(new SolidColorBrush(Color.FromRgb(0xE4, 0xE4, 0xE4)));
    private static readonly Pen Line = Frozen(new Pen(Frozen(new SolidColorBrush(Color.FromRgb(0xA8, 0xA8, 0xA8))), 0.5));

    public double Width => width;
    public double Height => height;
    public double Baseline => height;

    public void Draw(DrawingContext dc) => dc.DrawRectangle(Fill, Line, new Rect(0, 0, width, height));

    private static T Frozen<T>(T f) where T : Freezable
    {
        f.Freeze();
        return f;
    }
}

/// <summary>A piece with empty room around it (what shadows and outlines of a picture in the line take).</summary>
internal sealed class PaddedPiece(IPiece inner, Thickness room) : IPiece
{
    public IPiece Inner => inner;
    public Thickness Room => room;
    public double Width => inner.Width + room.Left + room.Right;
    public double Height => inner.Height + room.Top + room.Bottom;
    public double Baseline => room.Top + inner.Baseline + room.Bottom;

    public void Draw(DrawingContext dc)
    {
        dc.PushTransform(new TranslateTransform(room.Left, room.Top));
        inner.Draw(dc);
        dc.Pop();
    }
}

/// <summary>Boxes instead of drawings and equations: for tests and when there is no package to take pictures from.</summary>
internal sealed class PlainFactory : IDrawingFactory, IMathFactory
{
    public static readonly PlainFactory Instance = new();

    public IPiece Create(XElem element, Size sizeInPoints, DrawingScope scope) => new BoxPiece(sizeInPoints.Width, sizeInPoints.Height);

    public IPiece Create(XElem math, double fontSize, Color color, bool display, double maxWidth) => new BoxPiece(fontSize * 4, fontSize);
}
