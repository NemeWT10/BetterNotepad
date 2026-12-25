using System.Windows;
using System.Windows.Documents;
using System.Windows.Media;
using BetterNotepad.Office.Equations;

namespace BetterNotepad.Office.Wpf.Equations;

/// <summary>
/// The picture of a gallery item, drawn by the same code as equations on the page: sharp at every size, in the text color of the
/// theme. Never bigger than the space it gets.
/// </summary>
public sealed class MathPreview : FrameworkElement
{
    public static readonly DependencyProperty ContentProperty = DependencyProperty.Register(nameof(Content), typeof(MathRow), typeof(MathPreview),
        new FrameworkPropertyMetadata(null, FrameworkPropertyMetadataOptions.AffectsMeasure | FrameworkPropertyMetadataOptions.AffectsRender, Forget));

    /// <summary>In WPF units, like the font size of a TextBlock.</summary>
    public static readonly DependencyProperty FontSizeProperty = TextElement.FontSizeProperty.AddOwner(typeof(MathPreview), new FrameworkPropertyMetadata(16.0, FrameworkPropertyMetadataOptions.Inherits | FrameworkPropertyMetadataOptions.AffectsMeasure | FrameworkPropertyMetadataOptions.AffectsRender, Forget));

    public static readonly DependencyProperty ForegroundProperty = TextElement.ForegroundProperty.AddOwner(typeof(MathPreview), new FrameworkPropertyMetadata(Brushes.Black, FrameworkPropertyMetadataOptions.Inherits | FrameworkPropertyMetadataOptions.AffectsRender, Forget));

    private static readonly MathFactory Factory = new();
    private MathPiece? _piece;

    public MathRow? Content
    {
        get => (MathRow?)GetValue(ContentProperty);
        set => SetValue(ContentProperty, value);
    }

    public double FontSize
    {
        get => (double)GetValue(FontSizeProperty);
        set => SetValue(FontSizeProperty, value);
    }

    public Brush Foreground
    {
        get => (Brush)GetValue(ForegroundProperty);
        set => SetValue(ForegroundProperty, value);
    }

    private static void Forget(DependencyObject d, DependencyPropertyChangedEventArgs e) => ((MathPreview)d)._piece = null;

    private MathPiece? Piece => Content is not { } c ? null : _piece ??= Factory.Create(new MathEquation(c), FontSize, (Foreground as SolidColorBrush)?.Color ?? Colors.Black, true, double.PositiveInfinity);

    private static double Fit(MathPiece p, Size room) => p.Width <= 0 || p.Height <= 0 ? 1 : Math.Min(1, Math.Min(room.Width / p.Width, room.Height / p.Height));

    protected override Size MeasureOverride(Size available)
    {
        if (Piece is not { } p) return default;
        var k = Fit(p, available);
        return new Size(p.Width * k, p.Height * k);
    }

    protected override void OnRender(DrawingContext dc)
    {
        if (Piece is not { } p) return;
        var k = Fit(p, RenderSize);
        dc.PushTransform(new MatrixTransform(k, 0, 0, k, (RenderSize.Width - p.Width * k) / 2, (RenderSize.Height - p.Height * k) / 2));
        p.Draw(dc);
        dc.Pop();
    }
}
