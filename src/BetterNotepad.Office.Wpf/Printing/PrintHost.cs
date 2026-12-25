using System.Collections;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Animation;
using BetterNotepad.Office.Wpf.Controls;

namespace BetterNotepad.Office.Wpf.Printing;

/// <summary>
/// The document with the print panel beside it. Put the document's view in for good; <see cref="Show"/> brings the panel in from the
/// right and <see cref="Hide"/> takes it out again. Without a panel it is as if it were not there.
/// </summary>
public sealed class PrintHost : FrameworkElement
{
    private static readonly DependencyProperty OpenProperty = DependencyProperty.Register("Open", typeof(double), typeof(PrintHost), new FrameworkPropertyMetadata(0.0, FrameworkPropertyMetadataOptions.AffectsArrange));

    private readonly FrameworkElement _document;
    private FrameworkElement? _panel, _cover;

    public PrintHost(FrameworkElement document)
    {
        _document = document;
        ClipToBounds = true;
        AddVisualChild(document);
        AddLogicalChild(document);
    }

    public bool IsShown => _panel is not null;

    /// <param name="cover">Shown over the document while printing (the pages of a Word document); null = the document itself stays.</param>
    public void Show(PrintPanel panel, FrameworkElement? cover = null)
    {
        Take();
        (_panel, _cover) = (panel, cover);
        foreach (var e in new[] { cover, panel })
            if (e is not null)
            {
                AddVisualChild(e);
                AddLogicalChild(e);
            }
        InvalidateMeasure();
        // the document takes its new width at once and the panel glides over the gap: a sheet laid out at every step would stutter
        OfficeMotion.To(this, OpenProperty, 1, 240, OfficeMotion.EaseOut, 0);
        if (cover is not null) OfficeMotion.Appear(cover, 6, 0.995, 200);
        panel.TakeFocus();
    }

    public void Hide()
    {
        if (_panel is null) return;
        Take();
        SetValue(OpenProperty, 0.0);
        InvalidateMeasure();
        _document.Focus();
    }

    private void Take()
    {
        foreach (var e in new[] { _cover, _panel })
            if (e is not null)
            {
                RemoveVisualChild(e);
                RemoveLogicalChild(e);
            }
        _panel = _cover = null;
    }

    /// <summary>Named here too, or a change of the theme stops at this element: WPF looks for logical children in this list only.</summary>
    protected override IEnumerator LogicalChildren => new[] { _document, _cover, _panel }.Where(static e => e is not null).GetEnumerator();

    protected override int VisualChildrenCount => 1 + (_cover is null ? 0 : 1) + (_panel is null ? 0 : 1);

    protected override Visual GetVisualChild(int index) => index == 0 ? _document : index == 1 && _cover is not null ? _cover : _panel!;

    /// <summary>Esc works wherever the keyboard is: on the sheet, over the pages, in the panel.</summary>
    protected override void OnKeyDown(KeyEventArgs e)
    {
        base.OnKeyDown(e);
        if (e.Handled || e.Key != Key.Escape || _panel is not PrintPanel p) return;
        p.Leave();
        e.Handled = true;
    }

    private static double DocumentWidth(double width, bool panel) => panel ? Math.Max(200, width - PrintPanel.PanelWidth) : width;

    protected override Size MeasureOverride(Size availableSize)
    {
        var w = DocumentWidth(availableSize.Width, _panel is not null);
        _document.Measure(new Size(w, availableSize.Height));
        _cover?.Measure(new Size(w, availableSize.Height));
        _panel?.Measure(new Size(PrintPanel.PanelWidth, availableSize.Height));
        return new Size(double.IsInfinity(availableSize.Width) ? _document.DesiredSize.Width : availableSize.Width, double.IsInfinity(availableSize.Height) ? _document.DesiredSize.Height : availableSize.Height);
    }

    protected override Size ArrangeOverride(Size finalSize)
    {
        var w = DocumentWidth(finalSize.Width, _panel is not null);
        _document.Arrange(new Rect(0, 0, w, finalSize.Height));
        _cover?.Arrange(new Rect(0, 0, w, finalSize.Height));
        _panel?.Arrange(new Rect(finalSize.Width - PrintPanel.PanelWidth * (double)GetValue(OpenProperty), 0, PrintPanel.PanelWidth, finalSize.Height));
        return finalSize;
    }
}
