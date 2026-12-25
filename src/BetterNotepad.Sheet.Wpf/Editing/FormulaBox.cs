using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Sheet.Formulas;
using BetterNotepad.Sheet.Wpf.Controls;
using BetterNotepad.Sheet.Wpf.Drawing;
using BetterNotepad.Sheet.Wpf.View;
using WpfText = System.Windows.Media.FormattedText;

namespace BetterNotepad.Sheet.Wpf.Editing;

/// <summary>
/// A text field that paints the references of a formula in their colors. The text box does all the editing (caret, selection, input
/// methods, undo while typing); only its letters are painted by a layer on top while the text is a formula.
/// </summary>
internal sealed class FormulaBox : TextBox
{
    /// <summary>Paints the text of its box piece by piece where the box itself lays it out.</summary>
    private sealed class ColorLayer : FrameworkElement
    {
        public ColorLayer() => IsHitTestVisible = false;

        public FormulaBox? Box => TemplatedParent as FormulaBox;

        protected override void OnRender(DrawingContext dc) => Box?.Paint(dc, this);
    }

    private static readonly ControlTemplate Layered = MakeTemplate();

    private ColorLayer? _layer;
    private ScrollViewer? _scroll;

    public FormulaBox()
    {
        Template = Layered;
        AcceptsReturn = true;
        AcceptsTab = false;
        BorderThickness = default;
        Padding = default;
        Background = Brushes.Transparent;
        FocusVisualStyle = null;
        UndoLimit = 200;
        VerticalScrollBarVisibility = ScrollBarVisibility.Hidden;
        HorizontalScrollBarVisibility = ScrollBarVisibility.Hidden;
        SetResourceReference(CaretBrushProperty, "Brush.Accent");
        SetResourceReference(SelectionBrushProperty, "Brush.Accent");
        SelectionOpacity = 0.3;
        TextChanged += (_, _) => Recolor();
        SelectionChanged += (_, _) => _layer?.InvalidateVisual();
        SizeChanged += (_, _) => _layer?.InvalidateVisual();
    }

    public FormulaLocale Locale { get; set; } = FormulaLocale.English;

    /// <summary>Color of ordinary text (the box's own foreground is hidden while the layer paints).</summary>
    public Brush Ink
    {
        get => _inkBrush;
        set
        {
            _inkBrush = value;
            Recolor();
        }
    }

    private Brush _inkBrush = Brushes.Black;

    /// <summary>The layer paints: the text is a formula with something to color.</summary>
    internal bool IsColored { get; private set; }

    private static ControlTemplate MakeTemplate()
    {
        var scroll = new FrameworkElementFactory(typeof(ScrollViewer), "PART_ContentHost");
        scroll.SetValue(FocusableProperty, false);
        scroll.SetValue(ScrollViewer.PaddingProperty, new TemplateBindingExtension(PaddingProperty));
        var layer = new FrameworkElementFactory(typeof(ColorLayer), "Layer");
        var grid = new FrameworkElementFactory(typeof(Grid));
        grid.SetValue(Panel.BackgroundProperty, new TemplateBindingExtension(BackgroundProperty));
        grid.SetValue(ClipToBoundsProperty, true);
        grid.AppendChild(scroll);
        grid.AppendChild(layer);
        var t = new ControlTemplate(typeof(FormulaBox)) { VisualTree = grid };
        t.Seal();
        return t;
    }

    public override void OnApplyTemplate()
    {
        base.OnApplyTemplate();
        _layer = GetTemplateChild("Layer") as ColorLayer;
        _scroll = GetTemplateChild("PART_ContentHost") as ScrollViewer;
        if (_scroll is not null)
        {
            _scroll.HorizontalScrollBarVisibility = HorizontalScrollBarVisibility;
            _scroll.VerticalScrollBarVisibility = VerticalScrollBarVisibility;
            _scroll.ScrollChanged += (_, _) => _layer?.InvalidateVisual();
        }
        Recolor();
    }

    private void Recolor()
    {
        IsColored = FormulaAssist.IsFormula(Text) && _layer is not null;
        Foreground = IsColored ? Brushes.Transparent : _inkBrush;
        _layer?.InvalidateVisual();
    }

    /// <summary>Paints again after the box has laid out its lines (its size or padding was just changed).</summary>
    public void Repaint()
    {
        if (!IsColored || _repaint) return;
        _repaint = true;
        LayoutUpdated += Once;

        void Once(object? sender, EventArgs e)
        {
            LayoutUpdated -= Once;
            _repaint = false;
            _layer?.InvalidateVisual();
        }
    }

    private bool _repaint;

    private void Paint(DrawingContext dc, FrameworkElement layer)
    {
        if (!IsColored || Text.Length == 0) return;
        var text = Text;
        var face = new Typeface(FontFamily, FontStyle, FontWeight, FontStretch);
        var mode = TextOptions.GetTextFormattingMode(this);
        var ppd = VisualTreeHelper.GetDpi(this).PixelsPerDip;
        var clip = new Rect(0, 0, layer.ActualWidth, layer.ActualHeight);
        dc.PushClip(new RectangleGeometry(clip));
        var brackets = SelectionLength == 0 && IsKeyboardFocused ? FormulaAssist.Brackets(text, CaretIndex, Locale) : (-1, -1);
        // pieces: references in their color, everything between them in the ink
        var at = 0;
        foreach (var r in FormulaAssist.References(text, Locale))
        {
            Piece(at, r.Start, _inkBrush, false);
            Piece(r.Start, r.End, Drawing.Ink.Brush(ColorOf(r.Color)), false);
            at = r.End;
        }
        Piece(at, text.Length, _inkBrush, false);
        dc.Pop();

        void Piece(int from, int to, Brush brush, bool bold)
        {
            while (from < to)
            {
                // cut where the lines break
                var line = GetLineIndexFromCharacterIndex(from);
                if (line < 0) return;
                var next = line + 1 < LineCount ? GetCharacterIndexFromLineIndex(line + 1) : text.Length;
                var end = Math.Min(to, next < 0 ? to : next);
                if (end <= from) return;
                foreach (var bracket in new[] { brackets.Item1, brackets.Item2 })
                    if (bracket > from && bracket < end) end = bracket;
                    else if (bracket == from)
                    {
                        end = from + 1;
                        bold = true;
                    }
                var rect = GetRectFromCharacterIndex(from);
                var piece = text[from..end].TrimEnd('\r', '\n');
                if (piece.Length > 0 && !rect.IsEmpty && rect.Bottom >= 0 && rect.Top <= clip.Height)
                {
                    var t = new WpfText(piece, CultureInfo.InvariantCulture, FlowDirection.LeftToRight, bold ? new Typeface(FontFamily, FontStyle, FontWeights.Bold, FontStretch) : face, FontSize,
                        brush, null, mode, ppd);
                    dc.DrawText(t, new Point(rect.X, rect.Y));
                }
                from = end;
                bold = false;
            }
        }
    }

    public static Rgba ColorOf(int i) => ViewInk.References[i % ViewInk.References.Length];

    /// <summary>Puts text over a part of the content and the caret behind it, as one step of typing.</summary>
    public void Put(int start, int length, string text)
    {
        Select(start, length);
        SelectedText = text;
        Select(start + text.Length, 0);
    }
}
