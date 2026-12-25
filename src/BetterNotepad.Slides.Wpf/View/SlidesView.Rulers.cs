using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Wpf.View;

// Rulers above and beside the slide: centimeters from its middle; while text is written, from the edge of the text, with indents and tab stops to drag.
public sealed partial class SlidesView
{
    private Ruler? _ruler, _sideRuler;
    private Border? _rulerCorner;
    private double? _rulerGuide;

    internal (RulerState? Across, RulerState? Down) RulerStates => (_ruler?.State, _sideRuler?.State);

    internal Ruler? RulerAcross => _ruler;

    private void ConnectRulers(RibbonCommands c) => Check("slides.view.ruler", v => Change(_options with { Ruler = v }), () => _options.Ruler);

    private void ApplyRulers()
    {
        var on = _options is { Ruler: true, Compact: false } && _mode != SlidesViewMode.Sorter;
        Toggle(ref _ruler, on, () =>
        {
            var r = new Ruler(false, Labels);
            r.Indented += (left, first, right) =>
            {
                var now = _ruler?.State;
                left = Math.Max(0, left);
                Edit(() => Editor.FormatParagraphs(new ParagraphFormat
                {
                    // the first line cannot begin in front of the text; a right margin is only written when it was moved
                    MarginLeft = left, Indent = Math.Max(first, -left), MarginRight = now is null || Math.Abs(now.Right - right) > 0.05 ? Math.Max(0, right) : null,
                }));
            };
            r.TabsChanged += tabs => Edit(() => Editor.FormatParagraphs(new ParagraphFormat { Tabs = [.. tabs.Where(static t => t.Kind != "clear" && t.Position > 0).Select(static t => new TabStop(t.Position, AlignOfTab(t.Kind)))] }));
            r.Guide += x =>
            {
                _rulerGuide = x;
                _surface.RedrawTop();
            };
            r.DoubleClicked += () => RunCommand("slides.paragraph.dialog");
            return r;
        }, r => InMiddle(r, 0, 1));
        Toggle(ref _sideRuler, on, () => new Ruler(true, Labels), r => InMiddle(r, 1, 0));
        Toggle(ref _rulerCorner, on, () =>
        {
            var b = new Border();
            b.SetResourceReference(Border.BackgroundProperty, "Brush.Bg");
            return b;
        }, b => InMiddle(b, 0, 0));
        PlaceRulers();
    }

    private static string AlignOfTab(string kind) => kind switch { "center" => "ctr", "right" => "r", "decimal" => "dec", _ => "l" };

    private static string KindOfTab(string align) => align switch { "ctr" => "center", "r" => "right", "dec" => "decimal", _ => "left" };

    private void PlaceRulers()
    {
        if (_ruler is null || _sideRuler is null) return;
        var g = _surface.Geometry;
        if (Front is null)
        {
            _ruler.Show(null, 0, 1);
            _sideRuler.Show(null, 0, 1);
            return;
        }
        var size = g.Page;
        var (across, down) = OfText(size) ?? (new RulerState(size.Width, 0, size.Width, 0, size.Width, 0, 0, 0, [], false) { Zero = size.Width / 2 }, new RulerState(size.Height, 0, size.Height, 0, size.Height, 0, 0, 0, [], false) { Zero = size.Height / 2 });
        var origin = g.ToView(new Point(0, 0));
        _ruler.Show(across, origin.X, g.Scale);
        _sideRuler.Show(down, origin.Y, g.Scale);
    }

    /// <summary>The rulers of the text that is written; null without one, and for text that does not lie along them.</summary>
    private (RulerState Across, RulerState Down)? OfText(Size page)
    {
        if (!IsWriting || IsInNotes || Editor.Selection.Text is not { } t || PlaceOf(t.Text) is not { } place || Editor.TextOf(t.Text) is not { } text || t.Focus.Paragraph >= text.Paragraphs.Length) return null;
        var m = place.To;
        var body = Editor.BodyOf(t.Text);
        if (Math.Abs(m.M12) > 0.001 || Math.Abs(m.M21) > 0.001 || m.M11 <= 0 || m.M22 <= 0 || body.Direction != "horz") return null;
        var p = text.Paragraphs[t.Focus.Paragraph];
        var look = Editor.StylesOf(t.Text).Of(p);
        // the text of the first column: the others are as wide
        var columns = Math.Max(1, body.Columns);
        double left = m.OffsetX + body.Left * m.M11, width = (place.Flow.Width - body.Left - body.Right - (columns - 1) * body.ColumnGap) / columns * m.M11;
        double top = m.OffsetY + body.Top * m.M22, bottom = m.OffsetY + (place.Flow.Height - body.Bottom) * m.M22;
        if (width < 1) return null;
        var tabs = look.Tabs.Select(static x => new RulerTab(x.Position, KindOfTab(x.Align))).ToArray();
        return (new RulerState(page.Width, left, left + width, left, left + width, look.MarginLeft, look.Indent, look.MarginRight, tabs, CanEdit && !look.RightToLeft) { Zero = left },
            new RulerState(page.Height, top, Math.Max(top, bottom), 0, 0, 0, 0, 0, [], false) { Zero = top });
    }

    /// <summary>A fine line on both rulers follows the pointer.</summary>
    private void MarkRulers(Point? at)
    {
        _ruler?.Mark(at?.X);
        _sideRuler?.Mark(at?.Y);
    }

    private void PaintRulerGuide(DrawingContext dc, Skin skin)
    {
        if (_rulerGuide is not { } x) return;
        var at = Math.Round(_surface.Geometry.ToView(new Point(x, 0)).X) + 0.5;
        dc.DrawLine(Handles.Dashed(skin.Accent, 1), new Point(at, 0), new Point(at, _surface.ActualHeight));
    }
}
