using System.Windows;
using System.Windows.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Office.Wpf.Viewing;

namespace BetterNotepad.Slides.Wpf.View;

// The small bar over text that was selected with the mouse: what is needed most, one click away. It goes with the next key or click elsewhere.
public sealed partial class SlidesView
{
    private Border? _miniBar;
    private readonly List<(ToolButton Button, string Command)> _miniButtons = [];
    private Editing.TextRange _miniOf;

    internal bool HasMiniBar => _miniBar is not null;

    /// <summary>The mouse was let go after selecting text.</summary>
    internal void TextWasSelected()
    {
        HideMiniBar();
        if (PaintSelected()) return;
        if (!CanEdit || !_options.MiniBar || IsInNotes || Editor.Selection.Text is not { IsEmpty: false } t) return;
        _miniOf = t;
        var row = new StackPanel { Orientation = Orientation.Horizontal };
        foreach (var (icon, command) in new[] { ("bold", "slides.bold"), ("italic", "slides.italic"), ("underline", "slides.underline"), ("font.grow", "slides.font.grow"), ("font.shrink", "slides.font.shrink") }) Tool(icon, command, () => RunCommand(command));
        Drop("font.color", "slides.font.color", new RibbonPopup(new ColorsPart("slides.font.color", "color.auto")));
        row.Children.Add(Look.Line(true));
        foreach (var (icon, command) in new[] { ("align.left", "slides.align.left"), ("align.center", "slides.align.center"), ("bullets", "slides.bullets"), ("link", "slides.link") }) Tool(icon, command, () => RunCommand(command));
        _miniBar = Look.Panel(row, 3, 10);
        _overlay.Children.Add(_miniBar);
        PlaceMiniBar();
        RefreshMiniBar();
        ViewMotion.Appear(_miniBar, rise: 5, ms: 160);

        void Tool(string icon, string command, Action run)
        {
            var b = Look.Tool(icon, _ribbonLabels[command], run, 28);
            _miniButtons.Add((b, command));
            row.Children.Add(b);
        }

        void Drop(string icon, string command, RibbonPopup popup)
        {
            ToolButton? b = null;
            b = Look.Tool(icon, _ribbonLabels[command], () => OpenPopup(popup, b!), 28);
            row.Children.Add(b);
        }
    }

    /// <summary>Above the selection, below it where there is no room.</summary>
    private void PlaceMiniBar()
    {
        if (_miniBar is null || PlaceOf(_miniOf.Text) is not { } place) return;
        var boxes = place.Flow.BoxesOf(PointOf(_miniOf.Start), PointOf(_miniOf.End));
        if (boxes.Count == 0) return;
        var r = _surface.Geometry.ToView(Rect.Transform(boxes.Aggregate(Rect.Union), place.To));
        _miniBar.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
        var y = r.Y - _miniBar.DesiredSize.Height - 8;
        PlaceCard(_miniBar, r.X, y >= 6 ? y : r.Bottom + 8);
    }

    /// <summary>The bar stays while its own buttons change the text, and shows what is on.</summary>
    private void RefreshMiniBar()
    {
        if (_miniBar is null) return;
        if (Editor.Selection.Text is not { } t || t.IsEmpty || t.Text != _miniOf.Text)
        {
            HideMiniBar();
            return;
        }
        foreach (var (b, command) in _miniButtons) b.IsChecked = Commands.State(command).Checked == true;
    }

    private void HideMiniBar()
    {
        if (_miniBar is null) return;
        _overlay.Children.Remove(_miniBar);
        _miniBar = null;
        _miniButtons.Clear();
    }
}
