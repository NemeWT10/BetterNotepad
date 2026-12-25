using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Icons;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.View.Objects;

namespace BetterNotepad.Slides.Wpf.View;

// Icons in empty placeholders: one click brings the table, chart, picture or film into that place. On a layout the placeholders say what they are for.
public sealed partial class SlidesView
{
    private const double IconSide = 30, IconGap = 14;

    private readonly List<(Rect Box, int Shape, string Command)> _placeIcons = [];
    private Rect _overIcon;

    /// <summary>What can be put into a placeholder with an icon: the icon and the command.</summary>
    private static (string Icon, string Command)[] IconsOf(string type) => type switch
    {
        "obj" => [("table", "slides.table.dialog"), ("chart", "slides.chart.insert"), ("picture", "slides.picture"), ("video", "slides.video")],
        "pic" or "clipArt" => [("picture", "slides.picture")], "tbl" => [("table", "slides.table.dialog")], "chart" => [("chart", "slides.chart.insert")], "media" => [("video", "slides.video"), ("audio", "slides.audio")], _ => [],
    };

    internal IReadOnlyList<(Rect Box, int Shape, string Command)> PlaceIcons => _placeIcons;

    private void PaintPlaceIcons(DrawingContext dc, ISlideScene scene, Skin skin, TextScale scale)
    {
        _placeIcons.Clear();
        if (scene.Page is SlideLayout or SlideMaster)
        {
            PaintPlaceNames(dc, scene, scale);
            return;
        }
        if (!CanEdit || _mode != SlidesViewMode.Normal || scene.Page is not Slide) return;
        foreach (var piece in scene.Shapes)
        {
            if (piece.Shape is not AutoShape { Placeholder: { } p, Text: null or { IsEmpty: true } } s || IconsOf(p.Type) is not { Length: > 0 } icons || Editor.Selection.Text is { } t && t.Text.Shape == s.Id) continue;
            var middle = _surface.Geometry.ToView(piece.ToPage.Transform(new Point(piece.Width / 2, piece.Height / 2)));
            double k = _surface.Geometry.Scale, wide = icons.Length * IconSide + (icons.Length - 1) * IconGap;
            // no room between the prompt and the edges
            if (piece.Width * k < wide + 20 || piece.Height * k < 3 * IconSide) continue;
            if (IsCovered(scene, s.Id, piece.ToPage.Transform(new Point(piece.Width / 2, piece.Height / 2)))) continue;
            var light = GroundUnder(s.Id).Luma < 0.5;
            var x = Math.Round(middle.X - wide / 2);
            foreach (var (icon, command) in icons)
            {
                var box = new Rect(x, Math.Round(middle.Y - IconSide / 2), IconSide, IconSide);
                _placeIcons.Add((box, s.Id, command));
                var over = box == _overIcon;
                dc.PushOpacity(over ? 1 : 0.6);
                if (over) dc.DrawRoundedRectangle(null, skin.Pen(skin.Accent, 1.5), Rect.Inflate(box, 3, 3), 7, 7);
                IconArt.Draw(dc, icon, box.TopLeft, IconSide, skin, scale.Dpi, light ? Brushes.White : Brushes.Black);
                dc.Pop();
                x += IconSide + IconGap;
            }
        }
    }

    /// <summary>"Picture", "Chart"… in the middle of placeholders that have no sample text.</summary>
    private void PaintPlaceNames(DrawingContext dc, ISlideScene scene, TextScale scale)
    {
        foreach (var piece in scene.Shapes)
        {
            if (piece.Shape is not AutoShape { Placeholder: { IsFooter: false } p, Text: null or { IsEmpty: true } } s || p.Type is not ("pic" or "chart" or "tbl" or "media" or "dgm" or "clipArt")) continue;
            var middle = _surface.Geometry.ToView(piece.ToPage.Transform(new Point(piece.Width / 2, piece.Height / 2)));
            var t = Txt.Make(Labels["place." + p.Type], 14, GroundUnder(s.Id).Luma < 0.5 ? Brushes.White : Brushes.Black, scale);
            dc.PushOpacity(0.55);
            Txt.Line(dc, t, middle.X - t.Width / 2, middle.Y, scale);
            dc.Pop();
        }
    }

    private bool PressPlaceIcon(Point at)
    {
        if (_placeIcons.Find(i => i.Box.Contains(at)) is not { Shape: > 0 } hit) return false;
        // the selected placeholder is the one that is filled
        SelectShapes([hit.Shape]);
        if (hit.Command != "slides.chart.insert") RunCommand(hit.Command);
        else if (PresentationSource.FromVisual(this) is not null) _menu.OpenAt(PopupOf(hit.Command), _surface, hit.Box.BottomLeft);
        return true;
    }

    /// <summary>The icon under the pointer lights up and says what it does.</summary>
    private bool FollowPlaceIcon(Point at)
    {
        var hit = _placeIcons.Find(i => i.Box.Contains(at));
        if (hit.Box != _overIcon)
        {
            _overIcon = hit.Shape > 0 ? hit.Box : default;
            _surface.RedrawTop();
        }
        if (hit.Shape == 0) return false;
        _surface.ToolTip = _ribbonLabels[hit.Command == "slides.chart.insert" ? "slides.chart" : hit.Command];
        return true;
    }
}
