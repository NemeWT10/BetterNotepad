using System.Windows;
using System.Windows.Input;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Slides.Wpf.View.Input;

namespace BetterNotepad.Slides.Wpf.View;

// Guides the user puts on the slide: dragged with the pointer, copied with Ctrl, gone when they leave the slide. They belong to the view and are saved with the tab.
public sealed partial class SlidesView
{
    private List<(bool Vertical, double At)> _guideLines = [];

    internal IReadOnlyList<(bool Vertical, double At)> GuideLines => _guideLines;

    private void ConnectGuides(RibbonCommands c)
    {
        // where the menu was opened, else through the middle
        c.Add("slides.guide.vertical", () => AddGuide(true)).Add("slides.guide.horizontal", () => AddGuide(false));
        c.Add("slides.guide.clear", () =>
        {
            _guideLines = [];
            _surface.RedrawOver();
        }, () => _guideLines.Count > 0);
    }

    private void AddGuide(bool vertical)
    {
        var size = _surface.Geometry.Page;
        double middle = (vertical ? size.Width : size.Height) / 2, at = middle;
        // one more beside those there are
        while (_guideLines.Contains((vertical, at)) && at < (vertical ? size.Width : size.Height)) at += 20;
        _guideLines = [.. _guideLines, (vertical, at)];
        if (!_options.Guides) Change(_options with { Guides = true });
        _surface.RedrawOver();
    }

    private int GuideAt(Point at)
    {
        if (!_options.Guides || IsPlaying || _mode is not (SlidesViewMode.Normal or SlidesViewMode.Master)) return -1;
        var g = _surface.Geometry;
        return _guideLines.FindLastIndex(l => l.Vertical ? Math.Abs(g.ToView(new Point(l.At, 0)).X - at.X) <= 3 : Math.Abs(g.ToView(new Point(0, l.At)).Y - at.Y) <= 3);
    }

    /// <summary>Objects come first: a guide is taken where nothing lies on it.</summary>
    private bool IsFree(Point at) => _scene is not { } scene || Objects.ShapeHits.At(scene, _surface.Geometry.ToPage(at), 2 / _surface.Geometry.Scale).Count == 0;

    private Cursor? GuideCursor(Point at) => GuideAt(at) is >= 0 and var i && IsFree(at) ? _guideLines[i].Vertical ? Cursors.SizeWE : Cursors.SizeNS : null;

    private bool PressGuideLine(Point at)
    {
        if (GuideAt(at) is not (>= 0 and var i) || !IsFree(at)) return false;
        Begin(new GuideDrag(this, at, i));
        return true;
    }

    /// <summary>Moves a guide; its distance from the middle of the slide is shown.</summary>
    private sealed class GuideDrag(SlidesView view, Point start, int index) : SlideDrag(view, start)
    {
        private readonly List<(bool Vertical, double At)> _before = view._guideLines;

        protected override bool ScrollsAtEdge => false;

        public override bool HidesCaret => false;

        protected override void Move(Point at, ModifierKeys mods)
        {
            var page = ToPage(at);
            var vertical = _before[index].Vertical;
            double place = vertical ? page.X : page.Y, middle = (vertical ? View.Surface.Geometry.Page.Width : View.Surface.Geometry.Page.Height) / 2;
            // it sticks to the middle of the slide; Alt frees
            if (!mods.HasFlag(ModifierKeys.Alt) && Math.Abs(place - middle) < Reach) place = middle;
            View._guideLines = mods.HasFlag(ModifierKeys.Control) ? [.. _before, (vertical, place)] : [.. _before.Select((l, i) => i == index ? (vertical, place) : l)];
            View.Tip = (View.LengthText(Math.Abs(place - middle)), new Point(at.X + 14, at.Y + 14));
            View.Surface.RedrawOver();
            View.Surface.RedrawTop();
        }

        public override void Finish(Point at, ModifierKeys mods)
        {
            if (!HasMoved) return;
            var size = View.Surface.Geometry.Page;
            // dragged off the slide
            View._guideLines = [.. View._guideLines.Where(l => l.At >= 0 && l.At <= (l.Vertical ? size.Width : size.Height))];
            View.Surface.RedrawOver();
        }

        public override void Cancel()
        {
            View._guideLines = _before;
            View.Surface.RedrawOver();
        }
    }
}
