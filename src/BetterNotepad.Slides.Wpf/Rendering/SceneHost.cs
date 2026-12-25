using System.Windows;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Office.Wpf.Printing;

namespace BetterNotepad.Slides.Wpf.Rendering;

/// <summary>
/// What the scenes of one page for one purpose share: the pictures, how sharp they are wanted, and who is told when one arrives. Pieces
/// outlive a scene (the next version of the page takes over what did not change), their host stays the same.
/// </summary>
internal sealed class SceneHost(OfficePackage package, PictureStore pictures, SceneLabels labels)
{
    private readonly List<WeakReference<SlideScene>> _scenes = [];

    public OfficePackage Package => package;

    public SceneLabels Labels => labels;

    public bool InPlace => pictures.InPlace;

    /// <summary>Device pixels per point.</summary>
    public double Sharpness { get; set; } = 2;

    /// <summary>The same as now, or that of the paper while this thread prints.</summary>
    public double SharpnessNow => PrintScope.PixelsPerPoint ?? Sharpness;

    /// <summary>The same on a screen, 0 on paper: for what is fitted to whole pixels.</summary>
    public double PixelGrid => PrintScope.IsOn ? 0 : Sharpness;

    /// <summary>Lines of tables are fitted to whole pixels: clearer to work with. A show and pictures have them where they are, as PowerPoint does.</summary>
    public bool SharpTables { get; init; } = true;

    public void Join(SlideScene scene)
    {
        lock (_scenes)
        {
            _scenes.RemoveAll(static s => !s.TryGetTarget(out _));
            _scenes.Add(new WeakReference<SlideScene>(scene));
        }
    }

    public BitmapSource? Picture(string part, PictureEffects effects, double width, double height, out bool failed)
    {
        var k = SharpnessNow;
        return pictures.Get(part, effects, width * k, height * k, out failed, Arrived);
    }

    /// <summary>The picture as it is in memory now; nothing is started.</summary>
    public BitmapSource? PictureNow(string part, PictureEffects effects) => pictures.Known(part, effects);

    public bool Has(string part, PictureEffects effects) => pictures.Has(part, effects);

    public Size? PointsOf(string part, PictureEffects effects) => pictures.PointsOf(part, effects);

    private void Arrived()
    {
        List<SlideScene> alive = [];
        lock (_scenes)
            foreach (var s in _scenes)
                if (s.TryGetTarget(out var scene)) alive.Add(scene);
        foreach (var s in alive) s.TellReady();
    }
}
