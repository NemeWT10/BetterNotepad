using System.Windows.Media;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;
using BetterNotepad.Slides.Wpf.Typesetting;

namespace BetterNotepad.Slides.Wpf.Rendering;

/// <summary>
/// Makes scenes of a presentation's pages. The last scenes are kept: the next version of a page takes over every shape nothing changed
/// about, with its laid out text and soft shadows. Decoded pictures are held only by those who draw them.
/// </summary>
public sealed class SlideRenderer : ISlideRenderer
{
    /// <summary>Scenes kept alive; others stay reachable only while somebody shows them.</summary>
    private const int Kept = 12;

    /// <summary>One page for one purpose.</summary>
    private readonly record struct Use(string Page, SceneUse For, bool Prompts, bool NoBackground);

    private sealed class Entry(SceneHost host)
    {
        public SceneHost Host => host;
        public WeakReference<SlideScene>? Last;
    }

    private readonly OfficePackage _package;
    private readonly ITextLayouter _text;
    private readonly SceneLabels _labels;
    private readonly DrawingFactory _drawings;
    private readonly PictureStore _pictures, _picturesInPlace;
    private readonly Lock _lock = new();
    private readonly Dictionary<Use, Entry> _entries = [];
    private readonly LinkedList<SlideScene> _recent = [];

    /// <summary>To be made on the UI thread: <see cref="ISlideScene.Ready"/> comes there.</summary>
    public SlideRenderer(OfficePackage package, ITextLayouter text, SceneLabels? labels = null)
    {
        (_package, _text, _labels) = (package, text, labels ?? new SceneLabels());
        _drawings = new DrawingFactory(_labels.Drawing);
        _pictures = new PictureStore(package, SynchronizationContext.Current);
        _picturesInPlace = new PictureStore(package, null) { InPlace = true };
    }

    public ISlideScene Create(Presentation presentation, SlidePage page, SceneOptions options)
    {
        if (page is Slide && options.SlideNumber is null && presentation.IndexOf(page.Part) is >= 0 and var index) options = options with { SlideNumber = presentation.NumberOf(index) };
        else if (page is NotesPage && options.SlideNumber is null && presentation.OwnerOfNotes(page.Part) is { } owner) options = options with { SlideNumber = presentation.NumberOf(presentation.IndexOf(owner.Part)) };

        var use = new Use(page.Part, options.Use, options.Prompts, options.NoBackground);
        Entry entry;
        SlideScene? last = null;
        lock (_lock)
        {
            if (!_entries.TryGetValue(use, out entry!)) _entries[use] = entry = new Entry(new SceneHost(_package, options.DecodeInPlace ? _picturesInPlace : _pictures, _labels) { SharpTables = options.Use is SceneUse.Edit or SceneUse.Thumbnail });
            // decoding in place or not belongs to the host: another wish gets another one
            if (entry.Host.InPlace != options.DecodeInPlace) _entries[use] = entry = new Entry(new SceneHost(_package, options.DecodeInPlace ? _picturesInPlace : _pictures, _labels) { SharpTables = options.Use is SceneUse.Edit or SceneUse.Thumbnail });
            entry.Host.Sharpness = Math.Clamp(options.PixelsPerPoint, 0.05, 32);
            entry.Last?.TryGetTarget(out last);
        }
        var look = PageResolver.Of(presentation, page);
        if (last is not null && ReferenceEquals(last.Page, page) && ReferenceEquals(last.Origin.Look, look) && ReferenceEquals(last.Origin.Presentation, presentation)
            && last.Origin.Options with { Now = options.Now, PixelsPerPoint = options.PixelsPerPoint } == options && !last.AllPieces.Any(static p => p.Time is not null || p.Key.Data is not null))
        {
            Remember(entry, last);
            return last;
        }

        var known = new Dictionary<Shape, Piece>(ReferenceEqualityComparer.Instance);
        if (last is not null)
            foreach (var p in last.AllPieces) known.TryAdd(p.Shape, p);
        var source = new SceneSource(presentation, page, options, entry.Host, _text, _drawings, this);
        var own = new SceneBuilder(source, look, page.Part, known);
        var behind = new List<Piece>();
        foreach (var below in PageResolver.BackdropOf(presentation, page).GroupBy(static b => b.Page))
            behind.AddRange(new SceneBuilder(source, PageResolver.Of(presentation, below.Key, page), below.Key.Part, known).Build(below.Select(static b => b.Shape)));
        var paint = own.Background;
        var backdrop = new BackdropPiece(own.PageSize, options.NoBackground ? null : paint, new PaintSourceReader(entry.Host, look.Theme), behind);
        var shapes = own.Build(page.Shapes);
        foreach (var p in behind) p.Prepare();
        foreach (var p in shapes) p.Prepare();
        var scene = new SlideScene(page, own.PageSize, backdrop, shapes, entry.Host, new SceneOrigin(presentation, look, options));
        Remember(entry, scene);
        return scene;
    }

    private void Remember(Entry entry, SlideScene scene)
    {
        lock (_lock)
        {
            if (entry.Last?.TryGetTarget(out var before) == true) _recent.Remove(before);
            entry.Last = new WeakReference<SlideScene>(scene);
            _recent.AddFirst(scene);
            while (_recent.Count > Kept) _recent.RemoveLast();
        }
    }

    public void Release(SceneUse use)
    {
        lock (_lock)
        {
            foreach (var of in _entries.Keys.Where(k => k.For == use).ToList()) _entries.Remove(of);
            for (var n = _recent.First; n is not null;)
            {
                var next = n.Next;
                if (n.Value.Origin.Options.Use == use) _recent.Remove(n);
                n = next;
            }
        }
    }

    public void Release()
    {
        lock (_lock)
        {
            _entries.Clear();
            _recent.Clear();
        }
        _pictures.Clear();
        _picturesInPlace.Clear();
        _drawings.Forget();
        (_text as TextLayouter)?.Release();
    }
}
