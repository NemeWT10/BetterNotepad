using System.Runtime.CompilerServices;
using System.Runtime.ExceptionServices;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using System.Xml.Linq;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Tests.Slides;
using BetterNotepad.Office.Tests.WordViews;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Wpf;
using BetterNotepad.Slides.Wpf.Rendering;
using BetterNotepad.Slides.Wpf.Show;
using BetterNotepad.Slides.Wpf.Typesetting;
using BetterNotepad.Slides.Wpf.View;
using DeckView = BetterNotepad.Slides.Wpf.View.SlidesView;

namespace BetterNotepad.Office.Tests.SlidesViews;

/// <summary>Runs the view of a presentation without any window: measured, arranged and drawn into bitmaps, driven through its own input methods.</summary>
internal sealed class SlidesHarness : IDisposable
{
    /// <summary>Pictures to look at: next to the tests, or where BN_SLIDES_PICTURES says.</summary>
    public static readonly string Folder = Directory.CreateDirectory(Environment.GetEnvironmentVariable("BN_SLIDES_PICTURES") is { Length: > 0 } own ? own : Path.Combine(AppContext.BaseDirectory, "png", "slidesview")).FullName;

    public PickedFile? PickedTheme { get; set; }

    /// <summary>The browser of the app that draws SVG files; here there is none.</summary>
    public Func<byte[], Task<(byte[] Png, double Width, double Height)?>> DrawSvg { get; set; } = static _ => Task.FromResult<(byte[], double, double)?>(null);

    private readonly Border _host;

    private readonly double _dpi;

    private SlidesHarness(OfficePackage package, Presentation p, bool dark, double width, double height, SlidesViewOptions? options, Action<PresentationEditor>? before, double dpi, IDocumentSpelling? spelling = null)
    {
        _dpi = dpi;
        Package = package;
        Text = new TextLayouter();
        var editor = new PresentationEditor(p, package) { Language = "pl-PL" };
        before?.Invoke(editor);
        View = new DeckView(editor, new SlidesViewServices
        {
            Renderer = new SlideRenderer(package, Text), Layouter = Text, Spelling = spelling, Player = new PreviewPlayer(new SlideRenderer(package, Text), () => Clock), Labels = SlidesViewLabels.InPolish, Author = static () => "Anna Nowak", GetClipboard = () => Clipboard, SetClipboard = x => Clipboard = x, Notify = (t, _) => Notices.Add(t),
            OpenLink = Opened.Add, StartShow = first => Shows.Add(first), Now = static () => new DateTime(2026, 5, 4, 10, 30, 0), PickPictures = () => Picked, PickTheme = () => PickedTheme, DrawSvg = b => DrawSvg(b), PickMedia = _ => Media, MediaFolder = Films, SilentMedia = true, SavePicture = (n, b) => Saved.Add((n, b)),
        }, options ?? new SlidesViewOptions()) { ShowsCaretAlways = true };
        View.Failed += ex => Broken = ex;
        _host = new Border { Child = View, Resources = WithScrollBars(dark ? TestTheme.Aurora() : TestTheme.Daylight()) };
        // the first scale WPF is told of becomes that of every element outside of a window, in the whole process: tell it the usual one before
        VisualTreeHelper.SetRootDpi(new Border(), new DpiScale(1, 1));
        // as on a screen of this scale: what is drawn for whole pixels has to know them
        VisualTreeHelper.SetRootDpi(_host, new DpiScale(dpi, dpi));
        Resize(width, height);
        Settle();
    }

    /// <summary>Another theme, as when the user switches it.</summary>
    public void Use(BetterNotepad.UI.Themes.ThemePalette theme)
    {
        _host.Resources = WithScrollBars(TestTheme.Of(theme));
        Settle();
    }

    private static ResourceDictionary WithScrollBars(ResourceDictionary theme)
    {
        if (AppScrollBars() is { } bars) theme.MergedDictionaries.Add(bars);
        return theme;
    }

    /// <summary>The scroll bars as the app draws them everywhere (a style without a key): the pictures show what users see. Null when the source is not there.</summary>
    private static ResourceDictionary? AppScrollBars()
    {
        var file = Path.GetFullPath(Path.Combine(Here(), "..", "..", "..", "src", "BetterNotepad", "UI", "Themes", "Base.xaml"));
        if (!File.Exists(file)) return null;
        XNamespace p = "http://schemas.microsoft.com/winfx/2006/xaml/presentation", x = "http://schemas.microsoft.com/winfx/2006/xaml";
        var root = XDocument.Load(file).Root!;
        var bar = root.Elements(p + "Style").First(s => (string?)s.Attribute("TargetType") == "ScrollBar");
        // with what it is made of
        var used = Regex.Matches(bar.ToString(), @"\{StaticResource ([^}]+)\}").Select(static m => m.Groups[1].Value).ToHashSet();
        var parts = root.Elements().Where(e => (string?)e.Attribute(x + "Key") is { } key && used.Contains(key)).ToList();
        // how it grows under the pointer needs the app itself, and a picture has no pointer
        parts.SelectMany(static e => e.Elements()).Where(static e => e.Name.LocalName.EndsWith(".Triggers", StringComparison.Ordinal)).ToList().ForEach(static e => e.Remove());
        var own = new XElement(root.Name, root.Attributes().Where(static a => a.IsNamespaceDeclaration), parts, bar);
        return (ResourceDictionary)System.Windows.Markup.XamlReader.Parse(own.ToString());
    }

    public OfficePackage Package { get; }
    public ITextLayouter Text { get; }
    public DeckView View { get; }
    public PresentationEditor Editor => View.Editor;
    public Presentation Document => View.Editor.Presentation;
    public Exception? Broken { get; private set; }
    public IDataObject? Clipboard { get; set; }
    public IReadOnlyList<PickedFile> Picked { get; set; } = [];
    public PickedFile? Media { get; set; }
    /// <summary>Films lie here while they play.</summary>
    public string Films { get; } = SlidesShow.FilmFolder.New("films");
    /// <summary>The time previews go by, milliseconds.</summary>
    public double Clock { get; set; }
    public List<string> Notices { get; } = [];
    public List<string> Opened { get; } = [];
    public List<bool> Shows { get; } = [];
    public List<(string Name, byte[] Bytes)> Saved { get; } = [];

    /// <summary>Runs a test on a thread with a dispatcher of its own.</summary>
    public static void Run(Action test)
    {
        Exception? error = null;
        var t = new Thread(() =>
        {
            SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
            OfficeMotion.Enabled = static () => false;
            try
            {
                test();
            }
            catch (Exception ex)
            {
                error = ex;
            }
            Dispatcher.CurrentDispatcher.InvokeShutdown();
        });
        t.SetApartmentState(ApartmentState.STA);
        t.IsBackground = true;
        t.Start();
        // much more than any of them needs: on a computer that is busy with other things they take several times as long
        if (!t.Join(TimeSpan.FromSeconds(300))) throw new TimeoutException("The test hangs.");
        if (error is not null) ExceptionDispatchInfo.Throw(error);
    }

    public static SlidesHarness Open(string pptx, bool dark = false, double width = 1280, double height = 800, SlidesViewOptions? options = null, Action<PresentationEditor>? before = null, double dpi = 1.25)
    {
        var (package, p) = SlideSamples.Open(pptx);
        return new SlidesHarness(package, p, dark, width, height, options, before, dpi);
    }

    /// <summary>A small deck made here; each text holds the shapes of a slide (see <see cref="Deck"/>).</summary>
    public static SlidesHarness Of(string[] slides, bool dark = false, double width = 1280, double height = 800, SlidesViewOptions? options = null, Action<PresentationEditor>? before = null, double dpi = 1, IDocumentSpelling? spelling = null, string background = "")
    {
        var (package, p) = Deck.Make(slides, background: background);
        return new SlidesHarness(package, p, dark, width, height, options, before, dpi, spelling);
    }

    /// <summary>A generated deck of the corpus by the start of its name; null where there is none.</summary>
    public static string? Corpus(string name) => SlideSamples.CorpusFiles().FirstOrDefault(f => Path.GetFileName(f).StartsWith(name, StringComparison.OrdinalIgnoreCase));

    public void Resize(double width, double height)
    {
        _host.Width = width;
        _host.Height = height;
        _host.Measure(new Size(width, height));
        _host.Arrange(new Rect(0, 0, width, height));
        _host.UpdateLayout();
    }

    /// <summary>Lets everything that waits run: the dispatcher, thumbnails, decoding of pictures.</summary>
    public void Settle()
    {
        var until = Environment.TickCount64 + 120000;
        do
        {
            _host.UpdateLayout();
            Pump();
            var work = View.WhenThumbnailsReady();
            while (!work.IsCompleted && Environment.TickCount64 < until)
            {
                Thread.Sleep(5);
                Pump();
            }
            if (View.Scene?.IsLoading == true) Thread.Sleep(15);
            Pump();
        }
        while (View.Scene?.IsLoading == true && Environment.TickCount64 < until);
        // going on would only make a later check fail for no reason one could see
        if (Environment.TickCount64 >= until) throw new TimeoutException($"Not settled after two minutes: {View.ThumbnailsWaiting} small pictures wait, drawing them {(View.WhenThumbnailsReady().IsCompleted ? "is over" : "goes on")}, pictures of the slide {(View.Scene?.IsLoading == true ? "are missing" : "are there")}.");
        _host.UpdateLayout();
        Pump();
        if (Broken is { } ex) throw new InvalidOperationException("The slide could not be drawn: " + ex, ex);
    }

    public static void Pump(DispatcherPriority priority = DispatcherPriority.ApplicationIdle) => Dispatcher.CurrentDispatcher.Invoke(static () => { }, priority);

    public void Type(string text)
    {
        foreach (var c in text) View.Type(c.ToString());
    }

    public bool Key(Key key, ModifierKeys mods = ModifierKeys.None) => View.HandleKey(key, mods);

    /// <summary>A place of the slide (points) on the surface.</summary>
    public Point At(double x, double y) => View.Surface.Geometry.ToView(new Point(x, y));

    public void Click(double x, double y, int clicks = 1, ModifierKeys mods = ModifierKeys.None)
    {
        View.Press(At(x, y), clicks, mods);
        View.Release(At(x, y), mods);
    }

    /// <summary>Drags on the slide, points; the last steps go slowly, as a hand does.</summary>
    public void DragMouse(Point from, Point to, ModifierKeys mods = ModifierKeys.None, bool release = true, int steps = 6)
    {
        Point a = View.Surface.Geometry.ToView(from), b = View.Surface.Geometry.ToView(to);
        View.Press(a, 1, mods);
        for (var i = 1; i <= steps; i++) View.Pointer(a + (b - a) * i / steps, mods);
        if (release) View.Release(b, mods);
    }

    public int[] Selected => [.. Editor.Selection.Shapes];

    public Shape Shape(int id) => Editor.Page!.Find(id)!;

    public string TextOf(int id) => ((AutoShape)Shape(id)).Text!.PlainText;

    /// <summary>What the view shows now, as a PNG to look at.</summary>
    public string Save(string name)
    {
        var scale = _dpi;
        // in a window WPF tells the scale to everything that is added later; here it has to be told again
        VisualTreeHelper.SetRootDpi(_host, new DpiScale(1, 1));
        VisualTreeHelper.SetRootDpi(_host, new DpiScale(_dpi, _dpi));
        Settle();
        var b = new RenderTargetBitmap((int)Math.Ceiling(_host.Width * scale), (int)Math.Ceiling(_host.Height * scale), 96 * scale, 96 * scale, PixelFormats.Pbgra32);
        b.Render(_host);
        var png = new PngBitmapEncoder();
        png.Frames.Add(BitmapFrame.Create(b));
        var path = Path.Combine(Folder, name + ".png");
        using var file = File.Create(path);
        png.Save(file);
        return path;
    }

    /// <summary>Waits for what comes from another thread. The limit is far beyond what it takes, also on a computer that is busy with other things.</summary>
    public static void WaitFor(Func<bool> done, string what, int seconds = 150)
    {
        var end = Environment.TickCount64 + seconds * 1000L;
        while (!done())
        {
            if (Environment.TickCount64 >= end) throw new TimeoutException($"Not within {seconds} s: {what}.");
            Thread.Sleep(15);
            Pump();
        }
    }

    /// <summary>Any element as a PNG to look at.</summary>
    public static void SaveAs(FrameworkElement element, string name, double scale = 1.25)
    {
        var b = new RenderTargetBitmap((int)Math.Ceiling(element.ActualWidth * scale), (int)Math.Ceiling(element.ActualHeight * scale), 96 * scale, 96 * scale, PixelFormats.Pbgra32);
        b.Render(element);
        var png = new PngBitmapEncoder();
        png.Frames.Add(BitmapFrame.Create(b));
        using var file = File.Create(Path.Combine(Folder, name + ".png"));
        png.Save(file);
    }

    public void Dispose()
    {
        View.Dispose();
        Package.Dispose();
    }

    public static string Here([CallerFilePath] string file = "") => Path.GetDirectoryName(file)!;
}
