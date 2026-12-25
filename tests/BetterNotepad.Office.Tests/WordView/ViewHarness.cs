using System.Runtime.CompilerServices;
using System.Runtime.ExceptionServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Reading;
using BetterNotepad.Word.Wpf.View;
using BetterNotepad.Word.Writing;
using PageView = BetterNotepad.Word.Wpf.View.WordView;

namespace BetterNotepad.Office.Tests.WordViews;

/// <summary>Runs a page view without any window: measured, arranged and drawn into bitmaps, driven through its own input methods.</summary>
internal sealed class ViewHarness : IDisposable
{
    public static readonly string Folder = Directory.CreateDirectory(Path.Combine(AppContext.BaseDirectory, "png", "view")).FullName;

    private readonly Border _host;

    private ViewHarness(WordDocument d, OfficePackage package, bool dark, double width, double height, WordViewOptions? options, WordViewServices? services)
    {
        Clipboard = null;
        View = new PageView(new DocumentEditor(d, package), services ?? new WordViewServices
        {
            Labels = WordViewLabels.InPolish, Author = static () => "Anna Nowak", GetClipboard = () => Clipboard, SetClipboard = x => Clipboard = x, Notify = (t, _) => Notices.Add(t), OpenLink = Opened.Add,
        }, options ?? new WordViewOptions());
        View.Failed += ex => Broken = ex;
        _host = new Border { Child = View, Resources = dark ? TestTheme.Aurora() : TestTheme.Daylight() };
        Resize(width, height);
    }

    /// <summary>Another theme, as when the user switches it.</summary>
    public void Use(BetterNotepad.UI.Themes.ThemePalette theme)
    {
        _host.Resources = TestTheme.Of(theme);
        Settle();
    }

    /// <summary>What went wrong in a layout pass.</summary>
    public Exception? Broken { get; private set; }

    public PageView View { get; }
    public DocumentEditor Editor => View.Editor;
    public WordDocument Document => View.Editor.Document;
    public IDataObject? Clipboard { get; set; }
    public List<string> Notices { get; } = [];
    public List<string> Opened { get; } = [];

    public string Text(int paragraph) => ((Paragraph)Document.Body.Blocks[paragraph]).Text;

    public static DocPosition At(int paragraph, int offset) => new(StoryId.Body, BlockPath.Of(paragraph), offset);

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
        if (!t.Join(TimeSpan.FromSeconds(100))) throw new TimeoutException("The test hangs.");
        if (error is not null) ExceptionDispatchInfo.Throw(error);
    }

    public static ViewHarness Open(string docx, bool dark = false, double width = 1100, double height = 900, WordViewOptions? options = null, WordViewServices? services = null)
    {
        var p = OfficePackage.Open(File.ReadAllBytes(docx));
        var h = new ViewHarness(WordReader.Read(p), p, dark, width, height, options, services);
        h.Settle();
        return h;
    }

    /// <summary>A new document with these paragraphs (raw w:p / w:tbl elements, or plain text).</summary>
    public static ViewHarness Of(string[] paragraphs, bool dark = false, double width = 1100, double height = 900, WordViewOptions? options = null, WordViewServices? services = null, string language = "pl-PL")
    {
        var p = NewDocument.Create(language);
        var xml = p.ReadText("word/document.xml");
        p.SetText("word/document.xml", xml.Replace("<w:p/>", string.Concat(paragraphs.Select(static s => s.StartsWith('<') ? s : "<w:p><w:r><w:t xml:space=\"preserve\">" + System.Security.SecurityElement.Escape(s) + "</w:t></w:r></w:p>")), StringComparison.Ordinal));
        var h = new ViewHarness(WordReader.Read(p), p, dark, width, height, options, services);
        h.Settle();
        return h;
    }

    public void Resize(double width, double height)
    {
        _host.Width = width;
        _host.Height = height;
        _host.Measure(new Size(width, height));
        _host.Arrange(new Rect(0, 0, width, height));
        _host.UpdateLayout();
    }

    /// <summary>Lets everything that waits on the dispatcher run, and the layout finish.</summary>
    public void Settle()
    {
        var done = View.WhenLaidOut();
        var until = Environment.TickCount64 + 60000;
        while (!done.IsCompleted && Environment.TickCount64 < until) Pump();
        done.GetAwaiter().GetResult();
        Pump();
        _host.UpdateLayout();
        Pump();
        if (Broken is { } ex) throw new InvalidOperationException("The layout failed: " + ex, ex);
    }

    /// <summary>Waits until the pages of what is being dragged are shown.</summary>
    public void SettlePreview()
    {
        var until = Environment.TickCount64 + 60000;
        while (View.IsPreviewing && View.Shown!.Document != View.PreviewDocument)
        {
            Pump();
            if (Broken is { } ex) throw new InvalidOperationException("The layout failed: " + ex, ex);
            if (Environment.TickCount64 > until) throw new TimeoutException("The preview never came.");
        }
        Settle();
    }

    public static void Pump(DispatcherPriority priority = DispatcherPriority.ApplicationIdle) => Dispatcher.CurrentDispatcher.Invoke(static () => { }, priority);

    public void Type(string text)
    {
        foreach (var c in text) View.Type(c.ToString());
    }

    public bool Key(Key key, ModifierKeys mods = ModifierKeys.None) => View.HandleKey(key, mods);

    /// <summary>The place of a caret position on the surface.</summary>
    public Point PointOf(DocPosition at, double dx = 0)
    {
        var c = View.Shown!.CaretAt(at) ?? throw new InvalidOperationException("Not laid out: " + at);
        var r = View.Surface.ToSurface(c.Page, c.Bounds);
        return new Point(r.X + dx, r.Y + r.Height / 2);
    }

    public void Click(Point at, int clicks = 1, ModifierKeys mods = ModifierKeys.None)
    {
        View.Press(at, clicks, mods);
        View.Release(at);
    }

    public void DragMouse(Point from, Point to, ModifierKeys mods = ModifierKeys.None, bool release = true, int steps = 6)
    {
        View.Press(from, 1, mods);
        for (var i = 1; i <= steps; i++) View.Pointer(from + (to - from) * i / steps, mods);
        if (release) View.Release(to);
    }

    /// <summary>What the view shows now, as a PNG to look at.</summary>
    public string Save(string name, double scale = 1.25)
    {
        // pictures are decoded in the background
        for (var i = 0; i < 40 && View.IsLoadingPictures; i++)
        {
            Thread.Sleep(25);
            Pump();
        }
        _host.UpdateLayout();
        var b = new RenderTargetBitmap((int)Math.Ceiling(_host.Width * scale), (int)Math.Ceiling(_host.Height * scale), 96 * scale, 96 * scale, PixelFormats.Pbgra32);
        b.Render(_host);
        var png = new PngBitmapEncoder();
        png.Frames.Add(BitmapFrame.Create(b));
        var path = Path.Combine(Folder, name + ".png");
        using var file = File.Create(path);
        png.Save(file);
        return path;
    }

    /// <summary>The folder of generated documents; null where there is none.</summary>
    public static string? Corpus([CallerFilePath] string file = "")
    {
        if (Environment.GetEnvironmentVariable("BN_OFFICE_CORPUS") is { Length: > 0 } own) return Directory.Exists(own) ? own : null;
        for (var d = Path.GetDirectoryName(file); d is not null; d = Path.GetDirectoryName(d))
            if (Directory.Exists(Path.Combine(d, "artifacts", "office-corpus", "docx"))) return Path.Combine(d, "artifacts", "office-corpus", "docx");
        return null;
    }

    public void Dispose() => View.Dispose();
}
