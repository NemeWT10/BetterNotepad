using System.Runtime.ExceptionServices;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using BetterNotepad.Office.Package;
using BetterNotepad.Sheet;

namespace BetterNotepad.Office.Tests.Grid;

/// <summary>Runs WPF code on a thread of its own and draws elements into pictures, without any window.</summary>
internal static class GridHarness
{
    /// <summary>Folder with the generated workbooks and Excel's references, null when it is not on this computer.</summary>
    public static string? Corpus { get; } = FindCorpus();

    /// <summary>Pictures to look at go here.</summary>
    public static string Output { get; } = Path.Combine(Root(), "tests", "output", "grid");

    private static string Root()
    {
        var d = new DirectoryInfo(AppContext.BaseDirectory);
        while (d is not null && !File.Exists(Path.Combine(d.FullName, "BetterNotepad.sln"))) d = d.Parent;
        return d?.FullName ?? AppContext.BaseDirectory;
    }

    private static string? FindCorpus()
    {
        if (Environment.GetEnvironmentVariable("OFFICE_CORPUS") is { Length: > 0 } set) return Directory.Exists(set) ? set : null;
        for (var d = new DirectoryInfo(AppContext.BaseDirectory); d is not null; d = d.Parent)
            foreach (var c in new[] { Path.Combine(d.FullName, "artifacts", "office-corpus"), Path.Combine(d.FullName, "corpus") })
                if (Directory.Exists(Path.Combine(c, "xlsx"))) return c;
        return null;
    }

    public static Workbook Open(string path, SheetCulture? culture = null)
    {
        var book = Workbook.Open(OfficePackage.Open(File.ReadAllBytes(path)), culture ?? SheetCulture.Polish);
        book.LoadAllAsync().GetAwaiter().GetResult();
        return book;
    }

    public static void OnUi(Action test)
    {
        ExceptionDispatchInfo? failed = null;
        var t = new Thread(() =>
        {
            SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
            try
            {
                test();
            }
            catch (Exception ex)
            {
                failed = ExceptionDispatchInfo.Capture(ex);
            }
            Dispatcher.CurrentDispatcher.InvokeShutdown();
        });
        t.SetApartmentState(ApartmentState.STA);
        t.Start();
        t.Join();
        failed?.Throw();
    }

    /// <summary>Lets everything queued on this thread run.</summary>
    public static void Pump(DispatcherPriority until = DispatcherPriority.ApplicationIdle) => Dispatcher.CurrentDispatcher.Invoke(static () => { }, until);

    public static void Arrange(FrameworkElement el, double width, double height)
    {
        el.Measure(new Size(width, height));
        el.Arrange(new Rect(0, 0, width, height));
        el.UpdateLayout();
    }

    /// <summary>Pixels of the screen the tests stand for: places on the surface are counted in them.</summary>
    public static double Px(double at96) => Math.Round(at96 * ScreenScale.Value);

    /// <param name="dpi">0 = as the screen has them: one pixel of the picture is one of the surface.</param>
    public static BitmapSource Draw(FrameworkElement el, double width, double height, double dpi = 0)
    {
        if (dpi == 0) dpi = 96 * ScreenScale.Value;
        Arrange(el, width, height);
        var b = new RenderTargetBitmap((int)(width * dpi / 96), (int)(height * dpi / 96), dpi, dpi, PixelFormats.Pbgra32);
        b.Render(el);
        b.Freeze();
        return b;
    }

    public static string Save(BitmapSource image, string name)
    {
        Directory.CreateDirectory(Output);
        var path = Path.Combine(Output, name + ".png");
        var enc = new PngBitmapEncoder();
        enc.Frames.Add(BitmapFrame.Create(image));
        using var f = File.Create(path);
        enc.Save(f);
        return path;
    }

    /// <summary>Color of a pixel as 0xAARRGGBB.</summary>
    public static uint Pixel(BitmapSource image, int x, int y)
    {
        var p = new uint[1];
        image.CopyPixels(new Int32Rect(x, y, 1, 1), p, 4, 0);
        return p[0];
    }
}
