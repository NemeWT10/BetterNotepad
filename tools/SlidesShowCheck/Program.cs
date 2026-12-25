using System.Globalization;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Media;

namespace SlidesShowCheck;

/// <summary>
/// SlidesShowCheck deck.pptx --data folder [--size 1920x1080] [--presenter] [--slides n] [--rounds n] [--software]
/// or SlidesShowCheck clip folder, clip2 folder: writes the small presentations for films made by PowerPoint (see <see cref="Clip"/>).
/// Goes through a presentation as fast as its animations allow and reports. Exit code 3 = not on a hidden desktop, nothing was opened.
/// </summary>
internal static class Program
{
    [STAThread]
    private static int Main(string[] args)
    {
        if (args is ["clip" or "clip2", var folder])
        {
            // writes a file, opens nothing
            CultureInfo.CurrentCulture = CultureInfo.InvariantCulture;
            if (args[0] == "clip2") Clip.WritePatterns(folder);
            else Clip.Write(folder);
            return 0;
        }
        // before anything of WPF is touched
        if (!HiddenHost.IsHidden)
        {
            Console.Error.WriteLine("Only through HiddenDesktopRunner: this desktop can be seen.");
            return 3;
        }
        CultureInfo.CurrentCulture = CultureInfo.InvariantCulture;
        string? Value(string name) => Array.IndexOf(args, name) is >= 0 and var i && i + 1 < args.Length ? args[i + 1] : null;
        var size = (Value("--size") ?? "1920x1080").Split('x').Select(int.Parse).ToArray();
        var data = Value("--data") ?? throw new ArgumentException("--data is missing");
        if (args.Contains("--software")) RenderOptions.ProcessRenderMode = RenderMode.SoftwareOnly;
        var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        var code = 1;
        app.DispatcherUnhandledException += (_, e) =>
        {
            Console.Error.WriteLine(e.Exception);
            Environment.Exit(1);
        };
        app.Startup += async (_, _) =>
        {
            await new Check(args[0], data, new Int32Rect(0, 0, size[0], size[1]), args.Contains("--presenter"), int.Parse(Value("--slides") ?? "100000")).Run(int.Parse(Value("--rounds") ?? "1"));
            code = 0;
            app.Shutdown();
        };
        app.Run();
        return code;
    }
}
