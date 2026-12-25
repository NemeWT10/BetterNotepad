using System.Diagnostics;
using System.IO;
using System.Runtime.CompilerServices;
using System.Windows.Media;
using BetterNotepad.Office.Package;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Wpf;
using BetterNotepad.Slides.Wpf.Rendering;
using BetterNotepad.Slides.Wpf.Typesetting;

namespace SlidesPictures;

/// <summary>How long it takes from the file to the first slide and to all of them, and what stays in memory.</summary>
internal static class Speed
{
    private static readonly Stopwatch Clock = new();

    public static int Run(List<string> files)
    {
        Console.WriteLine("Times in ms, memory in MB above the start. The first round holds what the runtime compiles: with a single file it is a cold start.");
        Console.WriteLine($"{"file",-34} {"slides",6} {"open",7} {"scene 1",8} {"draw 1",7} {"scenes",8} {"thumbs",8} {"again",6} | {"private",8} {"released",9} | {"managed",8} {"released",9} {"file",6}");
        foreach (var round in new[] { "first", "again" })
            foreach (var file in files)
            {
                var t = new Thread(() => One(file, round));
                t.SetApartmentState(ApartmentState.STA);
                t.Start();
                t.Join();
            }
        return 0;
    }

    private static (double Private, double Managed) Memory()
    {
        for (var i = 0; i < 3; i++)
        {
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }
        return (Process.GetCurrentProcess().PrivateMemorySize64 / 1048576.0, GC.GetTotalMemory(false) / 1048576.0);
    }

    private static double Lap()
    {
        var ms = Clock.Elapsed.TotalMilliseconds;
        Clock.Restart();
        return ms;
    }

    private static void One(string file, string round)
    {
        var before = Memory();
        Clock.Restart();
        using var package = OfficePackage.Open(File.ReadAllBytes(file));
        var p = PresentationReader.Read(package);
        var open = Lap();
        var renderer = new SlideRenderer(package, new TextLayouter());
        var kept = new List<ISlideScene>();
        // in methods of their own: nothing of them is left on this stack
        var times = Work(p, renderer, kept);
        var held = Memory();
        kept.Clear();
        renderer.Release();
        p.Release();
        var after = Memory();
        Console.WriteLine($"{Path.GetFileNameWithoutExtension(file) + " " + round,-34} {p.Slides.Length,6} {open,7:0.0} {times[0],8:0.0} {times[1],7:0.0} {times[2],8:0} {times[3],8:0} {times[4],6:0} | {held.Private - before.Private,8:0} {after.Private - before.Private,9:0} | {held.Managed - before.Managed,8:0.0} {after.Managed - before.Managed,9:0.0} {new FileInfo(file).Length / 1048576.0,6:0.0}");
        GC.KeepAlive(renderer);
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private static double[] Work(Presentation p, SlideRenderer renderer, List<ISlideScene> kept)
    {
        var first = renderer.Create(p, p.Slides[0], new SceneOptions(SceneUse.Edit) { PixelsPerPoint = 1.5, DecodeInPlace = true });
        var scene = Lap();
        Shoot(first, 1.5);
        var draw = Lap();
        var small = new SceneOptions(SceneUse.Thumbnail) { PixelsPerPoint = 0.25, DecodeInPlace = true };
        foreach (var s in p.Slides) kept.Add(renderer.Create(p, s, small));
        var scenes = Lap();
        foreach (var s in kept) Shoot(s, 0.25);
        var thumbs = Lap();
        foreach (var s in p.Slides) renderer.Create(p, s, small);
        var again = Lap();
        kept.Add(first);
        return [scene, draw, scenes, thumbs, again];
    }

    private static void Shoot(ISlideScene scene, double k) => Picture.Draw(Math.Max((int)(scene.Width * k), 1), Math.Max((int)(scene.Height * k), 1), dc =>
    {
        dc.PushTransform(new ScaleTransform(k, k));
        scene.Draw(dc);
        dc.Pop();
    });
}
