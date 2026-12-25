using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Threading;
using BetterNotepad.Office.Package;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Wpf.Rendering;
using BetterNotepad.Slides.Wpf.Show;
using BetterNotepad.Slides.Wpf.Typesetting;

namespace SlidesShowCheck;

/// <summary>Shows of one presentation, one after the other, with what they cost and what they leave behind.</summary>
internal sealed class Check(string file, string data, Int32Rect screen, bool presenter, int slides)
{
    private readonly Process _process = Process.GetCurrentProcess();
    private readonly List<double> _frames = [], _work = [];
    private readonly bool _trace = Environment.GetEnvironmentVariable("SHOW_TRACE") == "1";
    private TimeSpan _last;

    private double Private
    {
        get
        {
            _process.Refresh();
            return _process.PrivateMemorySize64 / 1048576.0;
        }
    }

    private void Say(string what)
    {
        var p = Private;
        Console.WriteLine($"{what,-34} private {p,6:0} MB   working set {_process.WorkingSet64 / 1048576.0,6:0} MB   managed {GC.GetTotalMemory(false) / 1048576.0,5:0} MB   handles {_process.HandleCount}");
    }

    private static async Task Settle(int ms)
    {
        await Task.Delay(ms);
        await Dispatcher.CurrentDispatcher.InvokeAsync(static () => { }, DispatcherPriority.ApplicationIdle);
    }

    private static async Task Collect()
    {
        for (var i = 0; i < 3; i++)
        {
            GC.Collect(2, GCCollectionMode.Aggressive, true, true);
            GC.WaitForPendingFinalizers();
            await Settle(150);
        }
    }

    /// <summary>CPU used in a stretch of time in which nothing should happen.</summary>
    private async Task<double> Idle(int ms)
    {
        await Settle(400);
        _process.Refresh();
        var before = _process.TotalProcessorTime;
        await Task.Delay(ms);
        _process.Refresh();
        return (_process.TotalProcessorTime - before).TotalMilliseconds;
    }

    public async Task Run(int rounds)
    {
        Console.WriteLine($"{Path.GetFileName(file)}  {screen.Width} x {screen.Height}{(presenter ? " + presenter view" : "")}  tier {RenderCapability.Tier >> 16}  desktop {HiddenHost.Desktop}  {(RenderOptions.ProcessRenderMode == RenderMode.SoftwareOnly ? "software" : "")}");
        var package = OfficePackage.Open(File.ReadAllBytes(file));
        var presentation = PresentationReader.Read(package);
        var renderer = new SlideRenderer(package, new TextLayouter());
        var host = new HiddenHost(screen, presenter ? new Int32Rect(0, 0, 1366, 768) : null);
        await Settle(300);
        Say("before");
        Console.WriteLine($"CPU in 3 s before any show: {await Idle(3000):0} ms");
        await Baseline();
        for (var i = 1; i <= rounds; i++)
        {
            await Show(host, presentation, package, renderer, i);
            await Settle(1000);
            await Collect();
            Say($"after show {i}");
            Console.WriteLine($"   windows {host.Windows.Count}, awake {host.Awake}, listeners {host.Listeners}, files {(Directory.Exists(data) ? Directory.GetFiles(data, "show-*").Length : 0)}, CPU in 3 s {await Idle(3000):0} ms");
        }
        renderer.Release();
        await Collect();
        Say("renderer released too");
        package.Dispose();
    }

    /// <summary>How often WPF makes pictures here at all: a window with one small moving square. Nothing can be faster on this desktop.</summary>
    private async Task Baseline()
    {
        var square = new System.Windows.Shapes.Rectangle { Width = 40, Height = 40, Fill = Brushes.Red, HorizontalAlignment = HorizontalAlignment.Left };
        var move = new TranslateTransform();
        square.RenderTransform = move;
        var w = new Window { Content = square, Width = 400, Height = 200, WindowStyle = WindowStyle.None, ShowActivated = false, ShowInTaskbar = false };
        w.Show();
        await Settle(300);
        _frames.Clear();
        _last = default;
        EventHandler step = (_, _) => move.X = (move.X + 1) % 300;
        CompositionTarget.Rendering += step;
        CompositionTarget.Rendering += OnRendering;
        await Task.Delay(2000);
        CompositionTarget.Rendering -= step;
        CompositionTarget.Rendering -= OnRendering;
        w.Close();
        var list = _frames.Order().ToList();
        Console.WriteLine($"an empty window here: {list.Count} pictures in 2 s, usual distance {(list.Count > 0 ? list[list.Count / 2] : 0):0.0} ms");
    }

    private async Task Show(HiddenHost host, Presentation presentation, OfficePackage package, SlideRenderer renderer, int round)
    {
        var speaks = round == 1;
        var watch = Stopwatch.StartNew();
        var show = new SlideShow(host, presentation, renderer, 0, new ShowOptions { Package = package, MediaFolder = data, Silent = true });
        if (!await show.StartAsync()) throw new InvalidOperationException("no show");
        await Dispatcher.CurrentDispatcher.InvokeAsync(static () => { }, DispatcherPriority.Loaded);
        var first = watch.ElapsedMilliseconds;
        var session = show.Session!;
        _work.Clear();
        session.Measured = _work.Add;
        await Settle(1500);
        if (speaks)
        {
            Console.WriteLine($"first slide after {first} ms   windows {host.Windows.Count}");
            var pictures = session.Frames;
            var cpu = await Idle(3000);
            Console.WriteLine($"standing still for 3 s: {cpu:0} ms of CPU, {session.Frames - pictures} pictures");
            Say("first slide");
        }

        var peak = 0.0;
        var steps = new List<(string What, double Click, double Longest, double Middle, int Count, int Late)>();
        while (show.Runs && !session.Run.IsOver && show.Index < slides)
        {
            _frames.Clear();
            _last = default;
            CompositionTarget.Rendering += OnRendering;
            watch.Restart();
            session.Forward();
            var click = watch.Elapsed.TotalMilliseconds;
            var what = $"slide {show.Index + 1} step {session.Run.Run.Done} {session.Run.Slide.Transition?.Element}";
            while (show.Runs && session.IsLooping && watch.ElapsedMilliseconds < 12000) await Task.Delay(15);
            CompositionTarget.Rendering -= OnRendering;
            if (_trace) Console.WriteLine($"   {what}: click {click:0} ms, {watch.ElapsedMilliseconds} ms, {_frames.Count} pictures, looping {session.IsLooping}");
            // the first distance is that from before the click
            var list = _frames.Skip(1).Order().ToList();
            if (list.Count > 2) steps.Add((what, click, list[^1], list[list.Count / 2], list.Count, list.Count(static f => f > 25)));
            else if (click > 25) steps.Add((what, click, 0, 0, 0, 0));
            peak = Math.Max(peak, Private);
            // as long as a speaker needs at least before the next click
            await Settle(250);
        }
        if (speaks)
        {
            Say("at the end");
            Console.WriteLine($"highest private memory {peak:0} MB; collections {GC.CollectionCount(0)}/{GC.CollectionCount(1)}/{GC.CollectionCount(2)}");
            var animated = steps.Where(static s => s.Count > 0).ToList();
            if (animated.Count > 0)
            {
                int all = animated.Sum(static s => s.Count), late = animated.Sum(static s => s.Late);
                Console.WriteLine($"{animated.Count} animated steps, {all} pictures: usual distance {animated.Select(static s => s.Middle).Order().ElementAt(animated.Count / 2):0.0} ms, later than 25 ms {late} ({100.0 * late / all:0.0} %), longest {animated.Max(static s => s.Longest):0} ms");
            }
            if (_work.Count > 0) Console.WriteLine($"work for a picture: usual {_work.Order().ElementAt(_work.Count / 2):0.00} ms, 99 % below {_work.Order().ElementAt(_work.Count * 99 / 100):0.0} ms, longest {_work.Max():0} ms");
            Console.WriteLine("slowest steps:");
            foreach (var s in steps.OrderByDescending(static s => Math.Max(s.Click, s.Longest)).Take(8)) Console.WriteLine($"   {s.What,-34} click {s.Click,5:0} ms   longest {s.Longest,5:0} ms   usual {s.Middle,5:0.0} ms   {s.Late} of {s.Count} late");
        }
        // every show ends in another way: standing still, in the middle of a change, in the middle of one with a menu open
        var times = 1;
        if (session.Run.IsOver) show.Press(Key.Left);
        show.Press(Key.Home);
        while (session.IsLooping) await Task.Delay(20);
        var way = (round - 1) % 3;
        if (way > 0)
        {
            session.Forward();
            await Task.Delay(120);
            if (way == 2)
            {
                show.Audience!.Overlay.OpenMain(new Point(300, 300));
                await Task.Delay(120);
                times = 2;
            }
        }
        var changing = session.Run.Change is not null;
        for (var i = 0; i < times; i++) show.Press(Key.Escape);
        if (show.Runs) throw new InvalidOperationException("Esc did not end the show");
        Console.WriteLine($"   ended by Esc {(way == 0 ? "standing still" : way == 1 ? "in a transition" : "in a transition with a menu open")} (a slide was coming in: {changing})");
    }

    private void OnRendering(object? sender, EventArgs e)
    {
        // WPF tells more than once about the same picture
        var now = ((RenderingEventArgs)e).RenderingTime;
        if (now == _last) return;
        if (_last != default) _frames.Add((now - _last).TotalMilliseconds);
        _last = now;
    }
}
