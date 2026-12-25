using System.Windows.Threading;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.Layout;

namespace BetterNotepad.Word.Wpf.View.Pages;

/// <summary>
/// Keeps the pages of one document up to date for the view. A pass runs in the background; the UI thread waits for it a few
/// milliseconds, so a key press normally shows in the same frame, and long documents finish behind it. While a pass is under way the
/// pages it has not reached yet stay as they were: nothing jumps and the scroll bar keeps its length.
/// </summary>
internal sealed class LayoutHost(LayoutEngine engine, Dispatcher ui)
{
    /// <summary>How long a key press waits for the pages it needs before the old picture stays for another frame.</summary>
    private const int PatienceMs = 24;

    private sealed class Pass
    {
        public required int Version;
        public required WordDocument Document;
        public required DocumentLayout? Previous;
        public required Func<DocumentLayout, bool> Enough;
        public readonly CancellationTokenSource Cancel = new();
        public readonly ManualResetEventSlim Ready = new();
        public DocumentLayout? Latest;
        public bool Queued;
    }

    private Pass? _pass;
    private int _version;
    private DocumentLayout? _whole;

    /// <summary>The newest layout: complete, or as far as the running pass got.</summary>
    public DocumentLayout? Current { get; private set; }

    /// <summary>What is shown: the pages of <see cref="Current"/> and behind them those of the version before.</summary>
    public IReadOnlyList<PageLayout> Pages { get; private set; } = [];

    /// <summary>All pages of the version asked for last are here.</summary>
    public bool IsComplete => Current is { Complete: true } l && (_pass is null || ReferenceEquals(l.Document, _pass.Document));

    /// <summary><see cref="Pages"/> are other ones. UI thread. True = the last call of this pass.</summary>
    public event Action<bool>? Shown;

    /// <summary>A pass failed: the pages stay as they were.</summary>
    public event Action<Exception>? Failed;

    /// <summary>
    /// Lays out a version. <paramref name="enough"/> tells whether an unfinished layout already holds what is on screen;
    /// <paramref name="wait"/> = the change comes from the keyboard or mouse and should be in the next frame.
    /// </summary>
    public void Update(WordDocument document, Func<DocumentLayout, bool> enough, bool wait)
    {
        _pass?.Cancel.Cancel();
        var pass = _pass = new Pass { Version = ++_version, Document = document, Previous = _whole ?? Current, Enough = enough };
        Start(pass);
        if (!wait || !pass.Ready.Wait(PatienceMs)) return;
        Show(pass);
    }

    // A key press waits for the pass, so it must not stand in the queue of the thread pool behind whatever else goes on there: the passes
    // have a thread of their own, which ends when nothing was typed for a while.
    private const int IdleMs = 8000;
    private readonly Lock _gate = new();
    private readonly AutoResetEvent _wake = new(false);
    private Pass? _next;
    private bool _running, _stop;

    private void Start(Pass pass)
    {
        lock (_gate)
        {
            _next = pass;
            _stop = false;
            if (!_running)
            {
                _running = true;
                new Thread(Work) { IsBackground = true, Name = "Word pages", Priority = ThreadPriority.AboveNormal }.Start();
                return;
            }
        }
        _wake.Set();
    }

    private void Work()
    {
        while (true)
        {
            Pass? pass;
            lock (_gate) (pass, _next) = (_next, null);
            if (pass is not null)
            {
                Run(pass);
                continue;
            }
            if (!_stop && _wake.WaitOne(IdleMs) && !_stop) continue;
            lock (_gate)
            {
                if (_next is not null) continue;
                _running = false;
                return;
            }
        }
    }

    /// <summary>Waits a little longer for the running pass: something is about to open at a place that was only just made.</summary>
    public void WaitForPages(int ms = 6000)
    {
        if (_pass is { } pass && Current?.Document != pass.Document && pass.Ready.Wait(ms)) Show(pass);
    }

    private void Run(Pass pass)
    {
        try
        {
            var done = engine.Layout(pass.Document, pass.Previous, l =>
            {
                if (l.Pages.Count > 0) Offer(pass, l);
            }, pass.Cancel.Token);
            Offer(pass, done);
        }
        catch (OperationCanceledException)
        {
            pass.Ready.Set();
        }
        catch (Exception ex)
        {
            pass.Ready.Set();
            ui.BeginInvoke(DispatcherPriority.Normal, () =>
            {
                if (_pass == pass) Failed?.Invoke(ex);
            });
        }
    }

    private void Offer(Pass pass, DocumentLayout l)
    {
        if (pass.Cancel.IsCancellationRequested || (!l.Complete && !pass.Enough(l))) return;
        bool post;
        lock (pass)
        {
            pass.Latest = l;
            post = !pass.Queued;
            pass.Queued = true;
        }
        pass.Ready.Set();
        // unfinished results may wait for input, the end of the pass is shown right away
        if (post) ui.BeginInvoke(DispatcherPriority.Render, () => Show(pass));
    }

    private void Show(Pass pass)
    {
        DocumentLayout? l;
        lock (pass)
        {
            l = pass.Latest;
            pass.Latest = null;
            pass.Queued = false;
        }
        if (l is null || pass != _pass) return;
        var old = Pages;
        Current = l;
        if (l.Complete)
        {
            _whole = l;
            Pages = l.Pages;
        }
        else if (old.Count > l.Pages.Count) Pages = [.. l.Pages, .. old.Skip(l.Pages.Count)];
        else Pages = l.Pages;
        Shown?.Invoke(l.Complete);
    }

    /// <summary>Waits until the running pass is through (printing, tests).</summary>
    public async Task WhenComplete()
    {
        while (!IsComplete && _pass is not null)
        {
            var next = new TaskCompletionSource();
            void Handler(bool last)
            {
                if (last) next.TrySetResult();
            }
            void Broken(Exception ex) => next.TrySetException(ex);
            Shown += Handler;
            Failed += Broken;
            try
            {
                if (!IsComplete) await next.Task;
            }
            finally
            {
                Shown -= Handler;
                Failed -= Broken;
            }
        }
    }

    /// <summary>Stops working and lets go of everything that can be made again.</summary>
    public void Release()
    {
        _pass?.Cancel.Cancel();
        _pass = null;
        _whole = Current = null;
        Pages = [];
        engine.Release();
        lock (_gate) (_next, _stop) = (null, true);
        _wake.Set();
    }
}
