using System.Globalization;
using System.Windows;
using System.Windows.Media;
using System.Windows.Threading;
using BetterNotepad.Office.Package;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Timing;
using BetterNotepad.Slides.Wpf.Show.Engine;

namespace BetterNotepad.Slides.Wpf.Show.Media;

/// <summary>A film or sound of the show while it is loaded.</summary>
internal sealed class Playing(string slide, int shape, bool isVideo, MediaPlayer player)
{
    public string Slide => slide;
    /// <summary>Its picture on the slide; 0 = the sound of an effect or a transition.</summary>
    public int Shape => shape;
    public bool IsVideo => isVideo;
    public MediaPlayer Player => player;
    public bool Loops { get; init; }
    public bool FullScreen { get; init; }
    /// <summary>Where it stops, in milliseconds; infinity = at its end.</summary>
    public double Until { get; set; } = double.PositiveInfinity;
    public double From { get; init; }
    /// <summary>Slides it still goes on for.</summary>
    public int Slides { get; set; } = 1;
    /// <summary>The first picture is there.</summary>
    public bool IsOpen { get; set; }
    public bool Runs { get; set; }
    /// <summary>The speaker stopped the whole show, not this film.</summary>
    public bool Held { get; set; }
    public double Volume { get; init; } = 1;
    public DispatcherTimer? End { get; set; }
}

/// <summary>Films and sounds during the show, through the player Windows has. One player for each that was started; they go with their slide.</summary>
internal sealed class ShowMedia : IDisposable
{
    private readonly OfficePackage _package;
    private readonly MediaFiles _files;
    private readonly string? _beside;
    private readonly bool _silent;
    private readonly List<Playing> _playing = [];
    private readonly Dispatcher _dispatcher = Dispatcher.CurrentDispatcher;
    private Slide? _slide;
    private bool _gone;

    /// <param name="folder">The app's own folder for temporary files.</param>
    /// <param name="beside">Where the presentation is saved.</param>
    /// <param name="silent">Nothing is heard (tests).</param>
    public ShowMedia(OfficePackage package, string folder, string? beside, bool silent)
    {
        (_package, _beside, _silent) = (package, beside, silent);
        _files = new MediaFiles(package, folder);
    }

    /// <summary>A film came, ended or was taken away: whoever shows the slide paints it anew.</summary>
    public event Action? Changed;

    /// <summary>One of them could not be played: the name of its shape.</summary>
    public event Action<string>? Failed;

    /// <summary>Films that have a picture to show, on the slide that is shown now.</summary>
    public IEnumerable<Playing> Films => _playing.Where(p => p.IsVideo && p.IsOpen && p.Slide == _slide?.Part);

    internal IReadOnlyList<Playing> All => _playing;

    internal Task Gone => _files.Gone;

    /// <summary>What was spoken for the slides stays silent: the speaker is here.</summary>
    public bool SkipsNarration { get; init; }

    public double Volume { get; private set; } = 1;

    public bool IsMuted { get; private set; }

    public static bool Has(Slide slide) => slide.AllShapes().Any(static s => s is PictureShape { Media: not null });

    // ───────────── slides ─────────────

    /// <summary>Another slide is shown: what belongs to the one before stops; music that goes on over several slides stays.</summary>
    /// <param name="ahead">Its films are written before anybody asks for them.</param>
    public void Enter(Slide slide, bool ahead = true)
    {
        if (ReferenceEquals(_slide, slide)) return;
        var before = _slide;
        _slide = slide;
        if (before is not null)
            foreach (var p in _playing.ToList())
                if (p.IsVideo || --p.Slides <= 0) Stop(p);
        if (ahead) Prepare(slide);
    }

    /// <summary>Writes the files of a slide ahead, so that they start at once.</summary>
    public void Prepare(Slide slide)
    {
        foreach (var s in slide.AllShapes().OfType<PictureShape>())
            if (s.Media is { } m && MediaSource.Of(_package, slide.Part, m, _beside) is { } source) _files.Get(source);
    }

    /// <summary>What an effect asks for.</summary>
    public void Do(ShowCue cue)
    {
        if (cue.Command == "sound")
        {
            if (cue.SoundRelId is { } id && _slide is { } slide) PlaySound(slide, id, false);
            return;
        }
        var (name, value) = Uncover(cue.Command);
        switch (name)
        {
            case "playFrom": Play(cue.Shape, value); break;
            case "play": Play(cue.Shape, null); break;
            case "togglePause": Toggle(cue.Shape); break;
            case "pause": if (Of(cue.Shape) is { Runs: true } p) Hold(p, true); break;
            case "resume": if (Of(cue.Shape) is { Runs: false } q) Hold(q, false); break;
            case "stop":
                if (Of(cue.Shape) is { } s) Stop(s);
                break;
        }

        static (string, double?) Uncover(string c) => c.IndexOf('(') is > 0 and var open
            ? (c[..open], double.TryParse(c.AsSpan(open + 1, Math.Max(0, c.Length - open - 2)), NumberStyles.Float, CultureInfo.InvariantCulture, out var v) ? v * 1000 : null) : (c, null);
    }

    /// <summary>A click on a film or sound: plays, stops for a moment, goes on.</summary>
    public void Toggle(int shape)
    {
        if (Of(shape) is { } p) Hold(p, p.Runs);
        else Play(shape, null);
    }

    public bool IsPlaying(int shape) => Of(shape) is { Runs: true };

    /// <summary>The film or sound a key means: the one that plays, else the first of the slide.</summary>
    public int? Nearest => (_playing.LastOrDefault(static p => p.Shape > 0)?.Shape ?? _slide?.AllShapes().FirstOrDefault(static s => s is PictureShape { Media: not null })?.Id) is { } id ? id : null;

    private Playing? Of(int shape) => _playing.Find(p => p.Shape == shape && p.Slide == _slide?.Part);

    // ───────────── playing ─────────────

    /// <summary>Goes on here, on the thread of the show, when a file is there; unless the slide or the show is over by then.</summary>
    private void WhenWritten(Playing p, Task<string?> file, Action<string?> then) => file.ContinueWith(t => _dispatcher.BeginInvoke(DispatcherPriority.Normal, () =>
    {
        if (!_gone && _playing.Contains(p)) then(t.IsCompletedSuccessfully ? t.Result : null);
    }), TaskScheduler.Default);

    private void Play(int shape, double? from)
    {
        if (_gone || _slide is not { } slide || slide.Find(shape) is not PictureShape { Media: { } media } picture) return;
        var node = slide.Timing.Media.FirstOrDefault(m => m.Shape == shape);
        if (SkipsNarration && node is { IsNarration: true }) return;
        if (Of(shape) is { } old) Stop(old);
        var player = new MediaPlayer();
        var p = new Playing(slide.Part, shape, media.IsVideo, player)
        {
            Loops = node?.Loops == true, FullScreen = node?.FullScreen == true && media.IsVideo, Slides = node?.Slides ?? 1, From = Math.Max(from ?? 0, 0) + media.TrimStart, Volume = node is { Muted: true } ? 0 : node?.Volume ?? 0.8, Runs = true,
        };
        _playing.Add(p);
        // a picture that is only there while it plays comes now, not when the file is open
        Changed?.Invoke();
        player.MediaFailed += (_, _) => Fail();
        player.MediaOpened += (_, _) =>
        {
            p.IsOpen = true;
            if (media.TrimEnd > 0 && player.NaturalDuration.HasTimeSpan) p.Until = player.NaturalDuration.TimeSpan.TotalMilliseconds - media.TrimEnd;
            Watch(p);
            Changed?.Invoke();
        };
        WhenWritten(p, MediaSource.Of(_package, slide.Part, media, _beside) is { } source ? _files.Get(source) : Task.FromResult<string?>(null), path =>
        {
            if (path is null || !Begin(p, path)) Fail();
        });

        void Fail()
        {
            Stop(p);
            Failed?.Invoke(picture.Name);
        }
    }

    /// <summary>The sound of an effect or of the change to a slide.</summary>
    public void PlaySound(Slide slide, string relation, bool loops)
    {
        if (_gone || _package.RelById(slide.Part, relation) is not { External: false } r || !_package.Exists(r.Target)) return;
        var player = new MediaPlayer();
        var p = new Playing(slide.Part, 0, false, player) { Loops = loops, Slides = loops ? int.MaxValue : 2, Runs = true };
        _playing.Add(p);
        player.MediaFailed += (_, _) => Stop(p);
        WhenWritten(p, _files.Get(new MediaSource(r.Target, null)), path =>
        {
            if (path is null || !Begin(p, path)) Stop(p);
        });
    }

    /// <summary>Ends the sounds of effects and transitions ("stop previous sound").</summary>
    public void StopSounds()
    {
        foreach (var p in _playing.Where(static p => p.Shape == 0).ToList()) Stop(p);
    }

    /// <returns>False = the player of Windows is not there or does not take the file.</returns>
    private bool Begin(Playing p, string path)
    {
        try
        {
            Open(p, path);
            return true;
        }
        catch (Exception e) when (e is InvalidOperationException or UriFormatException or ArgumentException or NotSupportedException or System.IO.IOException or System.Runtime.InteropServices.COMException)
        {
            return false;
        }
    }

    private void Open(Playing p, string path)
    {
        p.Player.MediaEnded += (_, _) => Ended(p);
        p.Player.IsMuted = _silent || IsMuted;
        p.Player.Volume = p.Volume * Volume;
        p.Player.Open(new Uri(path));
        if (p.From > 0) p.Player.Position = TimeSpan.FromMilliseconds(p.From);
        if (p.Runs) p.Player.Play();
    }

    private void Ended(Playing p)
    {
        if (p.Loops)
        {
            p.Player.Position = TimeSpan.FromMilliseconds(p.From);
            p.Player.Play();
            Watch(p);
            return;
        }
        // a film stays at its last picture until the slide goes
        if (p.IsVideo && !p.FullScreen)
        {
            p.Runs = false;
            p.Player.Pause();
        }
        else Stop(p);
        Changed?.Invoke();
    }

    /// <summary>Stops a trimmed one where it is to end.</summary>
    private void Watch(Playing p)
    {
        p.End?.Stop();
        if (double.IsInfinity(p.Until) || !p.Runs) return;
        p.End ??= Timer();
        p.End.Interval = TimeSpan.FromMilliseconds(Math.Max(1, p.Until - p.Player.Position.TotalMilliseconds));
        p.End.Start();

        DispatcherTimer Timer()
        {
            var t = new DispatcherTimer(DispatcherPriority.Send);
            t.Tick += (_, _) =>
            {
                t.Stop();
                Ended(p);
            };
            return t;
        }
    }

    private void Hold(Playing p, bool stop)
    {
        p.Runs = !stop;
        if (stop) p.Player.Pause();
        else
        {
            // at its end it begins again
            if (p.Player.NaturalDuration.HasTimeSpan && p.Player.Position.TotalMilliseconds >= Math.Min(p.Until, p.Player.NaturalDuration.TimeSpan.TotalMilliseconds) - 30) p.Player.Position = TimeSpan.FromMilliseconds(p.From);
            p.Player.Play();
        }
        Watch(p);
        Changed?.Invoke();
    }

    /// <summary>The whole show stands still, or goes on.</summary>
    public void HoldAll(bool stop)
    {
        foreach (var p in _playing.ToList())
            if (stop && p.Runs)
            {
                Hold(p, true);
                p.Held = true;
            }
            else if (!stop && p.Held)
            {
                p.Held = false;
                Hold(p, false);
            }
    }

    public void SetVolume(double volume)
    {
        Volume = Math.Clamp(volume, 0, 1);
        IsMuted = false;
        Tell();
    }

    public void Mute()
    {
        IsMuted = !IsMuted;
        Tell();
    }

    private void Tell()
    {
        foreach (var p in _playing) (p.Player.Volume, p.Player.IsMuted) = (p.Volume * Volume, _silent || IsMuted);
    }

    /// <summary>Everything that is heard or seen from a slide stops (Alt+Q).</summary>
    public void StopAll()
    {
        foreach (var p in _playing.ToList()) Stop(p);
    }

    private void Stop(Playing p)
    {
        if (!_playing.Remove(p)) return;
        p.Runs = false;
        p.End?.Stop();
        p.Player.Stop();
        p.Player.Close();
        Changed?.Invoke();
    }

    public void Dispose()
    {
        if (_gone) return;
        StopAll();
        _gone = true;
        _files.Dispose();
    }
}
