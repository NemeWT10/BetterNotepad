using BetterNotepad.Office.Package;
using BetterNotepad.Slides.Wpf.Show.Media;

namespace BetterNotepad.Slides.Wpf.Show;

/// <summary>What the speaker arranged in the presenter view; the app keeps it with its settings.</summary>
public sealed class PresenterMemory
{
    /// <summary>Size of the notes in units of 1/96 inch.</summary>
    public double NotesSize { get; set; } = 20;

    /// <summary>The part of the width the current slide has.</summary>
    public double SlideShare { get; set; } = 0.62;

    /// <summary>The part of the height the next slide has, the rest are the notes.</summary>
    public double NextShare { get; set; } = 0.4;

    /// <summary>Something was changed by the speaker.</summary>
    public event Action? Changed;

    internal void Tell() => Changed?.Invoke();
}

/// <summary>What a show needs from the app besides its windows (<see cref="IShowHost"/>).</summary>
public sealed record ShowOptions
{
    /// <summary>The file of the presentation: films, sounds and links are read from it.</summary>
    public required OfficePackage Package { get; init; }

    public ShowLabels Labels { get; init; } = new();

    /// <summary>The app's own folder for films and sounds while they play; it is made when it is needed. Null = nothing is played.</summary>
    public string? MediaFolder { get; init; }

    /// <summary>Where the presentation is saved, for films and links beside it; null = nowhere yet.</summary>
    public string? Folder { get; init; }

    /// <summary>Opens an address or a file a link on a slide leads to; the app decides what it lets through.</summary>
    public Action<string> OpenLink { get; init; } = static _ => { };

    public PresenterMemory Presenter { get; init; } = new();

    /// <summary>Films and sounds are played without being heard (tests).</summary>
    public bool Silent { get; init; }

    /// <summary>Another clock than the real one, in milliseconds (tests).</summary>
    internal Func<double>? Clock { get; init; }
}

/// <summary>What the speaker is told about films and sounds before the show starts.</summary>
public static class ShowChecks
{
    /// <summary>One sentence for each problem, in the language of the labels.</summary>
    public static IReadOnlyList<string> Describe(IEnumerable<MediaProblem> problems, ShowLabels labels) =>
        [.. problems.Select(p => labels.Format("check." + p.Trouble.ToString().ToLowerInvariant(), p.Slide + 1, p.Name.Length > 0 ? p.Name : p.Target, p.Detail ?? ""))];
}
