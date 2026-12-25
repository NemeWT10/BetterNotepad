using System.Windows;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Wpf.View;

/// <summary>What is to be tried out on the canvas.</summary>
public sealed record SlidePreview(Presentation Presentation, Slide Slide)
{
    /// <summary>The change from the slide before to this one is played first.</summary>
    public bool Transition { get; init; }

    /// <summary>The animations are played, clicks included, one after the other.</summary>
    public bool Animations { get; init; }

    /// <summary>The effect to begin with, by its place in the list of effects.</summary>
    public int FirstEffect { get; init; }

    /// <summary>Only so many effects; null = to the end.</summary>
    public int? Count { get; init; }
}

/// <summary>
/// Plays transitions and animations inside the editing view. The show supplies it, so that a preview looks exactly like the show
/// itself; the view only gives it a place and takes it away again.
/// </summary>
public interface ISlidePlayer
{
    /// <summary>
    /// An element that shows the slide as large as it is arranged and begins to play when it is loaded. Taking it out of the tree stops
    /// it. <paramref name="done"/> is called once on the UI thread when everything was played.
    /// </summary>
    FrameworkElement Create(SlidePreview preview, Action done);
}
