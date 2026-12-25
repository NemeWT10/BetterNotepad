namespace BetterNotepad.Office.Wpf;

/// <summary>
/// A piece with pictures. They are decoded in the background when the piece is first drawn, so a page never waits for them:
/// <see cref="IPiece.Draw"/> leaves their place empty and <see cref="Ready"/> tells when drawing again shows them.
/// </summary>
public interface ILoadingPiece : IPiece
{
    /// <summary>True while drawing would leave a picture out.</summary>
    bool IsLoading { get; }

    /// <summary>
    /// A picture arrived (or a sharper version of one): draw the piece again. Raised on the thread the factory was made on when
    /// that has a synchronization context (the UI thread), else on a worker thread.
    /// </summary>
    event Action? Ready;
}

/// <summary>A shape that grows with its text (a:spAutoFit).</summary>
public interface IGrowingPiece : IPiece
{
    /// <summary>The height in points the shape needs for its text; null when its size is fixed.</summary>
    double? FitHeight { get; }

    /// <summary>The same for its width: vertical text, and text that does not wrap.</summary>
    double? FitWidth => null;
}
