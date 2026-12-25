using System.Windows;
using System.Windows.Input;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Timing;

namespace BetterNotepad.Slides.Wpf.View;

/// <summary>Which arrangement of the window is shown.</summary>
public enum SlidesViewMode { Normal, Sorter, Notes, Master }

/// <summary>The panel at the right side.</summary>
public enum SidePane { None, Format, Selection, Animation, Comments, Fonts, Size }

/// <summary>How a presentation is shown and how typing behaves; the app keeps these per user or per tab.</summary>
public sealed record SlidesViewOptions
{
    /// <summary>Everything can be read, selected and copied, nothing changed.</summary>
    public bool ReadOnly { get; init; }
    /// <summary>A small pinned window: only the slide.</summary>
    public bool Compact { get; init; }

    public bool Panel { get; init; } = true;
    public double PanelWidth { get; init; } = 212;
    public bool Notes { get; init; } = true;
    public double NotesHeight { get; init; } = 92;
    public double SideWidth { get; init; } = 292;

    public bool Ruler { get; init; }
    public bool Gridlines { get; init; }
    public bool Guides { get; init; }
    /// <summary>Lines that light up while something is dragged.</summary>
    public bool SmartGuides { get; init; } = true;
    public bool SnapToGrid { get; init; }
    /// <summary>Points; the usual one is 2 mm.</summary>
    public double GridSpacing { get; init; } = 72 / 25.4 * 2;
    public bool Comments { get; init; } = true;

    public bool Spelling { get; init; } = true;
    /// <summary>A quiet mark at text the last rows of a room cannot read.</summary>
    public bool SmallTextMark { get; init; } = true;
    /// <summary>Text smaller than this (points on a slide 7.5 inches high) is marked.</summary>
    public double SmallTextSize { get; init; } = 14;

    /// <summary>A newly chosen transition or effect is played at once.</summary>
    public bool AutoPreview { get; init; } = true;
    /// <summary>The small bar over text selected with the mouse.</summary>
    public bool MiniBar { get; init; } = true;

    // smart typing
    /// <summary>"- " and "1. " at the start of a paragraph begin a list.</summary>
    public bool SmartLists { get; init; } = true;
    public bool SmartQuotes { get; init; } = true;
    public bool SmartDashes { get; init; } = true;
    public bool SmartLinks { get; init; } = true;
    public bool CapitalizeSentences { get; init; }

    /// <summary>Photos much larger than they are shown are stored smaller when they are put in.</summary>
    public bool ShrinkPictures { get; init; }
}

/// <summary>A file the user chose or dropped.</summary>
public sealed record PickedFile(string Name, byte[] Bytes);

/// <summary>What the view needs from the app around it. Everything has a harmless default, so the view also runs alone (samples, tests).</summary>
public sealed class SlidesViewServices
{
    public SlidesViewLabels Labels { get; init; } = new();

    /// <summary>Draws slides; one per open presentation.</summary>
    public required ISlideRenderer Renderer { get; init; }

    /// <summary>Lays out text the renderer does not: notes in their pane, a text that is just begun.</summary>
    public required ITextLayouter Layouter { get; init; }

    /// <summary>Plays previews; null = the buttons for them are off.</summary>
    public ISlidePlayer? Player { get; init; }

    /// <summary>Texts of the ribbon ("ribbon.slides.bold") for the menus of the view; null = the built-in ones in the language of <see cref="Labels"/>.</summary>
    public Func<string, string?>? RibbonText { get; init; }

    /// <summary>Colors and fonts used last, shared with the ribbon.</summary>
    public RibbonMemory? Memory { get; init; }

    public IDocumentSpelling? Spelling { get; init; }

    public Func<IDataObject?> GetClipboard { get; init; } = static () => null;
    public Action<IDataObject> SetClipboard { get; init; } = static _ => { };

    /// <summary>Opens a web or mail address the user clicked on (with Ctrl).</summary>
    public Action<string> OpenLink { get; init; } = static _ => { };

    /// <summary>A short message at the bottom of the window; true = a warning.</summary>
    public Action<string, bool> Notify { get; init; } = static (_, _) => { };

    /// <summary>A message with one button ("Undo"): text, button, what it does. Null = only the text is shown.</summary>
    public Action<string, string, Action>? Offer { get; init; }

    /// <summary>Lets the user choose picture files; empty = cancelled.</summary>
    public Func<IReadOnlyList<PickedFile>> PickPictures { get; init; } = static () => [];

    /// <summary>Lets the user choose one film (true) or sound (false).</summary>
    public Func<bool, PickedFile?> PickMedia { get; init; } = static _ => null;

    /// <summary>Lets the user choose a theme or presentation to take the look from.</summary>
    public Func<PickedFile?> PickTheme { get; init; } = static () => null;

    /// <summary>Saves a picture of a slide or shape where the user wants it: suggested name with extension, bytes.</summary>
    public Action<string, byte[]> SavePicture { get; init; } = static (_, _) => { };

    /// <summary>Opens the app's picture editor with a picture; the edited one as PNG or JPEG, null = nothing changed.</summary>
    public Func<byte[], Task<byte[]?>>? EditPicture { get; init; }

    /// <summary>Draws an SVG as a PNG for programs that cannot show it, with its size in points; null = SVG files cannot be put in.</summary>
    public Func<byte[], Task<(byte[] Png, double Width, double Height)?>>? DrawSvg { get; init; }

    /// <summary>The app's own folder films and sounds lie in while they play on the canvas; null = they do not play there.</summary>
    public string? MediaFolder { get; init; }

    /// <summary>Where the presentation is saved: films it only refers to are looked for there.</summary>
    public Func<string?> Folder { get; init; } = static () => null;

    /// <summary>Nothing is heard (tests).</summary>
    internal bool SilentMedia { get; init; }

    /// <summary>Starts the show: true = with the first slide, false = with the one in front.</summary>
    public Action<bool>? StartShow { get; init; }

    /// <summary>Who writes comments, asked each time; "" = they stay unsigned.</summary>
    public Func<string> Author { get; init; } = static () => "";

    /// <summary>Called before a comment is begun or answered: the app may ask first how to sign it. False = the user gave up.</summary>
    public Func<Task<bool>> Sign { get; init; } = static () => Task.FromResult(true);

    public string Initials => string.Concat(Author().Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(static w => char.ToUpperInvariant(w[0])));

    /// <summary>The size of the saved file in bytes; null = never saved.</summary>
    public Func<long?> FileSize { get; init; } = static () => null;

    /// <summary>The shortcut of an app command may have been changed: true = the view leaves this key to the app.</summary>
    public Func<Key, ModifierKeys, bool>? AppKey { get; init; }

    /// <summary>What date fields show now.</summary>
    public Func<DateTime> Now { get; init; } = static () => DateTime.Now;
}

/// <summary>What the status bar shows.</summary>
/// <param name="Slide">1-based, 0 = there is none.</param>
/// <param name="Selected">Slides selected in the panel.</param>
/// <param name="SmallTexts">Texts of this slide that are too small for the back rows; 0 also when the mark is switched off.</param>
public sealed record SlidesViewStatus(int Slide, int Slides, int Selected, string? Language, double Zoom, SlidesViewMode Mode, string? LayoutName, int SmallTexts = 0);

/// <summary>Which extra ribbon tabs belong to what is selected.</summary>
[Flags]
public enum SlidesContexts { None = 0, Shape = 1, Picture = 2, Table = 4, Chart = 8, Equation = 16, Media = 32, SmartArt = 64, Master = 128 }
