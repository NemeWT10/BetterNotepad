using BetterNotepad.Core.Settings;

namespace BetterNotepad.Modules.Slides;

/// <summary>What the user set for presentations (on the page "Word, Excel, PowerPoint") and switched in their ribbon.</summary>
public sealed class SlidesSettings : SettingsSection, ISettingsSection
{
    public static string Key => "slides";

    private bool _wideSlides = true;
    private bool _markSmallText = true;
    private double _smallText = 14;
    private bool _presenterView = true;
    private string _audienceScreen = "";
    private string _audienceScreenName = "";
    private int _pictureWidth = 1920;
    private bool _notes = true;
    private bool _ruler;
    private bool _guides;
    private bool _grid;
    private bool _smartGuides = true;
    private bool _spelling = true;
    private bool _snapToGrid;
    private double _gridSpacing = 72 / 25.4 * 2;
    private bool _autoPreview = true;
    private bool _panel = true;
    private double _panelWidth = 212;
    private double _notesHeight = 92;
    private double _sideWidth = 292;
    private double _presenterNotesSize = 20;
    private double _presenterSlideShare = 0.62;
    private double _presenterNextShare = 0.4;

    /// <summary>New presentations are 16:9; false = 4:3.</summary>
    public bool WideSlides { get => _wideSlides; set => Set(ref _wideSlides, value); }

    /// <summary>A quiet mark at text nobody can read from the last rows. Only on the canvas: neither in the file nor on paper nor in the show.</summary>
    public bool MarkSmallText { get => _markSmallText; set => Set(ref _markSmallText, value); }

    /// <summary>Points on a slide 7.5 inches high; smaller text is marked.</summary>
    public double SmallText { get => _smallText; set => Set(ref _smallText, Math.Clamp(Math.Round(value), 8, 28)); }

    /// <summary>With two monitors the speaker gets a window with notes on the other one.</summary>
    public bool PresenterView { get => _presenterView; set => Set(ref _presenterView, value); }

    /// <summary>The monitor the audience sees (<see cref="BetterNotepad.Slides.Wpf.ShowScreen.Id"/>), "" = not asked yet.</summary>
    public string AudienceScreen { get => _audienceScreen; set => Set(ref _audienceScreen, value ?? ""); }

    /// <summary>Its name for the settings page: it may not be plugged in just now.</summary>
    public string AudienceScreenName { get => _audienceScreenName; set => Set(ref _audienceScreenName, value ?? ""); }

    /// <summary>Pixels across a slide saved as a picture.</summary>
    public int PictureWidth { get => _pictureWidth; set => Set(ref _pictureWidth, Math.Clamp(value, 320, 7680)); }

    // switches of the ribbon, the same in every presentation
    public bool Notes { get => _notes; set => Set(ref _notes, value); }

    public bool Ruler { get => _ruler; set => Set(ref _ruler, value); }

    public bool Guides { get => _guides; set => Set(ref _guides, value); }

    public bool Grid { get => _grid; set => Set(ref _grid, value); }

    /// <summary>Lines that show when a moved object is in line with others.</summary>
    public bool SmartGuides { get => _smartGuides; set => Set(ref _smartGuides, value); }

    public bool Spelling { get => _spelling; set => Set(ref _spelling, value); }

    public bool SnapToGrid { get => _snapToGrid; set => Set(ref _snapToGrid, value); }

    /// <summary>Points.</summary>
    public double GridSpacing { get => _gridSpacing; set => Set(ref _gridSpacing, Math.Clamp(value, 1, 144)); }

    /// <summary>A transition or animation plays once when it is chosen.</summary>
    public bool AutoPreview { get => _autoPreview; set => Set(ref _autoPreview, value); }

    // the panels around the slide
    public bool Panel { get => _panel; set => Set(ref _panel, value); }

    public double PanelWidth { get => _panelWidth; set => Set(ref _panelWidth, Math.Clamp(value, 60, 800)); }

    public double NotesHeight { get => _notesHeight; set => Set(ref _notesHeight, Math.Clamp(value, 30, 800)); }

    public double SideWidth { get => _sideWidth; set => Set(ref _sideWidth, Math.Clamp(value, 200, 800)); }

    // how the speaker arranged the presenter view
    public double PresenterNotesSize { get => _presenterNotesSize; set => Set(ref _presenterNotesSize, Math.Clamp(value, 8, 96)); }

    public double PresenterSlideShare { get => _presenterSlideShare; set => Set(ref _presenterSlideShare, Math.Clamp(value, 0.1, 0.9)); }

    public double PresenterNextShare { get => _presenterNextShare; set => Set(ref _presenterNextShare, Math.Clamp(value, 0.1, 0.9)); }
}
