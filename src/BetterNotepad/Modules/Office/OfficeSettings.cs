using BetterNotepad.Core.Localization;
using BetterNotepad.Core.Settings;

namespace BetterNotepad.Modules.Office;

/// <summary>Settings page "Word, Excel, PowerPoint": what the three have in common, Word and Excel. Presentations have more of their own in <see cref="Slides.SlidesSettings"/>.</summary>
public sealed class OfficeSettings : SettingsSection, ISettingsSection
{
    public static string Key => "office";

    private string _defaultFont = "Calibri";
    private double _defaultFontSize = 11;
    private bool _whitePage = true;
    private string _functionLanguage = "auto";
    private bool _showComments = true;
    private bool _ribbonCollapsed;
    private bool _wordRuler = true;
    private bool _wordMarks;
    private bool _wordNavigation;
    private bool _wordSpelling = true;
    private bool _smartQuotes = true;
    private bool _smartDashes = true;
    private bool _smartLists = true;
    private bool _smartLinks = true;
    private bool _capitalizeSentences;
    private bool _shrinkPictures;
    private bool _inputLikeExcel;
    private bool _pivotPane = true;
    private int _pivotPaneLayout;
    private double _pivotPaneWidth = 288, _pivotFieldsPart = 0.46;
    private bool _pivotFormulas = true;
    private string _author = "";
    private bool _authorKnown;
    private List<uint> _recentColors = [];
    private List<string> _recentFonts = [];
    private List<string> _recentSymbols = [];

    /// <summary>Font of new documents and sheets.</summary>
    public string DefaultFont { get => _defaultFont; set => Set(ref _defaultFont, string.IsNullOrWhiteSpace(value) ? "Calibri" : value.Trim()); }

    /// <summary>In points.</summary>
    public double DefaultFontSize { get => _defaultFontSize; set => Set(ref _defaultFontSize, Math.Clamp(Math.Round(value * 2) / 2, 6, 72)); }

    /// <summary>Paper stays white in dark themes.</summary>
    public bool WhitePage { get => _whitePage; set => Set(ref _whitePage, value); }

    /// <summary>Names of Excel functions: "auto" (interface language), "pl", "en". Typing accepts both anyway.</summary>
    public string FunctionLanguage { get => _functionLanguage; set => Set(ref _functionLanguage, value is "pl" or "en" ? value : "auto"); }

    public bool ShowComments { get => _showComments; set => Set(ref _showComments, value); }

    // switches of the Word ribbon
    public bool WordRuler { get => _wordRuler; set => Set(ref _wordRuler, value); }

    /// <summary>¶ and dots for spaces.</summary>
    public bool WordMarks { get => _wordMarks; set => Set(ref _wordMarks, value); }

    public bool WordNavigation { get => _wordNavigation; set => Set(ref _wordNavigation, value); }

    public bool WordSpelling { get => _wordSpelling; set => Set(ref _wordSpelling, value); }

    // what Word and PowerPoint tabs change while typing; "don't do that again" after an undo switches one off
    public bool SmartQuotes { get => _smartQuotes; set => Set(ref _smartQuotes, value); }

    public bool SmartDashes { get => _smartDashes; set => Set(ref _smartDashes, value); }

    public bool SmartLists { get => _smartLists; set => Set(ref _smartLists, value); }

    public bool SmartLinks { get => _smartLinks; set => Set(ref _smartLinks, value); }

    public bool CapitalizeSentences { get => _capitalizeSentences; set => Set(ref _capitalizeSentences, value); }

    /// <summary>Photos much sharper than they can be printed are stored smaller.</summary>
    public bool ShrinkPictures { get => _shrinkPictures; set => Set(ref _shrinkPictures, value); }

    /// <summary>Typed data is changed the way Excel does it (leading zeros go, "3-4" becomes a date); off = only when nothing of it is lost.</summary>
    public bool InputLikeExcel { get => _inputLikeExcel; set => Set(ref _inputLikeExcel, value); }

    // the pane with the fields of a pivot table: shown, how it is divided, how wide
    public bool PivotPane { get => _pivotPane; set => Set(ref _pivotPane, value); }

    public int PivotPaneLayout { get => _pivotPaneLayout; set => Set(ref _pivotPaneLayout, Math.Clamp(value, 0, 4)); }

    public double PivotPaneWidth { get => _pivotPaneWidth; set => Set(ref _pivotPaneWidth, Math.Clamp(value, 220, 560)); }

    public double PivotFieldsPart { get => _pivotFieldsPart; set => Set(ref _pivotFieldsPart, Math.Clamp(value, 0.2, 0.8)); }

    /// <summary>A value of a pivot table clicked while a formula is typed becomes GETPIVOTDATA(…); off = its address.</summary>
    public bool PivotFormulas { get => _pivotFormulas; set => Set(ref _pivotFormulas, value); }

    /// <summary>The name on new comments and new documents, "" = none. It goes into files other people get: only what the user typed or picked.</summary>
    public string Author { get => _author; set => Set(ref _author, value?.Trim() ?? ""); }

    /// <summary>The user has said how to sign, be it with nothing: do not ask again.</summary>
    public bool AuthorKnown { get => _authorKnown; set => Set(ref _authorKnown, value); }

    /// <summary>Only the names of the ribbon's tabs are shown.</summary>
    public bool RibbonCollapsed { get => _ribbonCollapsed; set => Set(ref _ribbonCollapsed, value); }

    /// <summary>Colors picked last outside of the palette (0xAARRGGBB), newest first.</summary>
    public List<uint> RecentColors { get => _recentColors; set => Set(ref _recentColors, value ?? []); }

    public List<string> RecentFonts { get => _recentFonts; set => Set(ref _recentFonts, value ?? []); }

    public List<string> RecentSymbols { get => _recentSymbols; set => Set(ref _recentSymbols, value ?? []); }

    /// <summary>What a view needs of them.</summary>
    internal OfficeViewOptions ViewOptions(bool readOnly, bool compact) => new()
    {
        ReadOnly = readOnly || compact, Compact = compact, WhitePage = WhitePage, ShowComments = ShowComments && !compact, PolishUi = Loc.I.IsPolish,
        PolishFunctions = FunctionLanguage == "auto" ? Loc.I.IsPolish : FunctionLanguage == "pl",
    };

    internal OfficeNewOptions NewOptions() => new(DefaultFont, DefaultFontSize, Loc.I.IsPolish, Author);
}
