namespace BetterNotepad.Office.Formats;

/// <summary>
/// Turns files of one or more formats into the package a tab works on, and back. Runs in the short-lived converter process, one call per
/// process: it may take all the memory it needs, may keep static state, and need not defend itself against endless loops or deep
/// recursion of hostile files (the process has limits). It never touches the disk, the network or a window, and never starts
/// anything embedded in a file.
/// </summary>
public interface IForeignConverter
{
    /// <summary>
    /// The file as a docx / xlsx / pptx (always the plain type, also for templates: the caller knows what to do with those). What the package
    /// cannot hold is named in <see cref="ForeignResult.Losses"/>: the user is told before the file is written over for the first time.
    /// Any exception other than <see cref="ForeignException"/> means a damaged file.
    /// </summary>
    ForeignResult Read(ForeignFormat format, byte[] file, ForeignOptions options);

    /// <summary>
    /// The package written in the format, encrypted when there is a password. <see cref="ForeignResult.Losses"/> names what the document
    /// has and the new file has not. It is the only question asked about losses: the caller writes to memory, asks the user, then saves.
    /// Only formats with <see cref="ForeignFormats.CanWrite"/>.
    /// </summary>
    ForeignResult Write(ForeignFormat format, byte[] package, ForeignOptions options);
}

/// <summary>What a conversion needs to know besides the file. Room for more: always by name.</summary>
public sealed record ForeignOptions
{
    /// <summary>Reading: null = none was given (a file that needs one: <see cref="ForeignProblem.Encrypted"/>). Writing: null = not protected.</summary>
    public string? Password { get; init; }

    /// <summary>Language of the interface: names a format wants written out ("Slajd 1") and that nobody chose.</summary>
    public bool Polish { get; init; }
}

/// <summary>What came out of a conversion.</summary>
public sealed record ForeignResult(byte[] Bytes, IReadOnlyList<ForeignLoss> Losses)
{
    public ForeignResult(byte[] bytes) : this(bytes, []) { }
}

/// <summary>One thing a file has and its converted form has not.</summary>
/// <param name="Count">How many of them there are; 1 when nobody counted.</param>
public readonly record struct ForeignLoss(LossKind Kind, int Count = 1);

/// <summary>
/// Things a conversion may have to leave out, in words a user knows. The app has a text for every one ("office.loss.*", Polish and English):
/// a new member needs both. The numbers are kept in working copies: add at the end, never reorder.
/// Only what the user would miss is worth a member; a hair's breadth of difference in looks is not.
/// </summary>
public enum LossKind : byte
{
    // any document
    Macros = 0,
    EmbeddedObjects = 1,
    SmartArt = 2,
    /// <summary>A chart becomes a picture or goes.</summary>
    Charts = 3,
    /// <summary>Kinds of charts the format does not know (waterfall, treemap…).</summary>
    NewCharts = 4,
    Shapes = 5,
    ShapeEffects = 6,
    TextEffects = 7,
    Pictures = 8,
    /// <summary>Cropping, recoloring and other corrections of pictures.</summary>
    PictureEffects = 9,
    VideoAndSound = 10,
    Comments = 11,
    /// <summary>Answers under a comment and "resolved".</summary>
    CommentReplies = 12,
    TrackedChanges = 13,
    Signatures = 14,
    Protection = 15,
    /// <summary>A password the format has no place for.</summary>
    Password = 16,
    Equations = 17,
    FormControls = 18,
    ThemeColors = 19,
    CustomProperties = 20,
    Fonts = 21,
    /// <summary>Charts, SmartArt and the like that become pictures: they look the same and cannot be edited.</summary>
    DrawnAsPictures = 22,
    /// <summary>What is protected stays protected, but anybody can take the protection off.</summary>
    ProtectionPassword = 23,

    // Word
    Bibliography = 40,
    MailMerge = 41,
    Watermark = 42,
    PageBorders = 43,
    Fields = 44,
    IndexAndContents = 45,
    Notes = 46,
    TextBoxes = 47,
    LineNumbers = 48,
    CellSpacing = 49,

    // Excel
    PivotTables = 70,
    Slicers = 71,
    Sparklines = 72,
    ConditionalFormats = 73,
    /// <summary>Formulas with functions the format or its programs do not know: their values stay.</summary>
    Formulas = 74,
    TableStyles = 75,
    Validation = 76,
    Filters = 77,
    Connections = 78,
    Scenarios = 79,
    /// <summary>More rows or columns than the format has.</summary>
    CellsOutside = 80,
    CellStyles = 81,
    PrintSettings = 82,

    // PowerPoint
    Animations = 100,
    Transitions = 101,
    Layouts = 102,
    Sections = 103,
    HandoutMaster = 104,
    CustomShows = 105,
    SpeakerNotes = 106,
}

/// <summary>Why a file was not converted.</summary>
public enum ForeignProblem : byte
{
    /// <summary>Not a file of this format, a version that is not read, or protected in a way that is not opened.</summary>
    Unsupported,
    /// <summary>The file needs a password and none was given.</summary>
    Encrypted,
    Damaged,
    WrongPassword,
    /// <summary>The converter itself could not run (not the file's fault).</summary>
    Failed,
    /// <summary>The conversion needs more memory than it may have (not the file's fault).</summary>
    TooLarge,
}

/// <summary>A file that cannot be converted; <see cref="Problem"/> says which text to show.</summary>
public class ForeignException(ForeignProblem problem, string message, Exception? inner = null) : Exception(message, inner)
{
    public ForeignProblem Problem { get; } = problem;
}
