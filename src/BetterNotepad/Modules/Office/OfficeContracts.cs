using System.IO;
using System.Windows;
using BetterNotepad.Documents;

namespace BetterNotepad.Modules.Office;

// The seam between the app's Word / Excel / PowerPoint tabs and the engines behind them. The app side (OfficeDocument, OfficeDocumentView)
// knows files, tabs, saving, backups, passwords, commands and texts; an engine knows one kind of document. Nothing here names
// a type of the Office assemblies, so reading this file's types never loads them.

/// <summary>
/// Opens one kind of document (Word, Excel or PowerPoint). Made when the first tab of its kind needs it (<see cref="OfficeEngines"/>):
/// the constructor and static members must not do anything heavy.
/// </summary>
public interface IOfficeEngine
{
    /// <summary>
    /// A document of this kind starts loading: get what its first view needs (texts, compiled code) ready meanwhile, on another
    /// thread. Called from the reading thread, more than once.
    /// </summary>
    /// <param name="dpi">Scale of the window, 1.5 = 150 %.</param>
    void Prepare(double dpi) { }

    /// <summary>A new, empty .docx / .xlsx / .pptx as bytes. Background thread.</summary>
    byte[] CreateBlank(OfficeNewOptions options);

    /// <summary>
    /// Opens a document; background thread. Returns as soon as the first page / sheet can be shown; the rest may go on in the
    /// background (<see cref="IOfficeSession.FullyLoaded"/>). The source stays readable until the session is disposed.
    /// Throws <see cref="OfficeOpenException"/> (or InvalidDataException = damaged) when it cannot be shown.
    /// </summary>
    IOfficeSession Open(OfficeSource source, CancellationToken cancel);

    /// <summary>A view of an open document; UI thread. A split shows two of them over one session.</summary>
    IOfficeContent CreateContent(IOfficeSession session, OfficeViewOptions options, IOfficeHost host);

    /// <summary>The last tab of this kind was closed (or all of them released their content): drop caches held in static fields.</summary>
    void ReleaseShared() { }

    /// <summary>The app is quitting, everything unsaved is on disk: close what is open in windows of its own, leave no temporary files.</summary>
    void Quit() { }
}

/// <summary>
/// An open document: the content, its undo history and "changed since the last save". Used on the UI thread except where said.
/// Dispose lets go of the content itself, not only of files: WPF keeps the last focused element of a window, and with it a view
/// and its session, until something else has the keyboard.
/// </summary>
public interface IOfficeSession : IDisposable
{
    /// <summary>Done when the whole file has been read (saving and the working copy wait for it); faults when a later part is damaged.</summary>
    Task FullyLoaded => Task.CompletedTask;

    /// <summary>UI thread, once when <see cref="FullyLoaded"/> is done: what needs the whole document (first results of formulas saved without them). No change of the document.</summary>
    void CompleteLoading() { }

    /// <summary>The content differs from what was opened or last marked saved. Undoing back to that point gives false again.</summary>
    bool IsModified { get; }

    /// <summary>There is something to undo or redo. Such a session is kept while its tab is hidden; others are dropped and read again.</summary>
    bool HasHistory { get; }

    /// <summary>After every edit, undo and redo, and whenever <see cref="IsModified"/> changed. UI thread.</summary>
    event Action? Changed;

    /// <summary>The file's name with its extension, for what asks for it (a formula, a header). Set after opening and whenever it changes.</summary>
    string FileName { set { } }

    /// <summary>
    /// The content as it is now, to be written in the background while the user goes on editing. UI thread, fast: hold on to an
    /// immutable state and leave the writing to <see cref="IOfficeSnapshot.Write"/>. Several snapshots may exist at a time.
    /// </summary>
    IOfficeSnapshot Capture();

    /// <summary>Excel: the sheet in front as CSV with the texts its cells show. UI thread.</summary>
    string ToCsv(char separator) => throw new NotSupportedException();

    /// <summary>This snapshot is what the file now holds: <see cref="IsModified"/> compares with it from here on.</summary>
    void MarkSaved(IOfficeSnapshot snapshot);

    /// <summary>All tabs showing it are hidden, or the window is in the tray: drop decoded pictures, layouts and whatever comes back by itself.</summary>
    void ReleaseCaches() { }
}

/// <summary>The content at one moment. Its methods run on a background thread, one at a time.</summary>
public interface IOfficeSnapshot
{
    /// <summary>
    /// Writes the document as Office Open XML, in the format it was opened in (the app changes docx ↔ dotx / docm and encrypts).
    /// Parts nobody changed go out byte for byte.
    /// </summary>
    void Write(Stream to);

    /// <summary>PowerPoint: how many slides there are to export as pictures; 0 for kinds without.</summary>
    int Pages => 0;

    /// <summary>Writes the content in a format that is only written (<see cref="OfficeFileTypes.IsExport"/>): the document as PDF, one slide as PNG.</summary>
    void Export(OfficeExport what, Stream to) => throw new NotSupportedException();
}

/// <summary>What <see cref="IOfficeSnapshot.Export"/> writes.</summary>
/// <param name="Page">Zero-based slide of a picture; a PDF has all of them.</param>
/// <param name="PixelWidth">Width of a picture; its height follows from the slide.</param>
public sealed record OfficeExport(OfficeFileType Type, int Page = 0, int PixelWidth = 1920);

/// <summary>What a tab shows: the ribbon and the pages, or the formula bar, grid and sheet tabs.</summary>
public interface IOfficeContent : IDisposable
{
    FrameworkElement Element { get; }

    /// <summary>Puts the keyboard into the page / grid.</summary>
    void FocusContent();

    /// <summary>
    /// Takes over what is still being typed (a cell in edit mode): before saving, closing, quitting and when the tab is left.
    /// False: it cannot be taken over (a formula with a mistake stays open), the save is called off.
    /// </summary>
    /// <param name="saving">The file is about to be written: also the place to put view settings the file keeps (selection, zoom) into the document.</param>
    bool CommitEdit(bool saving) => true;

    /// <summary>After <see cref="CommitEdit"/> and before the document is saved: bring up to date what depends on the pages (contents, captions, references). A document nobody edited stays as it is.</summary>
    Task BeforeWriteAsync() => Task.CompletedTask;

    /// <summary>
    /// Caret or selection, scroll position, zoom, sheet… as a short text of the engine's own making (JSON). Kept with the
    /// session, the working copy and while a hidden tab's content is dropped.
    /// </summary>
    string? CaptureState();

    /// <summary>Goes back to a captured state; called once before the element is shown. A state that no longer fits is ignored.</summary>
    void RestoreState(string state);

    /// <summary>Settings, read-only lock or presentation changed. (Another interface language makes a new content.)</summary>
    void Apply(OfficeViewOptions options);

    /// <summary>1 = 100 %.</summary>
    double Zoom { get; set; }

    /// <summary>One zoom step in (+1) or out (-1).</summary>
    void ZoomStep(int direction);

    /// <summary>What the status bar says, null = nothing yet.</summary>
    OfficeStatus? Status { get; }

    /// <summary><see cref="Status"/> or <see cref="Zoom"/> changed. UI thread.</summary>
    event Action? StatusChanged;

    /// <summary>
    /// Whether a command (<see cref="OfficeCommandIds"/>) makes sense now. False for everything the engine does not know: its
    /// shortcut then falls through to the app and the palette does not list it.
    /// </summary>
    bool CanRun(string command);

    void Run(string command);

    bool CanPrint => false;

    /// <summary>Opens the print view in the tab: the pages as they will be, their settings, the printer and "Save as PDF". It closes itself.</summary>
    /// <param name="title">Name of the print job.</param>
    /// <param name="path">The document's file, null when it was never saved.</param>
    Task ShowPrintAsync(string title, string? path) => throw new NotSupportedException();

    /// <summary>
    /// A slide show runs in windows of its own: the document is neither read again nor let go of until it is over, whatever happens to the
    /// file or to the app's window meanwhile.
    /// </summary>
    bool IsPresenting => false;

    /// <summary><see cref="IsPresenting"/> changed. UI thread.</summary>
    event Action? PresentingChanged { add { } remove { } }

    /// <summary>Hidden for a while or in the tray: drop what is drawn; it comes back by itself when the element is visible again.</summary>
    void ReleaseRendering();
}

/// <summary>What a view asks of the app around it.</summary>
public interface IOfficeHost
{
    /// <summary>Runs an app command by its full id ("office.bold", "file.save"), as a ribbon button does: the same way as its shortcut.</summary>
    void RunCommand(string id);

    /// <summary>The shortcut of a command for tooltips ("Ctrl+B"), "" when it has none.</summary>
    string GestureText(string id);

    /// <summary>The user gave the command that has this key by default another one: the view must not act on the key itself.</summary>
    bool IsFreed(System.Windows.Input.Key key, System.Windows.Input.ModifierKeys modifiers);

    /// <summary>This view has the user's attention: Alt and Ctrl+F1 are meant for it and not for the other half of a split.</summary>
    bool IsInFront { get; }

    /// <summary>Lets the user choose picture files; empty = cancelled.</summary>
    IReadOnlyList<string> PickPictures();

    /// <summary>Lets the user choose films or sounds; empty = cancelled.</summary>
    IReadOnlyList<string> PickMedia(bool video);

    /// <summary>Lets the user choose a theme, template or presentation to take the look from; null = cancelled.</summary>
    string? PickTheme();

    /// <summary>Saves a picture where the user wants it.</summary>
    /// <param name="name">Suggested name with its extension.</param>
    void SavePicture(string name, byte[] picture);

    /// <summary>PowerPoint: asks for a place and saves the slide in front, or all of them, as PNG.</summary>
    void ExportPictures(bool all);

    /// <summary>The folder the document is saved in, null = nowhere yet.</summary>
    string? Folder { get; }

    /// <summary>The document's name without its extension.</summary>
    string DocumentName { get; }

    /// <summary>Lets the user choose a folder; null = cancelled.</summary>
    string? PickFolder();

    /// <summary>Shows a file in Explorer.</summary>
    void Reveal(string path);

    /// <summary>Bytes of the document's file, null = never saved.</summary>
    long? FileSize { get; }

    /// <summary>The app's window around the view, the owner of windows of its own; null while the view is not in one.</summary>
    Window? Window { get; }

    /// <summary>Asks where a PDF of the document should go; null = cancelled.</summary>
    string? PickPdfFile();

    /// <summary>A PDF was written: says so and offers to open it.</summary>
    void PdfSaved(string path);

    /// <summary>The app's picture editor over the window; the edited picture as PNG or JPEG, null = nothing changed.</summary>
    Task<byte[]?> EditPictureAsync(byte[] picture);

    /// <summary>A yes / no question; <paramref name="yes"/> names the button that agrees.</summary>
    Task<bool> AskAsync(string text, string yes);

    /// <summary>
    /// Before a comment is begun or answered. The first time it asks how comments are to be signed and remembers the answer; nothing is
    /// ever signed without that. False = the user gave up.
    /// </summary>
    Task<bool> SignAsync();

    /// <summary>The name comments are signed with; "" = none.</summary>
    string Author { get; }

    /// <summary>Opens a web or mail address in the user's browser.</summary>
    void OpenLink(string address);

    /// <summary>
    /// Follows a link out of a file, web address or document. Nothing about it is trusted (<see cref="LinkRules"/>): documents open in a tab,
    /// one on another computer only after a question, programs and scripts never.
    /// </summary>
    /// <returns>Something opens that the user will want to see.</returns>
    Task<bool> FollowLinkAsync(string address);

    /// <summary>A list of remarks in a dialog. With <paramref name="yes"/> it is a question; false = cancelled.</summary>
    Task<bool> TellAsync(string title, IReadOnlyList<string> remarks, string? yes = null);

    /// <summary>A short message at the bottom of the window (already translated).</summary>
    void Notify(string text, bool warning = false);

    /// <summary>A message with one button ("Undo").</summary>
    void Offer(string text, string button, Action action);

    /// <summary>Puts data on the clipboard; a test instance keeps it to itself. Reading goes through <see cref="GetClipboard"/>.</summary>
    void SetClipboard(IDataObject data);

    IDataObject? GetClipboard();
}

/// <summary>How a view presents a document. A new one is handed to <see cref="IOfficeContent.Apply"/> on every change.</summary>
public sealed record OfficeViewOptions
{
    /// <summary>The tab is locked: everything can be read, selected and copied, nothing changed.</summary>
    public bool ReadOnly { get; init; }

    /// <summary>Pinned on top in a small window: pages or grid only, no ribbon.</summary>
    public bool Compact { get; init; }

    /// <summary>Paper stays white in dark themes; false = the page takes the theme's colors.</summary>
    public bool WhitePage { get; init; } = true;

    public bool ShowComments { get; init; } = true;

    /// <summary>Formulas show Polish function names (SUMA) instead of English ones (SUM); both are accepted.</summary>
    public bool PolishFunctions { get; init; }

    /// <summary>Interface language: labels objects are filled from it, dates and numbers follow it.</summary>
    public bool PolishUi { get; init; }
}

/// <summary>What a new, empty document starts with.</summary>
/// <param name="Author">Written into the file's properties; "" = no author.</param>
/// <param name="WideSlides">Slides of a new presentation: 16:9 or 4:3.</param>
public sealed record OfficeNewOptions(string FontName, double FontSize, bool Polish, string Author = "", bool WideSlides = true);

/// <summary>What the status bar shows; the app makes the texts.</summary>
public abstract record OfficeStatus;

/// <param name="Page">1-based page of the caret (or the top one shown), 0 = not known yet.</param>
/// <param name="Words">Words of the whole document, -1 = still counting.</param>
/// <param name="Language">Proofing language at the caret ("pl-PL"), null = not known.</param>
public sealed record WordStatus(int Page, int Pages, int Words, int SelectedWords = 0, string? Language = null) : OfficeStatus;

/// <param name="Sheet">1-based.</param>
/// <param name="Count">Filled cells of a selection of more than one cell, 0 = no summary.</param>
/// <param name="Average">As text in the number format of the selection, null when there are no numbers.</param>
public sealed record SheetStatus(int Sheet, int Sheets, long Count = 0, string? Average = null, string? Sum = null) : OfficeStatus;

/// <param name="Slide">1-based slide in front, 0 = none (a layout or master is shown).</param>
/// <param name="Hidden">That slide is left out of the show.</param>
/// <param name="SelectedSlides">Slides selected in the panel; more than one is worth a word.</param>
/// <param name="Language">Proofing language at the caret or of the presentation, null = not known.</param>
/// <param name="SmallTexts">Texts of the slide in front that cannot be read from the last rows; 0 also when they are not marked.</param>
public sealed record SlidesStatus(int Slide, int Slides, bool Hidden = false, int SelectedSlides = 1, string? Language = null, int SmallTexts = 0) : OfficeStatus;

// ───────────── opening ─────────────

/// <summary>
/// The bytes of a document as it was opened: in memory, or for a large file a private copy on disk — so nothing another program
/// does to the user's file can pull it away from under an open document.
/// </summary>
public sealed class OfficeSource : IDisposable
{
    /// <summary>Files up to this size are held in memory.</summary>
    public const long InMemoryLimit = 16L << 20;

    private readonly bool _ownsCopy;

    private OfficeSource(byte[]? bytes, string? copy, long length, OfficeFileType type, bool ownsCopy)
    {
        Bytes = bytes;
        CopyPath = copy;
        Length = length;
        Type = type;
        _ownsCopy = ownsCopy;
    }

    public byte[]? Bytes { get; }

    /// <summary>The private copy, when <see cref="Bytes"/> is null.</summary>
    public string? CopyPath { get; }

    public long Length { get; }

    /// <summary>By the file's name; an engine never gets an old binary one (it was converted before).</summary>
    public OfficeFileType Type { get; }

    public static OfficeSource FromBytes(byte[] bytes, OfficeFileType type) => new(bytes, null, bytes.Length, type, ownsCopy: false);

    /// <summary>Reads a file that others may have open for writing. <paramref name="newCopyPath"/> names the private copy of a large one.</summary>
    public static OfficeSource Read(string path, OfficeFileType type, Func<string> newCopyPath)
    {
        using var from = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete, 1, FileOptions.SequentialScan);
        if (from.Length <= InMemoryLimit)
        {
            var bytes = new byte[from.Length];
            from.ReadExactly(bytes);
            return FromBytes(bytes, type);
        }
        var copy = newCopyPath();
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(copy)!);
            using (var to = new FileStream(copy, FileMode.Create, FileAccess.Write, FileShare.None, 1)) from.CopyTo(to, 1 << 20);
            return new OfficeSource(null, copy, new FileInfo(copy).Length, type, ownsCopy: true);
        }
        catch
        {
            File.Delete(copy);
            throw;
        }
    }

    /// <summary>The same content on disk instead of in memory (a hidden tab lets go of its document but can still bring it back).</summary>
    public OfficeSource Park(string copyPath)
    {
        if (Bytes is null) throw new InvalidOperationException("Already on disk.");
        Directory.CreateDirectory(Path.GetDirectoryName(copyPath)!);
        File.WriteAllBytes(copyPath, Bytes);
        return new OfficeSource(null, copyPath, Length, Type, ownsCopy: true);
    }

    /// <summary>The first bytes (what kind of file it really is).</summary>
    public byte[] Head(int count)
    {
        if (Bytes is not null) return Bytes[..(int)Math.Min(count, Bytes.Length)];
        using var fs = File.OpenRead(CopyPath!);
        var head = new byte[Math.Min(count, fs.Length)];
        fs.ReadExactly(head);
        return head;
    }

    public byte[] ReadAll() => Bytes ?? File.ReadAllBytes(CopyPath!);

    public void Dispose()
    {
        if (!_ownsCopy || CopyPath is null) return;
        try
        {
            File.Delete(CopyPath);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            // still open somewhere: removed with the other leftovers at the next start
        }
    }
}

/// <summary>Why a document cannot be shown; each has a text for the user ("office.fail.*").</summary>
public enum OfficeOpenError
{
    Damaged,
    /// <summary>Something else under this name: a web page called .xls, a sheet called .docx, a document called .pptx.</summary>
    WrongContent,
    /// <summary>A binary .doc / .xls / .ppt this app cannot convert (from before Office 97).</summary>
    OldFormat,
    /// <summary>Another format in a version or with a protection that is not read.</summary>
    Unsupported,
    /// <summary>Protected in a way that is not supported.</summary>
    Protection,
    NotFound,
    AccessDenied,
    /// <summary>Another program holds it so that it cannot even be read.</summary>
    InUse,
    TooLarge,
    /// <summary>The converter for old files did not start: not the file's fault.</summary>
    Converter,
    /// <summary>The working copy with the unsaved changes cannot be read.</summary>
    WorkingCopy,
    Other,
}

public sealed class OfficeOpenException(OfficeOpenError error, string? detail = null, Exception? inner = null) : Exception(detail ?? error.ToString(), inner)
{
    public OfficeOpenError Error { get; } = error;
}

/// <summary>The document is protected: a password is needed, or the one given is <see cref="Wrong"/>.</summary>
public sealed class OfficePasswordException(bool wrong) : Exception(wrong ? "Wrong password." : "Password needed.")
{
    public bool Wrong { get; } = wrong;
}

/// <summary>What is inside a compound file (D0 CF 11 E0).</summary>
public enum OfficeCompound
{
    /// <summary>A binary Word / Excel / PowerPoint document.</summary>
    Old,
    /// <summary>A docx / xlsx / pptx encrypted with a password.</summary>
    Encrypted,
    /// <summary>Something of another program.</summary>
    Unknown,
}

/// <summary>Old binary files and passwords. Set in <see cref="OfficeEngines.Converter"/>; all methods run on a background thread.</summary>
public interface IOfficeConverter
{
    OfficeCompound Inspect(OfficeSource source);

    /// <summary>
    /// An encrypted docx / xlsx / pptx → the plain package and the password to protect it with again (Excel has a built-in one for files
    /// nobody is asked about). Throws <see cref="OfficePasswordException"/> when one is needed or the given one is wrong.
    /// </summary>
    (byte[] Package, string Password) Unprotect(OfficeSource source, string? password);

    /// <summary>A plain package → encrypted with the password (saving a protected document keeps it protected).</summary>
    byte[] Protect(byte[] package, string password);

    /// <summary>
    /// A file of any format that is not Office Open XML → docx, xlsx or pptx. Throws <see cref="OfficePasswordException"/> when a password
    /// is needed or wrong, <see cref="OfficeOpenException"/> when the file is too old or damaged.
    /// </summary>
    OfficeConversion Convert(OfficeSource source, OfficeFileType from, string? password, CancellationToken cancel);

    /// <summary>A plain docx / xlsx / pptx → a file of such a format (<see cref="OfficeFileTypes.IsForeign"/>). Throws NotSupportedException when it cannot be written.</summary>
    OfficeConversion Write(byte[] package, OfficeFileType to, string? password, CancellationToken cancel);
}

/// <summary>What a conversion gave.</summary>
/// <param name="Losses">What the one form has and the other has no place for: names of texts ("office.loss.Comments").</param>
public sealed record OfficeConversion(byte[] Bytes, IReadOnlyList<string> Losses);

/// <summary>Where the engines plug in: a module sets its factory at startup, the engine is made with the first tab that needs it.</summary>
public static class OfficeEngines
{
    private static readonly Dictionary<DocumentKind, Lazy<IOfficeEngine>> Engines = [];
    private static Lazy<IOfficeConverter>? _converter;

    /// <summary>Old formats and protected files; null while no package brings them (such files open as an Info card then).</summary>
    public static IOfficeConverter? Converter => _converter?.Value;

    public static void Register(DocumentKind kind, Func<IOfficeEngine> make) => Engines[kind] = new Lazy<IOfficeEngine>(make);

    public static void RegisterConverter(Func<IOfficeConverter>? make) => _converter = make is null ? null : new Lazy<IOfficeConverter>(make);

    public static IOfficeEngine For(DocumentKind kind) => Engines[kind].Value;

    /// <summary>The engine if some tab has used it already.</summary>
    public static IOfficeEngine? Started(DocumentKind kind) => Engines.TryGetValue(kind, out var e) && e.IsValueCreated ? e.Value : null;
}
