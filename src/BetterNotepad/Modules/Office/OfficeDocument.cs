using System.Diagnostics;
using System.IO;
using System.Windows.Controls;
using BetterNotepad.Core;
using BetterNotepad.Core.Localization;
using BetterNotepad.Core.Settings;
using BetterNotepad.Documents;
using BetterNotepad.UI;
using BetterNotepad.UI.Controls;
using BetterNotepad.UI.Windows;

namespace BetterNotepad.Modules.Office;

/// <summary>Where the content of a Word, Excel or PowerPoint tab is.</summary>
public enum OfficeState
{
    /// <summary>Nothing read yet, or let go of while hidden: shown → loaded.</summary>
    NotLoaded,
    Loading,
    Ready,
    NeedsPassword,
    /// <summary>Cannot be shown: the tab is an Info card with the reason.</summary>
    Failed,
}

/// <summary>
/// A Word, Excel or PowerPoint tab. It owns the open document (<see cref="IOfficeSession"/>, made by the engine of its kind), shared by
/// every view of it, and does everything that has to do with files: loading and saving off the UI thread, the working copy of
/// unsaved changes, old formats, passwords, changes made by other programs, letting go of the content while nobody looks.
/// </summary>
public abstract class OfficeDocument : Document, ISaveableDocument, ISessionState
{
    private readonly record struct Stamp(long Length, DateTime WriteUtc)
    {
        public static Stamp? Of(string path)
        {
            try
            {
                var fi = new FileInfo(path);
                return fi.Exists ? new Stamp(fi.Length, fi.LastWriteTimeUtc) : null;
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                return null;
            }
        }
    }

    /// <summary>What to open, collected on the UI thread for the background.</summary>
    private sealed record Request(string? Path, OfficeFileType Type, OfficeNote? Note, OfficeSource? Parked, string? Password, OfficeNewOptions New, double Dpi, string? Template = null, bool Converted = false, string[]? Losses = null);

    private double Dpi() => WindowOf() is { } w ? System.Windows.Media.VisualTreeHelper.GetDpi(w).PixelsPerDip : 1;

    /// <summary>A document that was opened in the background and waits to be taken over.</summary>
    private sealed record Opened(IOfficeSession Session, OfficeSource Source, OfficeFileType Package, Stamp? Stamp, bool Converted, string? Password, string? HeldBy, bool ConvertedNow, string[]? Losses)
    {
        public bool Signed { get; init; }

        public void Dispose()
        {
            Session.Dispose();
            Source.Dispose();
        }
    }

    /// <summary>Passwords typed in this session, by file. Memory only, like those of PDFs: never in the session, the settings or on disk.</summary>
    private static readonly Dictionary<string, string> Passwords = new(StringComparer.OrdinalIgnoreCase);

    private readonly OfficeBackup _backup;
    private readonly SettleTimer _backupTimer;
    private readonly SemaphoreSlim _saveGate = new(1, 1);
    private readonly CancellationTokenSource _life = new();
    private readonly List<OfficeDocumentView> _views = [];
    private Task? _load;
    private int _generation;
    private IOfficeSession? _session;
    private OfficeSource? _source;
    private OfficeSource? _parked;
    private OfficeFileType _package;
    private Stamp? _stamp;
    private string? _password;
    private OfficeNote? _note;
    private bool _unsaved;
    private bool _converted;
    private string[]? _losses; // of a file that is OpenDocument or RTF: what could not be taken over from it
    private bool _signed; // the package has a digital signature: it is for the file as it was, so no file written here gets it
    private readonly HashSet<string> _accepted = []; // losses the user has said yes to
    private bool _saving;
    private bool _reloading;
    private bool _reloadAgain;
    private bool _reloadAfterShow;
    private bool _disposed;
    private int _changes;
    private int _backedUp = -1;
    private Task _backupWrite = Task.CompletedTask;
    private Task _saveWrite = Task.CompletedTask;
    private readonly Lock _writing = new();
    private TimeSpan _backupCost;

    protected OfficeDocument(string? path, Guid? id) : base(id)
    {
        _backup = new OfficeBackup(Id);
        _backupTimer = new SettleTimer(() => TimeSpan.FromSeconds(Math.Clamp(_backupCost.TotalSeconds * 8, 1.5, 20)), TimeSpan.FromSeconds(20), () => _ = WriteBackupAsync());
        if (path is not null) FilePath = path;
        _note = _backup.Read();
        if (_note is null) return;
        // unsaved changes of last time: the tab is unsaved from the start, the content is read when the tab is shown
        _unsaved = true;
        _converted = _note.Converted;
        _losses = _note.Losses;
        _stamp = new Stamp(_note.Length, _note.WriteUtc);
        SessionState = _note.State;
        _backedUp = 0;
    }

    // ───────────── state ─────────────

    public OfficeState State { get; private set; }

    /// <summary>Why it cannot be shown (<see cref="OfficeState.Failed"/>).</summary>
    public OfficeOpenError? Error { get; private set; }

    /// <summary>The last password tried was wrong (<see cref="OfficeState.NeedsPassword"/>).</summary>
    public bool WrongPassword { get; private set; }

    /// <summary>"Word" / "Excel" / "PowerPoint" when that program had the file open while it was read here.</summary>
    public string? HeldBy { get; private set; }

    /// <summary>State or session changed: views follow (UI thread).</summary>
    public event Action? StateChanged;

    /// <summary>The file on disk got another size, date or name.</summary>
    public event Action? FileChanged;

    /// <summary>The open document, null unless <see cref="OfficeState.Ready"/>.</summary>
    public IOfficeSession? Session => _session;

    /// <summary>View state (caret, scroll, zoom, sheet) of the view shown last.</summary>
    public string? SessionState { get; set; }

    /// <summary>Format by the file's name; of an untitled document by the name it was given, or by the template it was made from.</summary>
    public OfficeFileType Type
    {
        get
        {
            if (OfficeFileTypes.FromName(NameForType) is { } t && t.Kind() == Kind) return t;
            return FilePath is null && OfficeFileTypes.FromName(MadeFrom) is { } from && from.Kind() == Kind ? from.FromTemplate().Written() : OfficeFileTypes.Plain(Kind);
        }
    }

    /// <summary>The file is protected with a password (saving keeps it so).</summary>
    public bool IsProtected => _password is not null || State == OfficeState.NeedsPassword;

    /// <summary>A private copy on disk this document uses (the cleanup leaves it alone).</summary>
    internal string? CopyFile => (_parked ?? _source)?.CopyPath;

    internal OfficeBackup Backup => _backup;

    public override bool IsDirty => HasOwnChanges || External != ExternalChange.None;

    public bool HasOwnChanges => _unsaved || _session is { IsModified: true };

    public override bool CanSave => State is not (OfficeState.Failed or OfficeState.NeedsPassword);

    public bool MustSaveAs => FilePath is not null && (_converted || Type.IsReadOnly());

    public bool CanSaveElevated => true;

    protected override string NumberedName(int number) => Loc.T("office.untitled." + Kind, number) + Type.Extension();

    public override string CleanUntitledName(string name) =>
        OfficeFileTypes.FromName(name) is { } t && t.Kind() == Kind && !t.IsReadOnly() ? name : name.TrimEnd('.', ' ') + OfficeFileTypes.Plain(Kind).Extension();

    /// <summary>The view used last; its caret, scroll position and zoom are the ones kept.</summary>
    internal OfficeDocumentView? LeadView { get; set; }

    /// <summary>One of the views is asking for the password right now.</summary>
    internal bool PasswordAsked { get; set; }

    private bool _toldHeld;

    /// <summary>True once per loaded file: "open in Word" is worth one message, not one per view.</summary>
    internal bool TellHeld()
    {
        if (_toldHeld) return false;
        return _toldHeld = true;
    }

    private bool _tellConverted;

    /// <summary>True once per file that was converted just now: from here on it is another format.</summary>
    internal bool TellConverted()
    {
        var tell = _tellConverted;
        _tellConverted = false;
        return tell;
    }

    /// <summary>Opened by the user as a show (.ppsx): the first view offers to start it, once.</summary>
    internal bool OffersShow { get; set; }

    internal void Attach(OfficeDocumentView v) => _views.Add(v);

    internal void Detach(OfficeDocumentView v) => _views.Remove(v);

    private bool IsShown => _views.Any(v => v.IsVisible);

    private bool IsPresented => _views.Any(v => v.IsPresenting);

    /// <summary>The slide show is over: a change of the file that came meanwhile is taken over now.</summary>
    internal void AfterShow()
    {
        if (!_reloadAfterShow || _disposed || IsPresented) return;
        _reloadAfterShow = false;
        if (!HasOwnChanges && DiskDiffers(out var gone) && !gone) _ = ReloadAsync();
    }

    private void SetState(OfficeState s)
    {
        State = s;
        IsLoaded = s == OfficeState.Ready;
        StateChanged?.Invoke();
        OnPropertyChanged(nameof(CanSave));
    }

    internal MainWindow? WindowOf() =>
        Workspace.I.Locate(this) is { } l && App.Current?.WindowFor(l.Window) is { } w ? w : App.Current?.MainAppWindow;

    // ───────────── loading ─────────────

    /// <summary>Reads the document if that has not happened yet; done when it is shown, needs a password or cannot be shown.</summary>
    public override Task LoadAsync() => State == OfficeState.NotLoaded || _load is not null ? _load ??= LoadCoreAsync() : Task.CompletedTask;

    /// <summary>Another try with a password (asked for by the view). <see cref="WrongPassword"/> says when it did not fit.</summary>
    public Task UnlockAsync(string password)
    {
        if (State != OfficeState.NeedsPassword) return Task.CompletedTask;
        _password = password;
        return _load ??= LoadCoreAsync();
    }

    /// <summary>Another try after a failure (the file may be readable now).</summary>
    public Task RetryAsync()
    {
        if (State != OfficeState.Failed) return Task.CompletedTask;
        return _load ??= LoadCoreAsync();
    }

    private async Task LoadCoreAsync()
    {
        var generation = ++_generation;
        // the state change below is seen by views that may ask for the load again: _load is set by the caller after this returns
        await Task.Yield();
        SetState(OfficeState.Loading);
        var request = new Request(FilePath, Type, _note, _parked, _password ?? KnownPassword(), NewOptions(), Dpi(), FilePath is null ? MadeFrom : null, _converted, _losses);
        try
        {
            var opened = await Task.Run(() => Open(request, _life.Token));
            if (generation != _generation || _disposed)
            {
                opened.Dispose();
                return;
            }
            Use(opened);
            _load = null;
            SetState(OfficeState.Ready); // a view that is on screen shows its first page now; the rest is asked for after it
            if (_session is { } s) _ = WatchRest(s);
        }
        catch (Exception ex)
        {
            if (generation != _generation || _disposed) return;
            _load = null;
            if (ex is OfficePasswordException p)
            {
                WrongPassword = p.Wrong && request.Password is not null;
                ForgetPassword();
                SetState(OfficeState.NeedsPassword);
                return;
            }
            Error = (ex as OfficeOpenException)?.Error ?? OfficeOpenError.Other;
            Log.Warn($"office: cannot open {Title}: {Error}: {ex.GetBaseException().Message}");
            SetState(OfficeState.Failed);
        }
    }

    /// <summary>What a new document of this kind starts with.</summary>
    protected virtual OfficeNewOptions NewOptions() => SettingsService.I.Get<OfficeSettings>().NewOptions();

    /// <summary>Background: file, working copy or a new document → an open session.</summary>
    private Opened Open(Request r, CancellationToken cancel)
    {
        var engine = OfficeEngines.For(Kind);
        engine.Prepare(r.Dpi);
        OfficeSource source;
        Stamp? stamp = null;
        string? heldBy = null;
        if (r.Note is { } note)
        {
            source = ReadSource(_backup.DataFile, note.Type, workingCopy: true);
            stamp = new Stamp(note.Length, note.WriteUtc);
        }
        else if (r.Parked is not null)
        {
            source = r.Parked;
        }
        else if (r.Template is { } template)
        {
            source = ReadSource(template, OfficeFileTypes.FromName(template) ?? r.Type, workingCopy: false);
        }
        else if (r.Path is null)
        {
            source = OfficeSource.FromBytes(engine.CreateBlank(r.New), r.Type);
        }
        else
        {
            stamp = Stamp.Of(r.Path);
            source = ReadSource(r.Path, r.Type, workingCopy: false);
            // an empty file is a new document, as in Word
            if (source.Length == 0) source = OfficeSource.FromBytes(engine.CreateBlank(r.New), r.Type);
            heldBy = HolderOf(r.Path);
        }
        var file = source;
        string? password = null;
        var converted = r.Note?.Converted ?? (r.Parked is not null && r.Converted);
        var losses = r.Note is { } n ? n.Losses : r.Parked is not null ? r.Losses : null;
        var convertedNow = false;
        try
        {
            cancel.ThrowIfCancellationRequested();
            var compound = OfficeSniffer.IsCompound(source.Head(8)) ? Inside(source) : (OfficeCompound?)null;
            if (compound == OfficeCompound.Encrypted)
            {
                if (OfficeEngines.Converter is not { } opener) throw new OfficeOpenException(OfficeOpenError.Protection);
                (var plain, password) = opener.Unprotect(source, r.Password);
                source = OfficeSource.FromBytes(plain, r.Type.Written());
            }
            // what it is, whatever its name says
            var content = compound == OfficeCompound.Old ? Kind switch { DocumentKind.Word => OfficeFileType.Doc, DocumentKind.Sheet => OfficeFileType.Xls, _ => OfficeFileType.Ppt }
                : OfficeSniffer.IsZip(source.Head(4)) ? OfficePackages.TypeOf(source)
                : compound is null ? OfficeSniffer.TextFormat(source) : null;
            if (content is not { } package || package.Kind() != Kind) throw new OfficeOpenException(OfficeOpenError.WrongContent);
            if (package.IsReadOnly() || package.IsForeign())
            {
                if (OfficeEngines.Converter is not { } converter) throw new OfficeOpenException(package == OfficeFileType.Xlsb || package.IsForeign() ? OfficeOpenError.Unsupported : OfficeOpenError.OldFormat);
                OfficeConversion modern;
                try
                {
                    modern = converter.Convert(source, package, null, cancel);
                }
                catch (OfficePasswordException) when (r.Password is not null)
                {
                    modern = converter.Convert(source, package, r.Password, cancel);
                    password = r.Password; // the new file gets the protection of the old one
                }
                Log.Info($"office: {package} converted: {source.Length / 1024} KB → {modern.Bytes.Length / 1024} KB");
                var office = OfficeSource.FromBytes(modern.Bytes, OfficeFileTypes.Plain(Kind));
                if (!ReferenceEquals(source, file)) source.Dispose();
                source = office;
                // a file that is what its name says is saved as that again
                converted = package.IsReadOnly() || !(package == OfficeFileType.Rtf ? r.Type == OfficeFileType.Rtf : r.Type.IsOpenDocument());
                convertedNow = package.IsReadOnly();
                losses = package.IsForeign() ? [.. modern.Losses] : null;
                if (OfficePackages.TypeOf(source) is not { } result || result.Kind() != Kind) throw new OfficeOpenException(OfficeOpenError.Damaged);
                package = result;
            }
            if (r.Note is null && r.Parked is null && r.Template is not null && package.FromTemplate() is var made && made != package)
            {
                // the template itself stays as it is: from here on it is a new document of the plain kind
                var plain = OfficeSource.FromBytes(OfficePackages.ChangeType(source.ReadAll(), made), made);
                if (!ReferenceEquals(source, file)) source.Dispose();
                (source, package) = (plain, made);
            }
            var signed = OfficePackages.IsSigned(source);
            var session = engine.Open(source, cancel);
            if (!ReferenceEquals(file, source)) file.Dispose();
            return new Opened(session, source, package, stamp, converted, password, heldBy, convertedNow, losses) { Signed = signed };
        }
        catch (Exception ex)
        {
            if (!ReferenceEquals(file, source)) source.Dispose();
            if (!ReferenceEquals(file, r.Parked)) file.Dispose();
            throw ex switch
            {
                OfficeOpenException or OfficePasswordException or OperationCanceledException => ex,
                OutOfMemoryException => new OfficeOpenException(OfficeOpenError.TooLarge, ex.Message, ex),
                _ => new OfficeOpenException(OfficeOpenError.Damaged, ex.Message, ex),
            };
        }
    }

    private static OfficeCompound Inside(OfficeSource source) =>
        OfficeEngines.Converter is { } c ? c.Inspect(source) : OfficeSniffer.LooksEncrypted(source) ? OfficeCompound.Encrypted : OfficeCompound.Old;

    private static OfficeSource ReadSource(string path, OfficeFileType type, bool workingCopy)
    {
        try
        {
            return OfficeSource.Read(path, type, OfficeBackup.NewCopyFile);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            throw new OfficeOpenException(workingCopy ? OfficeOpenError.WorkingCopy : ex switch
            {
                FileNotFoundException or DirectoryNotFoundException => OfficeOpenError.NotFound,
                UnauthorizedAccessException => OfficeOpenError.AccessDenied,
                _ when (ex.HResult & 0xFFFF) is 32 or 33 => OfficeOpenError.InUse,
                _ => OfficeOpenError.Other,
            }, ex.Message, ex);
        }
    }

    /// <summary>Word, Excel, PowerPoint and LibreOffice leave a small file next to a document while they have it open.</summary>
    private static string? HolderOf(string path)
    {
        try
        {
            if (OfficeFileTypes.FromName(path) is not { } t) return null;
            return OfficeFileTypes.OwnerFiles(path).Any(File.Exists) ? OfficeFileTypes.Program(t.Kind()) : File.Exists(OfficeFileTypes.LibreOfficeLock(path)) ? "LibreOffice" : null;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            return null;
        }
    }

    private void Use(Opened o)
    {
        DropSession(keepParked: ReferenceEquals(o.Source, _parked));
        if (ReferenceEquals(o.Source, _parked)) _parked = null; // the session reads from it now
        _session = o.Session;
        _source = o.Source;
        _package = o.Package;
        _converted = o.Converted;
        _losses = o.Losses;
        _signed = o.Signed;
        _note = null;
        _password = o.Password;
        if (o.Password is not null && FilePath is not null) Passwords[FilePath] = o.Password;
        if (o.Stamp is not null) _stamp = o.Stamp;
        HeldBy = o.HeldBy;
        _tellConverted |= o.ConvertedNow;
        Error = null;
        WrongPassword = false;
        _session.FileName = Title;
        _session.Changed += OnSessionChanged;
        FileChanged?.Invoke();
        RaiseDirtyChanged();
    }

    /// <summary>The part read after the first page was shown turned out to be damaged.</summary>
    private async Task WatchRest(IOfficeSession session)
    {
        try
        {
            await session.FullyLoaded;
            if (!_disposed && ReferenceEquals(session, _session)) session.CompleteLoading();
        }
        catch (Exception ex)
        {
            if (_disposed || !ReferenceEquals(session, _session)) return;
            Log.Warn($"office: {Title}: the rest cannot be read: {ex.Message}");
            DropSession(keepParked: false);
            Error = OfficeOpenError.Damaged;
            SetState(OfficeState.Failed);
        }
    }

    private void DropSession(bool keepParked)
    {
        var (session, source) = (_session, _source);
        _session = null;
        _source = null;
        if (session is not null) session.Changed -= OnSessionChanged;
        void Free()
        {
            session?.Dispose();
            source?.Dispose();
        }
        var busy = Task.WhenAll(_backupWrite, _saveWrite); // a snapshot of it may still be on its way to the disk
        if (busy.IsCompleted) Free();
        else busy.ContinueWith(_ => Free(), CancellationToken.None, TaskContinuationOptions.None, TaskScheduler.FromCurrentSynchronizationContext());
        if (keepParked) return;
        _parked?.Dispose();
        _parked = null;
    }

    private string? KnownPassword() => FilePath is not null ? Passwords.GetValueOrDefault(FilePath) : null;

    /// <summary>As after a restart (tests).</summary>
    internal static void ForgetPasswords() => Passwords.Clear();

    private void ForgetPassword()
    {
        _password = null;
        if (FilePath is not null) Passwords.Remove(FilePath);
    }

    // ───────────── letting go of the content ─────────────

    /// <summary>No view is kept any more (the tab was not used for a while).</summary>
    public override void ReleaseHeavyContent() => TryRelease();

    /// <summary>
    /// Nobody looks at the document: a document without changes and undo steps is let go of and read again when its tab is
    /// shown; any other only drops what it can rebuild. True = nothing is held any more.
    /// </summary>
    internal bool TryRelease()
    {
        if (_session is null) return State == OfficeState.NotLoaded;
        if (IsShown || _saving || _reloading || IsPresented) return false;
        if (_session.IsModified || _session.HasHistory || !_session.FullyLoaded.IsCompletedSuccessfully || !CanComeBack())
        {
            _session.ReleaseCaches();
            return false;
        }
        foreach (var v in _views) v.DropContent(); // they write their state into SessionState first
        DropSession(keepParked: true);
        SetState(OfficeState.NotLoaded);
        return true;
    }

    /// <summary>Makes sure the content can be read again after the session is gone (the user's file may be deleted meanwhile).</summary>
    private bool CanComeBack()
    {
        if (_unsaved)
        {
            // unsaved from an earlier run and untouched since: its working copy is on disk
            if (_backedUp != _changes || _backup.Read() is not { } note) return false;
            _note = note;
            return true;
        }
        if (FilePath is null) return MadeFrom is null; // (the template may be another one by then)
        if (_password is not null || _source is null) return false; // decrypted: never on disk
        try
        {
            _parked = _source.Bytes is null ? _source : _source.Park(OfficeBackup.NewCopyFile());
            if (ReferenceEquals(_parked, _source)) _source = null;
            return true;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            Log.Warn($"office: cannot park {Title}: {ex.Message}");
            return false;
        }
    }

    // ───────────── working copy ─────────────

    private void OnSessionChanged()
    {
        _changes++;
        RaiseDirtyChanged();
        if (HasOwnChanges || _backedUp >= 0) _backupTimer.Trigger();
    }

    private OfficeNote Note() => new(FilePath, _package, _converted, _stamp?.Length ?? 0, _stamp?.WriteUtc ?? default, SessionState, Losses: _losses);

    /// <summary>Writes the unsaved document next to the session, off the UI thread; nothing unsaved → the copy goes.</summary>
    internal async Task WriteBackupAsync()
    {
        _backupTimer.Cancel();
        if (_disposed) return;
        if (!HasOwnChanges)
        {
            DeleteBackup();
            return;
        }
        if (_session is not { } session || _backedUp == _changes) return;
        if (!_backupWrite.IsCompleted || !session.FullyLoaded.IsCompleted)
        {
            _backupTimer.Trigger(); // busy: once more in a moment
            return;
        }
        if (!session.FullyLoaded.IsCompletedSuccessfully) return;
        var changes = _changes;
        var clock = Stopwatch.StartNew();
        var done = false;
        try
        {
            foreach (var v in _views) v.KeepState(); // (without disturbing a cell that is being edited)
            var (epoch, note, write) = (_backup.Epoch, Note(), Writer(session.Capture(), _package));
            var job = Task.Run(() => done = _backup.Write(epoch, note, write));
            _backupWrite = job;
            await job;
        }
        catch (Exception ex)
        {
            if (!_disposed) Log.Error($"office backup: write failed for {Id}", ex);
            return;
        }
        _backupCost = clock.Elapsed;
        DropBuffers();
        if (done && !_disposed) _backedUp = changes;
    }

    /// <summary>A file of this size (packed) unpacks to tens of MB while it is written.</summary>
    private const long LargeFile = 2L << 20;

    /// <summary>Written: the buffers of a large file live where the garbage collector seldom looks, they would stay for hours.</summary>
    private void DropBuffers()
    {
        if (_source is { Length: > LargeFile }) OfficeModule.DropBuffersSoon();
    }

    private void DeleteBackup()
    {
        _backupTimer.Cancel();
        _backedUp = -1;
        _backup.Delete();
    }

    /// <summary>The app is quitting: what is not on disk yet is written now.</summary>
    internal void FlushBackup()
    {
        _backupTimer.Cancel();
        if (_disposed) return;
        try
        {
            Task.WaitAll([_backupWrite, _saveWrite], TimeSpan.FromSeconds(30));
        }
        catch (AggregateException)
        {
            // logged where it was started; written again below
        }
        if (!HasOwnChanges)
        {
            _backup.Delete();
            return;
        }
        if (_session is null || _backedUp == _changes)
        {
            if (_session is not null || _note is not null) _backup.UpdateNote(_note is { } n ? n with { Path = FilePath, State = SessionState } : Note());
            return;
        }
        try
        {
            if (!_session.FullyLoaded.Wait(TimeSpan.FromSeconds(30))) throw new TimeoutException("the document is still being read");
            if (_backup.Write(_backup.Epoch, Note(), Writer(_session.Capture(), _package))) _backedUp = _changes;
        }
        catch (Exception ex)
        {
            Log.Error($"office backup: last write failed for {Id}", ex);
        }
    }

    // ───────────── changes on disk ─────────────

    /// <summary>Stamp of a file that was deleted while its content was kept here: missing is no news, coming back is.</summary>
    private static readonly Stamp Gone = new(-1, default);

    public bool DiskDiffers(out bool deleted)
    {
        deleted = false;
        if (FilePath is null || _stamp is not { } known || _saving) return false;
        if (Stamp.Of(FilePath) is { } now) return now != known;
        deleted = known != Gone && !File.Exists(FilePath);
        return deleted;
    }

    /// <summary>The file has been changed by us, not in its content (metadata cleared): no question about it.</summary>
    internal void RefreshDiskStamp()
    {
        if (FilePath is not null && Stamp.Of(FilePath) is { } now) _stamp = now;
        FileChanged?.Invoke();
    }

    /// <summary>
    /// Reads the file again, dropping changes made here. The old content stays on screen until the new one is there; a file
    /// another program is still writing is tried a few times and, if that does not help, left as "changed on disk".
    /// </summary>
    public async Task ReloadAsync()
    {
        if (_disposed || FilePath is null) return;
        if (_reloading)
        {
            _reloadAgain = true;
            return;
        }
        if (IsPresented)
        {
            _reloadAfterShow = true;
            return;
        }
        if (_session is null)
        {
            // nothing shown: forget what was known, the next look reads the file
            _generation++;
            _load = null;
            ForgetChanges();
            DropSession(keepParked: false);
            _stamp = null;
            SetState(OfficeState.NotLoaded);
            if (IsShown) await LoadAsync();
            return;
        }
        _reloading = true;
        _reloadAgain = false;
        try
        {
            foreach (var v in _views) v.KeepState();
            var generation = _generation;
            var asked = HasOwnChanges; // dropping them was the user's answer
            for (var attempt = 0;; attempt++)
            {
                var request = new Request(FilePath, Type, null, null, _password, NewOptions(), Dpi());
                try
                {
                    var opened = await Task.Run(() => Open(request, _life.Token));
                    if (_disposed || generation != _generation)
                    {
                        opened.Dispose();
                        return;
                    }
                    if (HasOwnChanges && !asked)
                    {
                        // edited in that very moment: now it is a question
                        opened.Dispose();
                        External = ExternalChange.Modified;
                        if (WindowOf() is { IsActive: true } w) w.QueueExternalPrompt(this);
                        return;
                    }
                    ForgetChanges();
                    Use(opened);
                    SetState(OfficeState.Ready);
                    if (_session is { } s) _ = WatchRest(s);
                    return;
                }
                catch (OfficePasswordException)
                {
                    if (_disposed) return;
                    ForgetChanges();
                    DropSession(keepParked: false);
                    ForgetPassword();
                    SetState(OfficeState.NeedsPassword);
                    return;
                }
                catch (Exception ex) when (ex is not OperationCanceledException)
                {
                    if (_disposed) return;
                    if (attempt < 3)
                    {
                        await Task.Delay(250 << attempt);
                        continue;
                    }
                    Log.Warn($"office: {Title} changed on disk but cannot be read: {ex.Message}");
                    if (External == ExternalChange.None) External = ExternalChange.Modified;
                    WindowOf()?.Toasts.Show(Loc.T("office.reloadFailed", Title), ToastKind.Warning);
                    return;
                }
            }
        }
        catch (OperationCanceledException)
        {
            // the tab was closed
        }
        finally
        {
            _reloading = false;
        }
        if (_reloadAgain && !HasOwnChanges && DiskDiffers(out var gone) && !gone) await ReloadAsync();
    }

    private void ForgetChanges()
    {
        _unsaved = false;
        _note = null;
        External = ExternalChange.None;
        DeleteBackup();
        RaiseDirtyChanged();
    }

    public void KeepMine()
    {
        if (FilePath is not null) _stamp = Stamp.Of(FilePath) ?? Gone;
        External = ExternalChange.None;
        _unsaved = true;
        _backedUp = -1;
        RaiseDirtyChanged();
        if (_session is not null) _backupTimer.Trigger();
        else _ = LoadThenBackUp();
    }

    /// <summary>Kept while its content was let go of: it is brought back (from the private copy) so the working copy can be written.</summary>
    private async Task LoadThenBackUp()
    {
        await LoadAsync();
        await WriteBackupAsync();
    }

    // ───────────── save ─────────────

    public (string FileName, string Filter, int FilterIndex) SaveAsDialog()
    {
        var choices = Type.SaveChoices();
        var filter = string.Join("|", choices.Select(t => $"{Loc.T("office.type." + t)} (*{t.Extension()})|*{t.Extension()}"));
        return (Path.GetFileNameWithoutExtension(Title) + choices[0].Extension(), filter, 1);
    }

    public Task<bool> SaveToAsync(string path, int filterIndex = 0) => SaveAsync(path, filterIndex, elevated: false);

    public Task<bool> SaveElevatedAsync(string path, int filterIndex = 0) => SaveAsync(path, filterIndex, elevated: true);

    /// <summary>The slide in front (false) or all of them (true) as PNG; null = the user is asked.</summary>
    internal Task ExportPicturesAsync(string path, bool? all) => SaveAsync(path, 0, elevated: false, all);

    private async Task<bool> SaveAsync(string path, int filterIndex, bool elevated, bool? allPages = null)
    {
        var (done, instead) = await SaveCoreAsync(path, filterIndex, elevated, allPages);
        if (instead is not { } office) return done;
        // the user would rather keep everything: a new file of the Office format, where they want it
        var (_, filter, _) = SaveAsDialog();
        var index = Type.SaveChoices().ToList().IndexOf(office) + 1;
        if (WindowOf()?.AskSaveFile(Path.GetFileNameWithoutExtension(Title) + office.Extension(), filter, index, FilePath) is not { } picked) return false;
        return await SaveAsync(picked.Path, picked.Filter, elevated: false);
    }

    /// <summary>Whether it was saved, or the format the user wants instead.</summary>
    private async Task<(bool Done, OfficeFileType? Instead)> SaveCoreAsync(string path, int filterIndex, bool elevated, bool? allPages)
    {
        await LoadAsync();
        if (State != OfficeState.Ready) return (false, null);
        var same = FileUtil.PathEquals(path, FilePath) && !MustSaveAs;
        var (type, target) = same ? (Type, path) : OfficeFileTypes.Resolve(path, filterIndex, Type.SaveChoices());
        // the dialog asked about the name as it was typed; the extension added here may name another existing file
        if (target != path && File.Exists(target) && WindowOf() is { } w)
        {
            var answer = await w.DialogLayer.Show(Loc.T("office.replace.title", Path.GetFileName(target)), Loc.T("office.replace.text"),
            [
                new DialogButton("replace", Loc.T("office.replace.yes"), DialogButtonKind.Danger),
                new DialogButton("cancel", Loc.T("common.cancel"), DialogButtonKind.Primary, IsDefault: true, IsCancel: true),
            ], glyph: Glyphs.Warning);
            if (answer != "replace") return (false, null);
        }
        await _saveGate.WaitAsync();
        try
        {
            if (_disposed || _session is not { } session) return (false, null);
            foreach (var v in _views)
                if (!v.CommitEdit(saving: true)) return (false, null); // it says what is wrong
            if (same && !IsDirty && File.Exists(target)) return (true, null);
            await session.FullyLoaded;
            if (_views.FirstOrDefault(v => v.HasContent) is { } shown) await shown.BeforeWriteAsync();
            if (_disposed || !ReferenceEquals(session, _session)) return (false, null);
            if (type.IsExport())
            {
                if (type == OfficeFileType.Csv) await ExportCsvAsync(session, target, elevated);
                else await ExportPagesAsync(session, type, target, elevated, allPages);
                return (false, null); // the document itself is as (un)saved as before
            }
            var snapshot = session.Capture();
            var changes = _changes;
            var write = Writer(snapshot, type, forFile: true);
            if (type.IsForeign())
            {
                // written to memory first: only then it is known what the format has no place for
                var (foreign, password) = (type, type.CanProtect() ? _password : null);
                var plain = PackageWriter(snapshot);
                var converting = Task.Run(() => (OfficeEngines.Converter ?? throw new NotSupportedException(Loc.T("office.write.failed", foreign.Extension()))).Write(plain(), foreign, password, _life.Token));
                _saveWrite = converting;
                OfficeConversion file;
                try
                {
                    file = await converting;
                }
                catch (OperationCanceledException)
                {
                    return (false, null); // the tab was closed
                }
                if (_disposed) return (false, null);
                IEnumerable<string> lost = file.Losses;
                if (_password is not null && password is null) lost = lost.Append("Password");
                var answer = await AskLossesAsync(target, type, [.. lost]);
                if (answer == LossAnswer.Cancel || _disposed || !ReferenceEquals(session, _session)) return (false, null);
                if (answer == LossAnswer.Office) return (false, OfficeFileTypes.Plain(Kind));
                write = to => to.Write(file.Bytes);
            }
            else if (_signed && FileUtil.PathEquals(target, FilePath) && !_accepted.Contains(SignatureLoss) && WindowOf() is { } window)
            {
                var answer = await window.DialogLayer.Show(Loc.T("office.signed.title"), Loc.T("office.signed.text", Title),
                [
                    new DialogButton("cancel", Loc.T("common.cancel"), DialogButtonKind.Ghost, IsCancel: true),
                    new DialogButton("save", Loc.T("office.signed.save"), DialogButtonKind.Primary, IsDefault: true),
                ], glyph: Glyphs.Warning);
                if (answer != "save" || _disposed || !ReferenceEquals(session, _session)) return (false, null);
            }
            var gone = type.IsForeign() ? [] : _losses ?? [];
            _saving = true;
            Stamp? stamp;
            try
            {
                var job = Task.Run(() => WriteFile(target, write, elevated) ? Stamp.Of(target) : null);
                _saveWrite = job;
                stamp = await job;
            }
            finally
            {
                _saving = false;
            }
            if (stamp is null) return (false, null); // the administrator prompt was refused
            DropBuffers();
            if (_disposed) return (true, null);
            _stamp = stamp;
            _unsaved = false;
            _converted = false;
            if (_losses is not null || type.IsForeign()) _losses = []; // the file has only what the document has
            _note = null;
            if (_signed) _accepted.Add(SignatureLoss); // the file on disk has none any more
            session.MarkSaved(snapshot);
            if (!FileUtil.PathEquals(target, FilePath)) ChangePath(target);
            MadeFrom = null;
            session.FileName = Title;
            if (!type.CanProtect()) ForgetPassword();
            if (_password is not null) Passwords[FilePath!] = _password;
            External = ExternalChange.None;
            if (changes == _changes || !session.IsModified) DeleteBackup();
            else _backupTimer.Trigger();
            RaiseDirtyChanged();
            FileChanged?.Invoke();
            // a new file in the Office format, the old one is still there: worth a word, not a question
            if (gone.Length > 0) WindowOf()?.Toasts.Show(Loc.T("office.loss.left", Title, Names(gone)), ToastKind.Info, seconds: 8);
            return (true, null);
        }
        finally
        {
            _saveGate.Release();
        }
    }

    private const string SignatureLoss = "Signatures";

    private enum LossAnswer { Go, Office, Cancel }

    /// <summary>
    /// Before a file is written in a format that has no place for something: one sentence with the names of the things, and the Office
    /// format as the way to keep them. Asked once for the same things, and never again for a file when the user says so.
    /// </summary>
    /// <param name="format">What the format cannot hold.</param>
    private async Task<LossAnswer> AskLossesAsync(string path, OfficeFileType type, string[] format)
    {
        // (what the program itself did not take over is lost only where the file is written over)
        string[] program = FileUtil.PathEquals(path, FilePath) ? [.. (_losses ?? []).Except(format)] : [];
        if (format.Concat(program).All(_accepted.Contains) || Documents.Session.FileStateStore.I.Get(path).KeepFormat || WindowOf() is not { } w) return LossAnswer.Go;
        var (own, office) = (type.Extension(), OfficeFileTypes.Plain(Kind).Extension());
        var text = format.Length > 0 && program.Length == 0 ? Loc.T("office.loss.format", own, Names(format), office)
            : Loc.T("office.loss.both", own, Names([.. format, .. program]), office);
        var never = new CheckBox { Uid = "loss.never" };
        never.SetResourceReference(System.Windows.FrameworkElement.StyleProperty, "Switch");
        System.Windows.Automation.AutomationProperties.SetName(never, Loc.T("office.loss.never"));
        var label = SettingsUi.Label(Loc.T("office.loss.never"), 13, "Brush.Text");
        label.Margin = new System.Windows.Thickness(12, 0, 0, 0);
        var answer = await w.DialogLayer.Show(Loc.T("office.loss.title", own), text,
        [
            new DialogButton("office", Loc.T("office.loss.office", office)),
            new DialogButton("cancel", Loc.T("common.cancel"), DialogButtonKind.Ghost, IsCancel: true),
            new DialogButton("go", Loc.T("office.loss.go", own), DialogButtonKind.Primary, IsDefault: true),
        ], new StackPanel { Orientation = Orientation.Horizontal, Children = { never, label } }, Glyphs.Warning);
        if (answer == "office") return LossAnswer.Office;
        if (answer != "go") return LossAnswer.Cancel;
        _accepted.UnionWith(format);
        _accepted.UnionWith(program);
        if (never.IsChecked == true) Documents.Session.FileStateStore.I.Update(path, static f => f with { KeepFormat = true });
        return LossAnswer.Go;
    }

    /// <summary>Pictures of the question: with these things as the ones lost.</summary>
    internal Task AskLossesForTest(string path, OfficeFileType type, string[] format, string[] program)
    {
        _losses = program;
        return AskLossesAsync(path, type, format);
    }

    /// <summary>"macros, comments, SmartArt": all of them, however many. Nothing is lost without being named.</summary>
    private static string Names(IEnumerable<string> losses) => string.Join(", ", losses.Select(static l => Loc.T("office.loss." + l)));

    /// <summary>
    /// What writes a snapshot in an Office format: straight from the engine, or changed to another format and encrypted on the way. A file
    /// (<paramref name="forFile"/>) does not get what a converter keeps for its own format; the working copy does.
    /// </summary>
    private Action<Stream> Writer(IOfficeSnapshot snapshot, OfficeFileType type, bool forFile = false)
    {
        var (package, password, clean) = (_package, _password, forFile && (_losses is not null || _signed));
        var plain = PackageWriter(snapshot);
        return to =>
        {
            if (type == package && password is null && !clean)
            {
                lock (_writing) snapshot.Write(to); // the engine never writes two snapshots at a time
                return;
            }
            var bytes = plain();
            if (clean) bytes = OfficePackages.ForFile(bytes);
            if (type != package) bytes = OfficePackages.ChangeType(bytes, type);
            if (password is not null) bytes = (OfficeEngines.Converter ?? throw new NotSupportedException("No encryption available.")).Protect(bytes, password);
            to.Write(bytes);
        };
    }

    /// <summary>The snapshot as the package it is worked on in, in memory.</summary>
    private Func<byte[]> PackageWriter(IOfficeSnapshot snapshot) => () =>
    {
        using var ms = new MemoryStream();
        lock (_writing) snapshot.Write(ms);
        return ms.ToArray();
    };

    /// <summary>Background. False = the administrator prompt was refused.</summary>
    private static bool WriteFile(string path, Action<Stream> write, bool elevated)
    {
        if (elevated)
        {
            var temp = Path.Combine(AppEnv.CacheDir, "BetterNotepad-" + Guid.NewGuid().ToString("N") + ".tmp");
            try
            {
                Directory.CreateDirectory(AppEnv.CacheDir);
                using (var fs = File.Create(temp)) write(fs);
                return ElevatedSave.Run(temp, path);
            }
            finally
            {
                OfficeBackup.TryDelete(temp);
            }
        }
        try
        {
            FileUtil.WriteAtomic(path, write);
            return true;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException && File.Exists(path) && FileUtil.IsInUse(path))
        {
            throw new FileInUseException(path, HolderOf(path), ex);
        }
    }

    private async Task ExportCsvAsync(IOfficeSession session, string path, bool elevated)
    {
        var text = session.ToCsv(Loc.I.IsPolish ? ';' : ','); // what Excel of that language opens by itself
        var ok = await Task.Run(() => WriteFile(path, to =>
        {
            using var w = new StreamWriter(to, new System.Text.UTF8Encoding(encoderShouldEmitUTF8Identifier: true), 64 << 10, leaveOpen: true);
            w.Write(text);
        }, elevated));
        if (ok) WindowOf()?.Toasts.Show(Loc.T("office.csvSaved", Path.GetFileName(path)), ToastKind.Success);
    }

    /// <summary>
    /// Slides as a PDF or as pictures: one, or all of them in a new folder of the chosen name (an existing one is never touched). Written
    /// from a snapshot in the background, the user goes on working.
    /// </summary>
    private async Task ExportPagesAsync(IOfficeSession session, OfficeFileType type, string path, bool elevated, bool? wish)
    {
        var snapshot = session.Capture();
        var all = type == OfficeFileType.Png && wish == true;
        if (type == OfficeFileType.Png && wish is null && snapshot.Pages > 1 && WindowOf() is { } w)
        {
            var answer = await w.DialogLayer.Show(Loc.T("office.pictures.title"), Loc.T("office.pictures.text", Path.GetFileNameWithoutExtension(path)),
            [
                new DialogButton("one", Loc.T("office.pictures.one"), DialogButtonKind.Primary, IsDefault: true),
                new DialogButton("all", Loc.T("office.pictures.all", snapshot.Pages)),
                new DialogButton("cancel", Loc.T("common.cancel"), DialogButtonKind.Ghost, IsCancel: true),
            ], glyph: Glyphs.Image);
            if (answer is not ("one" or "all") || _disposed) return;
            all = answer == "all";
        }
        if (all && elevated) throw new NotSupportedException(Loc.T("office.pictures.noAdmin"));
        var width = PictureWidth;
        var current = Math.Clamp(((LeadView ?? _views.FirstOrDefault())?.Content?.Status as SlidesStatus)?.Slide ?? 1, 1, Math.Max(1, snapshot.Pages)) - 1;
        var done = path;
        var name = Loc.T("office.pictures.name");
        var job = Task.Run(() =>
        {
            if (!all) return WriteFile(path, to => snapshot.Export(new OfficeExport(type, current, width), to), elevated);
            done = FileUtil.FreePath(Path.ChangeExtension(path, null));
            Directory.CreateDirectory(done);
            var digits = Math.Max(2, snapshot.Pages.ToString(System.Globalization.CultureInfo.InvariantCulture).Length);
            for (var i = 0; i < snapshot.Pages; i++)
            {
                _life.Token.ThrowIfCancellationRequested();
                var page = i;
                WriteFile(Path.Combine(done, name + (i + 1).ToString("D" + digits, System.Globalization.CultureInfo.InvariantCulture) + type.Extension()), to => snapshot.Export(new OfficeExport(type, page, width), to), elevated: false);
            }
            return true;
        });
        _saveWrite = job; // the session is not let go of before it is done
        if (snapshot.Pages > 20 && (all || type == OfficeFileType.Pdf)) WindowOf()?.Toasts.Show(Loc.Plural("office.pictures.writing", snapshot.Pages));
        bool ok;
        try
        {
            ok = await job;
        }
        catch (OperationCanceledException)
        {
            return; // the tab was closed
        }
        if (!ok || _disposed || WindowOf() is not { } window) return;
        DropBuffers();
        if (all) window.Toasts.Show(Loc.Plural("office.pictures.done", snapshot.Pages), ToastKind.Success, Loc.T("office.pictures.show"), () => window.RevealPath(done), seconds: 5);
        else window.Toasts.Show(Loc.T("save.done", Path.GetFileName(path)), ToastKind.Success, Loc.T("office.pdf.open"), () => window.OpenFile(path), seconds: 5);
    }

    /// <summary>Pixels across a slide saved as a picture.</summary>
    protected virtual int PictureWidth => 1920;

    // ───────────── end ─────────────

    public override void Dispose()
    {
        if (_disposed) return;
        _disposed = true;
        _generation++;
        _life.Cancel();
        _backupTimer.Cancel();
        _backup.Delete(); // closed: the user chose (save or discard)
        DropSession(keepParked: false);
        SessionState = null;
    }
}
