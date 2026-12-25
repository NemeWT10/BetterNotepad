using System.Diagnostics;
using System.IO;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using BetterNotepad.Core;
using BetterNotepad.Core.Localization;
using BetterNotepad.Core.Settings;
using BetterNotepad.Documents;
using BetterNotepad.Documents.Diff;
using BetterNotepad.Documents.Files;
using BetterNotepad.Documents.Session;
using BetterNotepad.Editor.Highlighting;
using BetterNotepad.UI.Controls;
using Microsoft.Win32;

namespace BetterNotepad.UI.Windows;

public partial class MainWindow
{
    private static readonly Stack<string> RecentlyClosed = new();
    private readonly Queue<Document> _externalQueue = new();
    private bool _externalPromptOpen;

    // ───────────── new / open ─────────────

    public TextDocument NewTab(TabGroup? group = null, string? content = null, string? languageId = null)
    {
        // a pinned window shows one tab: new tabs and opened files go to the main window
        if (Model.Pinned && App.Current.MainAppWindow is { } main && main != this)
        {
            main.BringToFront();
            return main.NewTab(null, content, languageId);
        }
        var doc = DocumentManager.I.NewUntitled(content, languageId);
        (group ?? Model.ActiveGroup).Add(doc);
        FocusActiveSoon();
        return doc;
    }

    /// <summary>A new, untitled Word document, Excel sheet or presentation in its own tab; <paramref name="template"/> = the file it starts from.</summary>
    public Document? NewOfficeTab(DocumentKind kind, TabGroup? group = null, string? template = null, bool focus = true)
    {
        if (Model.Pinned && App.Current.MainAppWindow is { } main && main != this)
        {
            main.BringToFront();
            return main.NewOfficeTab(kind, null, template, focus);
        }
        if (DocumentManager.I.NewUntitled(kind) is not { } doc) return null;
        doc.MadeFrom = template;
        AddInPlaceOfEmpty(group ?? Model.ActiveGroup, doc);
        if (focus) FocusActiveSoon();
        return doc;
    }

    /// <summary>A template was opened: a new document made from it, as Office does. The template itself is one click away.</summary>
    private void OpenTemplate(string path, DocumentKind kind, TabGroup? group, bool focus)
    {
        // clicked once more in the folder tree: the new document nobody has touched yet is the answer
        if (DocumentManager.I.Documents.FirstOrDefault(d => d is { IsUntitled: true, IsDirty: false } && FileUtil.PathEquals(d.MadeFrom, path)) is { } again && Workspace.I.Locate(again) is { } where)
        {
            where.Group.Active = again;
            if (App.Current.WindowFor(where.Window) is { } w && w != this) w.BringToFront();
            if (focus) FocusActiveSoon();
            return;
        }
        if (NewOfficeTab(kind, group, path, focus) is not { } made) return;
        RecentFiles.I.Add(path);
        Toasts.Show(Loc.T("office.fromTemplate." + kind, Path.GetFileName(path)), ToastKind.Info, Loc.T("office.fromTemplate.edit"), () =>
        {
            var place = Workspace.I.Locate(made)?.Group;
            OpenFile(path, place, itself: true);
            if (place is null || made.IsDirty || !place.Tabs.Contains(made) || place.Tabs.Count < 2) return;
            place.Remove(made);
            if (!Workspace.I.IsOpenAnywhere(made)) DocumentManager.I.Close(made);
        }, seconds: 7);
    }

    /// <summary>Adds a tab; a lone untitled one nobody has used (fresh start) makes room for it instead of staying behind.</summary>
    private static void AddInPlaceOfEmpty(TabGroup target, Document doc)
    {
        static bool Unused(Document d) => d is { IsUntitled: true, IsDirty: false, MadeFrom: null } && (d is not TextDocument t || !t.HasBuffer || t.Buffer.TextLength == 0);
        var lone = target.Tabs.Count == 1 && Unused(target.Tabs[0]) ? target.Tabs[0] : null;
        target.Add(doc);
        if (lone is null || lone == doc) return;
        target.Remove(lone);
        if (!Workspace.I.IsOpenAnywhere(lone)) DocumentManager.I.Close(lone);
    }

    /// <summary>Opens a file in a tab (or activates its tab). <paramref name="focus"/> false keeps the keyboard where it is (the folder tree). A template gives a new document unless it is wanted <paramref name="itself"/>.</summary>
    public void OpenFile(string path, TabGroup? group = null, bool focus = true, bool itself = false)
    {
        if (string.IsNullOrWhiteSpace(path) || Directory.Exists(path)) return;
        if (Model.Pinned && App.Current.MainAppWindow is { } main && main != this)
        {
            main.OpenFile(path, focus: focus, itself: itself);
            if (DocumentManager.I.FindByPath(path) is { } opened && Workspace.I.Locate(opened) is { Window.IsMain: true }) main.BringToFront();
            return;
        }
        if (!File.Exists(path))
        {
            Toasts.Show(Loc.T("file.notFound", Path.GetFileName(path)), ToastKind.Warning);
            RecentFiles.I.Remove(path);
            return;
        }
        var existing = DocumentManager.I.FindByPath(path);
        if (existing is not null && Workspace.I.Locate(existing) is { } where)
        {
            where.Group.Active = existing;
            var w = App.Current.WindowFor(where.Window);
            if (w is not null && w != this) w.BringToFront();
            if (where.Window == Model) Model.ActiveGroup = where.Group;
            if (focus) FocusActiveSoon();
            return;
        }

        var office = Modules.Office.OfficeFileTypes.FromName(path);
        if (!itself && office is { } t && Modules.Office.OfficeFileTypes.IsTemplate(t))
        {
            OpenTemplate(FileUtil.Normalize(path), Modules.Office.OfficeFileTypes.Kind(t), group, focus);
            return;
        }

        var doc = DocumentManager.I.Open(path);
        if (office is { } show && Modules.Office.OfficeFileTypes.IsShow(show) && doc is Modules.Office.OfficeDocument deck) deck.OffersShow = true;
        if (FileStateStore.I.IsLocked(path) || IsReadOnlyAttribute(path)) doc.IsLocked = true;
        AddInPlaceOfEmpty(group ?? Model.ActiveGroup, doc);
        RecentFiles.I.Add(path);
        FileWatchService.I.Sync();
        if (focus) FocusActiveSoon();
    }

    private static bool IsReadOnlyAttribute(string path)
    {
        try { return File.GetAttributes(path).HasFlag(FileAttributes.ReadOnly); }
        catch { return false; }
    }

    public void OpenDialog()
    {
        var files = SettingsService.I.Get<FilesSettings>();
        var dlg = new OpenFileDialog
        {
            Multiselect = true,
            Title = Loc.T("dialog.openTitle"),
            Filter = OpenFilter(),
            InitialDirectory = CurrentFolder() ?? files.LastFolder ?? Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
        };
        if (dlg.ShowDialog(this) != true) return;
        files.LastFolder = Path.GetDirectoryName(dlg.FileNames[0]);
        foreach (var f in dlg.FileNames) OpenFile(f);
    }

    internal static string OpenFilter()
    {
        static string Group(string key, IEnumerable<string> extensions) => $"{Loc.T(key)}|{string.Join(";", extensions.Select(e => "*" + e))}";
        return string.Join("|", Loc.T("dialog.filterAll") + "|*.*", Group("dialog.filterWord", FileTypes.WordExt), Group("dialog.filterSheet", FileTypes.SheetExt), Group("dialog.filterSlides", FileTypes.SlidesExt),
            Group("dialog.filterPdf", [".pdf"]), Group("dialog.filterImages", FileTypes.ImageExt));
    }

    private string? CurrentFolder()
    {
        var p = ActiveDocument?.FilePath;
        return p is null ? null : Path.GetDirectoryName(p);
    }

    public void ReopenClosed()
    {
        while (RecentlyClosed.Count > 0)
        {
            var p = RecentlyClosed.Pop();
            if (File.Exists(p))
            {
                OpenFile(p);
                return;
            }
        }
        Toasts.Show(Loc.T("tab.nothingToReopen"));
    }

    private void FocusActiveSoon() => Dispatcher.BeginInvoke(() => ActiveView?.FocusContent(), System.Windows.Threading.DispatcherPriority.Input);

    // ───────────── save ─────────────

    public async Task<bool> SaveAsync(Document? doc = null, bool saveAs = false)
    {
        doc ??= ActiveDocument;
        if (doc is ISaveableDocument other) return await SaveOtherAsync(doc, other, saveAs);
        if (doc is not TextDocument text) return false;
        if (!text.IsLoaded) await text.LoadAsync();
        ActiveView?.CaptureState();

        if (text.IsLocked && !saveAs)
        {
            Toasts.Show(Loc.T("save.locked"), ToastKind.Warning, Loc.T("save.unlock"), () => SetLocked(text, false));
            return false;
        }

        var path = text.FilePath;
        if (path is null || saveAs)
        {
            path = AskSavePath(text);
            if (path is null) return false;
        }

        if (!TextFileIO.CanEncode(text.Buffer.Text, text.Encoding))
        {
            var choice = await Dialogs.Show(Loc.T("save.encodingTitle"), Loc.T("save.encodingText", text.EncodingLabel),
            [
                new DialogButton("utf8", Loc.T("save.encodingUtf8"), DialogButtonKind.Primary, IsDefault: true),
                new DialogButton("keep", Loc.T("save.encodingKeep")),
                new DialogButton("cancel", Loc.T("common.cancel"), DialogButtonKind.Ghost, IsCancel: true),
            ], glyph: Glyphs.Warning);
            if (choice is null or "cancel") return false;
            if (choice == "utf8")
            {
                text.Encoding = TextFileIO.Utf8NoBom;
                text.HasBom = false;
            }
        }

        try
        {
            text.SaveTo(path);
        }
        catch (UnauthorizedAccessException)
        {
            return await OfferElevatedSave(text, path);
        }
        catch (IOException ex)
        {
            Toasts.Show(Loc.T("save.failed", Path.GetFileName(path), ex.Message), ToastKind.Error);
            return false;
        }

        BackupStore.Delete(text.Id);
        RecentFiles.I.Add(path);
        FileWatchService.I.Sync();
        Toasts.Show(Loc.T("save.done", text.Title), ToastKind.Success, seconds: 1.6);
        UpdateTitle();
        return true;
    }

    /// <summary>Save / save as of a document that is not text (an edited image): the dialog here, the writing in the document.</summary>
    private async Task<bool> SaveOtherAsync(Document doc, ISaveableDocument saveable, bool saveAs)
    {
        ActiveView?.CaptureState();
        if (doc.IsLocked && !saveAs)
        {
            Toasts.Show(Loc.T("save.locked"), ToastKind.Warning, Loc.T("save.unlock"), () => SetLocked(doc, false));
            return false;
        }
        var path = doc.FilePath;
        var filter = 0;
        if (path is null || saveAs || saveable.MustSaveAs)
        {
            var (name, filters, index) = saveable.SaveAsDialog();
            if (AskSaveFile(name, filters, index, doc.FilePath) is not { } picked) return false;
            (path, filter) = picked;
        }
        try
        {
            while (true)
            {
                try
                {
                    if (!await saveable.SaveToAsync(path, filter)) return false;
                    break;
                }
                catch (FileInUseException ex)
                {
                    // Word, Excel, PowerPoint or some other program has it open: nothing is lost, the user decides
                    Log.Info($"save {path}: in use by {ex.Program ?? "another program"}");
                    var choice = await Dialogs.Show(Loc.T("save.inUseTitle"), Loc.T("save.inUseText", Path.GetFileName(path), ex.Program ?? Loc.T("save.inUseOther")),
                    [
                        new DialogButton("again", Loc.T("save.tryAgain"), DialogButtonKind.Primary, IsDefault: true),
                        new DialogButton("saveas", Loc.T("save.saveAsElsewhere")),
                        new DialogButton("cancel", Loc.T("common.cancel"), DialogButtonKind.Ghost, IsCancel: true),
                    ], glyph: Glyphs.Lock);
                    if (choice == "saveas") return await SaveAsync(doc, saveAs: true);
                    if (choice != "again") return false;
                }
            }
        }
        catch (UnauthorizedAccessException) when (saveable.CanSaveElevated)
        {
            var choice = await AskElevated(path);
            if (choice == "saveas") return await SaveAsync(doc, saveAs: true);
            if (choice != "admin") return false;
            if (!await saveable.SaveElevatedAsync(path, filter))
            {
                Toasts.Show(Loc.T("save.adminFailed"), ToastKind.Error);
                return false;
            }
        }
        catch (Exception ex) when (ex is UnauthorizedAccessException or IOException or NotSupportedException or InvalidOperationException or System.Runtime.InteropServices.ExternalException)
        {
            Log.Warn($"save {path}: {ex.Message}");
            Toasts.Show(Loc.T("save.failed", Path.GetFileName(path), ex.Message), ToastKind.Error, Loc.T("save.saveAsElsewhere"), () => _ = SaveAsync(doc, saveAs: true));
            return false;
        }
        RecentFiles.I.Add(doc.FilePath ?? path);
        FileWatchService.I.Sync();
        Toasts.Show(Loc.T("save.done", doc.Title), ToastKind.Success, seconds: 1.6);
        UpdateTitle();
        return true;
    }

    /// <summary>Test instances answer the file dialogs here (suggested name, filter → path and filter index, null = cancelled); a real dialog never opens in them.</summary>
    internal static Func<string, string, (string Path, int Filter)?>? SaveDialogForTest { get; set; }

    /// <summary>The "Save as" dialog: suggested name, filter list, the entry to preselect (1-based), the file whose folder it starts in.</summary>
    internal (string Path, int Filter)? AskSaveFile(string name, string filters, int index, string? nextTo)
    {
        if (AppEnv.TestMode) return SaveDialogForTest?.Invoke(name, filters);
        var files = SettingsService.I.Get<FilesSettings>();
        var dlg = new SaveFileDialog
        {
            Title = Loc.T("dialog.saveTitle"),
            FileName = name,
            Filter = filters,
            FilterIndex = index,
            InitialDirectory = nextTo is not null ? Path.GetDirectoryName(nextTo) : CurrentFolder() ?? files.LastFolder ?? Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
            AddExtension = true,
            OverwritePrompt = true,
        };
        if (dlg.ShowDialog(this) != true) return null;
        files.LastFolder = Path.GetDirectoryName(dlg.FileName);
        return (dlg.FileName, dlg.FilterIndex);
    }

    private string? AskSavePath(TextDocument text)
    {
        var files = SettingsService.I.Get<FilesSettings>();
        var lang = Languages.Get(text.LanguageId);
        var name = text.Title;
        if (!Path.HasExtension(name)) name += lang.DefaultExtension;
        var dlg = new SaveFileDialog
        {
            Title = Loc.T("dialog.saveTitle"),
            FileName = name,
            Filter = (lang.Id == Languages.PlainText ? "" : $"{lang.Name}|{string.Join(";", lang.Extensions.Select(e => "*" + e))}|") + Loc.T("dialog.filterAll") + "|*.*",
            InitialDirectory = text.FilePath is { } p ? Path.GetDirectoryName(p) : CurrentFolder() ?? files.LastFolder ?? Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
            AddExtension = false,
            OverwritePrompt = true,
        };
        if (dlg.ShowDialog(this) != true) return null;
        files.LastFolder = Path.GetDirectoryName(dlg.FileName);
        return dlg.FileName;
    }

    /// <summary>Protected file (e.g. hosts): write a temp copy and let an elevated copy of the app move it in place.</summary>
    private async Task<bool> OfferElevatedSave(TextDocument text, string path)
    {
        var choice = await AskElevated(path);
        if (choice == "saveas") return await SaveAsync(text, saveAs: true);
        if (choice != "admin") return false;

        var temp = Path.Combine(Path.GetTempPath(), "BetterNotepad-" + Guid.NewGuid().ToString("N") + ".tmp");
        try
        {
            TextFileIO.Write(temp, text.Buffer.Text, text.Encoding, text.HasBom);
            var ok = await Task.Run(() => ElevatedSave.Run(temp, path));
            if (!ok)
            {
                Toasts.Show(Loc.T("save.adminFailed"), ToastKind.Error);
                return false;
            }
            text.SaveToCompleted(path);
            Toasts.Show(Loc.T("save.done", text.Title), ToastKind.Success, seconds: 1.6);
            return true;
        }
        catch (Exception ex)
        {
            Log.Error("elevated save failed", ex);
            Toasts.Show(Loc.T("save.adminFailed"), ToastKind.Error);
            return false;
        }
        finally
        {
            try { File.Delete(temp); } catch { /* best effort */ }
        }
    }

    /// <summary>"admin", "saveas", "cancel" or null.</summary>
    private Task<string?> AskElevated(string path) => Dialogs.Show(Loc.T("save.deniedTitle"), Loc.T("save.deniedText", Path.GetFileName(path)),
        [
            new DialogButton("admin", Loc.T("save.asAdmin"), DialogButtonKind.Primary, IsDefault: true),
            new DialogButton("saveas", Loc.T("save.saveAsElsewhere")),
            new DialogButton("cancel", Loc.T("common.cancel"), DialogButtonKind.Ghost, IsCancel: true),
        ], glyph: Glyphs.Shield);

    public async Task SaveAllAsync()
    {
        foreach (var d in DocumentManager.I.Documents.ToList())
            if (d.IsDirty && d.CanSave) await SaveAsync(d);
    }

    // ───────────── close ─────────────

    /// <summary>Closes a tab; asks to save only when this was the last view of an unsaved document.</summary>
    public async Task<bool> CloseTabAsync(TabGroup group, Document doc)
    {
        var elsewhere = Workspace.I.Windows.SelectMany(w => w.Groups).Any(g => g != group && g.Tabs.Contains(doc));
        if (!elsewhere && doc.IsDirty)
        {
            group.Active = doc;
            var name = doc.Title;
            var choice = await Dialogs.Show(Loc.T("close.saveTitle", name), Loc.T("close.saveText"),
            [
                new DialogButton("save", Loc.T("close.save"), DialogButtonKind.Primary, IsDefault: true),
                new DialogButton("discard", Loc.T("close.discard"), DialogButtonKind.Danger),
                new DialogButton("cancel", Loc.T("common.cancel"), DialogButtonKind.Ghost, IsCancel: true),
            ], glyph: Glyphs.Save);
            if (choice is null or "cancel") return false;
            if (choice == "save" && !await SaveAsync(doc)) return false;
        }

        group.Remove(doc);
        if (!Workspace.I.IsOpenAnywhere(doc))
        {
            if (doc.FilePath is not null) RecentlyClosed.Push(doc.FilePath);
            BackupStore.Delete(doc.Id);
            DocumentManager.I.Close(doc);
            FileWatchService.I.Sync();
        }
        CleanupGroup(group);
        FocusActiveSoon();
        return true;
    }

    public async Task CloseOthersAsync(TabGroup group, Document keep)
    {
        foreach (var d in group.Tabs.Where(t => t != keep && !t.IsPinned).ToList())
            if (!await CloseTabAsync(group, d)) return;
    }

    public async Task CloseToRightAsync(TabGroup group, Document from)
    {
        var index = group.Tabs.IndexOf(from);
        foreach (var d in group.Tabs.Skip(index + 1).Where(t => !t.IsPinned).ToList())
            if (!await CloseTabAsync(group, d)) return;
    }

    public async Task CloseSavedAsync(TabGroup group)
    {
        foreach (var d in group.Tabs.Where(t => !t.IsDirty && !t.IsPinned).ToList())
            await CloseTabAsync(group, d);
    }

    public async Task CloseAllAsync(TabGroup group)
    {
        foreach (var d in group.Tabs.Where(t => !t.IsPinned).ToList())
            if (!await CloseTabAsync(group, d)) return;
    }

    /// <summary>Empty secondary group → unsplit; empty torn-off window → close it.</summary>
    private void CleanupGroup(TabGroup group)
    {
        if (group.Tabs.Count > 0) return;
        if (Model.Groups.Count > 1)
        {
            Model.RemoveGroup(group);
            return;
        }
        if (!Model.IsMain) Close();
    }

    // ───────────── rename ─────────────

    public void Rename(Document doc, string newName, TabChip? chip = null)
    {
        if (newName.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0)
        {
            chip?.ShakeRename();
            Toasts.Show(Loc.T("rename.invalid"), ToastKind.Warning);
            return;
        }
        if (doc.IsUntitled)
        {
            doc.UntitledName = doc.CleanUntitledName(newName);
            return;
        }
        // a Word / Excel / PowerPoint file under another kind of name is opened anew below: not while it has unsaved changes
        var otherKind = FileTypes.IsOffice(doc.Kind) && FileTypes.KindFor(newName) != doc.Kind;
        if (otherKind && doc.IsDirty)
        {
            chip?.ShakeRename();
            Toasts.Show(Loc.T("office.renameKind"), ToastKind.Warning);
            return;
        }
        var oldPath = doc.FilePath!;
        var target = Path.Combine(Path.GetDirectoryName(oldPath)!, newName);
        if (string.Equals(target, oldPath, StringComparison.Ordinal)) return;
        if (File.Exists(target) && !string.Equals(target, oldPath, StringComparison.OrdinalIgnoreCase))
        {
            chip?.ShakeRename();
            Toasts.Show(Loc.T("rename.exists", newName), ToastKind.Warning);
            return;
        }
        try
        {
            File.Move(oldPath, target);
            doc.ChangePath(target);
            if (FileStateStore.I.IsLocked(oldPath))
            {
                FileStateStore.I.SetLocked(oldPath, false);
                FileStateStore.I.SetLocked(target, true);
            }
            if (FileStateStore.I.Get(oldPath).KeepFormat)
            {
                FileStateStore.I.Update(oldPath, static f => f with { KeepFormat = false });
                FileStateStore.I.Update(target, static f => f with { KeepFormat = true });
            }
            RecentFiles.I.Remove(oldPath);
            RecentFiles.I.Add(target);
            FileWatchService.I.Sync();
            Toasts.Show(Loc.T("rename.done", newName), ToastKind.Success, seconds: 1.6);
            if (otherKind) ReopenAs(doc, DocumentManager.I.CreateFor(target));
        }
        catch (Exception ex)
        {
            chip?.ShakeRename();
            Toasts.Show(Loc.T("rename.failed", ex.Message), ToastKind.Error);
        }
    }

    /// <summary>The same file as another kind of document, in the same place of every group that shows it.</summary>
    private static void ReopenAs(Document old, Document fresh)
    {
        var places = Workspace.I.AllGroups.Where(g => g.Tabs.Contains(old)).Select(g => (Group: g, Index: g.Tabs.IndexOf(old), Active: g.Active == old)).ToList();
        foreach (var (g, _, _) in places) g.Remove(old);
        DocumentManager.I.Close(old);
        DocumentManager.I.Add(fresh);
        fresh.IsPinned = old.IsPinned;
        fresh.IsLocked = old.IsLocked;
        foreach (var (g, index, active) in places) g.Add(fresh, index, active);
    }

    /// <summary>A document that is text underneath (RTF, flat XML), or a file that is something else than its name says and readable as text.</summary>
    internal static bool CanOpenAsText(Document? doc) =>
        doc is Modules.Office.OfficeDocument { FilePath: { } path } office && File.Exists(path) && (Modules.Office.OfficeFileTypes.IsText(office.Type)
            || office.Error == Modules.Office.OfficeOpenError.WrongContent && !DocumentManager.IsBinary(path));

    /// <summary>A text tab of a file that has a document tab otherwise.</summary>
    internal static bool CanOpenAsDocument(Document? doc) => doc is TextDocument { FilePath: { } path } && FileTypes.IsOffice(FileTypes.KindFor(path)) && File.Exists(path);

    public void OpenAsText(Document doc) => ReopenAs(doc, static path => new TextDocument(path));

    public void OpenAsDocument(Document doc) => ReopenAs(doc, static path => DocumentManager.I.CreateFor(path));

    private void ReopenAs(Document doc, Func<string, Document> make)
    {
        if (doc.IsDirty)
        {
            Toasts.Show(Loc.T("office.asText.dirty"), ToastKind.Warning);
            return;
        }
        ReopenAs(doc, make(doc.FilePath!));
        FileWatchService.I.Sync();
        FocusActiveSoon();
    }

    public void BeginRename(Document? doc = null)
    {
        doc ??= ActiveDocument;
        if (doc is null) return;
        var loc = Workspace.I.Locate(doc);
        if (loc is null) return;
        var view = App.Current.WindowFor(loc.Value.Window)?._groupViews.GetValueOrDefault(loc.Value.Group);
        view?.ChipFor(doc)?.BeginRename();
    }

    // ───────────── lock (read-only) ─────────────

    public async void SetLocked(Document doc, bool locked)
    {
        if (!locked && doc.FilePath is { } path && IsReadOnlyAttribute(path))
        {
            var choice = await Dialogs.Show(Loc.T("lock.attrTitle"), Loc.T("lock.attrText", doc.Title),
            [
                new DialogButton("remove", Loc.T("lock.attrRemove"), DialogButtonKind.Primary, IsDefault: true),
                new DialogButton("app", Loc.T("lock.attrAppOnly")),
                new DialogButton("cancel", Loc.T("common.cancel"), DialogButtonKind.Ghost, IsCancel: true),
            ], glyph: Glyphs.Unlock);
            if (choice is null or "cancel") return;
            if (choice == "remove")
            {
                try { File.SetAttributes(path, File.GetAttributes(path) & ~FileAttributes.ReadOnly); }
                catch (Exception ex) { Toasts.Show(ex.Message, ToastKind.Error); return; }
            }
        }
        doc.IsLocked = locked;
        if (doc.FilePath is not null) FileStateStore.I.SetLocked(doc.FilePath, locked);
        Toasts.Show(Loc.T(locked ? "lock.on" : "lock.off", doc.Title), ToastKind.Info, seconds: 1.8);
    }

    // ───────────── moving tabs between groups and windows ─────────────

    public void MoveTab(TabGroup source, TabGroup target, Document doc, int index = -1)
    {
        if (source == target)
        {
            if (index >= 0) target.Move(doc, index);
            target.Active = doc;
            return;
        }
        if (!target.Tabs.Contains(doc)) target.Add(doc, index);
        else target.Active = doc;
        source.Remove(doc);
        var sourceWindow = Workspace.I.Windows.FirstOrDefault(w => w.Groups.Contains(source));
        var targetWindow = Workspace.I.Windows.FirstOrDefault(w => w.Groups.Contains(target));
        if (targetWindow is not null)
        {
            targetWindow.ActiveGroup = target;
            App.Current.WindowFor(targetWindow)?.BringToFront();
        }
        if (sourceWindow is not null) App.Current.WindowFor(sourceWindow)?.CleanupGroup(source);
    }

    /// <summary>Tab dropped outside every tab strip: it becomes its own window under the cursor.</summary>
    public void TearOff(TabGroup source, Document doc, Point deviceCursor)
    {
        var dip = DeviceToDip(deviceCursor);
        var model = new WindowModel();
        model.Bounds = new Rect(dip.X - 140, dip.Y - 20, Math.Min(ActualWidth, 980), Math.Min(ActualHeight, 680));
        model.Groups[0].Add(doc);
        source.Remove(doc);
        Workspace.I.Windows.Add(model);
        CleanupGroup(source);
    }

    public void MoveToNewWindow(TabGroup source, Document doc)
    {
        var p = new Point(Left + 80, Top + 80);
        var model = new WindowModel { Bounds = new Rect(p.X, p.Y, Math.Min(ActualWidth, 980), Math.Min(ActualHeight, 680)) };
        model.Groups[0].Add(doc);
        source.Remove(doc);
        Workspace.I.Windows.Add(model);
        CleanupGroup(source);
    }

    /// <summary>Split the window (VS Code style: the active document also opens in the new group).</summary>
    public void Split(Orientation orientation, bool moveInsteadOfCopy = false)
    {
        if (Model.Pinned) return; // one tab, edge to edge
        var doc = ActiveDocument;
        Model.SplitOrientation = orientation;
        var target = Model.Groups.Count > 1 ? Model.Groups.First(g => g != Model.ActiveGroup) : Model.AddGroup();
        if (doc is not null)
        {
            target.Add(doc);
            if (moveInsteadOfCopy) Model.ActiveGroup.Remove(doc);
        }
        else
        {
            target.Add(DocumentManager.I.NewUntitled());
        }
        Model.ActiveGroup = target;
        FocusActiveSoon();
    }

    public void Unsplit()
    {
        if (Model.Groups.Count < 2) return;
        var keep = Model.Groups[0];
        foreach (var g in Model.Groups.Skip(1).ToList())
        {
            foreach (var d in g.Tabs.ToList())
            {
                if (!keep.Tabs.Contains(d)) keep.Add(d, activate: false);
                g.Remove(d);
            }
            Model.RemoveGroup(g);
        }
        Model.ActiveGroup = keep;
    }

    public void FocusOtherGroup()
    {
        if (Model.Groups.Count < 2) return;
        Model.ActiveGroup = Model.Groups.First(g => g != Model.ActiveGroup);
        FocusActiveSoon();
    }

    // ───────────── changes made by other programs ─────────────

    private void OnWindowActivated(object? sender, EventArgs e)
    {
        PinnedWindows.Touch(Model);
        if (!Model.IsMain && !IsActive) return;
        CheckExternalChanges(Model.AllDocuments);
    }

    /// <summary>Called by the watcher (any window) and on activation: marks documents and queues prompts.</summary>
    public void CheckExternalChanges(IEnumerable<Document> docs)
    {
        foreach (var d in docs.OfType<TextDocument>().ToList())
        {
            if (!d.IsLoaded || d.FilePath is null) continue;
            if (!d.DiskDiffers(out var deleted)) continue;
            if (d.TailMode && !deleted && !d.IsDirty)
            {
                _ = ReloadTail(d);
                continue;
            }
            var change = deleted ? ExternalChange.Deleted : ExternalChange.Modified;
            if (d.External != change) d.External = change;
            if (IsActive && Model.AllDocuments.Contains(d)) QueueExternalPrompt(d);
        }
        // saveable non-text documents (images): nothing to lose → read the new file quietly; unsaved changes → ask
        foreach (var d in docs.Where(x => x is ISaveableDocument && x.FilePath is not null).ToList())
        {
            var other = (ISaveableDocument)d;
            if (!other.DiskDiffers(out var deleted))
            {
                // the file is back as it was (another program saved it by deleting and renaming): no question any more
                if (d.External == ExternalChange.Deleted) d.External = ExternalChange.None;
                continue;
            }
            if (!deleted && !other.HasOwnChanges)
            {
                d.External = ExternalChange.None;
                _ = other.ReloadAsync();
                continue;
            }
            var change = deleted ? ExternalChange.Deleted : ExternalChange.Modified;
            if (d.External != change) d.External = change;
            if (IsActive && Model.AllDocuments.Contains(d)) QueueExternalPrompt(d);
        }
    }

    private async Task ReloadTail(TextDocument d)
    {
        await d.ReloadAsync();
        foreach (var w in App.Current.OpenWindows)
            foreach (var g in w.Model.Groups)
                if (g.Active == d && w.ViewOf(g)?.ActiveView?.Editor is { } ed)
                    ed.ScrollToEnd();
    }

    internal TabGroupView? ViewOf(TabGroup g) => _groupViews.GetValueOrDefault(g);

    public void QueueExternalPrompt(Document d)
    {
        if (_externalQueue.Contains(d)) return;
        _externalQueue.Enqueue(d);
        if (!_externalPromptOpen) _ = PumpExternalPrompts();
    }

    private async Task PumpExternalPrompts()
    {
        _externalPromptOpen = true;
        try
        {
            while (_externalQueue.Count > 0)
            {
                var d = _externalQueue.Dequeue();
                if (d is ISaveableDocument other && d.External != ExternalChange.None && DocumentManager.I.Documents.Contains(d))
                {
                    await PromptOther(d, other);
                    continue;
                }
                if (d is not TextDocument t || d.External == ExternalChange.None || !DocumentManager.I.Documents.Contains(d)) continue;
                if (t.External == ExternalChange.Deleted) await PromptDeleted(t);
                else await PromptModified(t);
            }
        }
        finally
        {
            _externalPromptOpen = false;
        }
    }

    private async Task PromptModified(TextDocument t)
    {
        var loc = Workspace.I.Locate(t);
        if (loc is { } l && l.Window == Model) l.Group.Active = t;
        var choice = await Dialogs.Show(Loc.T("external.modifiedTitle", t.Title), Loc.T("external.modifiedText"),
        [
            new DialogButton("reload", Loc.T("external.reload"), DialogButtonKind.Primary, IsDefault: true),
            new DialogButton("keep", Loc.T("external.keep")),
            new DialogButton("compare", Loc.T("external.compare"), DialogButtonKind.Ghost),
        ], glyph: Glyphs.Refresh);
        switch (choice)
        {
            case "reload":
                await t.ReloadAsync();
                Toasts.Show(Loc.T("external.reloaded", t.Title), ToastKind.Info, seconds: 1.8);
                break;
            case "compare":
                await OpenCompareWithDisk(t);
                t.KeepMine();
                break;
            default:
                t.KeepMine();
                break;
        }
    }

    private async Task PromptDeleted(TextDocument t)
    {
        var loc = Workspace.I.Locate(t);
        if (loc is { } l && l.Window == Model) l.Group.Active = t;
        var choice = await Dialogs.Show(Loc.T("external.deletedTitle", t.Title), Loc.T("external.deletedText"),
        [
            new DialogButton("keep", Loc.T("external.keepInApp"), DialogButtonKind.Primary, IsDefault: true),
            new DialogButton("close", Loc.T("external.closeTab"), DialogButtonKind.Danger),
        ], glyph: Glyphs.Warning);
        if (choice == "close" && Workspace.I.Locate(t) is { } where)
        {
            t.External = ExternalChange.None;
            t.MarkClean();
            where.Group.Remove(t);
            DocumentManager.I.Close(t);
            CleanupGroup(where.Group);
            return;
        }
        if (!t.IsLoaded) await t.LoadAsync();
        t.External = ExternalChange.None;
        t.MarkForcedDirty();
    }

    /// <summary>A changed image (or another saveable non-text document) was changed or deleted by another program.</summary>
    private async Task PromptOther(Document d, ISaveableDocument other)
    {
        var loc = Workspace.I.Locate(d);
        if (loc is { } l && l.Window == Model) l.Group.Active = d;
        if (d.External == ExternalChange.Deleted)
        {
            var gone = await Dialogs.Show(Loc.T("external.deletedTitle", d.Title), Loc.T("external.deletedText"),
            [
                new DialogButton("keep", Loc.T("external.keepInApp"), DialogButtonKind.Primary, IsDefault: true),
                new DialogButton("close", Loc.T("external.closeTab"), DialogButtonKind.Danger),
            ], glyph: Glyphs.Warning);
            if (gone == "close" && Workspace.I.Locate(d) is { } where)
            {
                d.External = ExternalChange.None;
                where.Group.Remove(d);
                if (!Workspace.I.IsOpenAnywhere(d)) DocumentManager.I.Close(d);
                CleanupGroup(where.Group);
                return;
            }
            other.KeepMine();
            return;
        }
        var choice = await Dialogs.Show(Loc.T("external.modifiedTitle", d.Title), Loc.T("external.modifiedText"),
        [
            new DialogButton("reload", Loc.T("external.reload"), DialogButtonKind.Primary, IsDefault: true),
            new DialogButton("keep", Loc.T("external.keep")),
        ], glyph: Glyphs.Refresh);
        if (choice == "reload")
        {
            await other.ReloadAsync();
            Toasts.Show(Loc.T("external.reloaded", d.Title), ToastKind.Info, seconds: 1.8);
        }
        else
        {
            other.KeepMine();
        }
    }

    /// <summary>Unified diff: disk version vs. the version in the app, in a new tab.</summary>
    public async Task OpenCompareWithDisk(TextDocument t)
    {
        if (t.FilePath is null) return;
        string disk;
        try
        {
            disk = (await Task.Run(() => TextFileIO.Read(t.FilePath))).Text;
        }
        catch (Exception ex)
        {
            Toasts.Show(ex.Message, ToastKind.Error);
            return;
        }
        var mine = t.HasBuffer ? t.Buffer.Text : "";
        var diff = LineDiff.Unified(disk, mine, Loc.T("compare.diskSide", t.Title), Loc.T("compare.appSide", t.Title));
        var tab = NewTab(content: diff, languageId: "diff");
        tab.UntitledName = Loc.T("compare.tabName", t.Title);
    }

    public async Task CompareTabs(Document a, Document b)
    {
        if (a is not TextDocument ta || b is not TextDocument tb) return;
        if (!ta.IsLoaded) await ta.LoadAsync();
        if (!tb.IsLoaded) await tb.LoadAsync();
        var diff = LineDiff.Unified(ta.Buffer.Text, tb.Buffer.Text, ta.Title, tb.Title);
        var tab = NewTab(content: diff, languageId: "diff");
        tab.UntitledName = Loc.T("compare.tabName2", ta.Title, tb.Title);
    }

    // ───────────── misc file actions ─────────────

    public void RevealInExplorer(Document doc)
    {
        if (doc.FilePath is not null) RevealPath(doc.FilePath);
    }

    /// <summary>Selects a file or folder in Explorer.</summary>
    internal void RevealPath(string path)
    {
        if (AppEnv.TestMode) return; // a test instance never starts programs
        try { Process.Start(new ProcessStartInfo("explorer.exe", $"/select,\"{path}\"") { UseShellExecute = true }); }
        catch (Exception ex) { Toasts.Show(ex.Message, ToastKind.Error); }
    }

    /// <summary>Test instances: the file that would have been handed to another program.</summary>
    internal string? LastOpenedElsewhere { get; private set; }

    /// <summary>Windows' own "Open with" list for a file this app cannot show (not the default program: that may be this app).</summary>
    public void OpenInOtherProgram(string path)
    {
        LastOpenedElsewhere = path;
        if (AppEnv.TestMode) return; // a test instance never starts programs
        try
        {
            Process.Start(new ProcessStartInfo(path) { UseShellExecute = true, Verb = "openas" });
        }
        catch (Exception ex)
        {
            Toasts.Show(ex.Message, ToastKind.Error);
        }
    }

    public void CopyPath(Document doc, bool nameOnly)
    {
        var text = nameOnly ? doc.Title : doc.FilePath ?? doc.Title;
        try
        {
            Clipboard.SetText(text);
            Toasts.Show(Loc.T("tab.copied", text), ToastKind.Success, seconds: 1.4);
        }
        catch (Exception ex)
        {
            Toasts.Show(ex.Message, ToastKind.Error);
        }
    }

    public async Task ReopenWithEncoding(TextDocument doc, Encoding enc)
    {
        if (doc.FilePath is null)
        {
            doc.Encoding = enc;
            return;
        }
        if (doc.IsDirty)
        {
            var choice = await Dialogs.Show(Loc.T("encoding.reopenTitle"), Loc.T("encoding.reopenDirty"),
            [
                new DialogButton("reopen", Loc.T("encoding.reopen"), DialogButtonKind.Primary, IsDefault: true),
                new DialogButton("cancel", Loc.T("common.cancel"), DialogButtonKind.Ghost, IsCancel: true),
            ], glyph: Glyphs.Warning);
            if (choice != "reopen") return;
        }
        await doc.ReloadAsync(enc);
        doc.HasBom = false;
    }
}
